"""
api.py
──────
FastAPI HTTP API cho KisorDoc.
Chạy song song với Gradio UI (app.py) qua runner.py.

Endpoints:
    GET  /                        → health check
    GET  /options                 → danh sách option/quy trình
    GET  /packages?option=Opt1    → danh sách gói thầu theo option
    GET  /templates?option=Opt1   → danh sách template theo option
    POST /generate                → sinh văn bản (background job)
    GET  /jobs/{job_id}           → trạng thái + log của job
    GET  /jobs/{job_id}/files     → download file output (zip)
    DELETE /jobs/{job_id}         → xóa job khỏi store

Chạy độc lập:
    uvicorn api:app --host 127.0.0.1 --port 8000 --reload

Hay qua runner.py:
    python runner.py
"""

from __future__ import annotations

import io
import os
import threading
import time
import uuid
import zipfile
from datetime import datetime
from enum import Enum
from pathlib import Path
from typing import Any, Dict, List, Optional
from urllib.parse import urlparse

from fastapi import BackgroundTasks, FastAPI, Header, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from pydantic import BaseModel

# ── Import engine ────────────────────────────────────────────────────────────
from kisorlib.engine import (
    LEVEL_ERROR,
    LEVEL_SUCCESS,
    LEVEL_WARNING,
    GenerateRequest,
    GenerateResult,
    generate_documents,
    list_packages,
    list_templates,
    validate_placeholders,
)
from kisorlib.config import load_config   # type: ignore


# ──────────────────────────────────────────────────────────────────────────────
# App setup
# ──────────────────────────────────────────────────────────────────────────────

API_VERSION = Path("VERSION").read_text(encoding="utf-8").strip() if Path("VERSION").exists() else "?"

app = FastAPI(
    title="KisorDoc API",
    description="REST API để sinh văn bản Word từ template + dữ liệu Excel.",
    version=API_VERSION,
    docs_url="/docs",
    redoc_url="/redoc",
)

# CORS — chỉ cho phép frontend cục bộ
_CONFIGURED_CORS_ORIGINS = [
    o.strip()
    for o in os.environ.get("CORS_ORIGINS", "http://localhost:3000,http://localhost:5173").split(",")
    if o.strip()
]

app.add_middleware(
    CORSMiddleware,
    allow_origins=_CONFIGURED_CORS_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

_TRUSTED_WEBVIEW_HOSTS = {"127.0.0.1", "localhost", "::1", "[::1]", "tauri.localhost"}


def _is_trusted_local_origin(origin_or_referer: str) -> bool:
    """Chỉ chấp nhận Origin/Referer từ localhost, 127.0.0.1, ::1, tauri://localhost hoặc danh sách CORS_ORIGINS."""
    val = (origin_or_referer or "").strip()
    if not val or val.lower() == "null":
        return False
    if val in _CONFIGURED_CORS_ORIGINS:
        return True
    try:
        parsed = urlparse(val)
    except Exception:
        return False
    scheme = (parsed.scheme or "").lower()
    host = (parsed.hostname or "").lower()
    if scheme == "tauri" and host == "localhost":
        return True
    if scheme in ("http", "https") and host in _TRUSTED_WEBVIEW_HOSTS:
        return True
    return False


def _verify_csrf_headers(request: Request) -> None:
    """
    Chống trang web lạ mở trong trình duyệt gọi lén (CSRF / Drive-by POST) vào 127.0.0.1:8000:
    - Tauri Rust (reqwest), CLI nội bộ, TestClient: không gửi Origin / Sec-Fetch-Site -> hợp lệ.
    - Trình duyệt web từ domain ngoài hoặc sandbox/file://: gửi Sec-Fetch-Site=cross-site hoặc Origin lạ/null -> chặn 403.
    """
    origin = request.headers.get("origin")
    sec_fetch_site = (request.headers.get("sec-fetch-site") or "").strip().lower()
    referer = request.headers.get("referer")

    if origin is not None and not _is_trusted_local_origin(origin):
        raise HTTPException(
            status_code=403,
            detail=f"Từ chối yêu cầu từ Origin không tin cậy ('{origin}') để bảo vệ dữ liệu cục bộ (CSRF).",
        )

    if sec_fetch_site == "cross-site":
        if not (origin and _is_trusted_local_origin(origin)):
            raise HTTPException(
                status_code=403,
                detail="Từ chối yêu cầu cross-site từ trình duyệt bên ngoài vào API cục bộ (CSRF).",
            )

    if origin is None and referer is not None and not _is_trusted_local_origin(referer):
        raise HTTPException(
            status_code=403,
            detail="Từ chối yêu cầu có Referer từ trang web bên ngoài (CSRF).",
        )


@app.middleware("http")
async def csrf_protection_middleware(request: Request, call_next):
    if request.method in ("POST", "PUT", "PATCH", "DELETE"):
        try:
            _verify_csrf_headers(request)
        except HTTPException as exc:
            return JSONResponse(status_code=exc.status_code, content={"detail": exc.detail})
    return await call_next(request)


# ──────────────────────────────────────────────────────────────────────────────
# Job store (in-memory)
# Đủ cho dùng nội bộ. Scale ra thì thay bằng Redis.
# ──────────────────────────────────────────────────────────────────────────────

class JobStatus(str, Enum):
    PENDING   = "pending"
    RUNNING   = "running"
    DONE      = "done"
    FAILED    = "failed"
    CANCELLED = "cancelled"


class JobRecord(BaseModel):
    job_id:          str
    status:          JobStatus = JobStatus.PENDING
    created_at:      str
    finished_at:     Optional[str] = None
    total_count:     int = 0
    completed_count: int = 0
    request:         Dict[str, Any] = {}
    log:             List[Dict[str, Any]] = []
    result:          Optional[Dict[str, Any]] = None
    error:           Optional[str] = None


# Dict[job_id → JobRecord]  +  Dict[job_id → Event]  +  Lock để thread-safe
_job_store: Dict[str, JobRecord] = {}
_cancel_events: Dict[str, threading.Event] = {}
_store_lock = threading.Lock()

# Giữ tối đa N job gần nhất trong memory
_MAX_JOBS = int(os.environ.get("KISORDOC_MAX_JOBS", 100))


def _new_job(req: GenerateRequest) -> JobRecord:
    job_id = str(uuid.uuid4())
    record = JobRecord(
        job_id=job_id,
        created_at=datetime.now().isoformat(),
        total_count=len(req.templates),
        completed_count=0,
        request=req.model_dump(),
    )
    with _store_lock:
        _job_store[job_id] = record
        _cancel_events[job_id] = threading.Event()
        # Evict job cũ nhất nếu vượt giới hạn
        if len(_job_store) > _MAX_JOBS:
            oldest = next(iter(_job_store))
            del _job_store[oldest]
            _cancel_events.pop(oldest, None)
    return record


def _get_job(job_id: str) -> JobRecord:
    with _store_lock:
        job = _job_store.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail=f"Job '{job_id}' không tồn tại")
    return job


def _update_job(job_id: str, **kwargs):
    with _store_lock:
        job = _job_store.get(job_id)
        if job:
            for k, v in kwargs.items():
                setattr(job, k, v)


# ──────────────────────────────────────────────────────────────────────────────
# Background worker
# ──────────────────────────────────────────────────────────────────────────────

def _run_job(job_id: str, req: GenerateRequest):
    """Chạy trong background thread — cập nhật job store qua callback."""
    with _store_lock:
        cancel_ev = _cancel_events.get(job_id)

    if cancel_ev is not None and cancel_ev.is_set():
        _update_job(
            job_id,
            status=JobStatus.CANCELLED,
            finished_at=datetime.now().isoformat(),
        )
        with _store_lock:
            _cancel_events.pop(job_id, None)
        return

    _update_job(job_id, status=JobStatus.RUNNING)

    def on_progress(event: dict):
        with _store_lock:
            job = _job_store.get(job_id)
            if job:
                if "progress_step" in event:
                    job.completed_count = int(event["progress_step"])
                    if "progress_total" in event:
                        job.total_count = int(event["progress_total"])
                job.log.append({**event, "ts": datetime.now().isoformat()})

    try:
        result: GenerateResult = generate_documents(
            req,
            on_progress=on_progress,
            cancel_event=cancel_ev,
        )

        final_status = (
            JobStatus.CANCELLED
            if result.cancelled
            else (JobStatus.DONE if result.success else JobStatus.FAILED)
        )

        _update_job(
            job_id,
            status=final_status,
            finished_at=datetime.now().isoformat(),
            result={
                "success":          result.success,
                "cancelled":        result.cancelled,
                "total":            result.total,
                "succeeded":        result.succeeded,
                "failed":           result.failed,
                "skipped":          result.skipped,
                "duration_seconds": result.duration_seconds,
                "output_paths":     result.output_paths,
                "files": [
                    {
                        "template_name": f.template_name,
                        "success":       f.success,
                        "output_path":   f.output_path,
                        "error":         f.error,
                    }
                    for f in result.files
                ],
            },
        )
    except Exception as exc:
        _update_job(
            job_id,
            status=JobStatus.FAILED,
            finished_at=datetime.now().isoformat(),
            error=str(exc),
        )
    finally:
        with _store_lock:
            _cancel_events.pop(job_id, None)


# ──────────────────────────────────────────────────────────────────────────────
# Request / Response schemas
# ──────────────────────────────────────────────────────────────────────────────

class GenerateAPIRequest(BaseModel):
    """
    Body của POST /generate.
    Mở rộng GenerateRequest với thêm trường API-specific.
    """
    option:           str
    package_label:    str            # label hiển thị, ví dụ "01. MS26-01 - Gói thầu XYZ"
    templates:        List[str]      # danh sách tên template (không extension)
    config_row_range: Optional[str] = None
    group_name:       Optional[str] = None
    dry_run:          bool = False
    preserve_output:  bool = False
    # Tương lai: webhook_url để notify khi xong
    # webhook_url: Optional[str] = None


class JobCreatedResponse(BaseModel):
    job_id:    str
    status:    str
    poll_url:  str


class JobStatusResponse(BaseModel):
    job_id:          str
    status:          str
    created_at:      str
    finished_at:     Optional[str]
    total_count:     int = 0
    completed_count: int = 0
    log_count:       int
    log:             List[Dict[str, Any]]
    request:         Dict[str, Any] = {}
    result:          Optional[Dict[str, Any]]
    error:           Optional[str]


# ──────────────────────────────────────────────────────────────────────────────
# Helper: resolve package_label → package_id
# ──────────────────────────────────────────────────────────────────────────────

def _resolve_package_id(option: str, package_label: str) -> str:
    """
    UI dùng package_label (chuỗi hiển thị từ safe_format theo cột Show).
    engine.py dùng package_id (giá trị cột key_id).

    Hàm này query đúng sheet của option để map label → id.
    Nếu không khớp label thì giả sử caller đã truyền thẳng ID.
    """
    from kisorlib.dataset import DataSet             # type: ignore
    from kisorlib.service import KisorService        # type: ignore
    from kisorlib.utils import (                     # type: ignore
        _parse_repeat_key_id,
        _parse_repeat_sheet_config,
        resolve_sheet_query,
        safe_format,
    )
    import re as _re

    cfg = load_config()
    ds = DataSet(cfg)
    svc = KisorService(cfg, ds)
    opt_config = svc.get_option_config(option)

    key_id_raw = opt_config.get("key_id", "ID") or "ID"
    left_key, _ = _parse_repeat_key_id(key_id_raw)
    show_format = opt_config.get("show", cfg.DefaultShow)
    if "|" in show_format:
        show_format = show_format.split("|")[0].strip()

    sheet = opt_config.get("sheet", cfg.DataSheet)
    if opt_config.get("type") == "Repeat":
        left_sheet, _, _ = _parse_repeat_sheet_config(opt_config)
        where_clause = ""
        where_parts = _re.split(r"\s+WHERE\s+", sheet, flags=_re.IGNORECASE)
        if len(where_parts) > 1:
            where_clause = " WHERE " + where_parts[1].replace("==", "=").strip()
        sql = (
            f'SELECT * FROM "{left_sheet}"{where_clause}'
            if left_sheet
            else resolve_sheet_query(sheet)
        )
    else:
        sql = resolve_sheet_query(sheet)

    try:
        rows = ds.query(sql)
    except Exception:
        return package_label

    for row in rows:
        label = safe_format(show_format, row)
        if label == package_label:
            return str(row.get(left_key, package_label)).strip()

    # Không tìm thấy → giả sử caller truyền thẳng ID
    return package_label


# ──────────────────────────────────────────────────────────────────────────────
# Routes
# ──────────────────────────────────────────────────────────────────────────────

@app.get("/", tags=["health"])
def health():
    """Health check — kiểm tra API đang sống."""
    return {
        "status":  "ok",
        "version": API_VERSION,
        "time":    datetime.now().isoformat(),
    }


@app.get("/options", tags=["metadata"])
def get_options():
    """
    Trả về danh sách option (quy trình) từ sheet Options.
    Mỗi item có dạng: {"key": "Opt1", "label": "Opt1: ...", "type": ""}
    """
    try:
        from kisorlib.dataset import DataSet         # type: ignore

        cfg = load_config()
        ds = DataSet(cfg)
        rows = ds.query("SELECT Key, Value, Type FROM Options ORDER BY Key")
        return [
            {
                "key": str(r.get("Key", "")).strip(),
                "label": f"{str(r.get('Key','')).strip()}: {str(r.get('Value','')).strip()}",
                "type": str(r.get("Type") or "").strip(),
            }
            for r in rows
        ]
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/packages", tags=["metadata"])
def get_packages(option: str = Query(..., description="Option key, ví dụ 'Opt1'")):
    """
    Trả về danh sách gói thầu theo option, định dạng theo cột Show của sheet Options.
    Mỗi item: {"id": "...", "label": "01. MS26-01 - Tên gói thầu"}
    """
    try:
        from kisorlib.dataset import DataSet             # type: ignore
        from kisorlib.service import KisorService        # type: ignore

        cfg = load_config()
        ds = DataSet(cfg)
        labels = KisorService(cfg, ds).get_packages(option)
        return [{"id": label, "label": label} for label in labels]
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/templates", tags=["metadata"])
def get_templates(option: str = Query(..., description="Option key, ví dụ 'Opt1'")):
    """
    Trả về danh sách template theo option, kèm tên hiển thị từ cột Name của sheet Workflow.
    Mỗi item: {"file": "0. Danh muc.A-Template", "name": "Bảng kê hồ sơ-trên 50 triệu"}
    """
    try:
        from kisorlib.dataset import DataSet             # type: ignore
        from kisorlib.utils import _str                  # type: ignore

        stems = list_templates(option=option)
        cfg = load_config()
        ds = DataSet(cfg)

        wf_map: Dict[str, str] = {}
        try:
            ws_rows = ds.query("SELECT * FROM Workflow")
        except Exception:
            ws_rows = []

        for r in ws_rows:
            r_opt = _str(r.get("Option"))
            if r_opt and r_opt != option:
                continue
            f_val = _str(r.get("File"))
            n_val = _str(r.get("Name"))
            if f_val and n_val:
                f_stem = Path(f_val).stem if f_val.lower().endswith(".docx") else f_val
                # Ưu tiên dòng khớp đúng Option
                if r_opt == option or f_stem.lower() not in wf_map:
                    wf_map[f_stem.lower()] = n_val

        return [
            {"file": stem, "name": wf_map.get(stem.lower()) or stem}
            for stem in stems
        ]
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/repeat-members", tags=["metadata"])
def get_repeat_members(
    option: str = Query(..., description="Option key có Type=Repeat, ví dụ 'Opt7'"),
    package_label: str = Query("", description="Label gói thầu đang chọn"),
    group: str = Query("", description="Tên nhóm lặp (Name trong Workflow)"),
):
    """
    Trả về danh sách Nhóm lặp (groups) và Đối tượng lặp (members) cho Option có Type=Repeat,
    giống logic của Gradio UI (app.py).
    """
    try:
        from kisorlib.dataset import DataSet, _safe_table_name  # type: ignore
        from kisorlib.service import KisorService    # type: ignore
        from kisorlib.utils import _str              # type: ignore

        cfg = load_config()
        ds = DataSet(cfg)
        for tbl in list(ds.table_names):
            goc = _safe_table_name(f"{tbl}_Goc")
            try:
                ds.conn.execute(f'CREATE TABLE IF NOT EXISTS "{goc}" AS SELECT * FROM "{tbl}"')
            except Exception:
                pass
        svc = KisorService(cfg, ds)

        opt_code = option.split(":")[0].strip() if ":" in option else option.strip()
        group_choices: List[str] = []
        if package_label.strip():
            wf_filtered = svc.get_workflow_templates(option, package_label)
            group_choices = [_str(r.get("Name")) for r in wf_filtered if _str(r.get("Name"))]

        if not group_choices:
            try:
                wf_rows = ds.query("SELECT DISTINCT Name FROM Workflow WHERE Option = ?", (opt_code,))
                group_choices = [_str(r.get("Name")) for r in wf_rows if _str(r.get("Name"))]
            except Exception:
                group_choices = []

        active_group = group.strip() if group.strip() else (group_choices[0] if group_choices else "")
        goi_thau_id = _resolve_package_id(option, package_label) if package_label.strip() else ""
        members = svc.get_repeat_members(goi_thau_id, active_group, option) if goi_thau_id else []

        return {
            "groups": group_choices,
            "active_group": active_group,
            "members": members,
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/generate", response_model=JobCreatedResponse, status_code=202, tags=["generate"])
def create_generate_job(body: GenerateAPIRequest, background_tasks: BackgroundTasks):
    """
    Tạo job sinh văn bản và chạy nền.
    Trả về job_id ngay lập tức — caller poll GET /jobs/{job_id} để lấy kết quả.

    Body ví dụ:
    ```json
    {
        "option": "Opt1",
        "package_label": "01. MS26-01 - Gói thầu tư vấn XYZ",
        "templates": ["BaoCao", "TuTrinhPheDuyet"],
        "config_row_range": "2-97",
        "dry_run": false
    }
    ```
    """
    # Resolve label → id
    try:
        package_id = _resolve_package_id(body.option, body.package_label)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không resolve được package: {exc}")

    # Build GenerateRequest (Pydantic validate)
    try:
        req = GenerateRequest(
            option=body.option,
            package_id=package_id,
            templates=body.templates,
            config_row_range=body.config_row_range,
            group_name=body.group_name,
            dry_run=body.dry_run,
            preserve_output=body.preserve_output,
        )
    except Exception as exc:
        raise HTTPException(status_code=422, detail=str(exc))

    job = _new_job(req)
    background_tasks.add_task(_run_job, job.job_id, req)

    return JobCreatedResponse(
        job_id=job.job_id,
        status=JobStatus.PENDING,
        poll_url=f"/jobs/{job.job_id}",
    )


@app.post("/validate-placeholders", tags=["generate"])
def validate_job_placeholders(body: GenerateAPIRequest):
    """
    Quét trước toàn bộ {{...}} trong danh sách template và đối chiếu với dữ liệu Excel.
    Trả về các biến thiếu trong Excel, biến có ô trống, và các cột Excel chưa dùng.
    """
    try:
        package_id = _resolve_package_id(body.option, body.package_label)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Không resolve được package: {exc}")

    try:
        req = GenerateRequest(
            option=body.option,
            package_id=package_id,
            templates=body.templates,
            config_row_range=body.config_row_range,
            dry_run=True,
        )
        return validate_placeholders(req)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/jobs/{job_id}", response_model=JobStatusResponse, tags=["jobs"])
def get_job_status(job_id: str, log_offset: int = Query(0, description="Bỏ qua N log đầu")):
    """
    Lấy trạng thái + log của job.
    Dùng log_offset để poll incremental — chỉ lấy log mới từ offset trở đi.

    Poll pattern cho client:
        offset = 0
        while True:
            res = GET /jobs/{id}?log_offset={offset}
            offset += len(res.log)
            if res.status in ("done", "failed"): break
            sleep(0.5)
    """
    job = _get_job(job_id)
    with _store_lock:
        log_slice = job.log[log_offset:]

    return JobStatusResponse(
        job_id=job.job_id,
        status=job.status,
        created_at=job.created_at,
        finished_at=job.finished_at,
        total_count=job.total_count,
        completed_count=job.completed_count,
        log_count=len(job.log),
        log=log_slice,
        request=job.request,
        result=job.result,
        error=job.error,
    )


@app.post("/jobs/{job_id}/cancel", tags=["jobs"])
def cancel_job(job_id: str):
    """
    Yêu cầu hủy job đang chạy/đang chờ (dừng giữa các template).
    - 404 nếu job không tồn tại
    - 409 nếu job đã kết thúc (done/failed)
    - 200 nếu đang pending/running hoặc đã cancelled (idempotent)
    """
    with _store_lock:
        job = _job_store.get(job_id)
        if not job:
            raise HTTPException(status_code=404, detail=f"Job '{job_id}' không tồn tại")
        if job.status in (JobStatus.DONE, JobStatus.FAILED):
            raise HTTPException(
                status_code=409,
                detail=f"Không thể hủy job đã kết thúc (status={job.status})",
            )
        ev = _cancel_events.get(job_id)
        if ev is not None:
            ev.set()
        if job.status == JobStatus.PENDING:
            job.status = JobStatus.CANCELLED
            job.finished_at = datetime.now().isoformat()
        return {
            "job_id": job_id,
            "status": job.status,
            "cancelling": True,
        }


@app.get("/jobs/{job_id}/files", tags=["jobs"])
def download_job_files(job_id: str):
    """
    Download tất cả file output của job dưới dạng ZIP.
    Hỗ trợ khi job status = done hoặc cancelled (nếu đã sinh được file).
    """
    job = _get_job(job_id)
    if job.status not in (JobStatus.DONE, JobStatus.CANCELLED):
        raise HTTPException(
            status_code=409,
            detail=f"Job chưa hoàn thành (status={job.status}). Chỉ download khi status=done hoặc cancelled."
        )

    output_paths: List[str] = list(job.result.get("output_paths", [])) if job.result else []

    # Nếu là job chạy lại (preserve_output=True), gộp thêm các file .docx đã xong trước đó trong thư mục output
    if job.request.get("preserve_output"):
        try:
            out_dir = Path(job.request.get("output_dir") or load_config().output_path)
            if out_dir.is_dir():
                seen = {Path(p).resolve() for p in output_paths if p}
                for f in sorted(out_dir.glob("*.docx")):
                    if not f.name.startswith("~$") and f.resolve() not in seen:
                        output_paths.append(str(f))
                        seen.add(f.resolve())
        except Exception:
            pass

    if not output_paths:
        raise HTTPException(status_code=404, detail="Không có file output")

    # Build ZIP in memory
    buf = io.BytesIO()
    added_count = 0
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path_str in output_paths:
            p = Path(path_str)
            if p.is_file():
                zf.write(p, arcname=p.name)
                added_count += 1

    if added_count == 0:
        raise HTTPException(
            status_code=404,
            detail="Các file đầu ra không còn tồn tại trên đĩa",
        )

    buf.seek(0)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"kisordoc_{job_id[:8]}_{ts}.zip"

    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.delete("/jobs/{job_id}", tags=["jobs"])
def delete_job(job_id: str):
    """Xóa job khỏi store (không xóa file output trên đĩa)."""
    with _store_lock:
        if job_id not in _job_store:
            raise HTTPException(status_code=404, detail=f"Job '{job_id}' không tồn tại")
        del _job_store[job_id]
    return {"deleted": job_id}


@app.get("/jobs", tags=["jobs"])
def list_jobs(limit: int = Query(20, le=100)):
    """Liệt kê N job gần nhất trong store (mới nhất trước)."""
    with _store_lock:
        jobs = list(reversed(list(_job_store.values())))[:limit]
    return [
        {
            "job_id":      j.job_id,
            "status":      j.status,
            "created_at":  j.created_at,
            "finished_at": j.finished_at,
            "option":      j.request.get("option", ""),
            "package_id":  j.request.get("package_id", ""),
            "templates":   j.request.get("templates", []),
            "has_files":   bool(j.result and j.result.get("output_paths")),
        }
        for j in jobs
    ]


# ──────────────────────────────────────────────────────────────────────────────
# Project Config (.env) — chỉ cho phép gọi từ localhost
# ──────────────────────────────────────────────────────────────────────────────

_ENV_PATH = Path(__file__).resolve().parent / ".env"


def _require_loopback(request: Request) -> None:
    client_host = request.client.host if request.client else ""
    if client_host not in ("127.0.0.1", "::1", "localhost", "testclient"):
        raise HTTPException(
            status_code=403,
            detail="Chỉ cho phép truy cập cấu hình từ localhost (127.0.0.1)",
        )
    if hasattr(request, "headers") and request.headers is not None:
        _verify_csrf_headers(request)


class ProjectConfigPayload(BaseModel):
    project_path:    str
    data_folder:     str = "1. Data"
    template_folder: str = "2. Templates"
    file_folder:     str = "3. Files"


def _validate_subfolder_name(name: str, field_name: str) -> str:
    cleaned = name.strip()
    if not cleaned:
        raise HTTPException(status_code=400, detail=f"{field_name} không được để trống")
    if ".." in cleaned or "/" in cleaned or "\\" in cleaned:
        raise HTTPException(
            status_code=400,
            detail=f"{field_name} không hợp lệ (không được chứa '..', '/' hoặc '\\')",
        )
    return cleaned


@app.get("/config", response_model=ProjectConfigPayload, tags=["config"])
def get_project_config(request: Request):
    """Đọc cấu hình thư mục dự án hiện tại từ .env / AppConfig (chỉ loopback)."""
    _require_loopback(request)
    try:
        from dotenv import load_dotenv
        if _ENV_PATH.exists():
            load_dotenv(dotenv_path=_ENV_PATH, override=True)
        cfg = load_config()
        return ProjectConfigPayload(
            project_path=cfg.ProjectPath,
            data_folder=cfg.DataFolder,
            template_folder=cfg.TemplateFolder,
            file_folder=cfg.FileFolder,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.put("/config", response_model=ProjectConfigPayload, tags=["config"])
def update_project_config(body: ProjectConfigPayload, request: Request):
    """
    Cập nhật PROJECT_PATH, DATA_FOLDER, TEMPLATE_FOLDER, FILE_FOLDER vào file .env.
    Chỉ cho phép gọi từ loopback (127.0.0.1 / ::1). Có backup & rollback nếu load_config() lỗi.
    """
    _require_loopback(request)

    proj_str = body.project_path.strip()
    proj_path = Path(proj_str)
    if not proj_str or not proj_path.is_dir():
        raise HTTPException(
            status_code=400,
            detail=f"Thư mục dự án không tồn tại: '{proj_str}'",
        )

    data_folder     = _validate_subfolder_name(body.data_folder, "DATA_FOLDER")
    template_folder = _validate_subfolder_name(body.template_folder, "TEMPLATE_FOLDER")
    file_folder     = _validate_subfolder_name(body.file_folder, "FILE_FOLDER")

    for label, sub in (
        ("DATA_FOLDER", data_folder),
        ("TEMPLATE_FOLDER", template_folder),
        ("FILE_FOLDER", file_folder),
    ):
        if not (proj_path / sub).is_dir():
            raise HTTPException(
                status_code=400,
                detail=f"Không tìm thấy thư mục con {label} ('{sub}') trong '{proj_str}'",
            )

    from dotenv import load_dotenv, set_key

    env_existed = _ENV_PATH.exists()
    old_content = _ENV_PATH.read_text(encoding="utf-8") if env_existed else None

    try:
        if not env_existed:
            _ENV_PATH.write_text("", encoding="utf-8")

        env_file = str(_ENV_PATH)
        set_key(env_file, "PROJECT_PATH", proj_str, quote_mode="auto")
        set_key(env_file, "DATA_FOLDER", data_folder, quote_mode="auto")
        set_key(env_file, "TEMPLATE_FOLDER", template_folder, quote_mode="auto")
        set_key(env_file, "FILE_FOLDER", file_folder, quote_mode="auto")

        load_dotenv(dotenv_path=_ENV_PATH, override=True)
        cfg = load_config()
        return ProjectConfigPayload(
            project_path=cfg.ProjectPath,
            data_folder=cfg.DataFolder,
            template_folder=cfg.TemplateFolder,
            file_folder=cfg.FileFolder,
        )
    except HTTPException:
        raise
    except Exception as exc:
        # Rollback .env cũ nếu load_config() thất bại
        try:
            if old_content is not None:
                _ENV_PATH.write_text(old_content, encoding="utf-8")
            elif _ENV_PATH.exists():
                _ENV_PATH.unlink()
            load_dotenv(dotenv_path=_ENV_PATH, override=True)
        except Exception:
            pass
        raise HTTPException(
            status_code=500,
            detail=f"Lỗi cập nhật .env (đã khôi phục bản cũ): {exc}",
        )


# ──────────────────────────────────────────────────────────────────────────────
# Công cụ: Tra cứu Mua sắm công (PL / IB) & Ghi vào Excel
# ──────────────────────────────────────────────────────────────────────────────


class MscPushExcelRequest(BaseModel):
    filename:     str
    sheet_name:   str
    fields:       Dict[str, Any]
    match_column: str = ""
    match_value:  str = ""


@app.get("/msc/lookup", tags=["msc"])
def msc_lookup(code: str = Query(..., description="Số KHLCNT (PL...) hoặc TBMT (IB...)")):
    """Tra cứu dữ liệu công khai từ muasamcong.mof.gov.vn (không cần đăng nhập)."""
    try:
        from kisorlib.msc_client import lookup_msc  # type: ignore

        return lookup_msc(code)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"Lỗi kết nối Mua sắm công: {exc}")


@app.get("/msc/excel-targets", tags=["msc"])
def msc_excel_targets(request: Request):
    """Liệt kê các file Excel + sheet + cột trong DATA_FOLDER (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.msc_client import list_excel_targets  # type: ignore

        cfg = load_config()
        return list_excel_targets(cfg)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/msc/push-to-excel", tags=["msc"])
def msc_push_to_excel(body: MscPushExcelRequest, request: Request):
    """Đẩy 1 dòng dữ liệu Mua sắm công vào file Excel trong DATA_FOLDER (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.msc_client import write_msc_to_excel  # type: ignore

        cfg = load_config()
        return write_msc_to_excel(
            cfg=cfg,
            filename=body.filename,
            sheet_name=body.sheet_name,
            fields=body.fields,
            match_column=body.match_column,
            match_value=body.match_value,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ──────────────────────────────────────────────────────────────────────────────
# Checkpoints (Sao lưu / Hoàn tác) & Làm sạch Excel Offline — Đợt 1
# ──────────────────────────────────────────────────────────────────────────────

class CheckpointUndoRequest(BaseModel):
    force: bool = False


class ExcelCleanPreviewRequest(BaseModel):
    filename:   str
    sheet_name: str
    key_column: str = ""


class ExcelCleanApplyRequest(BaseModel):
    filename:            str
    sheet_name:          str
    key_column:          str = ""
    selected_change_ids: Optional[List[str]] = None
    remove_empty_rows:   bool = False
    expected_sha256:     str = ""


@app.get("/checkpoints", tags=["checkpoints"])
def api_list_checkpoints(request: Request):
    """Liệt kê các bản sao lưu hiện có cùng tổng dung lượng (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.checkpoint import list_checkpoints

        cfg = load_config()
        return list_checkpoints(cfg.checkpoint_path)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/checkpoints/{checkpoint_id}/undo", tags=["checkpoints"])
def api_undo_checkpoint(
    checkpoint_id: str,
    request: Request,
    body: Optional[CheckpointUndoRequest] = None,
):
    """Khôi phục file từ bản sao lưu; cảnh báo nếu file đã bị sửa tay mới hơn (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.checkpoint import restore_checkpoint

        cfg = load_config()
        force = bool(body.force) if body else False
        return restore_checkpoint(checkpoint_id, cfg.checkpoint_path, force=force)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.delete("/checkpoints/{checkpoint_id}", tags=["checkpoints"])
def api_delete_checkpoint(checkpoint_id: str, request: Request):
    """Xóa 1 bản sao lưu cụ thể (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.checkpoint import delete_checkpoint

        cfg = load_config()
        return delete_checkpoint(checkpoint_id, cfg.checkpoint_path)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.delete("/checkpoints", tags=["checkpoints"])
def api_clear_checkpoints(request: Request):
    """Xóa toàn bộ các bản sao lưu trên đĩa (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.checkpoint import clear_all_checkpoints

        cfg = load_config()
        return clear_all_checkpoints(cfg.checkpoint_path)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/excel/clean-preview", tags=["excel"])
def api_excel_clean_preview(body: ExcelCleanPreviewRequest, request: Request):
    """Quét và xem trước (dry-run) các ô cần chuẩn hóa & ô mơ hồ bị bỏ qua (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.excel_cleaner import preview_clean_excel

        cfg = load_config()
        return preview_clean_excel(
            cfg=cfg,
            filename=body.filename,
            sheet_name=body.sheet_name,
            key_column=body.key_column,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/excel/clean-apply", tags=["excel"])
def api_excel_clean_apply(body: ExcelCleanApplyRequest, request: Request):
    """Chụp bản sao lưu và áp dụng làm sạch file Excel (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.excel_cleaner import apply_clean_excel

        cfg = load_config()
        return apply_clean_excel(
            cfg=cfg,
            filename=body.filename,
            sheet_name=body.sheet_name,
            key_column=body.key_column,
            selected_change_ids=body.selected_change_ids,
            remove_empty_rows=body.remove_empty_rows,
            expected_sha256=body.expected_sha256,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ──────────────────────────────────────────────────────────────────────────────
# Trợ lý AI BYOK — Đợt 2A (Kiểm tra kết nối & Đo Token, chỉ loopback)
# ──────────────────────────────────────────────────────────────────────────────

class AiTestRequest(BaseModel):
    provider: str = "gemini"
    base_url: str = ""
    model:    str = ""


@app.post("/ai/test", tags=["ai"])
def api_ai_test_connection(
    body: AiTestRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """
    Kiểm tra kết nối BYOK tới nhà cung cấp AI (chỉ loopback).
    Đọc API Key từ header X-AI-API-Key trong bộ nhớ, tuyệt đối không lưu hay ghi log.
    """
    _require_loopback(request)
    try:
        from kisorlib.ai_client import AiClientError, ping_ai_connection

        return ping_ai_connection(
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail="Lỗi kiểm tra kết nối AI.")


@app.post("/ai/models", tags=["ai"])
def api_ai_list_models(
    body: AiTestRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Lấy danh sách model khả dụng trực tiếp từ nhà cung cấp AI (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.ai_client import list_provider_models

        return list_provider_models(
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail="Lỗi tải danh sách model AI.")


# ──────────────────────────────────────────────────────────────────────────────
# Trợ lý AI — Đợt 2B (OCR Offline, Đọc PDF/Ảnh đẩy Excel & Rà soát dữ liệu gói)
# ──────────────────────────────────────────────────────────────────────────────

class AiExtractPreviewRequest(BaseModel):
    file_path:       str
    target_filename: str
    target_sheet:    str
    provider:        str = "gemini"
    base_url:        str = ""
    model:           str = ""
    extract_mode:    str = "auto"
    max_file_mb:     int = 15
    max_pdf_pages:   int = 20


class AiAuditPackageRequest(BaseModel):
    option:         str
    package_label:  str
    provider:       str = "gemini"
    base_url:       str = ""
    model:          str = ""
    include_ai:     bool = True
    repeat_member:  str = ""
    repeat_members: List[str] = []


@app.get("/ai/ocr-status", tags=["ai"])
def api_ai_ocr_status(request: Request):
    """Kiểm tra trạng thái Windows WinRT OCR và gói ngôn ngữ Tiếng Việt (vi-VN) trên máy đích."""
    _require_loopback(request)
    try:
        from kisorlib.ocr_offline import check_winrt_ocr_vi

        return check_winrt_ocr_vi()
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/ai/extract-to-excel-preview", tags=["ai"])
def api_ai_extract_to_excel_preview(
    body: AiExtractPreviewRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Đọc PDF/Ảnh hồ sơ bằng AI Vision hoặc Offline OCR và map sang cột Excel (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.ai_client import HARD_MAX_AI_FILE_MB, HARD_MAX_AI_PDF_PAGES
        from kisorlib.ai_extract import extract_document_to_row

        cfg = load_config()
        safe_mb = min(HARD_MAX_AI_FILE_MB, max(1, int(body.max_file_mb or HARD_MAX_AI_FILE_MB)))
        safe_pages = min(HARD_MAX_AI_PDF_PAGES, max(1, int(body.max_pdf_pages or HARD_MAX_AI_PDF_PAGES)))
        return extract_document_to_row(
            cfg=cfg,
            file_path=body.file_path,
            target_filename=body.target_filename,
            target_sheet=body.target_sheet,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            extract_mode=body.extract_mode,
            max_file_mb=safe_mb,
            max_pdf_pages=safe_pages,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi phân tích tài liệu bằng AI: {exc}")


@app.post("/ai/audit-package", tags=["ai"])
def api_ai_audit_package(
    body: AiAuditPackageRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Rà soát bất thường logic của gói thầu đang chọn (Quy tắc tất định + AI, chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.ai_extract import audit_package_row

        cfg = load_config()
        return audit_package_row(
            cfg=cfg,
            option=body.option,
            package_label=body.package_label,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            include_ai=body.include_ai,
            repeat_member=body.repeat_member,
            repeat_members=body.repeat_members,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi rà soát gói thầu: {exc}")


# ──────────────────────────────────────────────────────────────────────────────
# Trợ lý AI — Đợt 3.1 (Chẩn đoán/vá lỗi Template .docx & Chuyển .docx thường → Template)
# ──────────────────────────────────────────────────────────────────────────────

class AiTemplateDiagnoseRequest(BaseModel):
    option:        str = ""
    template_name: str = ""
    template_path: str = ""
    error_message: str = ""
    missing_vars:  List[str] = []
    schema_only:   bool = True
    provider:      str = "gemini"
    base_url:      str = ""
    model:         str = ""
    max_file_mb:   int = 15


class AiTemplatePatchItem(BaseModel):
    old_text: str
    new_text: str = ""


class AiTemplateApplyPatchRequest(BaseModel):
    option:               str = ""
    template_name:        str = ""
    template_path:        str = ""
    patches:              List[AiTemplatePatchItem]
    expected_sha256:      str = ""
    require_valid_syntax: bool = True


class AiTemplateConvertPreviewRequest(BaseModel):
    source_docx_path: str
    option:           str = ""
    provider:         str = "gemini"
    base_url:         str = ""
    model:            str = ""
    max_file_mb:      int = 15


class AiTemplateConvertSaveRequest(BaseModel):
    source_docx_path:       str
    output_docx_path:       str
    replacements:           List[AiTemplatePatchItem]
    overwrite:              bool = False
    expected_source_sha256: str = ""
    require_valid_syntax:   bool = True


@app.post("/ai/template/diagnose", tags=["ai-template"])
def api_ai_template_diagnose(
    body: AiTemplateDiagnoseRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Chẩn đoán lỗi cú pháp Jinja2/docxtpl hoặc biến sai tên trong template .docx (mặc định schema_only=True)."""
    _require_loopback(request)
    try:
        from kisorlib.ai_client import HARD_MAX_AI_FILE_MB
        from kisorlib.ai_template import diagnose_template_error

        cfg = load_config()
        return diagnose_template_error(
            cfg=cfg,
            option=body.option,
            template_name=body.template_name,
            template_path=body.template_path,
            error_message=body.error_message,
            missing_vars=body.missing_vars,
            schema_only=body.schema_only,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            max_file_mb=min(HARD_MAX_AI_FILE_MB, max(1, int(body.max_file_mb or HARD_MAX_AI_FILE_MB))),
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi chẩn đoán template: {exc}")


@app.post("/ai/template/apply-patch", tags=["ai-template"])
def api_ai_template_apply_patch(body: AiTemplateApplyPatchRequest, request: Request):
    """Chụp Checkpoint, áp dụng bản vá lên XML của template .docx và chạy dry-run docxtpl (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.ai_template import apply_template_patches

        cfg = load_config()
        return apply_template_patches(
            cfg=cfg,
            patches=[{"old_text": p.old_text, "new_text": p.new_text} for p in body.patches],
            option=body.option,
            template_name=body.template_name,
            template_path=body.template_path,
            expected_sha256=body.expected_sha256,
            require_valid_syntax=body.require_valid_syntax,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/ai/template/convert-preview", tags=["ai-template"])
def api_ai_template_convert_preview(
    body: AiTemplateConvertPreviewRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Đọc file .docx mẫu có dữ liệu cứng và gợi ý danh sách thay thế sang biến {{...}} của KisorDoc."""
    _require_loopback(request)
    try:
        from kisorlib.ai_client import HARD_MAX_AI_FILE_MB
        from kisorlib.ai_template import convert_docx_to_template_preview

        cfg = load_config()
        return convert_docx_to_template_preview(
            cfg=cfg,
            source_docx_path=body.source_docx_path,
            option=body.option,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            max_file_mb=min(HARD_MAX_AI_FILE_MB, max(1, int(body.max_file_mb or HARD_MAX_AI_FILE_MB))),
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi phân tích chuyển đổi template: {exc}")


@app.post("/ai/template/convert-save", tags=["ai-template"])
def api_ai_template_convert_save(body: AiTemplateConvertSaveRequest, request: Request):
    """Lưu file Template .docx mới (không ghi đè file gốc) từ danh sách thay thế người dùng đã tick chọn."""
    _require_loopback(request)
    try:
        from kisorlib.ai_template import convert_docx_to_template_save

        cfg = load_config()
        return convert_docx_to_template_save(
            cfg=cfg,
            source_docx_path=body.source_docx_path,
            output_docx_path=body.output_docx_path,
            replacements=[{"old_text": r.old_text, "new_text": r.new_text} for r in body.replacements],
            overwrite=body.overwrite,
            expected_source_sha256=body.expected_source_sha256,
            require_valid_syntax=body.require_valid_syntax,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except (FileExistsError, PermissionError) as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ──────────────────────────────────────────────────────────────────────────────
# Hậu xử lý .docx — Đợt 3.2 (Chuẩn hóa NĐ 30/2020 & Soát chính tả 2 lớp)
# ──────────────────────────────────────────────────────────────────────────────

class DocxNd30PreviewRequest(BaseModel):
    docx_path: str


class DocxNd30ApplyRequest(BaseModel):
    docx_path:        str
    fix_margins_a4:   bool = True
    fix_font_tnr:     bool = True
    clean_whitespace: bool = True
    expected_sha256:  str = ""
    replace_em_dash:  bool = False


class DocxSpellcheckRequest(BaseModel):
    docx_path:   str
    include_ai:  bool = False
    provider:    str = "gemini"
    base_url:    str = ""
    model:       str = ""
    max_file_mb: int = 15


class DocxSpellExceptionRequest(BaseModel):
    term: str


@app.post("/docx/nd30-preview", tags=["docx"])
def api_docx_nd30_preview(body: DocxNd30PreviewRequest, request: Request):
    """Kiểm tra thể thức văn bản hành chính theo NĐ 30/2020/NĐ-CP (100% offline, chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.docx_postprocess import preview_docx_nd30

        return preview_docx_nd30(body.docx_path)
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/docx/nd30-apply", tags=["docx"])
def api_docx_nd30_apply(body: DocxNd30ApplyRequest, request: Request):
    """Chụp Checkpoint và áp dụng chuẩn hóa NĐ 30/2020 lên file .docx (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.docx_postprocess import apply_docx_nd30

        cfg = load_config()
        return apply_docx_nd30(
            cfg=cfg,
            docx_path=body.docx_path,
            fix_margins_a4=body.fix_margins_a4,
            fix_font_tnr=body.fix_font_tnr,
            clean_whitespace=body.clean_whitespace,
            expected_sha256=body.expected_sha256,
            replace_em_dash=body.replace_em_dash,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


@app.post("/docx/spellcheck", tags=["docx"])
def api_docx_spellcheck(
    body: DocxSpellcheckRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Soát chính tả 2 lớp cho .docx: Lớp 1 offline (từ điển + âm tiết + lặp từ), Lớp 2 AI tùy chọn."""
    _require_loopback(request)
    try:
        from kisorlib.ai_client import HARD_MAX_AI_FILE_MB
        from kisorlib.docx_postprocess import spellcheck_docx

        cfg = load_config()
        return spellcheck_docx(
            cfg=cfg,
            docx_path=body.docx_path,
            include_ai=body.include_ai,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            max_file_mb=min(HARD_MAX_AI_FILE_MB, max(1, int(body.max_file_mb or HARD_MAX_AI_FILE_MB))),
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi soát chính tả .docx: {exc}")


@app.post("/docx/spellcheck-exception", tags=["docx"])
def api_docx_spellcheck_exception(body: DocxSpellExceptionRequest, request: Request):
    """Thêm từ vào danh sách ngoại lệ chính tả tự học của KisorDoc (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.docx_postprocess import add_spell_exception

        cfg = load_config()
        return add_spell_exception(cfg, body.term)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


# ──────────────────────────────────────────────────────────────────────────────
# Bóc tách E-HSMT (Giai đoạn 1: Parse & Prepare Offline)
# ──────────────────────────────────────────────────────────────────────────────

class HsmtParseRequest(BaseModel):
    pkg_dir: str
    lots: Optional[List[str]] = None
    ocr_fallback: bool = True
    out_dir: Optional[str] = None


class HsmtPrepareRequest(BaseModel):
    pkg_dir: str
    ngan_sach: int = 30_000


class HsmtExtractBatchRequest(BaseModel):
    pkg_dir: str
    lo: str
    provider: str = "gemini"
    base_url: str = ""
    model: str = ""
    max_retries: int = 2
    force: bool = False
    max_tokens: Optional[int] = None
    timeout_sec: float = 180.0


class HsmtCheckRequest(BaseModel):
    pkg_dir: str


class HsmtExcelPreviewRequest(BaseModel):
    pkg_dir: str
    target_filename: str
    target_sheet: str


@app.post("/hsmt/parse", tags=["hsmt"])
def api_hsmt_parse(body: HsmtParseRequest, request: Request):
    """Đọc thư mục gói E-HSMT (PDF webform + File_IB*.zip), chia 6 chunk và tách TSKT thô (Offline)."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import parse_hsmt_package

        return parse_hsmt_package(
            pkg_dir=body.pkg_dir,
            lots=body.lots,
            ocr_fallback=body.ocr_fallback,
            out_dir=body.out_dir,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi phân tích gói E-HSMT: {exc}")


@app.post("/hsmt/prepare", tags=["hsmt"])
def api_hsmt_prepare(body: HsmtPrepareRequest, request: Request):
    """Chia 6 chunk của gói E-HSMT đã parse thành các lô .md và ước tính token cho bước AI."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import prepare_hsmt_batches

        return prepare_hsmt_batches(
            pkg_dir=body.pkg_dir,
            ngan_sach=body.ngan_sach,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi chia lô E-HSMT: {exc}")


@app.post("/hsmt/extract-batch", tags=["hsmt"])
def api_hsmt_extract_batch(
    body: HsmtExtractBatchRequest,
    request: Request,
    x_ai_api_key: Optional[str] = Header(default=None, alias="X-AI-API-Key"),
):
    """Trích xuất yêu cầu cho 1 lô E-HSMT bằng AI BYOK kèm vòng tự sửa lỗi schema/quote (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import extract_hsmt_batch

        safe_max_tokens = (
            max(512, min(int(body.max_tokens), 32768)) if body.max_tokens is not None else None
        )
        safe_timeout = max(5.0, min(float(body.timeout_sec or 180.0), 300.0))
        return extract_hsmt_batch(
            pkg_dir=body.pkg_dir,
            lo_id=body.lo,
            provider=body.provider,
            api_key=x_ai_api_key or "",
            base_url=body.base_url,
            model=body.model,
            max_retries=body.max_retries,
            force=body.force,
            max_tokens=safe_max_tokens,
            timeout_sec=safe_timeout,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        from kisorlib.ai_client import AiClientError

        if isinstance(exc, AiClientError):
            raise HTTPException(status_code=exc.status_code, detail=str(exc))
        raise HTTPException(status_code=502, detail=f"Lỗi trích xuất lô E-HSMT bằng AI: {exc}")


@app.post("/hsmt/check", tags=["hsmt"])
def api_hsmt_check(body: HsmtCheckRequest, request: Request):
    """Tổng hợp kết quả các lô, gắn cờ bất thường, lập Checklist 3 tầng và xuất TSKT_SO_SANH.xlsx / TOM_TAT.html."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import check_and_export_hsmt

        return check_and_export_hsmt(pkg_dir=body.pkg_dir)
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(
            status_code=409,
            detail=f"File Excel đầu ra đang mở trong Microsoft Excel, vui lòng đóng lại trước khi xuất: {exc}",
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi tổng hợp kết quả E-HSMT: {exc}")


@app.get("/hsmt/result", tags=["hsmt"])
def api_hsmt_result(request: Request, pkg_dir: str = Query(..., description="Đường dẫn thư mục gói E-HSMT")):
    """Đọc lại kết quả ket_qua.json và trạng thái parse/prepare đã lưu trên đĩa của gói E-HSMT."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import get_hsmt_result

        return get_hsmt_result(pkg_dir=pkg_dir)
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi đọc kết quả E-HSMT: {exc}")


@app.post("/hsmt/excel-preview", tags=["hsmt"])
def api_hsmt_excel_preview(body: HsmtExcelPreviewRequest, request: Request):
    """Map thông tin gói E-HSMT đã bóc sang các cột thực tế của sheet Excel trong DATA_FOLDER (chỉ loopback)."""
    _require_loopback(request)
    try:
        from kisorlib.hsmt_service import preview_hsmt_to_excel_fields

        cfg = load_config()
        return preview_hsmt_to_excel_fields(
            cfg=cfg,
            pkg_dir=body.pkg_dir,
            target_filename=body.target_filename,
            target_sheet=body.target_sheet,
        )
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Lỗi tạo bản xem trước đẩy Excel từ E-HSMT: {exc}")


# ──────────────────────────────────────────────────────────────────────────────
# Entry point (chạy độc lập, không qua runner.py)
# ──────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "api:app",
        host=os.environ.get("API_HOST", "127.0.0.1"),
        port=int(os.environ.get("API_PORT", 8000)),
        reload=False,
    )
