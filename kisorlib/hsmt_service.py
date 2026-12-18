"""
kisorlib/hsmt_service.py
────────────────────────
Lớp dịch vụ điều phối phân hệ Bóc tách E-HSMT (`bid_core`) cho KisorDoc:
- Giai đoạn 1:
  + `parse_hsmt_package`: Đọc bộ E-HSMT (PDF webform + `File_IB*.zip`), chia 6 chunk, tách dòng TSKT thô;
    tích hợp fallback OCR Offline (`pypdfium2` render trang thiếu lớp chữ → `run_winrt_ocr_on_images`).
  + `prepare_hsmt_batches`: Chia 6 chunk thành các lô (`_parsed/extract/lo/*.md`), nhận diện phương pháp
    đánh giá và ước tính token đầu vào/đầu ra cho các lô chưa chạy AI.
- Giai đoạn 2:
  + `extract_hsmt_batch`: Gọi AI BYOK (`kisorlib/ai_client.py`) cho 1 lô `.md`, tách JSON qua
    `_extract_json_object()` (`kisorlib/ai_extract.py`), kiểm chứng qua `save_lo()` và tự sửa lỗi
    (JSON hỏng / sai JSON Schema / `quote` không khớp nguyên văn / thiếu `khoi_da_doc`) tối đa 1–2 vòng.
"""

from __future__ import annotations

import json
import math
import re
import tempfile
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional

import pypdfium2 as pdfium

from bid_core.extract import check as bid_extract_check
from bid_core.extract import checklist as bid_checklist
from bid_core.extract.goi import GoiDaParse, load_goi
from bid_core.extract.kiem import save_lo
from bid_core.extract.lo import (
    NGAN_SACH_KY_TU,
    compute_lo_sha256,
    extract_dir,
    kiem_manifest_khop_goi,
    load_manifest,
    prepare,
)
from bid_core.extract.mat_hang import ranh_gioi
from bid_core.extract.phuong_phap import PHUONG_THUC, nhan_dien
from bid_core.extract.xuat import LOAI_CO
from bid_core.parser.package import CHUNK_TITLES, format_report, parse_package, write_outputs
from bid_core.parser.pdf_reader import PageOcrFn, with_page_ocr

from .ai_client import call_ai, normalize_provider_config
from .ai_extract import _extract_json_object, _get_sheet_columns, _postprocess_fields
from .config import AppConfig
from .ocr_offline import check_winrt_ocr_vi, run_winrt_ocr_on_images

_BID_REFERENCES_DIR = Path(__file__).resolve().parents[1] / "bid_core" / "references"
_SCHEMA_FILE = _BID_REFERENCES_DIR / "hsmt_extract.schema.json"
_PROMPT_GUIDE_FILE = _BID_REFERENCES_DIR / "trich-yeu-cau.md"

# Xấp xỉ ~3.2 ký tự tiếng Việt / token; mỗi lô chạy kèm hướng dẫn trích + schema JSON
_CHARS_PER_TOKEN = 3.2
_EST_OUTPUT_TOKENS_RATIO = 0.35
_OCR_BATCH_PAGES = 15
_OCR_RENDER_SCALE = 2.0


@lru_cache(maxsize=1)
def _system_prompt_char_count() -> int:
    total = 0
    for p in (_PROMPT_GUIDE_FILE, _SCHEMA_FILE):
        if p.is_file():
            total += len(p.read_text(encoding="utf-8"))
    return total


def estimate_tokens_from_chars(char_count: int) -> int:
    if char_count <= 0:
        return 0
    return max(1, int(math.ceil(char_count / _CHARS_PER_TOKEN)))


def render_pdf_pages_to_png(
    pdf_path: Path,
    page_numbers: List[int],
    out_dir: Path,
    scale: float = _OCR_RENDER_SCALE,
) -> List[tuple[int, Path]]:
    """
    Render danh sách trang PDF (đánh số từ 1) ra ảnh PNG bằng `pypdfium2` (Apache-2.0/BSD).
    """
    rendered: List[tuple[int, Path]] = []
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(pdf_path))
    try:
        total = len(doc)
        for pno in page_numbers:
            if pno < 1 or pno > total:
                continue
            page = doc[pno - 1]
            bmp = None
            try:
                bmp = page.render(scale=scale)
                pil_img = bmp.to_pil()
                img_path = out_dir / f"page_{pno:04d}.png"
                pil_img.save(img_path, format="PNG")
                rendered.append((pno, img_path))
            finally:
                if bmp is not None:
                    bmp.close()
                page.close()
    finally:
        doc.close()
    return rendered


def _make_winrt_ocr_hook(
    ocr_records: List[Dict[str, Any]],
    ocr_warnings: List[str],
    status_holder: Dict[str, Any],
    ocr_runner: Callable[[List[Path], str], Dict[str, Any]] = run_winrt_ocr_on_images,
    status_checker: Callable[[], Dict[str, Any]] = check_winrt_ocr_vi,
) -> PageOcrFn:
    """
    Tạo callback `PageOcrFn` cho `bid_core.parser.pdf_reader.with_page_ocr`.
    Chỉ khởi chạy kiểm tra WinRT OCR khi thực sự gặp trang PDF thiếu lớp chữ.
    """
    checked = False

    def _callback(pdf_path: Path, empty_pages: List[int]) -> Dict[int, str]:
        nonlocal checked
        if not empty_pages:
            return {}

        if not checked:
            checked = True
            st = status_checker()
            status_holder.update(st)
            if not st.get("available"):
                hint = st.get("install_hint") or "WinRT OCR không khả dụng trên máy này."
                ocr_warnings.append(f"Không thể chạy OCR fallback: {hint}")
            elif not st.get("has_vietnamese") and st.get("install_hint"):
                ocr_warnings.append(str(st["install_hint"]))

        if not status_holder.get("available"):
            return {}

        rescued: Dict[int, str] = {}
        lang_used = ""
        has_vi = bool(status_holder.get("has_vietnamese"))

        with tempfile.TemporaryDirectory(prefix="kisordoc_hsmt_ocr_") as tmp_name:
            tmp_dir = Path(tmp_name)
            for start in range(0, len(empty_pages), _OCR_BATCH_PAGES):
                chunk_pages = empty_pages[start : start + _OCR_BATCH_PAGES]
                try:
                    rendered = render_pdf_pages_to_png(pdf_path, chunk_pages, tmp_dir)
                    if not rendered:
                        continue
                    img_paths = [p for _, p in rendered]
                    ocr_res = ocr_runner(img_paths, "vi")
                    lang_used = str(ocr_res.get("language_used") or lang_used)
                    has_vi = bool(ocr_res.get("has_vietnamese", has_vi))
                    for w in ocr_res.get("warnings") or []:
                        if w and w not in ocr_warnings:
                            ocr_warnings.append(str(w))
                    texts = ocr_res.get("pages") or []
                    for (pno, _), txt in zip(rendered, texts):
                        clean_txt = str(txt or "").strip()
                        if clean_txt:
                            rescued[pno] = clean_txt
                except Exception as exc:  # noqa: BLE001 — lỗi OCR ghi nhận cảnh báo, không dừng cả gói
                    ocr_warnings.append(f"Lỗi WinRT OCR trên {pdf_path.name} (trang {chunk_pages[0]}..): {exc}")

        ocr_records.append(
            {
                "file": pdf_path.name,
                "pages_attempted": list(empty_pages),
                "pages_rescued": sorted(rescued.keys()),
                "language_used": lang_used,
                "has_vietnamese": has_vi,
            }
        )
        return rescued

    return _callback


def _validate_pkg_dir(pkg_dir: str | Path) -> Path:
    raw = str(pkg_dir or "").strip()
    if not raw:
        raise ValueError("Đường dẫn thư mục gói E-HSMT (`pkg_dir`) không được để trống.")
    p = Path(raw).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"Không tìm thấy thư mục gói E-HSMT: {p}")
    if not p.is_dir():
        raise ValueError(f"Đường dẫn gói E-HSMT phải là thư mục (không phải file lẻ): {p}")
    return p


def parse_hsmt_package(
    pkg_dir: str | Path,
    lots: Optional[List[str]] = None,
    ocr_fallback: bool = True,
    out_dir: Optional[str | Path] = None,
    *,
    _ocr_runner: Callable[[List[Path], str], Dict[str, Any]] = run_winrt_ocr_on_images,
    _ocr_status_checker: Callable[[], Dict[str, Any]] = check_winrt_ocr_vi,
) -> Dict[str, Any]:
    """
    Bước 1 (Offline): Đọc trọn một thư mục gói E-HSMT, chia 6 chunk, tách bảng TSKT thô và ghi `_parsed/`.
    Nếu `ocr_fallback=True`, các trang PDF thiếu lớp chữ sẽ được render bằng `pypdfium2` và chạy WinRT OCR.
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    target_out = Path(out_dir).expanduser().resolve() if out_dir else (p_dir / "_parsed")
    clean_lots = [str(x).strip() for x in (lots or []) if str(x).strip()] or None

    ocr_records: List[Dict[str, Any]] = []
    ocr_warnings: List[str] = []
    ocr_status: Dict[str, Any] = {}

    hook = (
        _make_winrt_ocr_hook(
            ocr_records,
            ocr_warnings,
            ocr_status,
            ocr_runner=_ocr_runner,
            status_checker=_ocr_status_checker,
        )
        if ocr_fallback
        else None
    )

    with with_page_ocr(hook):
        pkg = parse_package(p_dir, out_dir=target_out, selected_lots=clean_lots)

    for rec in ocr_records:
        if rec["pages_rescued"]:
            pkg.warnings.append(
                f"{rec['file']}: đã OCR tự động {len(rec['pages_rescued'])}/{len(rec['pages_attempted'])} "
                f"trang thiếu lớp chữ bằng WinRT OCR ({rec['language_used'] or 'default'})."
            )
    for w in ocr_warnings:
        if w not in pkg.warnings:
            pkg.warnings.append(w)

    written = write_outputs(pkg, target_out)
    summary = pkg.summary()

    return {
        "pkg_dir": str(p_dir),
        "parsed_dir": str(target_out),
        "summary": summary,
        "report": format_report(pkg),
        "ocr_fallback": bool(ocr_fallback),
        "ocr_status": ocr_status or None,
        "ocr_applied": ocr_records,
        "written_files": [str(p) for p in written],
    }


def prepare_hsmt_batches(
    pkg_dir: str | Path,
    ngan_sach: int = NGAN_SACH_KY_TU,
) -> Dict[str, Any]:
    """
    Bước 2 (Offline): Chia 6 chunk của gói đã parse thành các lô (`_parsed/extract/lo/<id>.md`),
    nhận diện tất định phương pháp đánh giá và tính ước tính token cho các lô chưa có kết quả LLM.
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    if ngan_sach < 2_000 or ngan_sach > 120_000:
        raise ValueError("Ngân sách ký tự mỗi lô (`ngan_sach`) phải nằm trong khoảng 2.000 đến 120.000.")

    parsed_pkg_json = p_dir / "_parsed" / "package.json"
    if not parsed_pkg_json.is_file():
        raise FileNotFoundError(
            f"Gói '{p_dir.name}' chưa được parse (`_parsed/package.json` chưa tồn tại). "
            "Hãy chạy bước Phân tích cấu trúc (`/hsmt/parse`) trước."
        )

    prep = prepare(p_dir, ngan_sach=ngan_sach)
    sys_chars = _system_prompt_char_count()
    sys_tokens = estimate_tokens_from_chars(sys_chars)

    enriched_batches: List[Dict[str, Any]] = []
    pending_count = 0
    done_count = 0
    pending_chars = 0
    pending_prompt_tokens = 0
    pending_completion_tokens = 0

    for lo in prep.get("lo", []):
        lo_file = Path(lo["file"])
        md_chars = len(lo_file.read_text(encoding="utf-8")) if lo_file.is_file() else int(lo.get("so_ky_tu") or 0)
        batch_input_tokens = sys_tokens + estimate_tokens_from_chars(md_chars)
        batch_output_tokens = max(250, int(math.ceil(estimate_tokens_from_chars(int(lo.get("so_ky_tu") or 0)) * _EST_OUTPUT_TOKENS_RATIO)))
        da_co = bool(lo.get("da_co_ket_qua"))

        if da_co:
            done_count += 1
        else:
            pending_count += 1
            pending_chars += int(lo.get("so_ky_tu") or 0)
            pending_prompt_tokens += batch_input_tokens
            pending_completion_tokens += batch_output_tokens

        enriched_batches.append(
            {
                **lo,
                "chunk_title": CHUNK_TITLES.get(lo["chunk"], lo["chunk"]),
                "uoc_tinh_prompt_tokens": batch_input_tokens,
                "uoc_tinh_completion_tokens": batch_output_tokens,
            }
        )

    return {
        **prep,
        "ngan_sach": ngan_sach,
        "lo": enriched_batches,
        "uoc_tinh_token": {
            "tong_so_lo": len(enriched_batches),
            "so_lo_da_co_ket_qua": done_count,
            "so_lo_chua_chay": pending_count,
            "ky_tu_chua_chay": pending_chars,
            "system_tokens_moi_lo": sys_tokens,
            "prompt_tokens_uoc_tinh": pending_prompt_tokens,
            "completion_tokens_uoc_tinh": pending_completion_tokens,
            "total_tokens_uoc_tinh": pending_prompt_tokens + pending_completion_tokens,
        },
    }


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 2: Trích xuất yêu cầu từng lô bằng AI BYOK + Vòng tự sửa lỗi
# ──────────────────────────────────────────────────────────────────────────────

_SUGGESTED_BLOCK_RE = re.compile(r"có ở khối\s+([A-Za-z0-9_.:-]+)")


@lru_cache(maxsize=1)
def _build_extract_system_prompt() -> str:
    guide_text = _PROMPT_GUIDE_FILE.read_text(encoding="utf-8") if _PROMPT_GUIDE_FILE.is_file() else ""
    schema_text = _SCHEMA_FILE.read_text(encoding="utf-8") if _SCHEMA_FILE.is_file() else "{}"
    return (
        "Bạn là chuyên gia phân tích Hồ sơ mời thầu điện tử (E-HSMT) của KisorDoc.\n"
        "CHẾ ĐỘ CHẠY QUA API TỰ ĐỘNG:\n"
        "- KHÔNG gọi công cụ MCP (`hsmt_extract_save`) và KHÔNG viết lời chào hay giải thích.\n"
        "- CHỈ trả về DUY NHẤT 01 đối tượng JSON hợp lệ tuân thủ nghiêm ngặt JSON Schema bên dưới.\n"
        "- Mọi trường `quote` (cả ở `yeu_cau` và `thong_so`) bắt buộc sao chép NGUYÊN VĂN liên tục từng ký tự "
        "(giữ nguyên dấu câu, chữ hoa/thường, ký hiệu ≥ ≤, lỗi chính tả của HSMT) từ nội dung sau `[block_id]` "
        "của đúng khối đó, độ dài tối thiểu 8 ký tự.\n"
        "- Mảng `khoi_da_doc` bắt buộc liệt kê đầy đủ tất cả `block_id` được giao trong lô.\n"
        "- Dùng đúng tên khóa `co_phap_ly` (không dùng `co`) cho danh sách cờ bất thường.\n\n"
        "=== HƯỚNG DẪN NGHIỆP VỤ TRÍCH XUẤT (`trich-yeu-cau/v6`) ===\n"
        f"{guide_text}\n\n"
        "=== JSON SCHEMA BẮT BUỘC (`hsmt_extract.schema.json`) ===\n"
        f"{schema_text}\n"
    )


def _build_extract_user_prompt(
    lo_md_text: str,
    ma_tbmt: str,
    lo_id: str,
    block_ids: List[str],
    model_name: str,
) -> str:
    ids_json = json.dumps(block_ids, ensure_ascii=False)
    return (
        f"Hãy đọc trọn lô E-HSMT dưới đây và trích xuất toàn bộ yêu cầu/thông số/cờ sang JSON.\n"
        f"- `ma_tbmt`: \"{ma_tbmt}\"\n"
        f"- `lo`: \"{lo_id}\"\n"
        f"- `model`: \"{model_name}\"\n"
        f"- Tổng số khối trong lô ({len(block_ids)} khối — cần có đủ trong `khoi_da_doc`): {ids_json}\n\n"
        f"=== NỘI DUNG LÔ `{lo_id}` ===\n"
        f"{lo_md_text}"
    )


def _normalize_llm_batch_payload(
    raw_obj: Dict[str, Any],
    ma_tbmt: str,
    lo_id: str,
    phien_ban_prompt: str,
    model_name: str,
) -> Dict[str, Any]:
    data = dict(raw_obj)
    data["ma_tbmt"] = str(ma_tbmt or data.get("ma_tbmt") or "GOI_HSMT")
    data["lo"] = lo_id
    data["phien_ban_prompt"] = phien_ban_prompt
    data["model"] = model_name

    # Chuẩn hóa lỗi đặt nhầm tên trường `co` thay vì `co_phap_ly`
    if "co" in data:
        co_val = data.pop("co")
        if "co_phap_ly" not in data and isinstance(co_val, list):
            data["co_phap_ly"] = co_val

    if data.get("yeu_cau") is None:
        data["yeu_cau"] = []
    if data.get("khoi_da_doc") is None:
        data["khoi_da_doc"] = []
    return data


def _build_json_error_repair_prompt(
    lo_md_text: str,
    parse_error: str,
    raw_reply: str,
    ma_tbmt: str,
    lo_id: str,
    block_ids: List[str],
    model_name: str,
) -> str:
    tail_preview = (raw_reply or "")[-1200:]
    return (
        f"Phản hồi trước của bạn cho lô `{lo_id}` KHÔNG phải là JSON hợp lệ.\n"
        f"Lỗi phân tích JSON: {parse_error}\n"
        f"Đoạn cuối phản hồi bị lỗi:\n{tail_preview}\n\n"
        "Hãy xuất lại TRỌN VẸN 01 đối tượng JSON hợp lệ duy nhất (đóng đủ dấu ngoặc, escape dấu nháy kép trong chuỗi, "
        "không kèm văn bản giải thích).\n\n"
        + _build_extract_user_prompt(lo_md_text, ma_tbmt, lo_id, block_ids, model_name)
    )


def _build_schema_repair_prompt(
    lo_md_text: str,
    prev_payload: Dict[str, Any],
    schema_errs: List[str],
) -> str:
    errs_bullet = "\n".join(f"- {e}" for e in schema_errs[:25])
    prev_json = json.dumps(prev_payload, ensure_ascii=False, indent=1)
    return (
        "Đối tượng JSON bạn vừa trả về bị lỗi kiểm tra JSON Schema:\n"
        f"{errs_bullet}\n\n"
        "Hãy sửa tất cả các trường sai schema ở JSON dưới đây (lưu ý đúng giá trị `enum` của `nhom`, `loai`, "
        "`toan_tu`, `hinh_thuc_nop`, `tang_checklist`; `quote` dài tối thiểu 8 ký tự; không thêm thuộc tính lạ ngoài schema) "
        "và trả về lại toàn bộ đối tượng JSON hoàn chỉnh.\n\n"
        f"=== JSON CẦN SỬA ===\n{prev_json}\n\n"
        f"=== NỘI DUNG LÔ GỐC ĐỂ ĐỐI CHIẾU ===\n{lo_md_text}"
    )


def _build_quote_and_coverage_repair_prompt(
    goi: GoiDaParse,
    prev_payload: Dict[str, Any],
    mismatched_quotes: List[Dict[str, Any]],
    unread_blocks: List[str],
) -> str:
    parts: List[str] = [
        "Kết quả JSON của bạn đã qua JSON Schema nhưng còn lỗi kiểm chứng nguyên văn (`quote`) hoặc thiếu khối trong `khoi_da_doc`.",
        "Hãy chỉnh lại chính xác trên JSON dưới đây và trả về toàn bộ đối tượng JSON hoàn chỉnh:\n",
    ]

    ref_bids: List[str] = []
    if mismatched_quotes:
        parts.append("1) CÁC DÒNG CÓ `quote` KHÔNG KHỚP NGUYÊN VĂN KHỐI:")
        for item in mismatched_quotes[:25]:
            bid = str(item.get("block_id") or "")
            q_bad = str(item.get("quote") or "")
            reasons = "; ".join(item.get("ly_do") or [])
            parts.append(f"  - Khối `{bid}` | quote đang ghi: {json.dumps(q_bad, ensure_ascii=False)} | Lý do: {reasons}")
            if bid and bid not in ref_bids:
                ref_bids.append(bid)
            for m in _SUGGESTED_BLOCK_RE.finditer(reasons):
                cand = m.group(1)
                if cand not in ref_bids:
                    ref_bids.append(cand)
        parts.append(
            "  -> Yêu cầu: Sửa `block_id` (nếu nhầm khối) và chép `quote` TRÙNG KHỚP 100% chuỗi con nguyên văn "
            "từ văn bản gốc của khối tương ứng bên dưới (cả ở `yeu_cau.quote` lẫn `thong_so.quote`).\n"
        )

    if unread_blocks:
        parts.append(
            f"2) CÁC KHỐI CHƯA CÓ TRONG `khoi_da_doc` ({len(unread_blocks)} khối): "
            f"{json.dumps(unread_blocks, ensure_ascii=False)}"
        )
        parts.append(
            "  -> Yêu cầu: Đọc các khối này bên dưới; nếu có yêu cầu/thông số thì bổ sung vào `yeu_cau` "
            "(hoặc `khong_phai_yeu_cau` nếu chỉ là chỉ dẫn mẫu), sau đó điền đầy đủ tất cả `block_id` của lô vào `khoi_da_doc`.\n"
        )
        for ub in unread_blocks[:30]:
            if ub not in ref_bids:
                ref_bids.append(ub)

    if ref_bids:
        parts.append("=== NGUYÊN VĂN CHÍNH XÁC CÁC KHỐI LIÊN QUAN TRONG HSMT ===")
        for bid in ref_bids:
            k = goi.khoi.get(bid)
            if k is not None:
                parts.append(f"[{bid}] {k.van_ban}")
        parts.append("")

    prev_json = json.dumps(prev_payload, ensure_ascii=False, indent=1)
    parts.append(f"=== JSON TRƯỚC ĐÓ CẦN CHỈNH SỬA ===\n{prev_json}")
    return "\n".join(parts)


def extract_hsmt_batch(
    pkg_dir: str | Path,
    lo_id: str,
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    max_retries: int = 2,
    force: bool = False,
    max_tokens: Optional[int] = None,
    timeout_sec: float = 180.0,
) -> Dict[str, Any]:
    """
    Bước 3 (AI BYOK): Đọc 1 lô `_parsed/extract/lo/<lo_id>.md`, gọi `call_ai()`,
    bóc JSON bằng `_extract_json_object()`, kiểm chứng bằng `save_lo()` và tự sửa lỗi
    tối đa `max_retries` vòng (mặc định 2 vòng).
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    clean_lo_id = str(lo_id or "").strip()
    if not clean_lo_id:
        raise ValueError("Mã lô (`lo_id`) không được để trống.")
    if max_retries < 0 or max_retries > 3:
        raise ValueError("Số vòng tự sửa tối đa (`max_retries`) phải từ 0 đến 3.")
    if max_tokens is not None:
        max_tokens = max(512, min(int(max_tokens), 32768))
    timeout_sec = max(5.0, min(float(timeout_sec), 300.0))

    goi = load_goi(p_dir)
    man = load_manifest(goi)
    kiem_manifest_khop_goi(goi, man)
    lo_entry = next((x for x in man.get("lo", []) if x["id"] == clean_lo_id), None)
    if lo_entry is None:
        valid_ids = [x["id"] for x in man.get("lo", [])]
        raise ValueError(f"Không tìm thấy lô '{clean_lo_id}'. Danh sách lô hợp lệ: {valid_ids}")

    expected_lo_sha = compute_lo_sha256(goi, list(lo_entry.get("block_ids") or []))
    ed = extract_dir(goi)
    saved_llm_path = ed / "llm" / f"{clean_lo_id}.json"
    if saved_llm_path.is_file() and not force:
        try:
            existing_data = json.loads(saved_llm_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            existing_data = None
        if (
            isinstance(existing_data, dict)
            and bool(expected_lo_sha)
            and existing_data.get("lo_sha256") == expected_lo_sha
            and lo_entry.get("content_sha256") == expected_lo_sha
        ):
            saved_check = save_lo(p_dir, clean_lo_id, existing_data)
            if saved_check.get("ok"):
                cache_warnings: List[str] = []
                bad_q = int(saved_check.get("so_quote_khong_khop") or 0)
                unread_b = int(saved_check.get("so_khoi_chua_xac_nhan_doc") or 0)
                if bad_q > 0:
                    cache_warnings.append(f"Lô từ cache có {bad_q} quote chưa khớp nguyên văn (đã gắn needs_review).")
                if unread_b > 0:
                    cache_warnings.append(f"Lô từ cache còn {unread_b} khối chưa xác nhận đọc trong `khoi_da_doc`.")
                return {
                    "ok": True,
                    "ma_tbmt": goi.ma_tbmt,
                    "lo": clean_lo_id,
                    "chunk": lo_entry["chunk"],
                    "chunk_title": CHUNK_TITLES.get(lo_entry["chunk"], lo_entry["chunk"]),
                    "skipped_cached": True,
                    "attempts": 0,
                    "save_result": saved_check,
                    "warnings": cache_warnings,
                    "attempts_log": [],
                    "usage": {
                        "provider": provider,
                        "model": existing_data.get("model") or model,
                        "prompt_tokens": 0,
                        "completion_tokens": 0,
                        "total_tokens": 0,
                        "estimated_cost_usd": 0.0,
                        "cost_known": True,
                        "is_cloud": False,
                        "latency_ms": 0,
                    },
                }

    lo_md_path = ed / "lo" / f"{clean_lo_id}.md"
    if not lo_md_path.is_file():
        raise FileNotFoundError(
            f"Chưa có file lô '{lo_md_path.name}'. Hãy chạy bước chia lô (`/hsmt/prepare`) trước."
        )
    lo_md_text = lo_md_path.read_text(encoding="utf-8")

    norm_provider, norm_url, norm_model = normalize_provider_config(provider, base_url, model)
    effective_max_tokens = max_tokens or (16384 if norm_provider == "gemini" else 8192)
    ma_tbmt_val = goi.ma_tbmt or p_dir.name
    phien_ban_prompt = str(man.get("phien_ban_prompt") or "trich-yeu-cau/v6")
    block_ids: List[str] = list(lo_entry.get("block_ids") or [])

    system_prompt = _build_extract_system_prompt()
    current_prompt = _build_extract_user_prompt(
        lo_md_text=lo_md_text,
        ma_tbmt=ma_tbmt_val,
        lo_id=clean_lo_id,
        block_ids=block_ids,
        model_name=norm_model,
    )

    total_p_tok = 0
    total_c_tok = 0
    total_t_tok = 0
    total_cost = 0.0
    total_latency_ms = 0
    cost_known_all = True
    is_cloud = False

    attempts_log: List[Dict[str, Any]] = []
    warnings: List[str] = []
    best_saved: Optional[Dict[str, Any]] = None
    best_payload: Optional[Dict[str, Any]] = None
    last_error_msg = ""

    max_attempts = 1 + max_retries
    for attempt in range(1, max_attempts + 1):
        ai_res = call_ai(
            provider=norm_provider,
            prompt=current_prompt,
            api_key=api_key,
            base_url=norm_url,
            model=norm_model,
            system_prompt=system_prompt,
            json_mode=True,
            max_tokens=effective_max_tokens,
            temperature=0.1 if attempt == 1 else 0.0,
            timeout_sec=timeout_sec,
        )

        total_p_tok += ai_res.prompt_tokens
        total_c_tok += ai_res.completion_tokens
        total_t_tok += ai_res.total_tokens
        total_cost = round(total_cost + ai_res.estimated_cost_usd, 8)
        total_latency_ms += ai_res.latency_ms
        cost_known_all = cost_known_all and ai_res.cost_known
        is_cloud = ai_res.is_cloud

        # 1. Tách JSON bằng _extract_json_object tái sử dụng từ kisorlib/ai_extract.py
        try:
            raw_obj = _extract_json_object(ai_res.text)
        except ValueError as json_exc:
            last_error_msg = f"JSON không hợp lệ: {json_exc}"
            attempts_log.append(
                {
                    "attempt": attempt,
                    "status": "json_error",
                    "prompt_tokens": ai_res.prompt_tokens,
                    "completion_tokens": ai_res.completion_tokens,
                    "estimated_cost_usd": ai_res.estimated_cost_usd,
                    "latency_ms": ai_res.latency_ms,
                    "issues": [last_error_msg],
                }
            )
            if attempt < max_attempts:
                current_prompt = _build_json_error_repair_prompt(
                    lo_md_text=lo_md_text,
                    parse_error=str(json_exc),
                    raw_reply=ai_res.text,
                    ma_tbmt=ma_tbmt_val,
                    lo_id=clean_lo_id,
                    block_ids=block_ids,
                    model_name=ai_res.model,
                )
                continue
            break

        # 2. Chuẩn hóa các trường định danh & kiểm tra qua save_lo()
        payload = _normalize_llm_batch_payload(
            raw_obj=raw_obj,
            ma_tbmt=ma_tbmt_val,
            lo_id=clean_lo_id,
            phien_ban_prompt=phien_ban_prompt,
            model_name=ai_res.model,
        )
        saved = save_lo(p_dir, clean_lo_id, payload)

        if not saved.get("ok"):
            errs = list(saved.get("loi") or ["Lỗi schema không xác định"])
            last_error_msg = f"Sai JSON Schema ({len(errs)} lỗi): {'; '.join(errs[:3])}"
            attempts_log.append(
                {
                    "attempt": attempt,
                    "status": "schema_error",
                    "prompt_tokens": ai_res.prompt_tokens,
                    "completion_tokens": ai_res.completion_tokens,
                    "estimated_cost_usd": ai_res.estimated_cost_usd,
                    "latency_ms": ai_res.latency_ms,
                    "issues": errs[:10],
                }
            )
            if attempt < max_attempts:
                current_prompt = _build_schema_repair_prompt(lo_md_text, payload, errs)
                continue
            break

        # Qua được JSON Schema -> save_lo đã ghi file llm/<lo_id>.json
        # Chỉ ghi đè best_saved nếu tốt hơn hoặc chưa có bản lưu hợp lệ trước đó
        if best_saved is None or (
            saved["so_quote_khong_khop"] + saved["so_khoi_chua_xac_nhan_doc"]
            <= best_saved["so_quote_khong_khop"] + best_saved["so_khoi_chua_xac_nhan_doc"]
        ):
            best_saved = saved
            best_payload = payload
        elif best_payload is not None:
            # Khôi phục bản tốt hơn trước đó trên đĩa nếu lần thử sửa lại làm tăng lỗi quote
            best_saved = save_lo(p_dir, clean_lo_id, best_payload)

        bad_quotes = int(saved.get("so_quote_khong_khop") or 0)
        unread_cnt = int(saved.get("so_khoi_chua_xac_nhan_doc") or 0)

        if bad_quotes == 0 and unread_cnt == 0:
            attempts_log.append(
                {
                    "attempt": attempt,
                    "status": "clean",
                    "prompt_tokens": ai_res.prompt_tokens,
                    "completion_tokens": ai_res.completion_tokens,
                    "estimated_cost_usd": ai_res.estimated_cost_usd,
                    "latency_ms": ai_res.latency_ms,
                    "issues": [],
                }
            )
            break

        issue_notes = []
        if bad_quotes > 0:
            issue_notes.append(f"{bad_quotes} yêu cầu/thông số có quote chưa khớp nguyên văn")
        if unread_cnt > 0:
            issue_notes.append(f"{unread_cnt} khối chưa liệt kê trong khoi_da_doc")

        attempts_log.append(
            {
                "attempt": attempt,
                "status": "needs_repair",
                "prompt_tokens": ai_res.prompt_tokens,
                "completion_tokens": ai_res.completion_tokens,
                "estimated_cost_usd": ai_res.estimated_cost_usd,
                "latency_ms": ai_res.latency_ms,
                "issues": issue_notes,
            }
        )

        if attempt < max_attempts:
            current_prompt = _build_quote_and_coverage_repair_prompt(
                goi=goi,
                prev_payload=payload,
                mismatched_quotes=saved.get("quote_khong_khop") or [],
                unread_blocks=saved.get("khoi_chua_xac_nhan_doc") or [],
            )

    if best_saved is None:
        raise ValueError(
            f"Không thể trích xuất hợp lệ lô '{clean_lo_id}' sau {len(attempts_log)} lần gọi AI. "
            f"Lỗi gần nhất: {last_error_msg}"
        )

    # Đảm bảo bản tốt nhất đang nằm trên đĩa nếu lần cuối bị lỗi JSON/Schema
    if attempts_log and attempts_log[-1]["status"] in ("json_error", "schema_error") and best_payload is not None:
        best_saved = save_lo(p_dir, clean_lo_id, best_payload)
        warnings.append(
            f"Lần tự sửa cuối gặp lỗi ({last_error_msg}); đã giữ lại kết quả hợp lệ tốt nhất từ lần thử trước."
        )

    if best_saved["so_quote_khong_khop"] > 0:
        warnings.append(
            f"Còn {best_saved['so_quote_khong_khop']} dòng có quote lệch nguyên văn sau khi tự sửa — "
            "đã tự động gắn `needs_review = true` để người duyệt kiểm tra."
        )
    if best_saved["so_khoi_chua_xac_nhan_doc"] > 0:
        warnings.append(
            f"Còn {best_saved['so_khoi_chua_xac_nhan_doc']} khối LLM chưa xác nhận trong `khoi_da_doc` — "
            "bước kiểm độ phủ sẽ đưa các khối có dấu hiệu yêu cầu vào hàng đợi xem lại."
        )

    return {
        "ok": True,
        "ma_tbmt": ma_tbmt_val,
        "lo": clean_lo_id,
        "chunk": lo_entry["chunk"],
        "chunk_title": CHUNK_TITLES.get(lo_entry["chunk"], lo_entry["chunk"]),
        "skipped_cached": False,
        "attempts": len(attempts_log),
        "save_result": best_saved,
        "warnings": warnings,
        "attempts_log": attempts_log,
        "usage": {
            "provider": norm_provider,
            "model": norm_model,
            "prompt_tokens": total_p_tok,
            "completion_tokens": total_c_tok,
            "total_tokens": total_t_tok,
            "estimated_cost_usd": total_cost,
            "cost_known": cost_known_all,
            "is_cloud": is_cloud,
            "latency_ms": total_latency_ms,
        },
    }


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 3: Tổng hợp kết quả, Cờ, Checklist 3 tầng & Xuất Excel / HTML
# ──────────────────────────────────────────────────────────────────────────────


def _build_hsmt_result_view(
    goi: GoiDaParse,
    kq: Dict[str, Any],
    all_files: Optional[List[str]] = None,
) -> Dict[str, Any]:
    ed = extract_dir(goi)
    ket_qua_p = ed / "ket_qua.json"
    tskt_p = ed / "TSKT_SO_SANH.xlsx"
    html_p = ed / "TOM_TAT.html"

    known_std = {str(ket_qua_p.resolve()), str(tskt_p.resolve()), str(html_p.resolve())}
    extra_files: List[str] = []
    if all_files:
        for fp in all_files:
            rp = str(Path(fp).resolve())
            if rp not in known_std and Path(fp).is_file():
                extra_files.append(str(Path(fp)))
    else:
        for xlsx in sorted(ed.glob("*.xlsx")):
            if str(xlsx.resolve()) not in known_std:
                extra_files.append(str(xlsx))

    cl = bid_checklist.lap(goi, kq)
    co_list = kq.get("co") or []
    co_enriched = [{**c, "loai_co_ten": LOAI_CO.get(c.get("loai_co", ""), c.get("loai_co", ""))} for c in co_list]

    yeu_cau_list = kq.get("yeu_cau") or []
    needs_review_items = [y for y in yeu_cau_list if y.get("needs_review")]
    hang_doi = kq.get("hang_doi_duyet") or []
    hang_doi_high_med = [h for h in hang_doi if h.get("uu_tien") in ("cao", "trung_binh")]
    pp = kq.get("phuong_phap_danh_gia") or {}

    so_can_xem = (
        len(needs_review_items)
        + sum(1 for c in co_list if c.get("muc") != "tham_khao")
        + (1 if pp.get("needs_review") else 0)
        + len(hang_doi_high_med)
    )

    thong_ke = {**(kq.get("thong_ke") or {}), "so_can_xem": so_can_xem}

    return {
        "ok": True,
        "exists": True,
        "pkg_dir": str(goi.parsed_dir.parent),
        "ma_tbmt": kq.get("ma_tbmt") or goi.ma_tbmt,
        "meta": goi.summary.get("meta") or {},
        "phan_lo": kq.get("phan_lo") or goi.phan_lo,
        "phuong_phap_danh_gia": pp,
        "mau_hsmt": extra_files[0] if extra_files else None,
        "thong_ke": thong_ke,
        "co": co_enriched,
        "needs_review_items": needs_review_items,
        "hang_doi_duyet": hang_doi_high_med[:120],
        "checklist": cl,
        "files": {
            "extract_dir": str(ed),
            "ket_qua_json": str(ket_qua_p) if ket_qua_p.is_file() else "",
            "tskt_xlsx": str(tskt_p) if tskt_p.is_file() else "",
            "tom_tat_html": str(html_p) if html_p.is_file() else "",
            "extra_files": extra_files,
        },
    }


def check_and_export_hsmt(pkg_dir: str | Path) -> Dict[str, Any]:
    """
    Bước 4: Gộp kết quả các lô, kiểm tra lại `quote` & độ phủ, gắn cờ bất thường,
    lập Checklist 3 tầng (A/B/C) và xuất `ket_qua.json`, `TSKT_SO_SANH.xlsx`, `TOM_TAT.html`.
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    manifest_p = p_dir / "_parsed" / "extract" / "manifest.json"
    if not manifest_p.is_file():
        raise FileNotFoundError(
            f"Gói '{p_dir.name}' chưa được chia lô (`_parsed/extract/manifest.json` chưa tồn tại). "
            "Hãy chạy bước Chia lô (`/hsmt/prepare`) trước."
        )

    check_res = bid_extract_check(p_dir)
    goi = load_goi(p_dir)
    ket_qua_p = extract_dir(goi) / "ket_qua.json"
    kq = json.loads(ket_qua_p.read_text(encoding="utf-8"))
    return _build_hsmt_result_view(goi, kq, all_files=check_res.get("file") or [])


def get_hsmt_result(pkg_dir: str | Path) -> Dict[str, Any]:
    """
    Đọc lại kết quả `ket_qua.json` (và trạng thái `_parsed/`) nếu thư mục gói đã từng chạy trước đó.
    Không ném lỗi khi chưa có `ket_qua.json` mà trả `exists=False` để UI tự động khôi phục trạng thái mượt mà.
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    parsed_json_p = p_dir / "_parsed" / "package.json"
    manifest_p = p_dir / "_parsed" / "extract" / "manifest.json"
    ket_qua_p = p_dir / "_parsed" / "extract" / "ket_qua.json"

    has_parsed = parsed_json_p.is_file()
    has_prepared = manifest_p.is_file()
    has_result = ket_qua_p.is_file()

    if not has_result or not has_parsed:
        parsed_summary = (
            json.loads(parsed_json_p.read_text(encoding="utf-8")) if has_parsed else None
        )
        return {
            "ok": True,
            "exists": False,
            "pkg_dir": str(p_dir),
            "has_parsed": has_parsed,
            "has_prepared": has_prepared,
            "parsed_summary": parsed_summary,
        }

    goi = load_goi(p_dir)
    kq = json.loads(ket_qua_p.read_text(encoding="utf-8"))
    view = _build_hsmt_result_view(goi, kq)
    view["has_parsed"] = has_parsed
    view["has_prepared"] = has_prepared
    view["parsed_summary"] = goi.summary
    return view


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 4: Map dữ liệu gói E-HSMT sang cột Excel KisorDoc (Preview -> Push)
# ──────────────────────────────────────────────────────────────────────────────

_PL_CODE_RE = re.compile(r"\b(PL\d{10})\b", re.IGNORECASE)
_DECISION_SPLIT_RE = re.compile(
    r"^(?:số\s*)?([^\s,;]+(?:/[^\s,;]+)+)?\s*(?:ngày\s*)?(\d{1,2}[/\-.]\d{1,2}[/\-.]\d{4})?",
    re.IGNORECASE,
)
_INVESTOR_RE = re.compile(
    r"(?:Tên\s+)?Chủ\s+đầu\s+tư\s*[:\-–]\s*([^\n.;]{4,160})",
    re.IGNORECASE,
)
_INVESTOR_ADDR_RE = re.compile(
    r"Địa\s+chỉ\s+chủ\s+đầu\s+tư\s*[:\-–]\s*([^\n]{4,220})",
    re.IGNORECASE,
)
_BID_FORM_EXPLICIT_RE = re.compile(
    r"Hình\s+thức\s+lựa\s+chọn\s+nhà\s+thầu\s*[:\-–]\s*([^\n.;]{4,100})",
    re.IGNORECASE,
)
_FUND_SOURCE_RE = re.compile(
    r"Nguồn\s+vốn(?:\s+để\s+thực\s+hiện\s+gói\s+thầu)?\s*[:\-–]\s*([^\n]{4,200})",
    re.IGNORECASE,
)
_CONTRACT_TIME_RE = re.compile(
    r"Thời\s+gian\s+thực\s+hiện\s+(?:hợp\s+đồng|gói\s+thầu)\s*(?:là|[:\-–])\s*(?:không\s+quá\s+|tối\s+đa\s+)?(\d+\s*(?:ngày|tháng|năm)[^\n.;]{0,60})",
    re.IGNORECASE,
)
_PACKAGE_PRICE_RE = re.compile(
    r"(?:Giá\s+gói\s+thầu|Dự\s+toán\s+gói\s+thầu)\s*[:\-–]\s*([\d.,]+)\s*(?:VND|VNĐ|đồng)\b",
    re.IGNORECASE,
)
_ADVANCE_PAY_RE = re.compile(
    r"Tạm\s+ứng(?:\s+hợp\s+đồng)?\s*[:\-–]\s*([^\n]{3,160})",
    re.IGNORECASE,
)
_PERF_BOND_RE = re.compile(
    r"Giá\s+trị\s+bảo\s+đảm\s+thực\s+hiện\s+hợp\s+đồng\s*[:\-–]\s*([^\n]{3,160})",
    re.IGNORECASE,
)
_OPTION_MORE_RE = re.compile(
    r"Tùy\s+chọn\s+mua\s+thêm\s*[:\-–]\s*([^\n]{2,160})",
    re.IGNORECASE,
)


def _chunk_text(goi: GoiDaParse, chunk_name: str) -> str:
    ids = goi.chunks.get(chunk_name) or []
    return "\n".join(goi.khoi[b].van_ban for b in ids if b in goi.khoi)


def _all_webform_text(goi: GoiDaParse) -> str:
    wf_blocks = goi.theo_tai_lieu.get("WF") or []
    return "\n".join(k.van_ban for k in wf_blocks)


def _parse_decision_no_and_date(raw_qd: str) -> tuple[str, str]:
    s = (raw_qd or "").strip(" :.-")
    if not s:
        return "", ""
    qd_date = ""
    m_date = re.search(r"(?:,?\s*ngày\s*)?(\d{1,2}\s*[/\-.]\s*\d{1,2}\s*[/\-.]\s*\d{4})", s, re.IGNORECASE)
    if m_date:
        qd_date = re.sub(r"\s+", "", m_date.group(1)).replace("-", "/").replace(".", "/")
        qd_no = (s[: m_date.start()] + " " + s[m_date.end() :]).strip(" ,;:-.")
    else:
        qd_no = s
    qd_no = re.sub(r"^số\s*[:.]?\s*", "", qd_no, flags=re.IGNORECASE).strip(" ,;:-.")
    return qd_no, qd_date


def preview_hsmt_to_excel_fields(
    cfg: AppConfig,
    pkg_dir: str | Path,
    target_filename: str,
    target_sheet: str,
) -> Dict[str, Any]:
    """
    Trích xuất thông tin chung gói thầu & danh mục hàng hóa từ gói E-HSMT đã parse (`_parsed/` + `ket_qua.json`),
    chuẩn hóa qua `_postprocess_fields` (`excel_cleaner` + `number_to_vietnamese_words`) và đối chiếu với cột thực tế
    của `target_sheet` trong `DATA_FOLDER` trước khi người dùng xác nhận ghi qua `write_msc_to_excel`.
    """
    p_dir = _validate_pkg_dir(pkg_dir)
    sheet_columns = _get_sheet_columns(cfg, target_filename, target_sheet)
    goi = load_goi(p_dir)

    meta = goi.summary.get("meta") or {}
    ebdl_txt = _chunk_text(goi, "01_e_bdl")
    edkct_txt = _chunk_text(goi, "06_e_dkct")
    wf_txt = _all_webform_text(goi)
    search_pool = f"{ebdl_txt}\n{edkct_txt}\n{wf_txt}"

    pp = nhan_dien(goi)
    ed = extract_dir(goi)
    ket_qua_p = ed / "ket_qua.json"
    kq: Dict[str, Any] = (
        json.loads(ket_qua_p.read_text(encoding="utf-8")) if ket_qua_p.is_file() else {}
    )
    mat_hang_p = ed / "mat_hang.json"
    mat_hang: List[Dict[str, Any]] = (
        json.loads(mat_hang_p.read_text(encoding="utf-8")) if mat_hang_p.is_file() else ranh_gioi(goi)
    )

    raw_fields: Dict[str, Any] = {}
    raw_conf: Dict[str, str] = {}
    notes: List[str] = []
    sheet_col_lookup = {c.strip().lower(): c for c in sheet_columns}

    def _put(col_candidates: List[str], value: Any, conf: str = "high") -> None:
        if value is None:
            return
        if isinstance(value, str) and not value.strip():
            return
        # Chỉ điền vào cột ứng viên ĐẦU TIÊN thực sự tồn tại trên sheet đích (tránh ghi trùng cùng 1 giá trị vào 2-3 cột)
        for col in col_candidates:
            actual_col = sheet_col_lookup.get(col.strip().lower())
            if actual_col is not None:
                if actual_col not in raw_fields:
                    raw_fields[actual_col] = value
                    raw_conf[actual_col] = conf
                return

    # 1. Mã TBMT, Số hiệu gói thầu, Tên gói thầu, Ngày phát hành, Quyết định phê duyệt HSMT
    ma_tbmt = (meta.get("ma_tbmt") or kq.get("ma_tbmt") or "").strip()
    if ma_tbmt:
        _put(["Đăng tải TBMT"], ma_tbmt, "high")

    etbmt_raw = (meta.get("etbmt") or "").strip()
    if etbmt_raw and ma_tbmt and etbmt_raw != ma_tbmt:
        # Nếu bìa ghi "Gói số 01 - IB2600..." thì tách phần trước mã IB làm Số hiệu gói thầu
        prefix = etbmt_raw.split(ma_tbmt)[0].strip(" -–:,;")
        if prefix:
            _put(["Số hiệu gói thầu"], prefix, "medium")

    ten_goi = (meta.get("ten_goi_thau") or "").strip()
    if not ten_goi:
        m_ten = re.search(r"Tên\s+gói\s+thầu\s*[:\-–]\s*([^\n]{4,220})", search_pool, re.IGNORECASE)
        if m_ten:
            ten_goi = m_ten.group(1).strip(" .;")
    if ten_goi:
        _put(["Tên gói thầu", "Tên Kế hoạch", "Kế hoạch mua sắm, sửa chữa, bảo dưỡng"], ten_goi, "high")
        _put(["Tóm tắt nội dung gói thầu"], ten_goi, "medium")

    ngay_ph = (meta.get("ngay_phat_hanh") or "").strip()
    if ngay_ph:
        _put(["Ngày Đăng tải TBMT"], ngay_ph, "high")

    qd_raw = (meta.get("quyet_dinh") or "").strip()
    if qd_raw:
        qd_no, qd_date = _parse_decision_no_and_date(qd_raw)
        if qd_no:
            _put(["QĐ phê duyệt HSMT"], qd_no, "high")
        if qd_date:
            _put(["Ngày QĐ phê duyệt HSMT"], qd_date, "high")

    # 2. Mã KHLCNT (PL...), Chủ đầu tư, Nguồn vốn, Giá gói thầu
    m_pl = _PL_CODE_RE.search(search_pool)
    if m_pl:
        pl_code = m_pl.group(1).upper()
        _put(["KHLCNT_ID", "Số KHLCNT", "Đăng tải KHLCNT"], pl_code, "high")

    m_cdt_ebdl = _INVESTOR_RE.search(ebdl_txt)
    m_cdt_fallback = None if m_cdt_ebdl else _INVESTOR_RE.search(wf_txt)
    if m_cdt_ebdl:
        _put(["Chủ đầu tư"], m_cdt_ebdl.group(1).strip(" .;"), "high")
    elif m_cdt_fallback:
        _put(["Chủ đầu tư"], m_cdt_fallback.group(1).strip(" .;"), "low")
        notes.append("Chủ đầu tư được trích ngoài E-BDL (độ tin cậy thấp), vui lòng kiểm tra lại trước khi ghi.")

    m_addr = _INVESTOR_ADDR_RE.search(ebdl_txt) or _INVESTOR_ADDR_RE.search(search_pool)
    if m_addr:
        _put(["Địa chỉ CĐT"], m_addr.group(1).strip(" .;"), "high" if _INVESTOR_ADDR_RE.search(ebdl_txt) else "low")

    m_fund = _FUND_SOURCE_RE.search(ebdl_txt) or _FUND_SOURCE_RE.search(search_pool)
    if m_fund:
        _put(
            ["Nguồn vốn gói thầu", "Nguồn vốn dự toán"],
            m_fund.group(1).strip(" .;"),
            "medium" if _FUND_SOURCE_RE.search(ebdl_txt) else "low",
        )

    price_ebdl_matches = [m.group(1) for m in _PACKAGE_PRICE_RE.finditer(ebdl_txt)]
    price_all_matches = price_ebdl_matches or [m.group(1) for m in _PACKAGE_PRICE_RE.finditer(search_pool)]
    if price_all_matches:
        distinct_prices = list(dict.fromkeys(price_all_matches))
        price_conf = "medium" if (price_ebdl_matches and len(distinct_prices) == 1) else "low"
        _put(["Giá gói thầu", "Tổng mức dự toán"], distinct_prices[0], price_conf)
        if len(distinct_prices) > 1:
            notes.append(
                f"Phát hiện nhiều mức giá gói thầu/dự toán khác nhau trong văn bản ({', '.join(distinct_prices[:3])}); "
                "vui lòng kiểm tra lại Giá gói thầu."
            )
        elif not price_ebdl_matches:
            notes.append("Giá gói thầu trích ngoài E-BDL (độ tin cậy thấp), vui lòng kiểm tra lại.")

    # 3. Hình thức LCNT, Phương thức đấu thầu, Hình thức hợp đồng, Thời gian thực hiện HĐ
    low_pool = search_pool.lower()
    m_ht = _BID_FORM_EXPLICIT_RE.search(ebdl_txt) or _BID_FORM_EXPLICIT_RE.search(wf_txt[:2500])
    ht_text = m_ht.group(1).lower() if m_ht else ""
    if "chào hàng cạnh tranh" in ht_text:
        _put(["Hình thức LCNT"], "Chào hàng cạnh tranh", "high")
        _put(["GoiThau_HTDT"], "CHCG", "high")
    elif "mua sắm trực tiếp" in ht_text:
        _put(["Hình thức LCNT"], "Mua sắm trực tiếp", "high")
        _put(["GoiThau_HTDT"], "MSTT", "high")
    elif "đấu thầu hạn chế" in ht_text:
        _put(["Hình thức LCNT"], "Đấu thầu hạn chế", "high")
        _put(["GoiThau_HTDT"], "DTHC", "high")
    elif "đấu thầu rộng rãi" in ht_text or ma_tbmt.upper().startswith("IB"):
        _put(["Hình thức LCNT"], "Đấu thầu rộng rãi", "high" if ht_text else "medium")
        _put(["GoiThau_HTDT"], "DTRR", "high" if ht_text else "medium")

    pt_key = (pp.get("phuong_thuc") or {}).get("gia_tri")
    if pt_key and pt_key in PHUONG_THUC:
        _put(["Phương thức đấu thầu"], PHUONG_THUC[pt_key], "high")

    if re.search(r"(?:loại|hình\s+thức)\s+hợp\s+đồng[^.\n]{0,40}trọn\s+gói|hợp\s+đồng\s+trọn\s+gói", low_pool):
        _put(["Hình thức hợp đồng"], "Trọn gói", "high")
    elif re.search(r"đơn\s+giá\s+cố\s+định", low_pool):
        _put(["Hình thức hợp đồng"], "Theo đơn giá cố định", "high")
    elif re.search(r"đơn\s+giá\s+điều\s+chỉnh", low_pool):
        _put(["Hình thức hợp đồng"], "Theo đơn giá điều chỉnh", "high")

    m_time = _CONTRACT_TIME_RE.search(search_pool)
    if m_time:
        t_val = m_time.group(1).strip(" .;")
        _put(["Thời gian thực hiện gói thầu", "Thời gian thực hiện HĐ"], t_val, "high")

    m_adv = _ADVANCE_PAY_RE.search(edkct_txt or search_pool)
    if m_adv:
        _put(["Tạm ứng"], m_adv.group(1).strip(" .;"), "medium")

    m_bond = _PERF_BOND_RE.search(edkct_txt or search_pool)
    if m_bond:
        _put(["Bảo lãnh hợp đồng"], m_bond.group(1).strip(" .;"), "medium")

    m_opt = _OPTION_MORE_RE.search(search_pool)
    if m_opt:
        _put(["Tùy chọn mua thêm"], m_opt.group(1).strip(" .;"), "medium")

    # 4. Phần/lô & Danh mục hàng hóa Chương V -> Phần gói thầu & Nội dung gói thầu
    lots = goi.phan_lo or []
    if lots:
        lots_str = "; ".join(
            f"{l.get('code')}: {l.get('name', '').strip()}"
            + (f" (BĐDT: {l['bid_security_vnd']} VND)" if l.get("bid_security_vnd") else "")
            for l in lots
            if l.get("code")
        )
        if lots_str:
            _put(["Phần gói thầu"], lots_str, "high")

    item_lines: List[str] = []
    if mat_hang:
        for mh in mat_hang[:25]:
            item_lines.append(f"{mh.get('stt')}. {mh.get('ten', '').strip()}")
    elif lots:
        for idx, l in enumerate(lots[:25], 1):
            if l.get("name"):
                item_lines.append(f"{idx}. {l['name'].strip()}")
    else:
        for yc in (kq.get("yeu_cau") or []):
            if yc.get("nhom") == "pham_vi_cung_cap" and yc.get("noi_dung"):
                item_lines.append(f"- {yc['noi_dung']}")
                if len(item_lines) >= 15:
                    break

    if item_lines:
        _put(["Nội dung gói thầu", "Nội dung đề xuất", "Nội dung kế hoạch"], "\n".join(item_lines), "medium")

    cleaned_fields, cleaned_conf, post_notes = _postprocess_fields(
        raw_fields=raw_fields,
        raw_conf=raw_conf,
        sheet_columns=sheet_columns,
    )
    notes.extend(post_notes)
    if pp.get("mo_ta"):
        notes.append(f"Phương pháp đánh giá E-HSDT: {pp['mo_ta']}.")
    if not cleaned_fields:
        notes.append(
            f"Sheet '{target_sheet}' không có cột nào trùng tên với các trường thông tin gói E-HSMT."
        )

    # Gợi ý cột đối chiếu cập nhật dòng nếu gói đã tồn tại trong sheet
    col_set = {c.lower(): c for c in sheet_columns}
    suggested_match_col = ""
    suggested_match_val = ""
    if "đăng tải tbmt" in col_set and ma_tbmt:
        suggested_match_col = col_set["đăng tải tbmt"]
        suggested_match_val = ma_tbmt
    elif "khlcnt_id" in col_set and cleaned_fields.get(col_set["khlcnt_id"]):
        suggested_match_col = col_set["khlcnt_id"]
        suggested_match_val = str(cleaned_fields[suggested_match_col])

    return {
        "ok": True,
        "pkg_dir": str(p_dir),
        "ma_tbmt": ma_tbmt or p_dir.name,
        "target_file": target_filename,
        "target_sheet": target_sheet,
        "sheet_columns": sheet_columns,
        "fields": cleaned_fields,
        "confidence": cleaned_conf,
        "suggested_match_column": suggested_match_col,
        "suggested_match_value": suggested_match_val,
        "notes": notes,
    }
