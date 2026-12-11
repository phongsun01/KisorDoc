"""
kisorlib/checkpoint.py
──────────────────────
Hệ thống chụp bản sao lưu (Checkpoint) và Hoàn tác (Undo) trước khi ghi file .xlsx / .docx.
- Lưu trữ tại thư mục do người dùng kiểm soát (cfg.checkpoint_path).
- Phát hiện file bị người dùng sửa tay sau thời điểm công cụ ghi để cảnh báo trước khi ghi đè.
- Tự cắt tỉa theo giới hạn số bản và tổng dung lượng.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Sequence

DEFAULT_MAX_KEEP = 10
DEFAULT_MAX_TOTAL_BYTES = 100 * 1024 * 1024  # 100 MB
_SAFE_ID_RE = re.compile(r"^[A-Za-z0-9_-]{6,64}$")


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _validate_checkpoint_id(checkpoint_id: str) -> str:
    cid = (checkpoint_id or "").strip()
    if not _SAFE_ID_RE.fullmatch(cid):
        raise ValueError("Mã bản sao lưu (checkpoint_id) không hợp lệ.")
    return cid


def _read_meta(cp_dir: Path) -> Dict[str, Any] | None:
    meta_file = cp_dir / "meta.json"
    if not meta_file.is_file():
        return None
    try:
        return json.loads(meta_file.read_text(encoding="utf-8"))
    except Exception:
        return None


def _write_meta(cp_dir: Path, meta: Dict[str, Any]) -> None:
    """Ghi meta.json nguyên tử qua file tạm + os.replace để tránh hỏng file nếu mất điện giữa chừng."""
    meta_file = cp_dir / "meta.json"
    tmp_file = cp_dir / f"meta.json.{uuid.uuid4().hex[:6]}.tmp"
    payload = json.dumps(meta, ensure_ascii=False, indent=2)
    with tmp_file.open("w", encoding="utf-8") as f:
        f.write(payload)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp_file, meta_file)


def _prune_checkpoints(
    backup_dir: Path,
    max_keep: int = DEFAULT_MAX_KEEP,
    max_total_bytes: int = DEFAULT_MAX_TOTAL_BYTES,
    protect_id: str = "",
) -> None:
    if not backup_dir.is_dir():
        return
    now_ts = time.time()
    entries: List[tuple[str, Path, int]] = []
    for sub in backup_dir.iterdir():
        if not sub.is_dir():
            continue
        if sub.name == protect_id:
            meta = _read_meta(sub) or {}
            entries.append((str(meta.get("timestamp") or "9999"), sub, int(meta.get("size_bytes") or 0)))
            continue
        meta = _read_meta(sub)
        if not meta:
            # Dọn thư mục sao lưu mồ côi/ghi dở (thiếu hoặc hỏng meta.json) đã cũ hơn 60 giây
            try:
                if now_ts - sub.stat().st_mtime > 60:
                    shutil.rmtree(sub, ignore_errors=True)
            except Exception:
                pass
            continue
        ts = str(meta.get("timestamp") or "")
        sz = int(meta.get("size_bytes") or 0)
        entries.append((ts, sub, sz))

    # Mới nhất đứng trước
    entries.sort(key=lambda x: x[0], reverse=True)

    kept_count = 0
    kept_bytes = 0
    for _, sub, sz in entries:
        if sub.name == protect_id:
            kept_count += 1
            kept_bytes += sz
            continue
        if kept_count >= max_keep or (kept_bytes + sz > max_total_bytes and kept_count >= 1):
            shutil.rmtree(sub, ignore_errors=True)
        else:
            kept_count += 1
            kept_bytes += sz


def create_checkpoint(
    paths: Sequence[Path | str],
    label: str,
    backup_dir: Path | str,
    max_keep: int = DEFAULT_MAX_KEEP,
    max_total_bytes: int = DEFAULT_MAX_TOTAL_BYTES,
) -> Dict[str, Any]:
    """Chụp bản sao lưu nguyên trạng cho danh sách file trước khi ghi."""
    if not paths:
        raise ValueError("Danh sách file cần sao lưu không được rỗng.")

    bdir = Path(backup_dir)
    resolved_paths = [Path(p).resolve() for p in paths]
    for p in resolved_paths:
        if not p.is_file():
            raise FileNotFoundError(f"Không tìm thấy file để sao lưu: {p.name}")

    now = datetime.now(timezone.utc).astimezone()
    cid = f"{now.strftime('%Y%m%d-%H%M%S')}-{uuid.uuid4().hex[:6]}"
    cp_dir = bdir / cid
    cp_dir.mkdir(parents=True, exist_ok=True)

    files_meta: List[Dict[str, Any]] = []
    total_size = 0
    for idx, p in enumerate(resolved_paths):
        stored_name = f"{idx}_{p.name}"
        dest = cp_dir / stored_name
        shutil.copy2(p, dest)
        stat = p.stat()
        sha = _sha256_file(p)
        files_meta.append(
            {
                "original_path": str(p),
                "stored_name": stored_name,
                "name": p.name,
                "size_bytes": stat.st_size,
                "pre_write_sha256": sha,
                "pre_write_mtime": stat.st_mtime,
                "post_write_sha256": None,
                "post_write_mtime": None,
            }
        )
        total_size += stat.st_size

    meta: Dict[str, Any] = {
        "checkpoint_id": cid,
        "timestamp": now.isoformat(timespec="microseconds"),
        "label": (label or "Sao lưu tự động").strip(),
        "size_bytes": total_size,
        "files": files_meta,
    }
    _write_meta(cp_dir, meta)
    _prune_checkpoints(bdir, max_keep=max_keep, max_total_bytes=max_total_bytes, protect_id=cid)
    return meta


def record_post_write(checkpoint_id: str, backup_dir: Path | str) -> Dict[str, Any]:
    """Ghi nhận mtime & sha256 ngay sau khi công cụ hoàn tất thao tác ghi."""
    cid = _validate_checkpoint_id(checkpoint_id)
    cp_dir = Path(backup_dir) / cid
    meta = _read_meta(cp_dir)
    if not meta:
        raise FileNotFoundError(f"Không tìm thấy bản sao lưu: {cid}")

    for f_info in meta.get("files", []):
        orig = Path(f_info["original_path"])
        if orig.is_file():
            f_info["post_write_sha256"] = _sha256_file(orig)
            f_info["post_write_mtime"] = orig.stat().st_mtime

    _write_meta(cp_dir, meta)
    return meta


def _is_manually_modified(f_info: Dict[str, Any]) -> bool:
    orig = Path(f_info["original_path"])
    if not orig.is_file():
        return False
    cur_sha = _sha256_file(orig)
    pre_sha = f_info.get("pre_write_sha256")
    post_sha = f_info.get("post_write_sha256")

    if post_sha:
        return cur_sha != post_sha and cur_sha != pre_sha

    # Trường hợp chưa gọi record_post_write: so sánh với pre_write
    pre_mtime = float(f_info.get("pre_write_mtime") or 0.0)
    return cur_sha != pre_sha and orig.stat().st_mtime > pre_mtime + 0.5


def _check_writable(path: Path, display_name: str) -> None:
    if path.exists():
        try:
            with path.open("r+b"):
                pass
        except PermissionError as exc:
            raise PermissionError(
                f"File '{display_name}' đang được mở trong Excel/Word. Vui lòng đóng file trước khi hoàn tác!"
            ) from exc


def restore_checkpoint(
    checkpoint_id: str,
    backup_dir: Path | str,
    force: bool = False,
) -> Dict[str, Any]:
    """
    Khôi phục các file trong checkpoint về nguyên trạng trước khi ghi.
    Nếu phát hiện file đã bị sửa tay sau thời điểm công cụ ghi và force=False,
    trả về needs_confirm=True để người dùng xác nhận trước khi ghi đè.
    """
    cid = _validate_checkpoint_id(checkpoint_id)
    cp_dir = Path(backup_dir) / cid
    meta = _read_meta(cp_dir)
    if not meta:
        raise FileNotFoundError(f"Không tìm thấy bản sao lưu: {cid}")

    files_info = meta.get("files") or []
    modified_files: List[str] = []
    for f_info in files_info:
        stored = cp_dir / f_info["stored_name"]
        if not stored.is_file():
            raise FileNotFoundError(f"Tệp sao lưu bị thiếu: {f_info['name']}")
        if _is_manually_modified(f_info):
            modified_files.append(f_info["name"])

    if modified_files and not force:
        names = ", ".join(modified_files)
        return {
            "ok": False,
            "needs_confirm": True,
            "checkpoint_id": cid,
            "modified_files": modified_files,
            "message": (
                f"Phát hiện file ({names}) đã được chỉnh sửa thêm sau thời điểm sao lưu. "
                "Hoàn tác sẽ ghi đè mất phần sửa tay này. Bạn có chắc chắn muốn hoàn tác?"
            ),
        }

    # Kiểm tra khóa file (Excel/Word đang mở) trước khi chép đè bất kỳ file nào
    for f_info in files_info:
        orig = Path(f_info["original_path"])
        _check_writable(orig, f_info["name"])

    # Khôi phục theo giao dịch (all-or-nothing): giữ bản chụp tạm của các file đích hiện tại
    # để tự động rollback nếu có bất kỳ file nào lỗi giữa chừng khi hoàn tác nhiều file.
    staging_dir = cp_dir / f".restore_staging_{uuid.uuid4().hex[:6]}"
    staged_originals: List[tuple[Path, Optional[Path]]] = []
    restored: List[str] = []
    try:
        staging_dir.mkdir(parents=True, exist_ok=True)
        for idx, f_info in enumerate(files_info):
            orig = Path(f_info["original_path"])
            if orig.is_file():
                stage_copy = staging_dir / f"cur_{idx}_{f_info['name']}"
                shutil.copy2(orig, stage_copy)
                staged_originals.append((orig, stage_copy))
            else:
                staged_originals.append((orig, None))

        for idx, f_info in enumerate(files_info):
            stored = cp_dir / f_info["stored_name"]
            orig = Path(f_info["original_path"])
            orig.parent.mkdir(parents=True, exist_ok=True)
            tmp_dest = orig.parent / f".{orig.name}.kisortmp_{uuid.uuid4().hex[:6]}"
            try:
                shutil.copy2(stored, tmp_dest)
                os.replace(tmp_dest, orig)
            except PermissionError as exc:
                if tmp_dest.exists():
                    tmp_dest.unlink(missing_ok=True)
                raise PermissionError(
                    f"Không thể khôi phục '{f_info['name']}' vì file đang được mở!"
                ) from exc
            except Exception:
                if tmp_dest.exists():
                    tmp_dest.unlink(missing_ok=True)
                raise
            restored.append(f_info["name"])
    except Exception:
        # Rollback các file đã trót chép trước khi xảy ra lỗi
        for idx in range(len(restored)):
            orig_path, stage_copy = staged_originals[idx]
            try:
                if stage_copy is not None and stage_copy.is_file():
                    shutil.copy2(stage_copy, orig_path)
                elif stage_copy is None and orig_path.is_file():
                    orig_path.unlink(missing_ok=True)
            except Exception:
                pass
        raise
    finally:
        shutil.rmtree(staging_dir, ignore_errors=True)

    return {
        "ok": True,
        "needs_confirm": False,
        "checkpoint_id": cid,
        "restored_files": restored,
        "label": meta.get("label", ""),
    }


def list_checkpoints(backup_dir: Path | str) -> Dict[str, Any]:
    """Liệt kê tất cả checkpoint hiện có (mới nhất đứng trước) cùng tổng dung lượng."""
    bdir = Path(backup_dir)
    items: List[Dict[str, Any]] = []
    total_size = 0
    if bdir.is_dir():
        for sub in bdir.iterdir():
            if not sub.is_dir():
                continue
            meta = _read_meta(sub)
            if not meta:
                continue
            sz = int(meta.get("size_bytes") or 0)
            total_size += sz
            items.append(
                {
                    "checkpoint_id": meta.get("checkpoint_id", sub.name),
                    "timestamp": meta.get("timestamp", ""),
                    "label": meta.get("label", ""),
                    "size_bytes": sz,
                    "files": [f.get("name", "") for f in (meta.get("files") or [])],
                }
            )
    items.sort(key=lambda x: str(x.get("timestamp") or ""), reverse=True)
    return {
        "backup_dir": str(bdir.resolve()) if bdir.exists() else str(bdir),
        "total_size_bytes": total_size,
        "count": len(items),
        "items": items,
    }


def delete_checkpoint(checkpoint_id: str, backup_dir: Path | str) -> Dict[str, Any]:
    cid = _validate_checkpoint_id(checkpoint_id)
    cp_dir = Path(backup_dir) / cid
    if not cp_dir.is_dir():
        raise FileNotFoundError(f"Không tìm thấy bản sao lưu: {cid}")
    shutil.rmtree(cp_dir)
    return {"ok": True, "deleted": cid}


def clear_all_checkpoints(backup_dir: Path | str) -> Dict[str, Any]:
    bdir = Path(backup_dir)
    removed = 0
    if bdir.is_dir():
        for sub in list(bdir.iterdir()):
            if sub.is_dir():
                shutil.rmtree(sub, ignore_errors=True)
                removed += 1
    return {"ok": True, "deleted_count": removed}
