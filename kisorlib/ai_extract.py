"""
kisorlib/ai_extract.py
──────────────────────
Đợt 2B:
1. Bóc tách tài liệu PDF / Ảnh (Quyết định phê duyệt KHLCNT, Báo giá, TBMT, Hợp đồng...)
   sang các cột thực tế của 1 sheet Excel trong DATA_FOLDER (kết hợp AI Vision & Offline OCR).
2. Rà soát logic dữ liệu của 1 gói thầu trước khi xuất hồ sơ Word (2 lớp: Quy tắc tất định + AI).
"""

from __future__ import annotations

import json
import math
import mimetypes
import os
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .ai_client import (
    AiAttachment,
    call_ai,
    normalize_provider_config,
    validate_ai_file_limits,
)
from .config import AppConfig
from .dataset import DataSet
from .excel_cleaner import (
    _classify_column,
    _clean_cccd_value,
    _clean_date_value,
    _clean_mst_value,
    _clean_phone_value,
    _clean_price_value,
    clean_text_whitespace,
)
from .filters import number_to_vietnamese_words
from .msc_client import is_protected_system_sheet, list_excel_targets
from .ocr_offline import SUPPORTED_DOC_EXTENSIONS, extract_text_offline
from .service import KisorService
from .utils import _parse_repeat_key_id, resolve_sheet_query, safe_format

_MIME_MAP = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".bmp": "image/bmp",
    ".tif": "image/tiff",
    ".tiff": "image/tiff",
}

# Các cặp mốc thời gian (cột_trước, cột_sau) cần thỏa mãn cột_trước <= cột_sau
_CHRONOLOGY_PAIRS: List[Tuple[str, str]] = [
    ("Ngày TTr phê duyệt HSMT", "Ngày QĐ phê duyệt HSMT"),
    ("Ngày QĐ phê duyệt HSMT", "Ngày Đăng tải TBMT"),
    ("Ngày Đăng tải TBMT", "Ngày đóng thầu"),
    ("Ngày đóng thầu", "Ngày mở thầu"),
    ("Ngày mở thầu", "Ngày BCĐG"),
    ("Ngày mở thầu", "Ngày thương thảo"),
    ("Ngày thương thảo", "Ngày phê duyệt KQ LCNT"),
    ("Ngày mở thầu", "Ngày phê duyệt KQ LCNT"),
    ("Ngày phê duyệt KQ LCNT", "Ngày thông báo kết quả"),
    ("Ngày phê duyệt KQ LCNT", "Ngày HĐ"),
    ("Ngày HĐ", "Ngày nghiệm thu"),
    ("Ngày nghiệm thu", "Ngày thanh lý HĐ"),
]


def _extract_json_object(raw_text: str) -> Dict[str, Any]:
    """Bóc đối tượng JSON từ phản hồi của LLM (hỗ trợ cả trường hợp bọc trong ```json ... ```)."""
    s = (raw_text or "").strip()
    if not s:
        raise ValueError("AI trả về phản hồi rỗng, không có dữ liệu JSON.")

    # Bỏ fence markdown nếu có
    fenced = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", s, flags=re.DOTALL | re.IGNORECASE)
    if fenced:
        s = fenced.group(1).strip()

    try:
        parsed = json.loads(s)
        if isinstance(parsed, dict):
            return parsed
    except Exception:
        pass

    # Tìm cặp { ... } ngoài cùng
    start = s.find("{")
    end = s.rfind("}")
    if start != -1 and end != -1 and end > start:
        try:
            parsed = json.loads(s[start : end + 1])
            if isinstance(parsed, dict):
                return parsed
        except Exception as exc:
            raise ValueError(f"Không thể phân tích JSON từ phản hồi AI: {exc}") from exc

    raise ValueError("Phản hồi của AI không đúng cấu trúc JSON mong đợi.")


_BACKUP_FILENAME_HINT_RE = re.compile(r"(?:\bcopy\b|\bbak\b|\bbackup\b|\bold\b|\bprev\b|sao[\s_-]*luu)", re.IGNORECASE)
_FORBIDDEN_FILE_NAMES = {".env", "ai_vault.dat", "settings.json"}


def validate_safe_user_file_path(file_path: Path | str, allowed_extensions: set[str]) -> Path:
    """Kiểm tra đường dẫn tệp đầu vào hợp lệ, đúng định dạng cho phép và không trỏ vào thư mục hệ thống/tệp khóa bí mật."""
    raw_str = str(file_path or "").strip()
    if not raw_str:
        raise ValueError("Đường dẫn tệp không được để trống.")
    if raw_str.startswith("\\\\"):
        raise ValueError("Không hỗ trợ đường dẫn mạng UNC từ xa cho thao tác đọc tệp AI.")
    p = Path(raw_str).resolve()
    if p.name.lower() in _FORBIDDEN_FILE_NAMES:
        raise ValueError(f"Từ chối truy cập tệp cấu hình nhạy cảm: '{p.name}'.")
    ext = p.suffix.lower()
    if ext not in allowed_extensions:
        raise ValueError(
            f"Định dạng '{ext or '(không có đuôi)'}' không được hỗ trợ. Chỉ chấp nhận: {', '.join(sorted(allowed_extensions))}."
        )
    win_root = os.environ.get("SystemRoot") or r"C:\Windows"
    try:
        win_resolved = Path(win_root).resolve()
        if p == win_resolved or win_resolved in p.parents:
            raise ValueError("Từ chối đọc tệp nằm trong thư mục hệ điều hành Windows.")
    except ValueError:
        raise
    except Exception:
        pass
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p.name}")
    return p


def _get_sheet_columns(cfg: AppConfig, target_filename: str, target_sheet: str) -> List[str]:
    if is_protected_system_sheet(cfg, target_sheet):
        raise ValueError(
            f"Không được phép trích xuất hoặc ghi dữ liệu gói thầu vào sheet cấu hình hệ thống '{target_sheet}'."
        )
    targets = list_excel_targets(cfg)
    file_entry = next((t for t in targets if t["file"] == target_filename), None)
    if not file_entry:
        raise ValueError(f"Không tìm thấy file Excel '{target_filename}' trong DATA_FOLDER.")
    sheet_entry = next((s for s in file_entry["sheets"] if s["name"] == target_sheet), None)
    if not sheet_entry:
        raise ValueError(f"Không tìm thấy sheet '{target_sheet}' trong '{target_filename}'.")
    cols = [c for c in sheet_entry["columns"] if c]
    if not cols:
        raise ValueError(f"Sheet '{target_sheet}' chưa có dòng tiêu đề cột.")
    return cols


def _postprocess_fields(
    raw_fields: Dict[str, Any],
    raw_conf: Dict[str, Any],
    sheet_columns: List[str],
) -> Tuple[Dict[str, Any], Dict[str, str], List[str]]:
    """
    Đối chiếu tên cột chính xác trong sheet, ép kiểu số cho cột giá (tránh lỗi |float),
    chuẩn hóa ngày dd/MM/yyyy, SĐT/CCCD/MST và tự gợi ý cột '... chữ' nếu thiếu.
    """
    col_exact = {c: c for c in sheet_columns}
    col_lower = {c.lower(): c for c in sheet_columns}

    cleaned_fields: Dict[str, Any] = {}
    cleaned_conf: Dict[str, str] = {}
    extra_notes: List[str] = []

    for k, v in (raw_fields or {}).items():
        if v is None:
            continue
        k_str = str(k).strip()
        target_col = col_exact.get(k_str) or col_lower.get(k_str.lower())
        if not target_col or target_col == "TT":
            continue

        if isinstance(v, str) and not v.strip():
            continue

        ctype = _classify_column(target_col)
        if isinstance(v, bool):
            extra_notes.append(
                f"Cột '{target_col}': Đã loại bỏ giá trị boolean ({v}) không hợp lệ từ phản hồi AI."
            )
            continue

        if isinstance(v, float):
            if math.isnan(v) or math.isinf(v):
                extra_notes.append(f"Cột '{target_col}': Đã loại bỏ giá trị số NaN/Inf không hợp lệ.")
                continue
            if v.is_integer():
                v = int(v)

        val: Any = clean_text_whitespace(v) if isinstance(v, str) else v
        amb_msg: Optional[str] = None

        if ctype == "price":
            new_v, _, amb_msg = _clean_price_value(val)
            if isinstance(new_v, float) and not math.isnan(new_v) and not math.isinf(new_v) and new_v.is_integer():
                new_v = int(new_v)
            val = new_v
        elif ctype == "date":
            new_v, _, amb_msg = _clean_date_value(val)
            val = new_v
        elif ctype == "phone":
            new_v, _, amb_msg = _clean_phone_value(val)
            val = new_v
        elif ctype == "cccd":
            new_v, _, amb_msg = _clean_cccd_value(val)
            val = new_v
        elif ctype == "mst":
            new_v, _, amb_msg = _clean_mst_value(val)
            val = new_v

        if amb_msg:
            extra_notes.append(f"Cột '{target_col}': {amb_msg}")

        cleaned_fields[target_col] = val
        conf_val = str((raw_conf or {}).get(k_str) or (raw_conf or {}).get(target_col) or "medium").lower()
        if conf_val not in ("high", "medium", "low"):
            conf_val = "medium"
        if amb_msg:
            conf_val = "low"
        cleaned_conf[target_col] = conf_val

    # Tự điền gợi ý cột '<Tên cột giá> chữ' nếu cột giá đã có số nguyên dương mà cột chữ chưa có
    for col in sheet_columns:
        if col.lower().endswith(" chữ"):
            base_col_cand = col[:-4].strip()
            matched_base = col_exact.get(base_col_cand) or col_lower.get(base_col_cand.lower())
            if (
                matched_base
                and matched_base in cleaned_fields
                and col not in cleaned_fields
                and isinstance(cleaned_fields[matched_base], (int, float))
                and cleaned_fields[matched_base] > 0
            ):
                words = number_to_vietnamese_words(cleaned_fields[matched_base])
                if words and words != "Không":
                    cleaned_fields[col] = f"{words} đồng"
                    cleaned_conf[col] = "medium"
                    extra_notes.append(
                        f"Đã tự động đọc số thành chữ cho cột '{col}' từ '{matched_base}'."
                    )

    return cleaned_fields, cleaned_conf, extra_notes


def extract_document_to_row(
    cfg: AppConfig,
    file_path: Path | str,
    target_filename: str,
    target_sheet: str,
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    extract_mode: str = "auto",
    max_file_mb: int = 15,
    max_pdf_pages: int = 20,
) -> Dict[str, Any]:
    """
    Đọc tài liệu PDF / Ảnh và map sang các cột thực tế của (target_filename, target_sheet).
    extract_mode:
      - 'auto': Gemini dùng Vision trực tiếp; các provider khác tự trích xuất text/WinRT OCR trước.
      - 'vision': Đính kèm trực tiếp file PDF/Ảnh gửi cho model đa phương thức.
      - 'ocr_text': Luôn trích xuất văn bản offline (pypdf / WinRT OCR) trước rồi gửi text cho AI.
    """
    p = validate_safe_user_file_path(file_path, SUPPORTED_DOC_EXTENSIONS)
    ext = p.suffix.lower()

    validate_ai_file_limits(p, max_file_mb=max_file_mb, max_pdf_pages=max_pdf_pages)
    sheet_columns = _get_sheet_columns(cfg, target_filename, target_sheet)
    norm_provider, _, _ = normalize_provider_config(provider, base_url, model)

    mode = (extract_mode or "auto").strip().lower()
    if mode not in ("auto", "vision", "ocr_text"):
        raise ValueError("Chế độ trích xuất (extract_mode) phải là 'auto', 'vision' hoặc 'ocr_text'.")

    # Quyết định phương thức đọc tài liệu
    use_vision = False
    if mode == "vision":
        if ext == ".pdf" and norm_provider != "gemini":
            raise ValueError(
                f"Đọc trực tiếp file PDF bằng Vision chỉ hỗ trợ trên Google Gemini; với '{norm_provider}', hãy chọn 'Tự động' hoặc 'OCR Offline → Text'."
            )
        if ext != ".pdf" and norm_provider in ("deepseek", "groq"):
            raise ValueError(
                f"Provider '{norm_provider}' không nhận file ảnh trực tiếp; hãy chọn 'Tự động' hoặc 'OCR Offline → Text'."
            )
        use_vision = True
    elif mode == "auto":
        if norm_provider == "gemini":
            use_vision = True
        elif ext != ".pdf" and norm_provider == "openai_compatible":
            use_vision = True
        else:
            use_vision = False

    warnings: List[str] = []
    ocr_preview = ""
    attachments: List[AiAttachment] = []

    if use_vision:
        mime = _MIME_MAP.get(ext) or mimetypes.guess_type(p.name)[0] or "application/octet-stream"
        attachments.append(
            AiAttachment(
                mime_type=mime,
                data_bytes=p.read_bytes(),
                filename=p.name,
            )
        )
        method_used = f"ai_vision ({norm_provider})"
    else:
        ocr_info = extract_text_offline(p, max_pdf_pages=max_pdf_pages)
        method_used = str(ocr_info["method"])
        warnings.extend(ocr_info.get("warnings") or [])
        ocr_preview = str(ocr_info.get("text") or "").strip()
        if not ocr_preview:
            raise ValueError(
                "Không trích xuất được chữ nào từ tài liệu ở chế độ Offline OCR. "
                "Nếu đây là file PDF scan phức tạp, hãy thử chuyển sang Google Gemini (chế độ AI Vision trực tiếp)."
            )

    # Mô tả gợi ý kiểu dữ liệu từng cột cho LLM
    col_specs: List[str] = []
    for col in sheet_columns:
        if col == "TT":
            continue
        ct = _classify_column(col)
        if ct == "price":
            hint = "số nguyên VNĐ không dấu chấm/phẩy, không chữ 'đ' (VD: 950000000)"
        elif ct == "date":
            hint = "chuỗi ngày dd/MM/yyyy đủ 2 chữ số ngày & tháng (VD: 15/03/2026)"
        elif ct == "mst":
            hint = "mã số thuế 10 hoặc 10-3 chữ số giữ số 0 đầu"
        elif ct == "phone":
            hint = "số điện thoại giữ số 0 đầu, không dấu chấm"
        elif ct == "cccd":
            hint = "số CCCD 12 chữ số giữ số 0 đầu"
        else:
            hint = "chuỗi văn bản chính xác theo tài liệu"
        col_specs.append(f"- {col}: {hint}")

    system_prompt = (
        "Bạn là chuyên gia trích xuất dữ liệu hồ sơ đấu thầu & mua sắm công Việt Nam cho phần mềm KisorDoc. "
        "Chỉ trích xuất thông tin CÓ THẬT trong tài liệu, tuyệt đối không bịa số liệu. "
        "Trả về DUY NHẤT một đối tượng JSON hợp lệ, không kèm giải thích ngoài JSON."
    )

    max_ocr_chars = 45000
    if not use_vision and len(ocr_preview) > max_ocr_chars:
        warnings.append(
            f"Văn bản OCR dài {len(ocr_preview):,} ký tự đã được cắt ở {max_ocr_chars:,} ký tự đầu; "
            "thông tin nằm ở các trang cuối có thể bị lược bớt."
        )

    doc_section = (
        f"\n\n=== NỘI DUNG VĂN BẢN TRÍCH XUẤT ({method_used}) ===\n{ocr_preview[:max_ocr_chars]}\n=== HẾT VĂN BẢN ==="
        if not use_vision
        else "\n\n(Hãy đọc kỹ toàn bộ các trang và bảng biểu trong tệp đính kèm.)"
    )

    user_prompt = f"""Hãy phân tích tài liệu '{p.name}' và ánh xạ dữ liệu vào đúng tên các cột của sheet Excel '{target_sheet}' dưới đây.

DANH SÁCH CỘT HỢP LỆ CỦA SHEET '{target_sheet}':
{chr(10).join(col_specs)}

QUY TẮC BẮT BUỘC:
1. Chỉ đưa vào "fields" những cột có thông tin xuất hiện trong tài liệu; bỏ qua các cột không có thông tin.
2. Tên khóa trong "fields" và "confidence" PHẢI khớp chính xác từng chữ với danh sách cột ở trên.
3. Các cột giá/tiền PHẢI để dạng số nguyên thuần (VD: 950000000), KHÔNG dùng chuỗi "950.000.000".
4. Các cột ngày PHẢI để định dạng "dd/MM/yyyy" (VD: "15/03/2026").
5. Nếu tài liệu có nhiều gói thầu/nhiều mục, hãy trích xuất gói thầu chính (hoặc gói đầu tiên) và ghi rõ các gói còn lại trong "notes".

ĐỊNH DẠNG JSON TRẢ VỀ:
{{
  "doc_type": "Quyết định phê duyệt KHLCNT | Báo giá | TBMT | Quyết định KQLCNT | Hợp đồng | Khác",
  "summary": "Tóm tắt ngắn gọn 1 câu về văn bản",
  "fields": {{
    "Tên cột": "Giá trị"
  }},
  "confidence": {{
    "Tên cột": "high | medium | low"
  }},
  "notes": [
    "Ghi chú ngắn gọn nếu có chỗ mờ, thiếu hoặc có nhiều gói thầu"
  ]
}}{doc_section}"""

    ai_res = call_ai(
        provider=provider,
        api_key=api_key,
        base_url=base_url,
        model=model,
        prompt=user_prompt,
        system_prompt=system_prompt,
        attachments=attachments,
        json_mode=True,
        max_tokens=4096,
        temperature=0.0,
        timeout_sec=75.0,
    )

    parsed = _extract_json_object(ai_res.text)
    raw_fields = parsed.get("fields") if isinstance(parsed.get("fields"), dict) else {}
    raw_conf = parsed.get("confidence") if isinstance(parsed.get("confidence"), dict) else {}
    raw_notes = parsed.get("notes") if isinstance(parsed.get("notes"), list) else []

    cleaned_fields, cleaned_conf, extra_notes = _postprocess_fields(
        raw_fields=raw_fields,
        raw_conf=raw_conf,
        sheet_columns=sheet_columns,
    )

    all_notes = [str(n).strip() for n in raw_notes if str(n).strip()] + extra_notes

    return {
        "ok": True,
        "source_file": p.name,
        "target_file": target_filename,
        "target_sheet": target_sheet,
        "sheet_columns": sheet_columns,
        "method_used": method_used,
        "doc_type": str(parsed.get("doc_type") or "Tài liệu đấu thầu").strip(),
        "summary": str(parsed.get("summary") or "").strip(),
        "fields": cleaned_fields,
        "confidence": cleaned_conf,
        "notes": all_notes,
        "warnings": warnings,
        "ocr_preview": ocr_preview[:1500] if ocr_preview else "",
        "usage": ai_res.to_dict(),
    }


# ──────────────────────────────────────────────────────────────────────────────
# Rà soát logic dữ liệu gói thầu (Quy tắc tất định + AI)
# ──────────────────────────────────────────────────────────────────────────────

def _normalize_vn_money_words(s: str) -> str:
    t = (s or "").strip().lower()
    t = re.sub(r"[.,;/!()\"']+", " ", t)
    for suffix in ("đồng chẵn", "đồng", "vnđ", "vnd", "chẵn"):
        if t.endswith(suffix):
            t = t[: -len(suffix)].strip()
    # Đồng nhất phương ngữ Bắc/Nam & chính tả y/i thường gặp trong đọc số tiền
    replacements = [
        ("tỉ", "tỷ"),
        ("ngàn", "nghìn"),
        ("lăm", "năm"),
        ("mốt", "một"),
        ("tư", "bốn"),
        ("linh", "lẻ"),
    ]
    for a, b in replacements:
        t = re.sub(rf"\b{a}\b", b, t)
    t = re.sub(r"\s+", " ", t).strip()
    for suffix in ("đồng chẵn", "đồng", "chẵn"):
        if t.endswith(suffix):
            t = t[: -len(suffix)].strip()
    return t


def _to_date_for_audit(val: Any) -> Optional[date]:
    import pandas as pd

    if val is None or (not isinstance(val, (str, bytes)) and pd.isna(val)):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    s = str(val).strip()
    if not s or not any(c.isdigit() for c in s):
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S"):
        try:
            return datetime.strptime(s[:19], fmt).date()
        except ValueError:
            continue
    return None


def _to_number_for_audit(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        import math

        return None if math.isnan(val) else float(val)
    cleaned, _, amb = _clean_price_value(val)
    if amb is None and isinstance(cleaned, (int, float)):
        return float(cleaned)
    return None


def _inspect_raw_excel_row(
    cfg: AppConfig,
    sheet_name: str,
    left_key: str,
    pkg_id_val: str,
    right_key: str = "",
    right_val: str = "",
) -> Dict[str, Any]:
    """Đọc kiểu dữ liệu gốc trong file .xlsx (để bắt chính xác ô giá bị lưu dạng str)."""
    if not cfg.data_path.is_dir():
        return {}
    clean_sheet = sheet_name.strip()
    exc_prefix = cfg.ExceptionSheet or "S."
    candidates = [
        p
        for p in cfg.data_path.glob("*.xlsx")
        if not p.name.startswith("~$")
        and not p.name.startswith(exc_prefix)
        and not p.name.lower().endswith(".prev.xlsx")
    ]
    # Ưu tiên file dữ liệu chính (không mang hậu tố copy/backup/bak/old) và có thời gian cập nhật mới hơn
    candidates.sort(
        key=lambda p: (
            1 if _BACKUP_FILENAME_HINT_RE.search(p.stem) else 0,
            -(p.stat().st_mtime if p.exists() else 0.0),
            p.name.lower(),
        )
    )
    for xlsx_file in candidates:
        try:
            wb = openpyxl.load_workbook(xlsx_file, read_only=True, data_only=True)
        except Exception:
            continue
        try:
            matched_sheet = next((s for s in wb.sheetnames if s.strip() == clean_sheet), None)
            if not matched_sheet:
                continue
            ws = wb[matched_sheet]
            rows_iter = ws.iter_rows(values_only=True)
            header_row = next(rows_iter, None)
            if not header_row:
                continue
            headers = [str(c).strip() if c is not None else "" for c in header_row]
            if left_key not in headers:
                continue
            key_idx = headers.index(left_key)
            right_idx = headers.index(right_key) if (right_key and right_key in headers) else -1
            for row in rows_iter:
                if key_idx < len(row) and row[key_idx] is not None and str(row[key_idx]).strip() == pkg_id_val:
                    if right_idx >= 0 and right_val:
                        rv = str(row[right_idx]).strip() if right_idx < len(row) and row[right_idx] is not None else ""
                        if rv != right_val:
                            continue
                    return {headers[i]: row[i] for i in range(min(len(headers), len(row))) if headers[i]}
        except Exception:
            continue
        finally:
            try:
                wb.close()
            except Exception:
                pass
    return {}


def run_deterministic_package_audit(row_data: Dict[str, Any], raw_excel_row: Dict[str, Any]) -> List[Dict[str, str]]:
    """Lớp 1: Kiểm tra tất định 100% chính xác (ô giá dạng chuỗi, lệch tiền số vs tiền chữ, ngược mốc ngày, giá trúng > giá gói)."""
    issues: List[Dict[str, str]] = []
    source_for_types = raw_excel_row or row_data

    # 1. Ô giá lưu dưới dạng chuỗi ký tự (gây lỗi |float khi trộn mẫu Word)
    for col, raw_v in source_for_types.items():
        if raw_v is None or _classify_column(col) != "price":
            continue
        if isinstance(raw_v, str) and any(ch.isdigit() for ch in raw_v) and not raw_v.lstrip().startswith("="):
            coerced, _, amb = _clean_price_value(raw_v)
            suggestion = (
                f"Đổi sang số nguyên {coerced} (có thể dùng công cụ Làm sạch Excel)."
                if amb is None and isinstance(coerced, (int, float))
                else "Kiểm tra và nhập lại bằng số thực trong Excel."
            )
            issues.append(
                {
                    "severity": "error",
                    "field": col,
                    "message": f"Cột giá '{col}' đang lưu dưới dạng chuỗi văn bản ('{raw_v}'), sẽ gây lỗi bộ lọc |float khi xuất Word.",
                    "suggestion": suggestion,
                    "source": "rule",
                }
            )

    # 2. Đối chiếu số tiền vs số tiền bằng chữ ('<Cột>' vs '<Cột> chữ')
    col_map_lower = {k.lower(): k for k in row_data}
    for col, val in row_data.items():
        if not col.lower().endswith(" chữ"):
            continue
        words_actual = str(val or "").strip()
        if not words_actual:
            continue
        base_cand = col[:-4].strip().lower()
        base_col = col_map_lower.get(base_cand)
        if not base_col:
            continue
        num_val = _to_number_for_audit(row_data.get(base_col))
        if num_val is None or num_val <= 0:
            continue
        expected_words = number_to_vietnamese_words(int(round(num_val)))
        if _normalize_vn_money_words(words_actual) != _normalize_vn_money_words(expected_words):
            issues.append(
                {
                    "severity": "error",
                    "field": col,
                    "message": (
                        f"Số tiền bằng chữ ('{words_actual}') không khớp với số tiền ở '{base_col}' "
                        f"({int(round(num_val)):,} → đọc chuẩn: '{expected_words} đồng')."
                    ),
                    "suggestion": f"{expected_words} đồng",
                    "source": "rule",
                }
            )

    # 3. Kiểm tra Giá trúng thầu > Giá gói thầu
    gia_goi = _to_number_for_audit(row_data.get("Giá gói thầu"))
    gia_trung = _to_number_for_audit(row_data.get("Giá trúng thầu"))
    if gia_goi and gia_trung and gia_goi > 0 and gia_trung > gia_goi:
        issues.append(
            {
                "severity": "error",
                "field": "Giá trúng thầu",
                "message": (
                    f"Giá trúng thầu ({int(gia_trung):,}) đang lớn hơn Giá gói thầu được duyệt ({int(gia_goi):,})."
                ),
                "suggestion": "Kiểm tra lại Giá trúng thầu hoặc dự toán gói thầu cập nhật.",
                "source": "rule",
            }
        )

    # 4. Kiểm tra trình tự thời gian giữa các mốc đấu thầu
    for earlier_col, later_col in _CHRONOLOGY_PAIRS:
        c1 = col_map_lower.get(earlier_col.lower())
        c2 = col_map_lower.get(later_col.lower())
        if not c1 or not c2:
            continue
        d1 = _to_date_for_audit(row_data.get(c1))
        d2 = _to_date_for_audit(row_data.get(c2))
        if d1 and d2 and d1 > d2:
            issues.append(
                {
                    "severity": "error",
                    "field": f"{c1} → {c2}",
                    "message": (
                        f"Trình tự ngày bất hợp lý: '{c1}' ({d1.strftime('%d/%m/%Y')}) diễn ra SAU '{c2}' ({d2.strftime('%d/%m/%Y')})."
                    ),
                    "suggestion": f"Kiểm tra lại ngày của '{c1}' và '{c2}'.",
                    "source": "rule",
                }
            )

    return issues


def _split_row_for_audit(row_obj: Dict[str, Any]) -> tuple[Dict[str, Any], List[str]]:
    """Tách các cột đã có dữ liệu vs cột đang để trống (xử lý cả pandas NaN và NaT)."""
    import pandas as pd

    non_empty: Dict[str, Any] = {}
    empty_cols: List[str] = []
    for k, v in row_obj.items():
        is_na = v is None or (not isinstance(v, (str, bytes)) and bool(pd.isna(v)))
        if is_na or str(v).strip() in ("", "None", "nan", "NaT"):
            empty_cols.append(k)
        else:
            if isinstance(v, (datetime, date)):
                non_empty[k] = v.strftime("%d/%m/%Y")
            elif isinstance(v, float) and v.is_integer():
                non_empty[k] = int(v)
            else:
                non_empty[k] = v
    return non_empty, empty_cols


def audit_package_row(
    cfg: AppConfig,
    option: str,
    package_label: str,
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    include_ai: bool = True,
    repeat_member: str = "",
    repeat_members: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Rà soát dữ liệu gói thầu đang chọn trong tab Tạo hồ sơ (hỗ trợ đầy đủ quy trình thường và quy trình Repeat):
    - Chạy kiểm tra tất định (Lớp 1) trên từng dòng thành viên được chọn (hoặc toàn bộ thành viên nếu chưa chọn).
    - Gọi AI kiểm tra logic nghiệp vụ đấu thầu (Lớp 2) nếu include_ai=True.
    """
    if not option or not package_label:
        raise ValueError("Vui lòng chọn Quy trình và Gói dữ liệu cần rà soát.")

    from .utils import _parse_repeat_sheet_config, _str

    requested_members: List[str] = []
    for m in repeat_members or []:
        mc = str(m or "").strip()
        if mc and mc not in requested_members:
            requested_members.append(mc)
    single_mc = str(repeat_member or "").strip()
    if single_mc and single_mc not in requested_members:
        requested_members.append(single_mc)

    audit_warnings: List[str] = []
    ds = DataSet(cfg)
    try:
        svc = KisorService(cfg, ds)
        opt_cfg = svc.get_option_config(option)
        sheet = opt_cfg.get("sheet", cfg.DataSheet)
        key_id = opt_cfg.get("key_id", cfg.DefaultKeyId)
        left_key, parsed_right_key = _parse_repeat_key_id(key_id)
        has_composite_key = "|" in (key_id or "")
        right_key = parsed_right_key if has_composite_key else ""
        left_sheet, right_sheet, join_key = _parse_repeat_sheet_config(opt_cfg)
        right_join_col = (
            join_key.split("=", 1)[1].strip()
            if (join_key and "=" in join_key)
            else (join_key or left_key)
        )
        raw_show = opt_cfg.get("show") or ""
        show_fmt = raw_show.split("|")[0].strip()
        member_show_fmt = raw_show.split("|", 1)[1].strip() if "|" in raw_show else ""
        is_repeat = bool(
            right_sheet
            or has_composite_key
            or "|" in raw_show
            or (opt_cfg.get("type") or "").strip().lower() == "repeat"
        )

        rows = ds.query(resolve_sheet_query(sheet))
        matching_rows: List[Dict[str, Any]] = []
        for r in rows:
            lbl = safe_format(show_fmt, r) if show_fmt else ""
            raw_id = str(r.get(left_key, "")).strip()
            if package_label in (lbl, raw_id):
                matching_rows.append(r)

        if not matching_rows:
            raise ValueError(f"Không tìm thấy gói '{package_label}' trong sheet '{sheet}'.")

        def _member_label(row_dict: Dict[str, Any], idx_fallback: int) -> str:
            if member_show_fmt:
                formatted = safe_format(member_show_fmt, {k: _str(v) for k, v in row_dict.items()}).strip()
                if formatted:
                    return formatted
            if right_key:
                rv = _str(row_dict.get(right_key)).strip()
                if rv:
                    return rv
            if not is_repeat:
                return ""
            return f"Dòng #{idx_fallback}"

        def _matches_target(row_dict: Dict[str, Any], lbl: str, target: str) -> bool:
            if lbl and lbl == target:
                return True
            if right_key and _str(row_dict.get(right_key)).strip() == target:
                return True
            return False

        labeled_rows: List[tuple[str, Dict[str, Any]]] = [
            (_member_label(r, idx), r) for idx, r in enumerate(matching_rows, 1)
        ]

        selected_pairs: List[tuple[str, Dict[str, Any]]] = []
        if is_repeat and len(labeled_rows) > 1:
            if requested_members:
                unmatched_targets: List[str] = []
                used_indices: set[int] = set()
                for target in requested_members:
                    found_any = False
                    for r_i, (m_lbl, r_obj) in enumerate(labeled_rows):
                        if _matches_target(r_obj, m_lbl, target):
                            found_any = True
                            if r_i not in used_indices:
                                used_indices.add(r_i)
                                selected_pairs.append((m_lbl or target, r_obj))
                    if not found_any:
                        unmatched_targets.append(target)
                if unmatched_targets:
                    audit_warnings.append(
                        f"Không tìm thấy thành viên Repeat: {', '.join(unmatched_targets)} trong gói '{package_label}'."
                    )
                if not selected_pairs:
                    selected_pairs = list(labeled_rows)
                    audit_warnings.append(
                        f"Đang rà soát toàn bộ {len(labeled_rows)} thành viên của gói '{package_label}'."
                    )
            else:
                selected_pairs = list(labeled_rows)
        elif requested_members and is_repeat and len(labeled_rows) == 1:
            m_lbl0, r0 = labeled_rows[0]
            if not any(_matches_target(r0, m_lbl0, t) for t in requested_members):
                audit_warnings.append(
                    f"Không tìm thấy thành viên '{', '.join(requested_members)}'; đang rà soát dòng duy nhất của gói '{package_label}'."
                )
            selected_pairs = labeled_rows
        else:
            selected_pairs = [labeled_rows[0]]

        pkg_id_val = str(selected_pairs[0][1].get(left_key, "")).strip()
    finally:
        ds.close()

    multi_member = len(selected_pairs) > 1
    audited_members = [lbl for lbl, _ in selected_pairs if lbl]

    primary_sheet_name = (left_sheet or sheet.split("|")[0]).strip()
    base_raw_excel = _inspect_raw_excel_row(
        cfg,
        primary_sheet_name,
        left_key,
        pkg_id_val,
        right_key="" if right_sheet else (right_key or ""),
        right_val="" if right_sheet else (str(selected_pairs[0][1].get(right_key, "")).strip() if right_key else ""),
    )

    issues: List[Dict[str, str]] = []
    seen_issue_sigs: set[tuple[str, str, str]] = set()
    per_member_non_empty: List[tuple[str, Dict[str, Any]]] = []
    first_non_empty: Dict[str, Any] = {}
    first_empty_cols: List[str] = []

    for idx, (m_lbl, r_obj) in enumerate(selected_pairs):
        cur_non_empty, cur_empty = _split_row_for_audit(r_obj)
        if idx == 0:
            first_non_empty = cur_non_empty
            first_empty_cols = cur_empty
        per_member_non_empty.append((m_lbl, cur_non_empty))

        merged_raw = dict(base_raw_excel)
        r_val = str(r_obj.get(right_key, "")).strip() if right_key else ""
        if right_sheet and right_join_col:
            member_raw = _inspect_raw_excel_row(
                cfg,
                right_sheet,
                right_join_col,
                pkg_id_val,
                right_key=right_key or "",
                right_val=r_val,
            )
            merged_raw.update(member_raw)
        elif not right_sheet and right_key and r_val:
            merged_raw = _inspect_raw_excel_row(
                cfg,
                primary_sheet_name,
                left_key,
                pkg_id_val,
                right_key=right_key,
                right_val=r_val,
            )

        row_issues = run_deterministic_package_audit(cur_non_empty, merged_raw)
        for it in row_issues:
            # Nếu lỗi thuộc cột chung của gói (giống hệt ở mọi thành viên), chỉ báo 1 lần không lặp N lần
            is_shared_col = it["field"] in base_raw_excel
            sig = (
                it["severity"],
                it["field"] if is_shared_col else f"{m_lbl}:{it['field']}",
                it["message"],
            )
            if sig in seen_issue_sigs:
                continue
            seen_issue_sigs.add(sig)
            tagged_field = (
                f"[{m_lbl}] {it['field']}"
                if (multi_member and m_lbl and not is_shared_col)
                else it["field"]
            )
            issues.append({**it, "field": tagged_field})

    for w_msg in audit_warnings:
        issues.append(
            {
                "severity": "info",
                "field": right_key or left_key,
                "message": w_msg,
                "suggestion": "Kiểm tra danh sách thành viên được tích chọn ở quy trình lặp (Repeat).",
                "source": "rule",
            }
        )

    non_empty = first_non_empty
    empty_cols = first_empty_cols

    usage_dict: Optional[Dict[str, Any]] = None
    ai_summary = ""
    max_empty_cols_prompt = 120
    empty_cols_truncated = len(empty_cols) > max_empty_cols_prompt
    if include_ai and empty_cols_truncated:
        audit_warnings.append(
            f"Sheet có {len(empty_cols)} cột trống; chỉ gửi {max_empty_cols_prompt} cột trống đầu tiên sang AI rà soát."
        )

    if include_ai:
        system_prompt = (
            "Bạn là chuyên gia thẩm định hồ sơ đấu thầu & mua sắm công Việt Nam. "
            "Hãy rà soát dòng dữ liệu gói thầu để tìm các điểm bất thường về logic, thiếu trường quan trọng "
            "theo hình thức LCNT, hoặc mâu thuẫn nội dung. Không báo lại các cột để trống bình thường của các bước chưa diễn ra "
            "(ví dụ gói mới ở bước lập KHLCNT/HSMT thì chưa có nhà thầu trúng thầu hay nghiệm thu là bình thường). "
            "Trả về DUY NHẤT một đối tượng JSON hợp lệ."
        )
        already_flagged = [f"- {it['field']}: {it['message']}" for it in issues]
        empty_cols_display = ", ".join(empty_cols[:max_empty_cols_prompt]) + (
            f" ... (+{len(empty_cols) - max_empty_cols_prompt} cột trống khác)"
            if empty_cols_truncated
            else ""
        )

        repeat_block = ""
        if multi_member:
            common_keys = {
                k
                for k, v in first_non_empty.items()
                if all(m_data.get(k) == v for _, m_data in per_member_non_empty[1:])
            }
            shared_payload = {k: v for k, v in first_non_empty.items() if k in common_keys}
            member_diffs = [
                {
                    "_thanh_vien": m_lbl or f"#{idx + 1}",
                    **{k: v for k, v in m_data.items() if k not in common_keys},
                }
                for idx, (m_lbl, m_data) in enumerate(per_member_non_empty[:30])
            ]
            data_section = (
                f"THÔNG TIN CHUNG CỦA GÓI ({len(shared_payload)} cột):\n"
                f"{json.dumps(shared_payload, ensure_ascii=False, indent=2)}\n\n"
                f"DANH SÁCH THÀNH VIÊN REPEAT ĐANG RÀ SOÁT ({len(per_member_non_empty)} thành viên):\n"
                f"{json.dumps(member_diffs, ensure_ascii=False, indent=2)}"
            )
            repeat_block = "\n4. Kiểm tra thông tin từng thành viên Repeat (họ tên, chức vụ, phân công, chứng chỉ hành nghề đấu thầu nếu có)."
        else:
            member_note = f" — Thành viên: '{audited_members[0]}'" if audited_members else ""
            data_section = (
                f"DỮ LIỆU ĐÃ NHẬP{member_note} ({len(non_empty)} cột):\n"
                f"{json.dumps(non_empty, ensure_ascii=False, indent=2)}"
            )

        user_prompt = f"""Rà soát dòng dữ liệu gói thầu '{package_label}' (Sheet: '{sheet}'):

{data_section}

CÁC CỘT ĐANG ĐỂ TRỐNG ({len(empty_cols)} cột):
{empty_cols_display}

CÁC LỖI ĐÃ ĐƯỢC HỆ THỐNG QUY TẮC BẮT TRƯỚC (KHÔNG LẶP LẠI):
{chr(10).join(already_flagged) if already_flagged else "(Chưa có)"}

Hãy kiểm tra thêm:
1. Sự nhất quán giữa Hình thức LCNT / GoiThau_HTDT / Phương thức đấu thầu (VD: Chào giá trực tuyến rút gọn / Chỉ định thầu rút gọn thường không có phương thức 1 giai đoạn 2 túi hồ sơ; Đấu thầu rộng rãi cần có số TBMT IB... khi đã tới bước mời thầu).
2. Sự nhất quán giữa Thời gian thực hiện gói thầu và Thời gian thực hiện HĐ, hoặc thông tin nhà thầu / mã số thuế / số hiệu văn bản.
3. Lỗi chính tả nghiêm trọng hoặc đơn vị tiền tệ/thời gian ghi bất thường.{repeat_block}

ĐỊNH DẠNG JSON TRẢ VỀ:
{{
  "summary": "Nhận xét tổng quan 1 câu về độ sẵn sàng của dữ liệu gói thầu",
  "issues": [
    {{
      "severity": "error | warning | info",
      "field": "Tên cột liên quan",
      "message": "Mô tả ngắn gọn, rõ ràng vấn đề phát hiện",
      "suggestion": "Gợi ý cách kiểm tra hoặc sửa"
    }}
  ]
}}"""

        ai_res = call_ai(
            provider=provider,
            api_key=api_key,
            base_url=base_url,
            model=model,
            prompt=user_prompt,
            system_prompt=system_prompt,
            json_mode=True,
            max_tokens=2048,
            temperature=0.0,
            timeout_sec=45.0,
        )
        usage_dict = ai_res.to_dict()
        parsed = _extract_json_object(ai_res.text)
        ai_summary = str(parsed.get("summary") or "").strip()
        for raw_it in parsed.get("issues") or []:
            if not isinstance(raw_it, dict):
                continue
            msg = str(raw_it.get("message") or "").strip()
            if not msg:
                continue
            sev = str(raw_it.get("severity") or "warning").lower()
            if sev not in ("error", "warning", "info"):
                sev = "warning"
            issues.append(
                {
                    "severity": sev,
                    "field": str(raw_it.get("field") or "Tổng quan").strip(),
                    "message": msg,
                    "suggestion": str(raw_it.get("suggestion") or "").strip(),
                    "source": "ai",
                }
            )

    if not ai_summary:
        ai_summary = (
            "Không phát hiện bất thường logic nào."
            if not issues
            else f"Phát hiện {len(issues)} điểm cần lưu ý trước khi xuất hồ sơ."
        )

    return {
        "ok": True,
        "option": option,
        "package_label": package_label,
        "package_id": pkg_id_val,
        "sheet": sheet,
        "audited_members": audited_members,
        "audited_rows_count": len(selected_pairs),
        "filled_columns_count": len(non_empty),
        "empty_columns_count": len(empty_cols),
        "empty_columns_truncated": empty_cols_truncated,
        "warnings": audit_warnings,
        "summary": ai_summary,
        "issues": issues,
        "usage": usage_dict,
    }
