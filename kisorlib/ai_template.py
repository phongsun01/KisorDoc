"""
kisorlib/ai_template.py
───────────────────────
Đợt 3.1 — Trợ lý sửa lỗi & tạo Template Word (.docx / docxtpl / Jinja2) cho KisorDoc:
1. diagnose_template_error(...):
   - Đọc các đoạn văn/bảng có chứa '{{', '}}', '{%', '%}', '<<', '>>' trong file .docx.
   - Chạy kiểm tra cú pháp docxtpl + bộ lọc Jinja2 của KisorDoc.
   - Mặc định chế độ schema_only=True: CHỈ gửi danh sách tên biến hợp lệ (Config + Tables)
     và cấu trúc đoạn lỗi, KHÔNG gửi dữ liệu thật của gói thầu lên Cloud AI.
   - Trả về lời giải thích nguyên nhân & danh sách bản vá { patch_id, old_text, new_text, reason, occurrences }.
2. apply_template_patches(...):
   - Kiểm tra khóa expected_sha256 (chống lệch file sau bước xem trước).
   - Chụp bản sao lưu Checkpoint trước khi ghi.
   - Vá trực tiếp trên WordprocessingML (<w:r>/<w:t>) giữ nguyên 100% định dạng font/bảng/style,
     xử lý được cả biến bị Word cắt vụn qua nhiều run XML.
   - Chạy dry-run docxtpl xác nhận hết lỗi cú pháp Jinja2.
3. convert_docx_to_template_preview(...) & convert_docx_to_template_save(...):
   - Đọc 1 file .docx mẫu có dữ liệu cứng -> AI đối chiếu với bộ biến Config/Excel của KisorDoc
     và đề xuất bảng thay thế sang {{Biến_KisorDoc}} (kèm bộ lọc |date, |date_long, |number...).
   - Người dùng tick chọn các mục đồng ý rồi lưu thành file MỚI '<TenFile>-Template.docx'
     (tuyệt đối không ghi đè file gốc).
"""

from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
import uuid
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import jinja2
from docxtpl import DocxTemplate
from lxml import etree

from .ai_client import call_ai, validate_ai_file_limits
from .ai_extract import _extract_json_object, validate_safe_user_file_path
from .checkpoint import (
    _check_writable,
    _sha256_file,
    create_checkpoint,
    delete_checkpoint,
    record_post_write,
)
from .config import AppConfig
from .dataset import DataSet
from .engine import _find_template_file
from .generator import _make_jinja_env
from .service import KisorService
from .text_migrator import (
    NAMESPACES,
    _TARGET_XML_PATTERNS,
    _apply_replacement,
    _forbidden_spans,
    _is_inside_mc_fallback,
    _overlaps,
    _reconstruct,
)
from .utils import clean_config_key

SUPPORTED_KISOR_FILTERS = [
    "date (dd/MM/yyyy)",
    "date_long (ngày dd tháng MM năm yyyy)",
    "date_text",
    "day",
    "month",
    "year",
    "quarter",
    "weekday",
    "add_days(n)",
    "add_months(n)",
    "date_diff(other)",
    "number (phân tách hàng nghìn 1.250.000)",
    "num2text (đọc số thành chữ tiếng Việt)",
    "upper",
    "lower",
    "float (chỉ dùng trên cột số nguyên/thực)",
    "int",
    "default('')",
]

_TAG_MARKER_RE = re.compile(r"(\{\{|\}\}|\{%|%\}|<<|>>)")


def ensure_valid_docx_file(docx_path: str | Path) -> Path:
    """
    Xác thực đường dẫn tệp .docx an toàn và đúng định dạng gói OpenXML hợp lệ.
    Ném FileNotFoundError (404) nếu không tồn tại, hoặc ValueError (400) thân thiện nếu file hỏng / không phải .docx thật.
    """
    p = validate_safe_user_file_path(docx_path, {".docx"})
    if not zipfile.is_zipfile(p):
        raise ValueError(f"Tệp '{p.name}' không phải file Word (.docx) hợp lệ hoặc đã bị hỏng cấu trúc ZIP.")
    try:
        with zipfile.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            if "word/document.xml" not in names:
                raise ValueError(f"Tệp '{p.name}' thiếu thành phần 'word/document.xml' của tài liệu Word (.docx).")
            etree.fromstring(zf.read("word/document.xml"))
    except ValueError:
        raise
    except (zipfile.BadZipFile, etree.XMLSyntaxError, OSError) as exc:
        raise ValueError(f"Tệp Word '{p.name}' bị hỏng không thể đọc ({exc}).") from exc
    return p


def _is_target_word_xml(zip_member: str) -> bool:
    norm = zip_member.replace("\\", "/")
    if not (norm.startswith("word/") and norm.endswith(".xml")):
        return False
    base = Path(norm).stem.lower()
    return any(base.startswith(pat) for pat in _TARGET_XML_PATTERNS)


def extract_docx_paragraphs(docx_path: Path) -> List[Dict[str, str]]:
    """
    Trích xuất toàn bộ các đoạn văn (<w:p>, bao gồm cả trong ô bảng, header, footer, bỏ qua nhánh mc:Fallback trùng lặp)
    đã ghép nối lại qua các <w:t> bị Word cắt run.
    """
    p = ensure_valid_docx_file(docx_path)
    paragraphs: List[Dict[str, str]] = []
    with zipfile.ZipFile(p, "r") as zin:
        for member in zin.namelist():
            if not _is_target_word_xml(member):
                continue
            try:
                root = etree.fromstring(zin.read(member))
            except etree.XMLSyntaxError as exc:
                raise ValueError(f"Thành phần XML '{member}' trong '{p.name}' bị hỏng: {exc}") from exc
            loc_name = Path(member).stem
            p_counter = 0
            for p_node in root.xpath("//w:p", namespaces=NAMESPACES):
                if _is_inside_mc_fallback(p_node):
                    continue
                p_counter += 1
                full_text, _ = _reconstruct(p_node)
                clean_text = full_text.replace("\ufffc", "")
                if clean_text and clean_text.strip():
                    paragraphs.append(
                        {
                            "location": f"{loc_name}#P{p_counter}",
                            "text": clean_text,
                        }
                    )
    return paragraphs


def _count_occurrences_in_paragraphs(
    paragraphs: Sequence[Dict[str, str]],
    needle: str,
    protect_existing_jinja: bool = False,
) -> int:
    if not needle:
        return 0
    total = 0
    pat = re.escape(needle)
    for p in paragraphs:
        txt = p["text"]
        forbidden = _forbidden_spans(txt) if protect_existing_jinja else []
        for m in re.finditer(pat, txt):
            if protect_existing_jinja and _overlaps(m.span(), forbidden):
                continue
            total += 1
    return total


def _replace_across_docx_xml(
    src_docx: Path,
    dst_docx: Path,
    replacements: Sequence[Tuple[str, str]],
    protect_existing_jinja: bool = False,
) -> int:
    """
    Áp dụng danh sách thay thế [(old_text, new_text), ...] trực tiếp lên các tệp XML của .docx,
    giữ nguyên định dạng <w:rPr>, bảng biểu, ảnh, style, header/footer.
    Trả về tổng số vị trí đã thay thế.
    """
    valid_pairs = [(old, new) for old, new in replacements if old and old != new]
    if not valid_pairs:
        shutil.copy2(src_docx, dst_docx)
        return 0

    if protect_existing_jinja:
        # Khi chuyển .docx thường -> Template: ưu tiên chuỗi dài hơn trước để không cắt nhầm chuỗi con
        valid_pairs = sorted(valid_pairs, key=lambda x: len(x[0]), reverse=True)

    total_applied = 0
    with zipfile.ZipFile(src_docx, "r") as zin:
        with zipfile.ZipFile(dst_docx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                raw_bytes = zin.read(item.filename)
                if not _is_target_word_xml(item.filename):
                    zout.writestr(item, raw_bytes)
                    continue

                root = etree.fromstring(raw_bytes)
                xml_changed = False
                for p_node in root.xpath("//w:p", namespaces=NAMESPACES):
                    is_fallback_dup = _is_inside_mc_fallback(p_node)
                    full_text, offset_map = _reconstruct(p_node)
                    if not full_text or not offset_map:
                        continue

                    for old_s, new_s in valid_pairs:
                        pat = re.escape(old_s)
                        forbidden = _forbidden_spans(full_text) if protect_existing_jinja else []
                        matches = list(re.finditer(pat, full_text))
                        if not matches:
                            continue

                        did_replace_in_p = False
                        for m in reversed(matches):
                            span = m.span()
                            if protect_existing_jinja and _overlaps(span, forbidden):
                                continue
                            si, ei = span
                            if si >= len(offset_map) or ei - 1 >= len(offset_map):
                                continue
                            _, start_off, start_t = offset_map[si]
                            _, end_off, end_t = offset_map[ei - 1]
                            if start_t is None or end_t is None:
                                continue
                            _apply_replacement(p_node, start_t, start_off, end_t, end_off, old_s, new_s)
                            if not is_fallback_dup:
                                total_applied += 1
                            did_replace_in_p = True
                            xml_changed = True

                            full_text, offset_map = _reconstruct(p_node)
                            if protect_existing_jinja:
                                forbidden = _forbidden_spans(full_text)

                        if did_replace_in_p and not full_text:
                            break

                if xml_changed:
                    out_bytes = etree.tostring(
                        root,
                        xml_declaration=True,
                        encoding="UTF-8",
                        standalone="yes",
                    )
                    zout.writestr(item, out_bytes)
                else:
                    zout.writestr(item, raw_bytes)

    return total_applied


def dry_run_verify_template(docx_path: Path) -> Dict[str, Any]:
    """
    Kiểm tra biên dịch thực tế template bằng DocxTemplate + Jinja2 environment chuẩn của KisorDoc.
    Phát hiện ngay lỗi thiếu {% endif %}, sai cú pháp {%p if ... %}, sai tên bộ lọc |filter, ngoặc {{ lẻ...
    """
    try:
        jenv = _make_jinja_env(undefined=jinja2.Undefined)
        doc = DocxTemplate(str(docx_path))
        undeclared = doc.get_undeclared_template_variables(jinja_env=jenv)
        return {
            "syntax_ok": True,
            "syntax_error": "",
            "undeclared_vars": sorted(str(v).strip() for v in undeclared if str(v).strip()),
        }
    except Exception as exc:
        return {
            "syntax_ok": False,
            "syntax_error": f"{type(exc).__name__}: {exc}",
            "undeclared_vars": [],
        }


def get_template_schema_for_option(cfg: AppConfig, option: str = "") -> Dict[str, Any]:
    """
    Trích xuất danh mục biến hợp lệ từ sheet Config + danh sách bảng từ sheet Tables.
    TUYỆT ĐỐI KHÔNG đọc hay đính kèm dữ liệu gói thầu thật (an toàn 100% cho chế độ schema_only).
    """
    ds = DataSet(cfg)
    try:
        svc = KisorService(cfg, ds)
        if option:
            config_rows = svc.get_config_for_option(option)
        else:
            try:
                config_rows = ds.query("SELECT Key, Value FROM Config WHERE Key IS NOT NULL")
            except Exception:
                config_rows = []

        variables: List[Dict[str, str]] = []
        seen_vars = set()
        for r in config_rows:
            raw_k = str(r.get("Key") or "").strip()
            raw_v = str(r.get("Value") or "").strip()
            if not raw_k or raw_k.lower() in ("none", "nan"):
                continue
            ck = clean_config_key(raw_k)
            if not ck or ck in seen_vars:
                continue
            seen_vars.add(ck)
            variables.append(
                {
                    "var": ck,
                    "meaning": raw_v if raw_v.lower() not in ("none", "nan") else ck,
                }
            )

        table_vars: List[str] = []
        try:
            t_rows = ds.query("SELECT DISTINCT Name FROM Tables WHERE Name IS NOT NULL")
            for tr in t_rows:
                nm = str(tr.get("Name") or "").strip().strip("{} ")
                if nm and nm.lower() not in ("none", "nan") and nm not in table_vars:
                    table_vars.append(nm)
        except Exception:
            pass

        return {
            "variables": variables,
            "table_placeholders": sorted(table_vars),
            "builtin_variables": ["now"],
            "filters": SUPPORTED_KISOR_FILTERS,
        }
    finally:
        ds.close()


def resolve_template_docx_path(
    cfg: AppConfig,
    option: str = "",
    template_name: str = "",
    template_path: str = "",
) -> Path:
    """Xác định đường dẫn file .docx template hợp lệ (từ chối khi trùng tên ở nhiều thư mục con)."""
    if template_path and template_path.strip():
        return ensure_valid_docx_file(template_path.strip())

    if not template_name.strip():
        raise ValueError("Cần cung cấp tên template hoặc đường dẫn file .docx.")

    t_name = template_name.strip()
    if t_name.lower().endswith(".docx"):
        t_name = t_name[:-5]

    found = _find_template_file(cfg.template_path, option or "", t_name)
    if found and found.is_file():
        return ensure_valid_docx_file(found)

    # Tìm dự phòng trong các thư mục con của TEMPLATE_FOLDER (nếu có > 1 kết quả phải báo rõ, không lấy bừa file đầu)
    if cfg.template_path.is_dir():
        matches = sorted({m.resolve() for m in cfg.template_path.rglob(f"{t_name}.docx") if m.is_file()})
        if len(matches) == 1:
            return ensure_valid_docx_file(matches[0])
        if len(matches) > 1:
            rel_list = ", ".join(
                m.relative_to(cfg.template_path).as_posix() for m in matches[:5]
            )
            raise ValueError(
                f"Có {len(matches)} file template trùng tên '{t_name}.docx' trong các thư mục khác nhau ({rel_list}). "
                "Vui lòng chọn đúng Quy trình (option) hoặc chỉ định đường dẫn đầy đủ để tránh vá nhầm file."
            )

    raise FileNotFoundError(
        f"Không tìm thấy file template '{template_name}' trong thư mục '{cfg.template_path}'."
    )


# ──────────────────────────────────────────────────────────────────────────────
# 1. Chẩn đoán & Đề xuất vá lỗi Template (schema_only mặc định = True)
# ──────────────────────────────────────────────────────────────────────────────

def diagnose_template_error(
    cfg: AppConfig,
    option: str = "",
    template_name: str = "",
    template_path: str = "",
    error_message: str = "",
    missing_vars: Optional[List[str]] = None,
    schema_only: bool = True,
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    max_file_mb: int = 15,
) -> Dict[str, Any]:
    """
    Phân tích lỗi cú pháp Jinja2 / docxtpl hoặc biến placeholder viết sai tên trong file .docx
    và trả về giải thích + danh sách bản vá { patch_id, old_text, new_text, reason, occurrences }.
    - schema_only=True (mặc định): không đọc dữ liệu gói thầu từ Excel; chỉ gửi danh mục tên biến Config/Tables
      và nguyên văn các đoạn văn có chứa thẻ Jinja2/placeholder ({{...}}, {%...%}, <<...>>).
    - schema_only=False: vẫn không đọc dữ liệu gói thầu từ Excel, nhưng gửi kèm toàn bộ các đoạn văn của template
      để tìm thêm ngữ cảnh ngoài các đoạn đã gắn tag.
    """
    tpl_file = resolve_template_docx_path(cfg, option, template_name, template_path)
    validate_ai_file_limits(tpl_file, max_file_mb=max_file_mb)
    file_sha256 = _sha256_file(tpl_file)

    verify_info = dry_run_verify_template(tpl_file)
    all_paras = extract_docx_paragraphs(tpl_file)
    tagged_paras = [p for p in all_paras if _TAG_MARKER_RE.search(p["text"])]
    selected_paras = tagged_paras if schema_only else all_paras

    schema = get_template_schema_for_option(cfg, option)
    valid_var_lines = [f"- {v['var']} ({v['meaning']})" for v in schema["variables"]]
    table_var_lines = [f"- {{{{{tv}}}}} (Bảng tự động từ sheet Tables)" for tv in schema["table_placeholders"]]

    max_diag_paras = 180
    max_diag_vars = 220
    warnings: List[str] = []
    truncated = len(selected_paras) > max_diag_paras or len(valid_var_lines) > max_diag_vars
    if len(selected_paras) > max_diag_paras:
        warnings.append(
            f"Template có {len(selected_paras)} đoạn cần xét; chỉ gửi {max_diag_paras} đoạn đầu tiên tới AI."
        )
    if len(valid_var_lines) > max_diag_vars:
        warnings.append(
            f"Danh mục Config có {len(valid_var_lines)} biến; chỉ gửi {max_diag_vars} biến đầu tiên tới AI."
        )

    combined_err_context: List[str] = []
    if not verify_info["syntax_ok"] and verify_info["syntax_error"]:
        combined_err_context.append(f"Lỗi biên dịch Jinja2/docxtpl: {verify_info['syntax_error']}")
    if error_message and error_message.strip():
        combined_err_context.append(f"Thông báo lỗi từ Job/Người dùng: {error_message.strip()}")
    if missing_vars:
        combined_err_context.append(f"Danh sách biến không khớp/thiếu trong Excel: {', '.join(missing_vars)}")

    # Kiểm tra offline các biến trong template chưa có trong schema để cung cấp thêm đầu mối cho AI
    known_roots = (
        {v["var"].split(".")[0] for v in schema["variables"]}
        | {v["var"] for v in schema["variables"]}
        | set(schema["table_placeholders"])
        | set(schema["builtin_variables"])
    )
    unmatched_in_doc = [
        uv for uv in verify_info.get("undeclared_vars", []) if uv.split(".")[0] not in known_roots
    ]
    if unmatched_in_doc and not missing_vars:
        combined_err_context.append(
            f"Các biến trong template không khớp danh mục Config/Tables: {', '.join(unmatched_in_doc)}"
        )

    para_section_label = (
        f"CÁC ĐOẠN VĂN CÓ CHỨA TAG TRONG TEMPLATE '{tpl_file.name}'"
        if schema_only
        else f"CÁC ĐOẠN VĂN TRONG TEMPLATE '{tpl_file.name}'"
    )
    para_dump = "\n".join(
        f"[{p['location']}] {p['text']}" for p in selected_paras[:max_diag_paras]
    ) or "(Không tìm thấy đoạn văn nào chứa dấu {{, {%, << trong template)"

    system_prompt = (
        "Bạn là chuyên gia sửa lỗi template Word docxtpl / Jinja2 cho phần mềm KisorDoc. "
        "Nhiệm vụ của bạn là tìm chính xác lỗi cú pháp Jinja2 (thiếu endif/endfor, sai thẻ {%p if %}, ngoặc đơn/kép lệch, "
        "sai tên filter, dùng |float trên chuỗi có dấu chấm phân cách...) hoặc tên biến viết sai chính tả so với danh mục biến hợp lệ, "
        "và đề xuất bản vá thay thế chuỗi chính xác (old_text -> new_text). "
        "Trả về DUY NHẤT một đối tượng JSON hợp lệ."
    )

    user_prompt = f"""Hãy chẩn đoán và đề xuất bản vá cho template Word '{tpl_file.name}'.

THÔNG TIN LỖI GHI NHẬN:
{chr(10).join(combined_err_context) if combined_err_context else "Kiểm tra tổng quát toàn bộ cú pháp Jinja2 và tên biến trong template."}

BỘ LỌC JINJA2 HỢP LỆ CỦA KISORDOC:
{", ".join(schema["filters"])}
(Lưu ý docxtpl: thẻ điều kiện/vòng lặp đứng riêng 1 dòng đoạn văn thường dùng '{{%p if ... %}} ... {{%p endif %}}', trên dòng bảng dùng '{{%tr for ... %}} ... {{%tr endfor %}}'.)

DANH SÁCH BIẾN HỢP LỆ TRONG CONFIG ({len(valid_var_lines)} biến, chế độ schema_only={bool(schema_only)}):
{chr(10).join(valid_var_lines[:max_diag_vars])}

DANH SÁCH PLACEHOLDER BẢNG (TABLES):
{chr(10).join(table_var_lines) if table_var_lines else "(Không có)"}

{para_section_label}:
{para_dump}

QUY TẮC TẠO BẢN VÁ (PATCHES):
1. "old_text" PHẢI là chuỗi con xuất hiện CHÍNH XÁC từng ký tự trong phần CÁC ĐOẠN VĂN ở trên (nên lấy vừa đủ cụm '{{{{...}}}}' hoặc cả thẻ '{{%...%}}' bị lỗi để không thay nhầm chỗ khác).
2. "new_text" là chuỗi Jinja2 đúng chuẩn để thay thế cho "old_text" (nếu cần xóa thẻ thừa như '{{%p endif %}}' dư thì để "new_text": "").
3. Chỉ đề xuất sửa những chỗ thực sự sai cú pháp, sai filter hoặc sai tên biến; KHÔNG tự ý đổi văn phong hành chính của người dùng.

ĐỊNH DẠNG JSON TRẢ VỀ:
{{
  "diagnosis": "Giải thích ngắn gọn, dễ hiểu bằng tiếng Việt về nguyên nhân lỗi và cách khắc phục",
  "patches": [
    {{
      "old_text": "chuỗi cũ chính xác trong template",
      "new_text": "chuỗi mới đã sửa",
      "reason": "Lý do sửa ngắn gọn"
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
        max_tokens=3072,
        temperature=0.0,
        timeout_sec=60.0,
    )

    parsed = _extract_json_object(ai_res.text)
    diagnosis = str(parsed.get("diagnosis") or "").strip()
    raw_patches = parsed.get("patches") if isinstance(parsed.get("patches"), list) else []

    verified_patches: List[Dict[str, Any]] = []
    unmatched_suggestions: List[Dict[str, str]] = []
    seen_pairs = set()

    for idx, item in enumerate(raw_patches, start=1):
        if not isinstance(item, dict):
            continue
        old_t = str(item.get("old_text") or "")
        new_t = str(item.get("new_text") if item.get("new_text") is not None else "")
        reason = str(item.get("reason") or "Sửa cú pháp/biến Jinja2").strip()
        if not old_t or old_t == new_t or (old_t, new_t) in seen_pairs:
            continue
        seen_pairs.add((old_t, new_t))

        occ = _count_occurrences_in_paragraphs(all_paras, old_t, protect_existing_jinja=False)
        if occ > 0:
            verified_patches.append(
                {
                    "patch_id": f"P{idx}",
                    "old_text": old_t,
                    "new_text": new_t,
                    "reason": reason,
                    "occurrences": occ,
                }
            )
        else:
            unmatched_suggestions.append(
                {"old_text": old_t, "new_text": new_t, "reason": reason}
            )

    return {
        "ok": True,
        "template_name": tpl_file.stem,
        "template_file": tpl_file.name,
        "template_path": str(tpl_file),
        "file_sha256": file_sha256,
        "schema_only": bool(schema_only),
        "truncated": truncated,
        "warnings": warnings,
        "current_syntax_ok": verify_info["syntax_ok"],
        "current_syntax_error": verify_info["syntax_error"],
        "tagged_paragraphs_count": len(tagged_paras),
        "diagnosis": diagnosis or "Đã phân tích cấu trúc template.",
        "patches": verified_patches,
        "unmatched_suggestions": unmatched_suggestions,
        "usage": ai_res.to_dict(),
    }


def apply_template_patches(
    cfg: AppConfig,
    patches: Sequence[Dict[str, str]],
    option: str = "",
    template_name: str = "",
    template_path: str = "",
    expected_sha256: str = "",
    require_valid_syntax: bool = True,
) -> Dict[str, Any]:
    """
    Áp dụng các bản vá người dùng đã duyệt vào file template .docx:
    1. Kiểm tra expected_sha256 và quyền ghi file (không đang mở trong Word).
    2. Vá thử trên file tạm và chạy dry_run_verify_template(tmp) để chắc chắn cú pháp Jinja2 hợp lệ.
    3. Chụp Checkpoint bản gốc -> ghi nguyên tử vào template -> record_post_write.
    """
    tpl_file = resolve_template_docx_path(cfg, option, template_name, template_path)
    if expected_sha256 and _sha256_file(tpl_file) != expected_sha256:
        raise ValueError(
            f"File template '{tpl_file.name}' đã thay đổi trên đĩa sau khi chẩn đoán. "
            "Vui lòng bấm chẩn đoán lại để duyệt đúng nội dung mới nhất!"
        )

    pairs: List[Tuple[str, str]] = []
    for p in patches or []:
        old_t = str(p.get("old_text") or "")
        new_t = str(p.get("new_text") if p.get("new_text") is not None else "")
        if old_t and old_t != new_t:
            pairs.append((old_t, new_t))

    if not pairs:
        raise ValueError("Chưa chọn bản vá hợp lệ nào để áp dụng.")

    _check_writable(tpl_file, tpl_file.name)

    with tempfile.TemporaryDirectory(prefix="kisordoc_tplpatch_") as tmp_dir:
        staged_docx = Path(tmp_dir) / tpl_file.name
        replaced_count = _replace_across_docx_xml(
            src_docx=tpl_file,
            dst_docx=staged_docx,
            replacements=pairs,
            protect_existing_jinja=False,
        )
        if replaced_count == 0:
            raise ValueError("Không tìm thấy đoạn văn bản nào khớp với bản vá đã chọn trong template.")

        dry_check = dry_run_verify_template(staged_docx)
        if require_valid_syntax and not dry_check["syntax_ok"]:
            raise ValueError(
                f"Bản vá sau khi áp dụng vẫn còn lỗi cú pháp Jinja2 ({dry_check['syntax_error']}). "
                "Đã giữ nguyên file gốc chưa ghi đè."
            )

        cp_meta = create_checkpoint(
            paths=[tpl_file],
            label=f"AI vá lỗi Template: {tpl_file.name}",
            backup_dir=cfg.checkpoint_path,
        )
        cp_id = cp_meta["checkpoint_id"]

        tmp_target = tpl_file.parent / f".{tpl_file.name}.kisortmp_{uuid.uuid4().hex[:6]}"
        try:
            shutil.copy2(staged_docx, tmp_target)
            os.replace(tmp_target, tpl_file)
        except PermissionError as exc:
            if tmp_target.exists():
                tmp_target.unlink(missing_ok=True)
            delete_checkpoint(cp_id, cfg.checkpoint_path)
            raise PermissionError(
                f"Không thể lưu '{tpl_file.name}' vì file đang được mở trong Microsoft Word!"
            ) from exc
        except Exception:
            if tmp_target.exists():
                tmp_target.unlink(missing_ok=True)
            delete_checkpoint(cp_id, cfg.checkpoint_path)
            raise

        try:
            record_post_write(cp_id, cfg.checkpoint_path)
        except Exception:
            pass

    return {
        "ok": True,
        "template_name": tpl_file.stem,
        "template_file": tpl_file.name,
        "template_path": str(tpl_file),
        "applied_patches": len(pairs),
        "total_replacements": replaced_count,
        "checkpoint_id": cp_id,
        "new_sha256": _sha256_file(tpl_file),
        "dry_run_syntax_ok": dry_check["syntax_ok"],
        "dry_run_error": dry_check["syntax_error"],
        "undeclared_vars": dry_check["undeclared_vars"],
    }


# ──────────────────────────────────────────────────────────────────────────────
# 2. Chuyển file .docx thường có dữ liệu cứng -> Template KisorDoc mới
# ──────────────────────────────────────────────────────────────────────────────

def _suggest_template_output_path(cfg: AppConfig, source_docx: Path, option: str = "") -> Path:
    stem = source_docx.stem
    if not stem.lower().endswith("-template"):
        out_name = f"{stem}-Template.docx"
    else:
        out_name = f"{stem}-New.docx"

    if option and (cfg.template_path / option).is_dir():
        base_dir = cfg.template_path / option
    elif cfg.template_path.is_dir():
        base_dir = cfg.template_path
    else:
        base_dir = source_docx.parent

    candidate = (base_dir / out_name).resolve()
    if candidate == source_docx.resolve():
        candidate = (base_dir / f"{stem}-KisorTemplate.docx").resolve()
    return candidate


def convert_docx_to_template_preview(
    cfg: AppConfig,
    source_docx_path: str | Path,
    option: str = "",
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    max_file_mb: int = 15,
) -> Dict[str, Any]:
    """
    Đọc nội dung file .docx mẫu có sẵn dữ liệu cứng, đối chiếu với danh sách biến Config/Tables
    của KisorDoc để đề xuất bảng thay thế 'giá trị cứng -> {{Biến_KisorDoc}}'.
    """
    src = ensure_valid_docx_file(source_docx_path)
    source_sha256 = _sha256_file(src)

    validate_ai_file_limits(src, max_file_mb=max_file_mb)
    paragraphs = extract_docx_paragraphs(src)
    if not paragraphs:
        raise ValueError(f"Tệp '{src.name}' không có đoạn văn bản nào để chuyển đổi.")

    schema = get_template_schema_for_option(cfg, option)
    valid_var_lines = [f"- {v['var']}: {v['meaning']}" for v in schema["variables"]]
    table_var_lines = [f"- {{{{{tv}}}}}: Bảng dữ liệu tự động" for tv in schema["table_placeholders"]]

    max_conv_paras = 220
    max_conv_chars = 42000
    max_conv_vars = 220
    doc_lines = "\n".join(f"[{p['location']}] {p['text']}" for p in paragraphs[:max_conv_paras])
    warnings: List[str] = []
    truncated = (
        len(paragraphs) > max_conv_paras
        or len(doc_lines) > max_conv_chars
        or len(valid_var_lines) > max_conv_vars
    )
    if len(paragraphs) > max_conv_paras or len(doc_lines) > max_conv_chars:
        warnings.append(
            f"Tài liệu mẫu dài ({len(paragraphs)} đoạn); chỉ phân tích {min(len(paragraphs), max_conv_paras)} đoạn đầu "
            f"(tối đa {max_conv_chars:,} ký tự)."
        )
    if len(valid_var_lines) > max_conv_vars:
        warnings.append(
            f"Danh mục Config có {len(valid_var_lines)} biến; chỉ gửi {max_conv_vars} biến đầu tiên tới AI."
        )

    system_prompt = (
        "Bạn là chuyên gia thiết kế Template Word docxtpl / Jinja2 cho phần mềm KisorDoc. "
        "Hãy tìm các thông tin cụ thể (tên chủ đầu tư, đơn vị trình, số tờ trình/quyết định, ngày tháng, "
        "tên gói thầu/kế hoạch, giá gói thầu bằng số và bằng chữ, nguồn vốn, hình thức LCNT, thời gian thực hiện, tên nhà thầu...) "
        "trong văn bản mẫu và ánh xạ sang đúng biến '{{TenBien}}' của KisorDoc. "
        "Trả về DUY NHẤT một đối tượng JSON hợp lệ."
    )

    user_prompt = f"""Phân tích tệp Word mẫu '{src.name}' và đề xuất danh sách thay thế chuỗi dữ liệu cứng sang placeholder Jinja2 của KisorDoc.

DANH MỤC BIẾN KISORDOC HỢP LỆ (Quy trình '{option or "Mặc định"}'):
{chr(10).join(valid_var_lines[:220])}

DANH SÁCH PLACEHOLDER BẢNG:
{chr(10).join(table_var_lines) if table_var_lines else "(Không có)"}

BỘ LỌC KISORDOC THƯỜNG DÙNG:
- Ngày dạng dd/MM/yyyy: {{{{TenBien_Date|date}}}}
- Ngày dạng 'ngày ... tháng ... năm ...': {{{{TenBien_Date|date_long}}}}
- Số tiền có dấu chấm phân cách nghìn: {{{{TenBienGia|number}}}}
- Chữ IN HOA tiêu đề đơn vị: {{{{CDT_TenTat|upper}}}}

NỘI DUNG VĂN BẢN MẪU '{src.name}':
{doc_lines[:42000]}

QUY TẮC BẮT BUỘC:
1. "old_text" PHẢI khớp CHÍNH XÁC từng ký tự với chuỗi dữ liệu cứng xuất hiện trong văn bản mẫu và dài ít nhất 3 ký tự (KHÔNG chọn từ quá ngắn dễ trùng lặp như '01', '2026', 'UBND' đứng lẻ; nếu là năm/số ngắn hãy lấy kèm cụm từ xung quanh như 'năm 2026' -> 'năm {{{{now|year}}}}' hoặc 'Số: 123/QĐ-BVSN' -> 'Số: {{{{QD_PheDuyet}}}}').
2. Ưu tiên dùng đúng tên biến có sẵn trong DANH MỤC BIẾN KISORDOC ở trên. Nếu một thông tin rõ ràng cần biến hóa nhưng chưa có trong danh mục, mới đặt tên biến gợi ý không dấu kiểu PascalCase_UnderScore và ghi rõ trong "reason".
3. Không thay thế các tiêu đề cố định của mẫu biểu hành chính (như 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', 'Độc lập - Tự do - Hạnh phúc', 'TỜ TRÌNH', 'QUYẾT ĐỊNH').

ĐỊNH DẠNG JSON TRẢ VỀ:
{{
  "summary": "Nhận xét ngắn gọn về loại văn bản mẫu và số trường nhận diện được",
  "replacements": [
    {{
      "old_text": "chuỗi dữ liệu cứng chính xác trong file mẫu",
      "new_text": "{{{{TenBien_KisorDoc}}}}",
      "reason": "Ý nghĩa trường dữ liệu (có sẵn trong Config hay biến gợi ý mới)"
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
        max_tokens=4096,
        temperature=0.0,
        timeout_sec=75.0,
    )

    parsed = _extract_json_object(ai_res.text)
    raw_reps = parsed.get("replacements") if isinstance(parsed.get("replacements"), list) else []

    known_var_set = {v["var"] for v in schema["variables"]} | set(schema["table_placeholders"]) | {"now"}
    items: List[Dict[str, Any]] = []
    seen_old = set()

    for idx, r in enumerate(raw_reps, start=1):
        if not isinstance(r, dict):
            continue
        old_t = str(r.get("old_text") or "").strip()
        new_t = str(r.get("new_text") or "").strip()
        reason = str(r.get("reason") or "").strip()
        if len(old_t) < 2 or not new_t or old_t == new_t or old_t in seen_old:
            continue

        occ = _count_occurrences_in_paragraphs(paragraphs, old_t, protect_existing_jinja=True)
        if occ <= 0:
            continue

        seen_old.add(old_t)
        # Kiểm tra biến đề xuất đã có trong Config chưa
        m_var = re.search(r"\{\{\s*([A-Za-z0-9_.]+)", new_t)
        extracted_var = m_var.group(1) if m_var else ""
        in_config = bool(
            extracted_var
            and (extracted_var in known_var_set or extracted_var.split(".")[0] in known_var_set)
        )

        items.append(
            {
                "item_id": f"C{idx}",
                "old_text": old_t,
                "new_text": new_t,
                "variable": extracted_var,
                "in_config": in_config,
                "occurrences": occ,
                "reason": reason,
            }
        )

    suggested_out = _suggest_template_output_path(cfg, src, option)

    return {
        "ok": True,
        "source_file": src.name,
        "source_path": str(src),
        "source_sha256": source_sha256,
        "suggested_output_path": str(suggested_out),
        "option": option,
        "truncated": truncated,
        "warnings": warnings,
        "summary": str(parsed.get("summary") or f"Nhận diện được {len(items)} vị trí có thể chuyển thành biến.").strip(),
        "items": items,
        "usage": ai_res.to_dict(),
    }


def convert_docx_to_template_save(
    cfg: AppConfig,
    source_docx_path: str | Path,
    output_docx_path: str | Path,
    replacements: Sequence[Dict[str, str]],
    overwrite: bool = False,
    expected_source_sha256: str = "",
    require_valid_syntax: bool = True,
) -> Dict[str, Any]:
    """
    Xuất tệp Template .docx MỚI từ tệp .docx gốc và danh sách các mục người dùng đã tick chọn.
    - Tuyệt đối KHÔNG cho phép ghi đè lên chính tệp gốc source_docx_path.
    - Kiểm tra khóa expected_source_sha256 của tệp mẫu gốc (nếu được truyền).
    - Từ chối ghi khi số vị trí thay thế bằng 0 hoặc khi template mới bị lỗi cú pháp Jinja2.
    """
    src = ensure_valid_docx_file(source_docx_path)
    if expected_source_sha256 and _sha256_file(src) != expected_source_sha256:
        raise ValueError(
            f"Tệp mẫu gốc '{src.name}' đã bị thay đổi trên đĩa sau khi xem trước. "
            "Vui lòng chạy phân tích lại để tránh lệch vị trí biến!"
        )

    out_str = str(output_docx_path or "").strip()
    if not out_str:
        raise ValueError("Vui lòng nhập đường dẫn lưu tệp Template mới.")

    dst = Path(out_str)
    if dst.suffix.lower() != ".docx":
        dst = dst.with_suffix(".docx")
    dst = dst.resolve()

    if dst == src:
        raise ValueError(
            "Không được ghi đè trực tiếp lên tệp .docx mẫu gốc! Vui lòng đặt tên khác (VD: <TenFile>-Template.docx)."
        )

    if dst.exists() and not overwrite:
        raise FileExistsError(
            f"Tệp đích '{dst.name}' đã tồn tại. Hãy đổi tên khác hoặc bật xác nhận ghi đè tệp đích."
        )

    pairs: List[Tuple[str, str]] = []
    for item in replacements or []:
        old_t = str(item.get("old_text") or "")
        new_t = str(item.get("new_text") if item.get("new_text") is not None else "")
        if old_t.strip() and new_t.strip() and old_t != new_t:
            pairs.append((old_t, new_t))

    if not pairs:
        raise ValueError("Chưa chọn mục thay thế nào để tạo Template.")

    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists():
        _check_writable(dst, dst.name)

    with tempfile.TemporaryDirectory(prefix="kisordoc_tplconv_") as tmp_dir:
        staged = Path(tmp_dir) / dst.name
        total_rep = _replace_across_docx_xml(
            src_docx=src,
            dst_docx=staged,
            replacements=pairs,
            protect_existing_jinja=True,
        )
        if total_rep == 0:
            raise ValueError(
                "Không tìm thấy đoạn văn bản nào khớp với các mục thay thế đã chọn trong tệp mẫu gốc. "
                "Đã hủy lưu để không tạo bản sao chưa biến hóa."
            )
        dry_check = dry_run_verify_template(staged)
        if require_valid_syntax and not dry_check["syntax_ok"]:
            raise ValueError(
                f"Template mới sinh ra có lỗi cú pháp Jinja2 ({dry_check['syntax_error']}). "
                "Vui lòng kiểm tra lại cú pháp các placeholder trước khi lưu!"
            )

        # Nếu ghi đè lên 1 file template cũ đã có, chụp Checkpoint trước
        cp_id: Optional[str] = None
        if dst.is_file():
            cp_meta = create_checkpoint(
                paths=[dst],
                label=f"Ghi đè Template chuyển đổi: {dst.name}",
                backup_dir=cfg.checkpoint_path,
            )
            cp_id = cp_meta["checkpoint_id"]

        tmp_target = dst.parent / f".{dst.name}.kisortmp_{uuid.uuid4().hex[:6]}"
        try:
            shutil.copy2(staged, tmp_target)
            os.replace(tmp_target, dst)
        except Exception:
            if tmp_target.exists():
                tmp_target.unlink(missing_ok=True)
            if cp_id:
                delete_checkpoint(cp_id, cfg.checkpoint_path)
            raise

        if cp_id:
            try:
                record_post_write(cp_id, cfg.checkpoint_path)
            except Exception:
                pass

    return {
        "ok": True,
        "source_path": str(src),
        "output_path": str(dst),
        "output_name": dst.name,
        "selected_items": len(pairs),
        "total_replacements": total_rep,
        "checkpoint_id": cp_id,
        "dry_run_syntax_ok": dry_check["syntax_ok"],
        "dry_run_error": dry_check["syntax_error"],
        "undeclared_vars": dry_check["undeclared_vars"],
    }
