"""
kisorlib/excel_cleaner.py
─────────────────────────
Công cụ làm sạch và chuẩn hóa file Excel (.xlsx) 100% offline cho KisorDoc:
- Xóa khoảng trắng thừa, chuẩn hóa dòng chữ.
- Chuyển bảng mã cũ TCVN3 (.VnTime) / VNI Windows -> Unicode.
- Ép kiểu số thực cho các cột giá/tiền (khắc phục lỗi filter |float trên chuỗi "2.521.105.560").
- Chuẩn hóa ngày tháng rõ ràng về dd/MM/yyyy; chuẩn hóa SĐT (10 số), CCCD (12 số), MST (10/13 số).
- Bỏ qua KHÔNG tự đoán các ô mơ hồ (VD: ngày "03/04/2026", số "1,5") và báo lại để kiểm tra tay.
- Phát hiện dòng trống, cột trống và dòng trùng lặp theo cột khóa.
- Mọi thao tác ghi đều chụp Checkpoint trước khi lưu để Hoàn tác 1 click.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl

from .checkpoint import _sha256_file, create_checkpoint, delete_checkpoint, record_post_write
from .config import AppConfig

PROTECTED_SYSTEM_SHEETS = {"config", "options", "workflow"}

# ──────────────────────────────────────────────────────────────────────────────
# Bảng chuyển mã TCVN3 (.VnTime) & VNI Windows -> Unicode
# ──────────────────────────────────────────────────────────────────────────────

# Chuỗi đối chiếu chuẩn 1-1 cho TCVN3 (ABC)
_TCVN3_SRC = (
    "µ¸¶·¹"  # à á ả ã ạ
    "¨»¾¼½Æ"  # ă ằ ắ ẳ ẵ ặ
    "©ÇÊÈÉË"  # â ầ ấ ẩ ẫ ậ
    "®ÌÐÎÏÑ"  # đ è é ẻ ẽ ẹ
    "ªÒÕÓÔÖ"  # ê ề ế ể ễ ệ
    "×ÝØÜÞ"  # ì í ỉ ĩ ị
    "ßãáâä"  # ò ó ỏ õ ọ
    "«åèæçé"  # ô ồ ố ổ ỗ ộ
    "¬êíëìî"  # ơ ờ ớ ở ỡ nợ -> ợ
    "ïóñòô"  # ù ú ủ ũ ụ
    "­õøö÷ù"  # ư ừ ứ ử ữ ự
    "úýûüþ"  # ỳ ýỷ ỹ ỵ
    "¡¢£¤¥¦§"  # Ă Â Đ Ê Ô Ơ Ư (hoa)
)
_TCVN3_DST = (
    "àáảãạ"
    "ăằắẳẵặ"
    "âầấẩẫậ"
    "đèéẻẽẹ"
    "êềếểễệ"
    "ìíỉĩị"
    "òóỏõọ"
    "ôồốổỗộ"
    "ơờớởỡợ"
    "ùúủũụ"
    "ưừứửữự"
    "ỳýỷỹỵ"
    "ĂÂĐÊÔƠƯ"
)
_TCVN3_TRANS = str.maketrans(_TCVN3_SRC, _TCVN3_DST)

# Các ký tự ĐỘC QUYỀN của TCVN3 (KHÔNG BAO GIỜ là chữ cái trong tiếng Việt Unicode chuẩn;
# đã loại bỏ hoàn toàn ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝàáâãèéêìíòóôõùúý để không bao giờ nhận nhầm chữ HOA Unicode như 'CÔNG TY...PHÁT')
_TCVN3_EXCLUSIVE_CHARS = (
    "¡¢£¤¥¦§¨©ª«¬\xad®µ¶·¸¹»¼½¾ÆÇËÎÏÐÑÖ×ØÛÜÞßäåæçëîïðñ÷øûüþ"
)
_TCVN3_STRONG_CHARS = set(_TCVN3_EXCLUSIVE_CHARS)

# Bảng cặp ký tự VNI Windows (ưu tiên chuỗi dài 2 ký tự trước)
_VNI_PAIRS: List[Tuple[str, str]] = [
    # chữ thường
    ("aê", "ă"), ("aé", "ắ"), ("aè", "ằ"), ("aú", "ẳ"), ("aü", "ẵ"), ("aë", "ặ"),
    ("aâ", "â"), ("aá", "ấ"), ("aà", "ầ"), ("aå", "ẩ"), ("aã", "ẫ"), ("aä", "ậ"),
    ("aù", "á"), ("aø", "à"), ("aû", "ả"), ("aõ", "ã"), ("aï", "ạ"),
    ("eâ", "ê"), ("eá", "ế"), ("eà", "ề"), ("eå", "ể"), ("eã", "ễ"), ("eä", "ệ"),
    ("eù", "é"), ("eø", "è"), ("eû", "ẻ"), ("eõ", "ẽ"), ("eï", "ẹ"),
    ("oâ", "ô"), ("oá", "ố"), ("oà", "ồ"), ("oå", "ổ"), ("oã", "ỗ"), ("oä", "ộ"),
    ("ôù", "ớ"), ("ôø", "ờ"), ("ôû", "ở"), ("ôõ", "ỡ"), ("ôï", "ợ"),
    ("où", "ó"), ("oø", "ò"), ("oû", "ỏ"), ("oõ", "õ"), ("oï", "ọ"),
    ("öù", "ứ"), ("öø", "ừ"), ("öû", "ử"), ("öõ", "ữ"), ("öï", "ự"),
    ("uù", "ú"), ("uø", "ù"), ("uû", "ủ"), ("uõ", "ũ"), ("uï", "ụ"),
    ("yù", "ý"), ("yø", "ỳ"), ("yû", "ỷ"), ("yõ", "ỹ"), ("yï", "ỵ"),
    ("í", "í"), ("ì", "ì"), ("æ", "ỉ"), ("ó", "ĩ"), ("ò", "ị"),
    ("ô", "ơ"), ("ö", "ư"), ("ñ", "đ"),
    # chữ HOA
    ("AÊ", "Ă"), ("AÉ", "Ắ"), ("AÈ", "Ằ"), ("AÚ", "Ẳ"), ("AÜ", "Ẵ"), ("AË", "Ặ"),
    ("AÂ", "Â"), ("AÁ", "Ấ"), ("AÀ", "Ầ"), ("AÅ", "Ẩ"), ("AÃ", "Ẫ"), ("AÄ", "Ậ"),
    ("AÙ", "Á"), ("AØ", "À"), ("AÛ", "Ả"), ("AÕ", "Ã"), ("AÏ", "Ạ"),
    ("EÂ", "Ê"), ("EÁ", "Ế"), ("EÀ", "Ề"), ("EÅ", "Ể"), ("EÃ", "Ễ"), ("EÄ", "Ệ"),
    ("EÙ", "É"), ("EØ", "È"), ("EÛ", "Ẻ"), ("EÕ", "Ẽ"), ("EÏ", "Ẹ"),
    ("OÂ", "Ô"), ("OÁ", "Ố"), ("OÀ", "Ồ"), ("OÅ", "Ổ"), ("OÃ", "Ỗ"), ("OÄ", "Ộ"),
    ("ÔÙ", "Ớ"), ("ÔØ", "Ờ"), ("ÔÛ", "Ở"), ("ÔÕ", "Ỡ"), ("ÔÏ", "Ợ"),
    ("OÙ", "Ó"), ("OØ", "Ò"), ("OÛ", "Ỏ"), ("OÕ", "Õ"), ("OÏ", "Ọ"),
    ("ÖÙ", "Ứ"), ("ÖØ", "Ừ"), ("ÖÛ", "Ử"), ("ÖÕ", "Ữ"), ("ÖÏ", "Ự"),
    ("UÙ", "Ú"), ("UØ", "Ù"), ("UÛ", "Ủ"), ("UÕ", "Ũ"), ("UÏ", "Ụ"),
    ("YÙ", "Ý"), ("YØ", "Ỳ"), ("YÛ", "Ỷ"), ("YÕ", "Ỹ"), ("YÏ", "Ỵ"),
    ("Í", "Í"), ("Ì", "Ì"), ("Æ", "Ỉ"), ("Ó", "Ĩ"), ("Ò", "Ị"),
    ("Ô", "Ơ"), ("Ö", "Ư"), ("Ñ", "Đ"),
]

_VNI_MAP: Dict[str, str] = dict(_VNI_PAIRS)
_VNI_TOKEN_RE = re.compile(
    "|".join(re.escape(k) for k in sorted(_VNI_MAP.keys(), key=len, reverse=True))
)

# Ký tự tiếng Việt Unicode dựng sẵn (nếu đã có -> không chạy đoán TCVN3/VNI để tránh sửa nhầm)
_UNICODE_VN_EXT_RE = re.compile(r"[\u0102\u0103\u0110\u0111\u0128\u0129\u0168\u0169\u01a0\u01a1\u01af\u01b0\u1ea0-\u1ef9]")
# Chỉ kích hoạt chuyển mã VNI khi có dấu hiệu ĐẶC TRƯNG KHÔNG THỂ XUẤT HIỆN trong tiếng Việt Unicode chuẩn
# (Lưu ý: KHÔNG đưa 'oà', 'oá', 'oå', 'oã' vào chữ ký nhận diện vì trùng với vần 'oa' tiếng Việt chuẩn như 'Hoàng', 'Hoá', 'toàn')
_VNI_SIGNATURE_RE = re.compile(
    r"(?:aâ|aê|eâ|oâ|aé|aè|aë|aá|aà|aä|eá|eà|eä|oä|"
    r"AÂ|AÊ|EÂ|OÂ|AÉ|AÈ|AË|AÁ|AÀ|AÄ|EÁ|EÀ|EÄ|OÄ|"
    r"[a-zA-Z](?:ø|û|ï|ö|æ|Ø|Û|Ï|Ö|Æ)|"
    r"(?:ô|ö|Ô|Ö)(?:ù|ø|û|õ|ï|Ù|Ø|Û|Õ|Ï)|"
    r"\b[Ññ][a-zA-ZôöÔÖ])"
)
_TCVN3_WORD_RE = re.compile(
    rf"(?:[bcdfghklmnpqrstvxBCDFGHKLMNPQRSTVX][{re.escape(_TCVN3_EXCLUSIVE_CHARS)}]|"
    rf"[®£§¡¢¤¥¦][a-zA-Z{re.escape(_TCVN3_EXCLUSIVE_CHARS)}])"
)


def convert_legacy_vn_to_unicode(text: str) -> Tuple[str, Optional[str]]:
    """
    Phát hiện và chuyển chuỗi TCVN3 hoặc VNI sang Unicode.
    Trả về (chuỗi_kết_quả, 'TCVN3' | 'VNI' | None).
    """
    if not text or _UNICODE_VN_EXT_RE.search(text):
        return text, None

    # Kiểm tra VNI trước (thay thế 1 lượt duy nhất bằng regex để không thay đè ký tự đích)
    if _VNI_SIGNATURE_RE.search(text):
        out = _VNI_TOKEN_RE.sub(lambda m: _VNI_MAP[m.group(0)], text)
        if out != text:
            return out, "VNI"

    # Kiểm tra TCVN3
    if any(ch in _TCVN3_STRONG_CHARS for ch in text) and _TCVN3_WORD_RE.search(text):
        out = text.translate(_TCVN3_TRANS)
        if out != text:
            return out, "TCVN3"

    return text, None


def clean_text_whitespace(text: str) -> str:
    """
    Chuẩn hóa khoảng trắng: thay NBSP, gộp khoảng trắng ngang liên tiếp, trim đầu/cuối từng dòng.
    Giữ nguyên khoảng trắng chừa chỗ điền tay ở mẫu số hiệu/ngày khuyết dạng '     /QĐ-...' hoặc '   /   /2026'.
    """
    s = text.replace("\u00a0", " ").replace("\r\n", "\n").replace("\r", "\n")
    if "\n" not in s and (re.match(r"^[ ]{2,}/\S", s) or re.fullmatch(r"\s*/\s*/\d{3,4}\s*", s)):
        return s.rstrip()
    lines = [re.sub(r"[ \t]{2,}", " ", ln).strip() for ln in s.split("\n")]
    joined = "\n".join(lines).strip()
    joined = re.sub(r"\n{3,}", "\n\n", joined)
    return joined


# ──────────────────────────────────────────────────────────────────────────────
# Phân loại ngữ nghĩa cột theo tiêu đề (row 1)
# ──────────────────────────────────────────────────────────────────────────────

_PRICE_KEYWORDS = (
    "đơn giá", "tổng giá", "mức giá", "trị giá", "chào giá",
    "kinh phí", "dự toán", "số tiền", "thành tiền",
    "tổng cộng", "giá trị", "tạm ứng", "thanh toán", "lũy kế",
    "số dư", "giảm giá",
)
_PRICE_EXCLUDE = (
    "chữ", "nội dung", "đơn vị", "tỷ lệ", "%", "hiệu lực",
    "thời gian", "thời hạn", "ngày", "ghi chú", "phương thức", "hình thức",
    "đánh giá", "báo giá", "qđ ", "quyết định", "tờ trình", "ttr",
    "link", "url", "số lượng", "biên bản", "thông báo", "hồ sơ",
)


def _has_price_word(h: str) -> bool:
    return (
        h == "giá"
        or h.startswith("giá ")
        or h.endswith(" giá")
        or " giá " in h
        or any(k in h for k in _PRICE_KEYWORDS)
    )


def _classify_column(header: str) -> str:
    """Trả về 'price' | 'date' | 'phone' | 'cccd' | 'mst' | 'text'."""
    h = (header or "").strip().lower()
    if not h:
        return "text"

    # Kiểm tra cột Ngày TRƯỚC CCCD/MST (để 'Ngày cấp CCCD' là 'date', không phải 'cccd')
    if (h == "ngày" or h.startswith("ngày ") or " ngày " in h or h.endswith(" ngày") or "date" in h) and not any(
        ex in h for ex in ("số ngày", "chữ", "giờ")
    ):
        return "date"

    if any(k in h for k in ("mã số thuế", "mst", "tax code")) and not any(
        ex in h for ex in ("nơi cấp", "cơ quan")
    ):
        return "mst"
    if any(k in h for k in ("cccd", "căn cước", "cmnd")) and not any(
        ex in h for ex in ("nơi cấp", "cơ quan", "ngày")
    ):
        return "cccd"
    if any(k in h for k in ("điện thoại", "sđt", "di động", "phone", "mobile")):
        return "phone"

    if _has_price_word(h) and not any(ex in h for ex in _PRICE_EXCLUDE):
        return "price"

    return "text"


# ──────────────────────────────────────────────────────────────────────────────
# Xử lý từng kiểu dữ liệu & phát hiện ô mơ hồ (KHÔNG tự đoán)
# ──────────────────────────────────────────────────────────────────────────────

_CURRENCY_SUFFIX_RE = re.compile(r"\s*(?:vnđ|vnd|đồng|đ)\s*$", re.IGNORECASE)


def _clean_price_value(val: Any) -> Tuple[Any, Optional[str], Optional[str]]:
    """
    Trả về (new_val, change_reason, ambiguous_reason).
    Nếu ambiguous_reason != None thì giữ nguyên val, không sửa.
    """
    if val is None:
        return val, None, None
    if isinstance(val, bool):
        return val, None, f"Giá trị boolean ('{val}') không hợp lệ cho cột giá/số tiền."
    if isinstance(val, int):
        return val, None, None
    if isinstance(val, float):
        import math

        if math.isnan(val) or math.isinf(val):
            return val, None, "Giá trị số thực NaN/Inf không hợp lệ."
        if val.is_integer():
            return int(val), None, None
        return val, None, None

    raw = str(val).strip()
    if not raw or raw.startswith("="):
        return val, None, None

    # Nếu ô ghi chú chữ thuần như "Không", "Theo HĐ" -> giữ nguyên, không báo lỗi
    if not any(ch.isdigit() for ch in raw):
        return val, None, None

    had_currency = bool(_CURRENCY_SUFFIX_RE.search(raw))
    s = _CURRENCY_SUFFIX_RE.sub("", raw).strip()
    s_nospace = s.replace(" ", "")

    # 1. Số nguyên thuần dạng chuỗi: "950000000"
    if re.fullmatch(r"[+-]?\d+", s_nospace):
        return int(s_nospace), "Ép kiểu số từ chuỗi chữ số", None

    # 2. Phân tách hàng nghìn từ 2 nhóm trở lên (VD: "2.521.105.560" hoặc "1,250,000,000") -> rõ ràng 100%
    if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3}){2,}", s_nospace):
        return int(s_nospace.replace(".", "")), "Chuyển chuỗi tiền phân cách dấu chấm sang số", None
    if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3}){2,}", s_nospace):
        return int(s_nospace.replace(",", "")), "Chuyển chuỗi tiền phân cách dấu phẩy sang số", None

    # 3. 1 nhóm phân cách hàng nghìn NHƯNG có hậu tố tiền tệ rõ ràng (VD: "500.000 đ", "250,000 VNĐ")
    if had_currency and re.fullmatch(r"[+-]?\d{1,3}[.,]\d{3}", s_nospace):
        digits = re.sub(r"[.,]", "", s_nospace)
        return int(digits), "Chuyển chuỗi tiền kèm đơn vị VNĐ sang số", None

    # 4. Có cả dấu phân cách nghìn (2+ nhóm) lẫn phần thập phân (VD: "1.250.000,50" hoặc "1,250,000.50")
    if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+,\d+", s_nospace):
        num = float(s_nospace.replace(".", "").replace(",", "."))
        return (int(num) if num.is_integer() else num), "Chuyển chuỗi số thập phân sang số thực", None
    if re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+\.\d+", s_nospace):
        num = float(s_nospace.replace(",", ""))
        return (int(num) if num.is_integer() else num), "Chuyển chuỗi số thập phân sang số thực", None

    # 5. Các chuỗi số mơ hồ (VD: "1,5", "12.5", "500.000" không đơn vị, "1,234", hoặc lẫn chữ & số như "1,5 tỷ")
    return (
        val,
        None,
        f"Giá trị số mơ hồ ('{raw}'): không rõ dấu thập phân, phân cách nghìn hay đơn vị rút gọn — bỏ qua không tự đoán.",
    )


def _valid_dmy(d: int, m: int, y: int) -> Optional[str]:
    if not (1900 <= y <= 2100):
        return None
    try:
        dt = date(y, m, d)
        return f"{dt.day:02d}/{dt.month:02d}/{dt.year:04d}"
    except ValueError:
        return None


def _clean_date_value(val: Any) -> Tuple[Any, Optional[str], Optional[str]]:
    """
    Chuẩn hóa ô ngày dạng chữ về dd/MM/yyyy khi hoàn toàn rõ ràng.
    Nếu cả 2 thành phần ngày/tháng đều <= 12 và khác nhau (VD: '03/04/2026', '3/4/2026'),
    bỏ qua và báo vào danh sách ô mơ hồ.
    """
    if val is None or isinstance(val, (datetime, date)):
        return val, None, None

    raw = str(val).strip()
    if not raw or raw.startswith("="):
        return val, None, None

    # Giữ nguyên định dạng ngày khuyết chủ đích của KisorDoc ("/03/2026", "   /08/2026", "//2026", "  /  /2026")
    # hoặc ô ghi chú chữ không chứa chữ số như "Không", "Chưa có"
    if not any(ch.isdigit() for ch in raw):
        return val, None, None
    if (
        re.fullmatch(r"\s*/\s*\d{1,2}/\d{3,4}\s*", str(val))
        or re.fullmatch(r"\s*/\s*/\d{3,4}\s*", str(val))
    ):
        return val, None, None

    # 0. Nếu đã đúng chuẩn dd/MM/yyyy đủ 2 chữ số ngày & tháng (VD: "05/03/2026") và ngày hợp lệ trên lịch -> coi là ổn, không báo mơ hồ gây nhiễu
    m_exact_dmy = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", raw)
    if m_exact_dmy:
        d_ex, mo_ex, y_ex = int(m_exact_dmy.group(1)), int(m_exact_dmy.group(2)), int(m_exact_dmy.group(3))
        if _valid_dmy(d_ex, mo_ex, y_ex) == raw:
            return val, None, None

    # 1. Định dạng ISO YYYY-MM-DD (kèm giờ tùy chọn) -> rõ ràng 100%
    m_iso = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ]\d{1,2}:\d{2}(?::\d{2})?)?", raw)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        formatted = _valid_dmy(d, mo, y)
        if not formatted:
            return val, None, f"Ngày không hợp lệ trên lịch ('{raw}')."
        if formatted != raw:
            return formatted, "Chuẩn hóa ngày ISO sang dd/MM/yyyy", None
        return val, None, None

    # 2. Định dạng A/B/YYYY (hoặc A-B-YYYY, A.B.YYYY)
    m_dmy = re.fullmatch(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", raw)
    if m_dmy:
        a, b, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))

        # Cả a và b đều <= 12
        if 1 <= a <= 12 and 1 <= b <= 12:
            if a == b:
                # VD: 5/5/2026 hoặc 05-05-2026 -> ngày và tháng bằng nhau nên không mơ hồ
                formatted = _valid_dmy(a, b, y)
                if not formatted:
                    return val, None, f"Ngày không hợp lệ trên lịch ('{raw}')."
                if formatted != raw:
                    return formatted, "Chuẩn hóa định dạng ngày dd/MM/yyyy", None
                return val, None, None
            # a != b -> MƠ HỒ giữa dd/MM/yyyy và MM/dd/yyyy
            return (
                val,
                None,
                f"Ngày dạng chữ mơ hồ ('{raw}'): cả 2 thành phần đều ≤ 12, không rõ dd/MM hay MM/dd — bỏ qua không tự đoán.",
            )

        # a > 12 và 1 <= b <= 12 -> chắc chắn a là ngày, b là tháng (VD: 31/3/2026, 15-04-2026)
        if a > 12 and 1 <= b <= 12:
            formatted = _valid_dmy(a, b, y)
            if not formatted:
                return val, None, f"Ngày không tồn tại trên lịch ('{raw}')."
            if formatted != raw:
                return formatted, "Chuẩn hóa định dạng ngày dd/MM/yyyy", None
            return val, None, None

        # 1 <= a <= 12 và b > 12 -> nhập ngược kiểu Mỹ MM/dd/yyyy (VD: 03/25/2026) -> báo mơ hồ để người dùng kiểm tra cả cột
        return (
            val,
            None,
            f"Ngày dạng chữ kiểu tháng/ngày ('{raw}'): phát hiện định dạng MM/dd/yyyy — bỏ qua để người dùng kiểm tra đồng bộ cả cột.",
        )

    return val, None, f"Chuỗi ngày không đúng chuẩn dd/MM/yyyy ('{raw}')."


def _clean_phone_value(val: Any) -> Tuple[Any, Optional[str], Optional[str]]:
    if val is None or isinstance(val, bool):
        return val, None, None

    if isinstance(val, int):
        s = str(val)
        if len(s) == 9 and s[0] in "235789":
            return "0" + s, "Khôi phục số 0 đầu cho SĐT (10 số)", None
        return val, None, f"Số điện thoại '{val}' không đủ 10 chữ số."

    raw = str(val).strip()
    if not raw or raw.startswith("="):
        return val, None, None

    cleaned = re.sub(r"[\s.\-()]+", "", raw)
    if cleaned.startswith("+84") and len(cleaned) == 12:
        cleaned = "0" + cleaned[3:]
    elif len(cleaned) == 9 and cleaned.isdigit() and cleaned[0] in "235789":
        cleaned = "0" + cleaned

    if re.fullmatch(r"0\d{9,10}", cleaned):
        if cleaned != raw:
            return cleaned, "Chuẩn hóa SĐT tiêu chuẩn", None
        return val, None, None

    return val, None, f"SĐT '{raw}' không khớp chuẩn 10–11 chữ số bắt đầu bằng 0."


def _clean_cccd_value(val: Any) -> Tuple[Any, Optional[str], Optional[str]]:
    if val is None or isinstance(val, bool):
        return val, None, None

    if isinstance(val, int):
        s = str(val)
        if len(s) == 11:
            return "0" + s, "Khôi phục số 0 đầu cho CCCD (12 số)", None
        if len(s) == 12:
            return s, "Chuyển CCCD sang chuỗi 12 chữ số", None
        return val, None, f"CCCD '{val}' không đủ 12 chữ số."

    raw = str(val).strip()
    if not raw or raw.startswith("="):
        return val, None, None

    digits = re.sub(r"[\s.\-]+", "", raw)
    if re.fullmatch(r"\d{11}", digits):
        return "0" + digits, "Khôi phục số 0 đầu cho CCCD (12 số)", None
    if re.fullmatch(r"\d{12}", digits):
        if digits != raw:
            return digits, "Chuẩn hóa CCCD 12 chữ số", None
        return val, None, None

    return val, None, f"CCCD '{raw}' không khớp chuẩn 12 chữ số."


def _clean_mst_value(val: Any) -> Tuple[Any, Optional[str], Optional[str]]:
    if val is None or isinstance(val, bool):
        return val, None, None

    if isinstance(val, int):
        s = str(val)
        if len(s) == 9:
            return "0" + s, "Khôi phục số 0 đầu cho Mã số thuế (10 số)", None
        if len(s) == 10:
            return s, "Chuyển Mã số thuế sang chuỗi 10 chữ số", None
        return val, None, f"Mã số thuế '{val}' không khớp chuẩn 10 hoặc 13 chữ số."

    raw = str(val).strip()
    if not raw or raw.startswith("="):
        return val, None, None

    compact = re.sub(r"\s+", "", raw)
    if re.fullmatch(r"\d{9}", compact):
        return "0" + compact, "Khôi phục số 0 đầu cho Mã số thuế (10 số)", None
    if re.fullmatch(r"\d{10}", compact):
        if compact != raw:
            return compact, "Chuẩn hóa Mã số thuế 10 chữ số", None
        return val, None, None
    if re.fullmatch(r"\d{10}-\d{3}", compact):
        if compact != raw:
            return compact, "Chuẩn hóa Mã số thuế chi nhánh (10-3 số)", None
        return val, None, None
    if re.fullmatch(r"\d{13}", compact):
        formatted = f"{compact[:10]}-{compact[10:]}"
        return formatted, "Chuẩn hóa Mã số thuế chi nhánh (10-3 số)", None

    return val, None, f"Mã số thuế '{raw}' không khớp chuẩn 10 hoặc 13 chữ số."


# ──────────────────────────────────────────────────────────────────────────────
# Quét xem trước (Dry-Run) & Áp dụng (Apply + Checkpoint)
# ──────────────────────────────────────────────────────────────────────────────

def _resolve_excel_path(cfg: AppConfig, filename: str) -> Tuple[str, Path]:
    clean_name = Path(filename).name
    if clean_name != filename or ".." in filename:
        raise ValueError("Tên file Excel không hợp lệ.")
    target_path = cfg.data_path / clean_name
    if not target_path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file Excel: {clean_name}")
    return clean_name, target_path


def _auto_detect_key_column(headers: Dict[int, str]) -> str:
    preferred = ["goithau_id", "khlcnt_id", "đăng tải tbmt", "mã gói thầu", "id"]
    lower_to_orig = {h.lower(): h for h in headers.values()}
    for cand in preferred:
        if cand in lower_to_orig:
            return lower_to_orig[cand]
    return ""


def _display_val(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y %H:%M:%S") if (v.hour or v.minute or v.second) else v.strftime("%d/%m/%Y")
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    return str(v)


def preview_clean_excel(
    cfg: AppConfig,
    filename: str,
    sheet_name: str,
    key_column: str = "",
) -> Dict[str, Any]:
    """
    Quét và trả về bản xem trước (dry-run) toàn bộ thay đổi đề xuất,
    danh sách ô mơ hồ bị bỏ qua, dòng/cột trống và dòng trùng lặp.
    """
    clean_name, target_path = _resolve_excel_path(cfg, filename)
    if sheet_name.strip().lower() in PROTECTED_SYSTEM_SHEETS:
        raise ValueError(
            f"Sheet hệ thống '{sheet_name}' (Config/Options/Workflow) không áp dụng làm sạch tự động để bảo vệ cấu hình."
        )

    file_sha256 = _sha256_file(target_path)
    wb = openpyxl.load_workbook(target_path, data_only=False)
    try:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{sheet_name}' trong '{clean_name}'.")

        ws = wb[sheet_name]
        merged_ranges_count = len(ws.merged_cells.ranges)
        formula_cells_count = 0
        headers: Dict[int, str] = {}
        col_types: Dict[int, str] = {}
        for c_idx in range(1, ws.max_column + 1):
            hv = ws.cell(row=1, column=c_idx).value
            if hv is not None and str(hv).strip():
                h_str = str(hv).strip()
                headers[c_idx] = h_str
                col_types[c_idx] = _classify_column(h_str)

        if not headers:
            raise ValueError(f"Sheet '{sheet_name}' chưa có dòng tiêu đề (row 1).")

        max_col = max(headers.keys())
        # Tìm dòng dữ liệu cuối cùng thực sự có nội dung
        last_non_empty_row = 1
        non_empty_by_row: Dict[int, bool] = {}
        col_has_data: Set[int] = set()

        for r_idx in range(2, ws.max_row + 1):
            row_has = False
            for c_idx in headers:
                v = ws.cell(row=r_idx, column=c_idx).value
                if v is not None and str(v).strip() != "":
                    row_has = True
                    col_has_data.add(c_idx)
            non_empty_by_row[r_idx] = row_has
            if row_has:
                last_non_empty_row = r_idx

        empty_rows = [r for r in range(2, last_non_empty_row) if not non_empty_by_row.get(r, False)]
        trailing_empty_rows = max(0, ws.max_row - last_non_empty_row)
        empty_columns = [headers[c] for c in sorted(headers) if c not in col_has_data]

        changes: List[Dict[str, Any]] = []
        ambiguous_cells: List[Dict[str, Any]] = []

        for r_idx in range(2, last_non_empty_row + 1):
            if not non_empty_by_row.get(r_idx, False):
                continue
            for c_idx, h_name in headers.items():
                orig_val = ws.cell(row=r_idx, column=c_idx).value
                if orig_val is None:
                    continue
                if isinstance(orig_val, str) and orig_val.lstrip().startswith("="):
                    formula_cells_count += 1
                    continue  # Tuyệt đối không đụng vào công thức Excel

                cur_val: Any = orig_val
                reasons: List[str] = []

                # Bước 1: Chuyển mã TCVN3 / VNI & dọn khoảng trắng nếu là chuỗi
                if isinstance(cur_val, str):
                    conv_val, enc_used = convert_legacy_vn_to_unicode(cur_val)
                    if enc_used:
                        cur_val = conv_val
                        reasons.append(f"Chuyển bảng mã {enc_used} → Unicode")

                    ws_cleaned = clean_text_whitespace(cur_val)
                    if ws_cleaned != cur_val:
                        cur_val = ws_cleaned
                        reasons.append("Xóa khoảng trắng thừa")

                # Bước 2: Chuẩn hóa theo ngữ nghĩa cột
                ctype = col_types[c_idx]
                amb_reason: Optional[str] = None
                type_reason: Optional[str] = None

                if ctype == "price":
                    cur_val, type_reason, amb_reason = _clean_price_value(cur_val)
                elif ctype == "date":
                    cur_val, type_reason, amb_reason = _clean_date_value(cur_val)
                elif ctype == "phone":
                    cur_val, type_reason, amb_reason = _clean_phone_value(cur_val)
                elif ctype == "cccd":
                    cur_val, type_reason, amb_reason = _clean_cccd_value(cur_val)
                elif ctype == "mst":
                    cur_val, type_reason, amb_reason = _clean_mst_value(cur_val)

                if type_reason:
                    reasons.append(type_reason)

                cell_coord = openpyxl.utils.get_column_letter(c_idx) + str(r_idx)

                if amb_reason:
                    ambiguous_cells.append(
                        {
                            "row": r_idx,
                            "col": c_idx,
                            "cell": cell_coord,
                            "column_name": h_name,
                            "value": _display_val(orig_val),
                            "reason": amb_reason,
                        }
                    )

                if cur_val != orig_val or type(cur_val) is not type(orig_val):
                    changes.append(
                        {
                            "change_id": f"R{r_idx}C{c_idx}",
                            "row": r_idx,
                            "col": c_idx,
                            "cell": cell_coord,
                            "column_name": h_name,
                            "column_type": ctype,
                            "old_value": _display_val(orig_val),
                            "old_type": type(orig_val).__name__,
                            "new_value": cur_val,
                            "new_display": _display_val(cur_val),
                            "new_type": type(cur_val).__name__,
                            "reason": "; ".join(reasons) if reasons else "Chuẩn hóa giá trị",
                        }
                    )

        # Bước 3: Phát hiện dòng trùng lặp theo cột khóa
        chosen_key = key_column.strip() or _auto_detect_key_column(headers)
        duplicate_groups: List[Dict[str, Any]] = []
        if chosen_key:
            key_col_idx = next((idx for idx, h in headers.items() if h.lower() == chosen_key.lower()), None)
            if key_col_idx is not None:
                seen: Dict[str, List[int]] = {}
                for r_idx in range(2, last_non_empty_row + 1):
                    kv = ws.cell(row=r_idx, column=key_col_idx).value
                    if kv is not None and str(kv).strip():
                        k_norm = str(kv).strip()
                        seen.setdefault(k_norm, []).append(r_idx)
                for k_val, rows_list in seen.items():
                    if len(rows_list) > 1:
                        duplicate_groups.append(
                            {
                                "key_column": headers[key_col_idx],
                                "key_value": k_val,
                                "rows": rows_list,
                            }
                        )

        return {
            "file": clean_name,
            "sheet": sheet_name,
            "file_sha256": file_sha256,
            "total_data_rows": max(0, last_non_empty_row - 1),
            "key_column_used": chosen_key,
            "changes": changes,
            "ambiguous_cells": ambiguous_cells,
            "duplicate_groups": duplicate_groups,
            "empty_rows": empty_rows,
            "trailing_empty_rows": trailing_empty_rows,
            "empty_columns": empty_columns,
            "merged_ranges_count": merged_ranges_count,
            "formula_cells_count": formula_cells_count,
            "max_col": max_col,
        }
    finally:
        wb.close()


def apply_clean_excel(
    cfg: AppConfig,
    filename: str,
    sheet_name: str,
    key_column: str = "",
    selected_change_ids: Optional[List[str]] = None,
    remove_empty_rows: bool = False,
    expected_sha256: str = "",
) -> Dict[str, Any]:
    """
    Áp dụng các thay đổi làm sạch vào file Excel sau khi chụp Checkpoint.
    Nếu expected_sha256 được truyền (từ bước xem trước), từ chối nếu file trên đĩa đã bị sửa khác đi.
    """
    clean_name, target_path = _resolve_excel_path(cfg, filename)
    if expected_sha256 and _sha256_file(target_path) != expected_sha256:
        raise ValueError(
            f"File '{clean_name}' đã bị thay đổi trên đĩa sau khi quét xem trước. "
            "Vui lòng bấm 'Quét & Xem Trước Thay Đổi' lại để duyệt đúng dữ liệu mới nhất!"
        )
    preview = preview_clean_excel(cfg, filename, sheet_name, key_column=key_column)

    changes_to_apply = preview["changes"]
    if selected_change_ids is not None:
        allowed = set(selected_change_ids)
        changes_to_apply = [c for c in changes_to_apply if c["change_id"] in allowed]

    rows_to_delete = sorted(preview["empty_rows"], reverse=True) if remove_empty_rows else []

    if not changes_to_apply and not rows_to_delete:
        return {
            "ok": True,
            "applied_count": 0,
            "deleted_empty_rows": 0,
            "checkpoint_id": None,
            "file": clean_name,
            "sheet": sheet_name,
        }

    try:
        wb = openpyxl.load_workbook(target_path)
    except PermissionError as exc:
        raise PermissionError(
            f"File '{clean_name}' đang được mở. Vui lòng đóng Excel trước khi áp dụng làm sạch!"
        ) from exc

    cp_meta = create_checkpoint(
        paths=[target_path],
        label=f"Làm sạch Excel: {clean_name} [{sheet_name}]",
        backup_dir=cfg.checkpoint_path,
    )
    cp_id = cp_meta["checkpoint_id"]

    try:
        ws = wb[sheet_name]
        for ch in changes_to_apply:
            cell = ws.cell(row=ch["row"], column=ch["col"])
            cell.value = ch["new_value"]
            # Giữ định dạng Text cho SĐT / CCCD / MST để Excel không tự cắt số 0 đầu khi mở lại
            if ch["column_type"] in ("phone", "cccd", "mst") and isinstance(ch["new_value"], str):
                cell.number_format = "@"
            elif ch["column_type"] == "price" and isinstance(ch["new_value"], int):
                cell.number_format = "#,##0"

        for r_idx in rows_to_delete:
            ws.delete_rows(r_idx, 1)

        wb.save(target_path)
    except PermissionError as exc:
        wb.close()
        delete_checkpoint(cp_id, cfg.checkpoint_path)
        raise PermissionError(
            f"Không thể lưu '{clean_name}' vì file đang được mở trong Excel!"
        ) from exc
    except Exception:
        wb.close()
        delete_checkpoint(cp_id, cfg.checkpoint_path)
        raise

    wb.close()
    try:
        record_post_write(cp_id, cfg.checkpoint_path)
    except Exception:
        pass

    return {
        "ok": True,
        "applied_count": len(changes_to_apply),
        "deleted_empty_rows": len(rows_to_delete),
        "checkpoint_id": cp_id,
        "file": clean_name,
        "sheet": sheet_name,
    }
