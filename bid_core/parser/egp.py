"""Nhận diện cấu trúc PDF webform E-HSMT xuất từ e-GP (Mẫu 4A, hàng hóa 1 giai đoạn 1 túi).

Chuyển từ `project-docs/boc-tach-hsmt/split_ehsmt.py` (parse_cover_metadata, detect_pdf_sections,
extract_lots_from_ebdl), chạy trên văn bản trang đã chuẩn hóa thay vì đối tượng PyMuPDF.
"""

from __future__ import annotations

import re

from .pdf_reader import clean_page_text

LOT_CODE_RE = re.compile(r"\bPP\d{8,12}\b")
_LOT_TABLE_HEAD_RE = re.compile(r"mã phần|tên phần|giá trị|số tiền|stt|số tt|E-CDNT|đồng|VND", re.IGNORECASE)

# Các trang đầu là bìa + mục lục: bỏ qua khi dò mốc chương (như script gốc).
TOC_PAGES = 6

COVER_LABELS = {
    "Số hiệu gói thầu và số E-TBMT": "etbmt",
    "Tên gói thầu": "ten_goi_thau",
    "Dự án/dự toán mua sắm": "du_an",
    "Phát hành ngày": "ngay_phat_hanh",
    "Ban hành kèm theo quyết định": "quyet_dinh",
}

# Thứ tự 6 chunk theo quy chuẩn bóc tách (khớp enum `chunk` trong schema v0.2)
CHUNKS = (
    "01_e_bdl",
    "02_nang_luc_kinh_nghiem",
    "03_pham_vi_va_tieu_chuan",
    "04_chuong_v_yeu_cau_chung",
    "05_chuong_v_tskt",
    "06_e_dkct",
)


def parse_cover_metadata(page0: str) -> dict[str, str]:
    """Siêu dữ liệu trang bìa. Không giả định mỗi nhãn một dòng (pypdfium2 có thể gộp nhãn và giá trị)."""
    text = " ".join(ln.strip() for ln in clean_page_text(page0).split("\n") if ln.strip())
    for stop in ("MỤC LỤC", "Chương I. CHỈ DẪN NHÀ THẦU"):
        k = text.find(stop)
        if k >= 0:
            text = text[:k]
    found = sorted((text.find(lbl), lbl) for lbl in COVER_LABELS if text.find(lbl) >= 0)
    meta = {v: "" for v in COVER_LABELS.values()}
    for i, (pos, lbl) in enumerate(found):
        end = found[i + 1][0] if i + 1 < len(found) else len(text)
        meta[COVER_LABELS[lbl]] = text[pos + len(lbl):end].strip(" :")
    m = re.search(r"IB\d{10}", meta["etbmt"]) or re.search(r"IB\d{10}", text)
    meta["ma_tbmt"] = m.group(0) if m else ""
    return meta


_MARKERS = [
    # (khóa, điều kiện khóa trước đã có, regex)
    ("c2_start", None, r"^Chương\s+II\.\s*BẢNG DỮ LIỆU"),
    ("c3_start", None, r"^Chương\s+III\.\s*TIÊU CHUẨN ĐÁNH GIÁ"),
    ("c3_m2_start", "c3_start", r"^Mục\s+2\.\s*Tiêu chuẩn đánh giá về năng lực"),
    ("c3_m3_start", "c3_m2_start", r"^Mục\s+3\.\s*Tiêu chuẩn đánh giá về kỹ thuật"),
    ("c4_start", None, r"^Chương\s+IV[:\.\s]+BIỂU MẪU"),
    ("c4_m02_start", "c4_start", r"^Mẫu số\s+02[AB]\b"),
    ("m04a_page", None, r"^Mẫu số\s+04A\b"),
    ("c5_start", "c4_start", r"^Chương\s+V\.\s*YÊU CẦU VỀ KỸ THUẬT"),
    ("c6_start", "c5_start", r"^Chương\s+VI\.\s*ĐIỀU KIỆN CHUNG CỦA HỢP ĐỒNG"),
    ("c7_start", "c6_start", r"^Chương\s+VII\.\s*ĐIỀU KIỆN CỤ THỂ CỦA HỢP ĐỒNG"),
    ("p3b_c7_start", "c7_start", r"^Chương\s+VII\.\s*ĐIỀU KIỆN CỤ THỂ CỦA THỎA THUẬN KHUNG"),
    ("p4_start", "c7_start", r"^Phần\s+4\.\s*BIỂU MẪU HỢP ĐỒNG"),
]


def detect_markers(pages: list[str]) -> dict[str, int | None]:
    """Trang (0-based) đầu tiên của từng mốc chương/mục."""
    markers: dict[str, int | None] = {k: None for k, _, _ in _MARKERS}
    for i, raw in enumerate(pages):
        if i < TOC_PAGES:
            continue
        for s in (ln.strip() for ln in raw.split("\n")):
            if not s:
                continue
            for key, need, pat in _MARKERS:
                if markers[key] is not None or (need and markers[need] is None):
                    continue
                if not re.match(pat, s, re.IGNORECASE):
                    continue
                if key == "m04a_page" and "BẢO LÃNH DỰ THẦU" not in raw:
                    continue
                markers[key] = i
                break  # một dòng chỉ ứng một mốc (như chuỗi elif của script gốc)
    return markers


def detect_sections_with_warnings(pages: list[str]) -> tuple[dict[str, tuple[int, int]], list[str]]:
    """Khoảng trang 0-based (gồm cả hai đầu) của các phần biến đổi, kèm cảnh báo khi mốc chương ngược thứ tự."""
    n = len(pages)
    m = detect_markers(pages)
    raw_ranges: list[tuple[str, int, int]] = []
    if m["c2_start"] is not None and m["c3_start"] is not None:
        raw_ranges.append(("chuong_2_ebdl", m["c2_start"], m["c3_start"] - 1))
    if m["c3_m2_start"] is not None and m["c3_m3_start"] is not None:
        raw_ranges.append(("chuong_3_muc_2", m["c3_m2_start"], m["c3_m3_start"] - 1))
    if m["c3_m3_start"] is not None and m["c4_start"] is not None:
        raw_ranges.append(("chuong_3_muc_3_4_stub", m["c3_m3_start"], m["c4_start"] - 1))
    if m["c4_start"] is not None and m["c4_m02_start"] is not None:
        raw_ranges.append(("chuong_4_mau_01", m["c4_start"], m["c4_m02_start"] - 1))
    if m["m04a_page"] is not None and n > 0:
        raw_ranges.append(("mau_04a", m["m04a_page"], min(m["m04a_page"] + 2, n - 1)))
    if m["c7_start"] is not None and n > 0:
        end = (m["p4_start"] - 1) if m["p4_start"] is not None else (n - 1)
        raw_ranges.append(("chuong_7_edkct", m["c7_start"], end))
    if m["p3b_c7_start"] is not None and n > 0:
        end = (m["p4_start"] - 1) if m["p4_start"] is not None else (n - 1)
        raw_ranges.append(("phan_3b_ttk", m["p3b_c7_start"], end))

    s: dict[str, tuple[int, int]] = {}
    warns: list[str] = []
    for name, start, end in raw_ranges:
        if start > end:
            warns.append(
                f"Mốc trang phần `{name}` bị ngược thứ tự (trang {start + 1} > {end + 1}): đã loại bỏ khoảng rỗng, cần kiểm tra tay."
            )
            continue
        s[name] = (start, end)
    return s, warns


def detect_sections(pages: list[str]) -> dict[str, tuple[int, int]]:
    """Khoảng trang 0-based, gồm cả hai đầu, của các phần biến đổi (chỉ giữ khoảng trang hợp lệ đầu <= cuối)."""
    return detect_sections_with_warnings(pages)[0]


# Phần webform thuộc chunk nào
SECTION_CHUNK = {
    "chuong_2_ebdl": "01_e_bdl",
    "chuong_3_muc_2": "02_nang_luc_kinh_nghiem",
    "chuong_4_mau_01": "03_pham_vi_va_tieu_chuan",
    "chuong_7_edkct": "06_e_dkct",
    "phan_3b_ttk": "06_e_dkct",
}


def extract_lots(pages: list[str], c2_range: tuple[int, int]) -> list[dict[str, str]]:
    """Mã phần, tên phần, giá trị bảo đảm dự thầu từ E-BDL 18.2."""
    text = "\n".join(clean_page_text(pages[p]) for p in range(c2_range[0], c2_range[1] + 1))
    m = re.search(
        r"^E-CDNT\s+18\.2\s*$(.*?)^(?:E-CDNT\s+18\.4|E-CDNT\s+28\.4|\Z)", text, flags=re.DOTALL | re.MULTILINE
    )
    block = m.group(1) if m else text
    lines = [ln.strip() for ln in block.split("\n") if ln.strip()]
    lots: list[dict[str, str]] = []
    seen: set[str] = set()
    prev_end = 0
    i = 0
    while i < len(lines):
        mm = LOT_CODE_RE.search(lines[i])
        if not mm:
            i += 1
            continue
        code = mm.group(0)
        if code in seen:
            i += 1
            continue
        seen.add(code)
        # Ô tên dài căn giữa theo chiều dọc: đầu tên nằm ở các dòng ngay trước dòng mã phần
        before: list[str] = []
        for k in range(i - 1, max(prev_end, i - 6) - 1, -1):
            ln = lines[k]
            if re.fullmatch(r"\d{1,3}", ln) or re.fullmatch(r"[\d\.]{5,18}", ln) or _LOT_TABLE_HEAD_RE.search(ln):
                break
            before.insert(0, ln)
        name_parts: list[str] = before
        bid_sec = ""
        # Phần còn lại trên cùng dòng (pypdfium2 hay để cả hàng bảng trên một dòng)
        rest = lines[i][mm.end():].strip(" -–:|")
        mt = re.search(r"(?:^|\s)(\d{1,3}(?:\.\d{3}){1,5})$", rest)
        if mt:
            bid_sec, rest = mt.group(1), rest[: mt.start()].strip()
        if rest:
            name_parts.append(rest)
        j = i + 1
        if bid_sec:
            lots.append({"code": code, "name": " ".join(name_parts), "bid_security_vnd": bid_sec})
            i = prev_end = j
            continue
        while j < len(lines) and j < i + 12:
            ln = lines[j]
            if LOT_CODE_RE.search(ln) or ln.startswith("Đối với nhà thầu có tên"):
                break
            if re.fullmatch(r"[\d\.]{5,18}", ln):
                bid_sec = ln
                j += 1
                break
            if not re.fullmatch(r"\d{1,3}", ln):
                name_parts.append(ln)
            j += 1
        lots.append({"code": code, "name": " ".join(name_parts).strip(), "bid_security_vnd": bid_sec})
        i = prev_end = j
    return lots
