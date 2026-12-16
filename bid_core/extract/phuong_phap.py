"""Nhận diện hình thức, phương thức và phương pháp đánh giá E-HSDT (hạng mục 1.5).

Tất định: E-BDL do Hệ thống sinh có dòng cố định "Phương pháp đánh giá E-HSDT là: - Đánh giá về kỹ thuật: ..."
và Mục 3, Mục 4 Chương III ghi phương pháp đã chọn. Code đọc các dòng đó, giữ `block_id` + `quote` (nguyên văn
khối) làm bằng chứng, đối chiếu các nguồn với nhau. Hai nguồn lệch nhau hoặc không thấy thì `needs_review`.

MVP chỉ xử lý kỹ thuật đạt/không đạt: HSMT chấm điểm kỹ thuật thì báo "ngoài phạm vi".
Câu mẫu "Sử dụng tiêu chí đạt/không đạt hoặc phương pháp chấm điểm..." là chỉ dẫn của mẫu, không phải lựa chọn.
"""

from __future__ import annotations

import re

from .goi import GoiDaParse

KY_THUAT = {"dat_khong_dat": "Đạt/không đạt", "cham_diem": "Chấm điểm"}
TAI_CHINH = {"gia_thap_nhat": "Giá thấp nhất", "gia_danh_gia": "Giá đánh giá",
             "ket_hop_ky_thuat_gia": "Kết hợp kỹ thuật và giá", "gia_co_dinh": "Giá cố định"}
PHUONG_THUC = {"mot_giai_doan_mot_tui": "Một giai đoạn một túi hồ sơ",
               "mot_giai_doan_hai_tui": "Một giai đoạn hai túi hồ sơ",
               "hai_giai_doan_mot_tui": "Hai giai đoạn một túi hồ sơ",
               "hai_giai_doan_hai_tui": "Hai giai đoạn hai túi hồ sơ"}

_SO = r"(?:một|hai|01|02|1|2)"


def _so(s: str) -> str:
    return "mot" if s.lower() in ("một", "01", "1") else "hai"


def _ky_thuat_cua(text: str) -> str | None:
    t = text.lower()
    if re.search(r"chấm\s*điểm|thang\s*điểm", t):
        return "cham_diem"
    if re.search(r"đạt\s*[/,]\s*không\s*đạt|“\s*đạt\s*”\s*,\s*“\s*không\s*đạt\s*”", t):
        return "dat_khong_dat"
    return None


def _tai_chinh_cua(text: str) -> str | None:
    t = text.lower()
    if "kết hợp" in t and "giá" in t:
        return "ket_hop_ky_thuat_gia"
    for k, pat in (("gia_danh_gia", r"giá\s*đánh\s*giá"), ("gia_thap_nhat", r"giá\s*thấp\s*nhất"),
                   ("gia_co_dinh", r"giá\s*cố\s*định")):
        if re.search(pat, t):
            return k
    return None


# (trường, mẫu dòng, hàm đọc giá trị, độ mạnh nguồn). Mẫu chỉ khớp dòng khai báo, không khớp câu chỉ dẫn.
_LUAT = [
    ("ky_thuat", re.compile(r"đánh giá về kỹ thuật\s*:\s*(.+)", re.IGNORECASE), _ky_thuat_cua, "E-BDL"),
    ("tai_chinh", re.compile(r"đánh giá về tài chính\s*:\s*(.+)", re.IGNORECASE), _tai_chinh_cua, "E-BDL"),
    ("nang_luc", re.compile(r"đánh giá về năng lực và kinh nghiệm\s*:\s*(.+)", re.IGNORECASE), _ky_thuat_cua, "E-BDL"),
    ("ky_thuat", re.compile(r"^\s*phương pháp đánh giá\s*:\s*(.+)", re.IGNORECASE), _ky_thuat_cua, "Mục 3 Chương III"),
    ("ky_thuat", re.compile(r"đánh giá theo phương pháp\s+(.+)", re.IGNORECASE), _ky_thuat_cua, "Mục 3 Chương III"),
    ("ky_thuat", re.compile(r"sử dụng (?:phương pháp đánh giá theo )?tiêu chí\s+(.{0,40}?(?:đạt|điểm).{0,40})", re.IGNORECASE),
     _ky_thuat_cua, "Mục 3 Chương III"),
    ("tai_chinh", re.compile(r"chọn phương pháp đánh giá về giá\s*:\s*(.+)", re.IGNORECASE), _tai_chinh_cua,
     "Mục 4 Chương III"),
    ("tai_chinh", re.compile(r"^\s*(?:\d+(?:\.\d+)*\.?\s*)?(phương pháp giá (?:thấp nhất|đánh giá))\s*:", re.IGNORECASE),
     _tai_chinh_cua, "Mục 4 Chương III"),
]
_CHI_DAN_MAU = re.compile(r"đạt\s*/\s*không\s*đạt\s+hoặc\s+phương\s+pháp\s+chấm\s+điểm", re.IGNORECASE)
_HINH_THUC = re.compile(r"hình thức (?:và phương thức )?(?:lựa chọn nhà thầu|LCNT)\s*:\s*(.+?)(?:\s+-\s+|$)", re.IGNORECASE)
_NANG_LUC = re.compile(r"tiêu chuẩn đánh giá về năng lực", re.IGNORECASE)  # câu của Mục 2, không phải kỹ thuật
_PHUONG_THUC = re.compile(rf"(?:phương thức(?: lựa chọn nhà thầu)?\s*:?\s*|theo phương thức\s+|,\s*)"
                          rf"({_SO})\s*giai\s*đoạn\s*,?\s*({_SO})\s*túi\s*hồ\s*sơ", re.IGNORECASE)
_CHAP_NHAN_DUOC = re.compile(r"chấp nhận được.{0,80}?không (?:được )?vượt quá\s*(\d+)\s*%", re.IGNORECASE)


def _bang_chung(k, nguon: str) -> dict:
    return {"block_id": k.block_id, "quote": k.van_ban, "nguon": nguon, "vi_tri": k.nguon}


def nhan_dien(goi: GoiDaParse) -> dict:
    """Trả {ky_thuat, tai_chinh, nang_luc, phuong_thuc, hinh_thuc, chap_nhan_duoc, pham_vi_mvp, needs_review...}.

    Mỗi trường: {gia_tri, bang_chung: [{block_id, quote, nguon}]}; nhiều giá trị khác nhau → `xung_dot`.
    """
    thay: dict[str, dict[str, list[dict]]] = {}
    hinh_thuc: list[dict] = []
    chap_nhan: list[dict] = []
    for k in goi.khoi.values():
        t = " ".join(k.van_ban.split())
        if len(t) > 600:  # đoạn văn dài: chỉ xét câu đầu, tránh câu chỉ dẫn lẫn trong đoạn
            t = t[:600]
        da_ghi: set[tuple[str, str]] = set()
        for truong, pat, doc, nguon in _LUAT:
            m = pat.search(t)
            if not m or _CHI_DAN_MAU.search(t) or _NANG_LUC.search(t[m.start():m.end() + 40]):
                continue
            v = doc(m.group(1))
            if v and (truong, v) not in da_ghi:
                da_ghi.add((truong, v))
                thay.setdefault(truong, {}).setdefault(v, []).append(_bang_chung(k, nguon))
        m = _PHUONG_THUC.search(t)
        if m:
            v = f"{_so(m.group(1))}_giai_doan_{_so(m.group(2))}_tui"
            thay.setdefault("phuong_thuc", {}).setdefault(v, []).append(_bang_chung(k, "E-CDNT/Chương V"))
        m = _HINH_THUC.search(t)
        if m and re.search(r"đấu thầu|chào hàng|chỉ định", m.group(1), re.IGNORECASE):
            hinh_thuc.append({**_bang_chung(k, "Chương V"), "gia_tri": m.group(1).strip()})
        m = _CHAP_NHAN_DUOC.search(t)
        if m:
            chap_nhan.append({**_bang_chung(k, "Mục 3 Chương III"), "nguong_phan_tram": int(m.group(1))})

    out: dict = {}
    ly_do: list[str] = []
    for truong in ("ky_thuat", "tai_chinh", "nang_luc", "phuong_thuc"):
        cac = thay.get(truong, {})
        if not cac:
            out[truong] = {"gia_tri": None, "bang_chung": []}
            if truong != "nang_luc":
                ly_do.append(f"không thấy dòng khai báo {truong.replace('_', ' ')}")
            continue
        # giá trị có nhiều bằng chứng nhất; E-BDL thắng khi hòa
        gia_tri = max(cac, key=lambda v: (len(cac[v]), any(b["nguon"] == "E-BDL" for b in cac[v])))
        out[truong] = {"gia_tri": gia_tri, "bang_chung": [b for v in cac for b in cac[v]]}
        if len(cac) > 1:
            out[truong]["xung_dot"] = sorted(cac)
            ly_do.append(f"{truong.replace('_', ' ')}: các nguồn ghi khác nhau ({', '.join(sorted(cac))})")
    out["hinh_thuc"] = {"gia_tri": hinh_thuc[0]["gia_tri"] if hinh_thuc else None, "bang_chung": hinh_thuc}
    out["chap_nhan_duoc"] = {
        "ap_dung": bool(chap_nhan),
        "nguong_phan_tram": chap_nhan[0]["nguong_phan_tram"] if chap_nhan else None,
        "bang_chung": chap_nhan,
    }
    kt = out["ky_thuat"]["gia_tri"]
    pt = out["phuong_thuc"]["gia_tri"]
    if kt == "cham_diem":
        pham_vi = "ngoai_pham_vi"
        ly_do.append("kỹ thuật chấm điểm: ngoài phạm vi MVP (chỉ xử lý đạt/không đạt)")
    elif kt == "dat_khong_dat" and pt in (None, "mot_giai_doan_mot_tui"):
        pham_vi = "trong_pham_vi"
    elif kt == "dat_khong_dat":
        pham_vi = "ngoai_pham_vi"
        ly_do.append(f"phương thức {PHUONG_THUC.get(pt, pt)}: MVP chỉ làm một giai đoạn một túi")
    else:
        pham_vi = "khong_ro"
    out["pham_vi_mvp"] = pham_vi
    out["needs_review"] = bool(ly_do)
    out["ly_do_xem_lai"] = ly_do
    out["mo_ta"] = mo_ta(out)
    return out


def mo_ta(pp: dict) -> str:
    """Một dòng cho người đọc, ví dụ "Kỹ thuật: Đạt/không đạt; Tài chính: Giá thấp nhất"."""
    parts = []
    for truong, ten, bang in (("ky_thuat", "Kỹ thuật", KY_THUAT), ("tai_chinh", "Tài chính", TAI_CHINH),
                              ("phuong_thuc", "Phương thức", PHUONG_THUC)):
        v = pp.get(truong, {}).get("gia_tri")
        parts.append(f"{ten}: {bang.get(v, 'chưa rõ') if v else 'chưa rõ'}")
    return "; ".join(parts)
