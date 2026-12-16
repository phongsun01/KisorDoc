"""Tra mục Chỉ dẫn nhà thầu (E-CDNT, Chương I) của mẫu E-HSMT ban hành kèm TT 79/2025.

Chương I "chỉ được sử dụng mà không được sửa đổi", nên nhiều cờ đọc HSMT lấy căn cứ ở đây (ví dụ Mục 18.8
E-CDNT Mẫu 4A: bảo đảm dự thầu < 50 triệu thì cam kết trong đơn dự thầu). Đọc thẳng file nguyên văn mẫu
trong law-wiki, không RAG. Trạng thái theo TT 79/2025 kèm ghi chú các lần sửa mẫu.
"""

from __future__ import annotations

import re
from functools import lru_cache

from bid_core.law.corpus import VAN_BAN, clean, law_wiki_dir, load_kho

MAU = {"4A": "raw/tt79-mau-4a.md"}  # mua sắm hàng hóa qua mạng, một giai đoạn một túi
VAN_BAN_MAU = "tt-79-2025"

_DONG_MUC = re.compile(r"^\|\s*(\d+)\.\s*([^|]+?)\s*\|\s*(.*?)\s*\|\s*$")


@lru_cache(maxsize=4)
def _muc_cua(mau: str) -> dict[str, dict]:
    """{số mục: {tieu_de, dong, noi_dung, tieu_muc: {"18.8": nguyên văn}}} từ bảng Chương I."""
    rel = MAU[mau]
    lines = (law_wiki_dir() / rel).read_text(encoding="utf-8-sig").splitlines()
    out: dict[str, dict] = {}
    trong = False
    for i, ln in enumerate(lines, start=1):
        st = ln.strip()
        if st.startswith("**Chương I.") and "CHỈ DẪN NHÀ THẦU" in st:  # tiêu đề viết hoa, không phải mục lục
            trong = True
            continue
        if trong and st.startswith(("**Chương", "Chương")) and "CHỈ DẪN NHÀ THẦU" not in st:
            break
        m = _DONG_MUC.match(st) if trong else None
        if not m:
            continue
        so = m.group(1)
        noi_dung = clean(m.group(3)).rstrip(" |")
        # tiểu mục "18.1. ...", "18.8. ..." nằm cùng ô, cách nhau bằng khoảng trắng
        parts = re.split(rf"(?:^|\s)({so}\.\d+)\.\s", noi_dung)
        tieu_muc = {parts[j]: f"{parts[j]}. {parts[j + 1].strip()}" for j in range(1, len(parts) - 1, 2)}
        out.setdefault(so, {"tieu_de": clean(m.group(2)), "dong": i, "noi_dung": noi_dung, "tieu_muc": tieu_muc})
    return out


def get_muc(mau: str, muc: str | int, tieu_muc: str | int | None = None) -> dict:
    """Nguyên văn Mục (hoặc tiểu mục, ví dụ muc=18, tieu_muc=8 → 18.8) E-CDNT của mẫu E-HSMT."""
    vb = VAN_BAN[VAN_BAN_MAU]
    muc = str(muc)
    ref = f"Mục {muc}{'.' + str(tieu_muc) if tieu_muc is not None else ''} E-CDNT Mẫu số {mau} {vb.ten_ngan}"
    res = {"trich_dan": ref, "van_ban": {"id": vb.id, "ten_ngan": vb.ten_ngan, "trang_thai": vb.trang_thai},
           "canh_bao": list(vb.ghi_chu), "nguon": {"repo": "phongsun01/law-wiki-bidding-v2",
                                                   "commit": load_kho().commit}}
    if mau not in MAU:
        return {**res, "trang_thai": "khong_co", "nguyen_van": None,
                "canh_bao": res["canh_bao"] + [f"Chưa nạp Mẫu số {mau}."]}
    m = _muc_cua(mau).get(muc)
    nv = None
    if m:
        nv = m["noi_dung"] if tieu_muc is None else m["tieu_muc"].get(f"{muc}.{tieu_muc}")
    if not nv:
        return {**res, "trang_thai": "khong_co", "nguyen_van": None,
                "canh_bao": res["canh_bao"] + [f"Không tìm thấy {ref}."]}
    return {**res, "trang_thai": vb.trang_thai, "tieu_de": m["tieu_de"], "nguyen_van": nv,
            "vi_tri": {"file": MAU[mau], "dong": m["dong"]}}
