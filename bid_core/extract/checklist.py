"""Checklist nộp thầu 3 tầng (hạng mục 1.17).

A trước đóng thầu, B đối chiếu và ký hợp đồng, C lỗi loại thẳng. Nguồn:
- Tầng LLM gán cho từng yêu cầu (`tang_checklist`), sửa bằng luật tất định: yêu cầu `dieu_kien_loai_tru` luôn ở C;
  yêu cầu `khong_bat_buoc` không vào C; bảo đảm dự thầu chưa gán tầng vào C.
- Mục 1 Chương III "Đánh giá tính hợp lệ của E-HSDT": phần webform cố định của mẫu, không nằm trong chunk nào nên LLM
  không đọc. Code lấy từng khoản đánh số ("1. Có bảo đảm dự thầu...") làm dòng tầng C, giữ `block_id` + nguyên văn.
Code không kết luận nhà thầu đạt hay không, chỉ liệt kê việc phải làm.
"""

from __future__ import annotations

import re

from .goi import GoiDaParse

TANG = ("A_truoc_dong_thau", "B_doi_chieu_ky_hd", "C_loai_thang")
_MUC1 = re.compile(r"Mục 1\.\s*Đánh giá tính hợp lệ của E-HSDT", re.IGNORECASE)
_HET_MUC1 = re.compile(r"^\s*(?:Mục 2\b|Nhà thầu có E-HSDT hợp lệ)", re.IGNORECASE)
_KHOAN = re.compile(r"^\s*(\d+)\.\s+\S")


def muc1_hop_le(goi: GoiDaParse) -> list[dict]:
    """Các khoản của Mục 1 Chương III: [{block_id, quote, noi_dung}]. Rỗng nếu không thấy mục."""
    out: list[dict] = []
    trong = False
    for k in goi.khoi.values():
        t = " ".join(k.van_ban.split())
        if not trong:
            trong = bool(_MUC1.search(t))
            continue
        if _HET_MUC1.match(t):
            break
        if _KHOAN.match(t):
            out.append({"block_id": k.block_id, "quote": t, "noi_dung": t})
        elif out and not re.match(r"^\d+\s+\D", t):  # đoạn nối tiếp khoản trước (bỏ chú thích chân trang "1 Trường hợp...")
            out[-1]["noi_dung"] += " " + t
    return out


def tang_cua(yc: dict) -> str | None:
    """Tầng checklist sau khi áp luật tất định lên tầng LLM gán."""
    tang = yc.get("tang_checklist")
    if yc.get("loai") == "dieu_kien_loai_tru":
        return "C_loai_thang"
    if yc.get("loai") == "khong_bat_buoc" and tang == "C_loai_thang":
        return None
    if tang is None and yc.get("nhom") == "bao_dam_du_thau":
        return "C_loai_thang"
    return tang


def lap(goi: GoiDaParse, kq: dict) -> list[dict]:
    """Các dòng checklist, sắp theo tầng A, B, C rồi theo thứ tự trong HSMT."""
    vt = goi.vi_tri
    tl = {t: i for i, t in enumerate(goi.theo_tai_lieu)}
    rows = []
    for yc in kq["yeu_cau"]:
        tang = tang_cua(yc)
        if tang:
            rows.append({"tang": tang, "noi_dung": yc["noi_dung"], "block_id": yc["block_id"], "quote": yc["quote"],
                         "nguon": yc.get("nguon", ""), "hinh_thuc_nop": yc.get("hinh_thuc_nop"),
                         "tai_lieu_yeu_cau": yc.get("tai_lieu_yeu_cau", []), "id": yc["id"],
                         "needs_review": yc["needs_review"], "nguon_dong": "LLM" if tang == yc.get("tang_checklist")
                         else "Luật tất định"})
    co_san = {r["block_id"] for r in rows if r["tang"] == "C_loai_thang"}
    for m in muc1_hop_le(goi):
        if m["block_id"] not in co_san:
            rows.append({"tang": "C_loai_thang", "noi_dung": m["noi_dung"], "block_id": m["block_id"],
                         "quote": m["quote"], "nguon": "Mục 1 Chương III (tính hợp lệ E-HSDT)", "hinh_thuc_nop": None,
                         "tai_lieu_yeu_cau": [], "id": "", "needs_review": False, "nguon_dong": "Luật tất định"})
    return sorted(rows, key=lambda r: (TANG.index(r["tang"]), tl.get(r["block_id"].split(":")[0], 99),
                                         vt.get(r["block_id"], 0)))
