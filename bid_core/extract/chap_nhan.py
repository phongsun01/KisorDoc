"""Kiểm giới hạn "chấp nhận được" trên bảng đáp ứng đã điền (hạng mục 1.8).

Mục 3 Chương III (mẫu TT 79): trong một tiêu chí tổng quát, tiêu chí chi tiết không cơ bản được đánh giá thêm
"chấp nhận được" nhưng không vượt quá N% (thường 30%) tổng số tiêu chí chi tiết; tiêu chí cơ bản chỉ đạt/không đạt.
Code đọc cột "Đánh giá" của sheet TSKT_SoSanh mà nhà thầu đã điền, đếm theo nhóm, so với ngưỡng đọc được từ HSMT
(1.5). Đây là cờ cho người duyệt, không phải kết luận đạt/không đạt của tổ chuyên gia.

Giả định: một nhóm = (mã phần, nhóm yêu cầu của Chương V: yêu cầu chung / cấu hình / kỹ thuật / dịch vụ). HSMT có
bảng tiêu chí tổng quát khác thì người duyệt đối chiếu lại.
"""

from __future__ import annotations

import json
from pathlib import Path

from .goi import parsed_dir_of

CHAP_NHAN = "chấp nhận được"
KHONG_AP_DUNG = "không áp dụng"


def _doc_bang(path: Path) -> list[dict]:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if "TSKT_SoSanh" not in wb.sheetnames:
        raise ValueError(f"{path.name} không có sheet TSKT_SoSanh")
    rows = list(wb["TSKT_SoSanh"].iter_rows(values_only=True))
    wb.close()
    hdr = [str(h or "") for h in rows[0]]
    ci = {k: next(i for i, h in enumerate(hdr) if h.startswith(k))
          for k in ("STT", "Mã phần", "Nhóm yêu cầu", "Tên thông số", "Đánh giá", "block_id")}
    out = []
    for r in rows[1:]:
        if not any(r):
            continue
        out.append({"stt": r[ci["STT"]], "ma_phan": r[ci["Mã phần"]] or "", "nhom": r[ci["Nhóm yêu cầu"]] or "",
                    "tham_so": r[ci["Tên thông số"]] or "", "danh_gia": str(r[ci["Đánh giá"]] or "").strip(),
                    "block_id": r[ci["block_id"]] or ""})
    return out


def kiem(pkg_dir: str | Path, file: str | Path | None = None) -> dict:
    """Đọc TSKT_SO_SANH.xlsx đã điền (mặc định trong `_parsed/extract/`), trả các nhóm vượt ngưỡng và dòng sai loại."""
    ed = parsed_dir_of(pkg_dir) / "extract"
    kq = json.loads((ed / "ket_qua.json").read_text(encoding="utf-8"))
    pp = kq.get("phuong_phap_danh_gia") or {}
    cn = pp.get("chap_nhan_duoc") or {}
    nguong = cn.get("nguong_phan_tram")
    co_ban: set[str] = {y["block_id"] for y in kq["yeu_cau"]
                        if y.get("loai_tieu_chi") == "co_ban" or y.get("loai") == "dieu_kien_loai_tru"}
    dong = _doc_bang(Path(file) if file else ed / "TSKT_SO_SANH.xlsx")

    nhom: dict[tuple[str, str], dict] = {}
    sai_loai, chua_danh_gia = [], 0
    for d in dong:
        dg = d["danh_gia"].lower()
        if not dg:
            chua_danh_gia += 1
            continue
        if dg.startswith(KHONG_AP_DUNG):
            continue
        g = nhom.setdefault((d["ma_phan"], d["nhom"]), {"ma_phan": d["ma_phan"], "nhom": d["nhom"], "so_dong": 0,
                                                        "chap_nhan_duoc": 0, "stt": []})
        g["so_dong"] += 1
        if dg.startswith(CHAP_NHAN):
            g["chap_nhan_duoc"] += 1
            g["stt"].append(d["stt"])
            if d["block_id"] in co_ban:
                sai_loai.append({**d, "ly_do": "tiêu chí cơ bản/điều kiện loại trừ chỉ được đạt hoặc không đạt"})
            elif cn and not cn.get("ap_dung"):
                sai_loai.append({**d, "ly_do": "không thấy HSMT cho áp dụng tiêu chí chấp nhận được"})
    vuot = []
    for g in nhom.values():
        g["ty_le_phan_tram"] = round(100 * g["chap_nhan_duoc"] / g["so_dong"], 1)
        if nguong is not None and g["chap_nhan_duoc"] * 100 > nguong * g["so_dong"]:
            vuot.append(g)
    out = {
        "ma_tbmt": kq["ma_tbmt"], "nguong_phan_tram": nguong,
        "nguon_nguong": (cn.get("bang_chung") or [{}])[0].get("block_id"),
        "nhom": sorted(nhom.values(), key=lambda g: (g["ma_phan"], g["nhom"])),
        "nhom_vuot_nguong": vuot, "dong_sai_loai": sai_loai, "so_dong_chua_danh_gia": chua_danh_gia,
        "ghi_chu": [] if nguong is not None else ["không đọc được ngưỡng % từ HSMT: chỉ đếm, không kết luận vượt"],
    }
    if not nhom:
        out["ghi_chu"].append("bảng chưa điền cột Đánh giá: chưa có gì để kiểm")
    out["can_xem"] = bool(vuot or sai_loai or nguong is None)
    (ed / "kiem_chap_nhan_duoc.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    return out
