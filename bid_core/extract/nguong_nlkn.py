"""Ngưỡng năng lực, kinh nghiệm đọc từ Chương III E-HSMT (Mục 2.1 Bảng số 01, Bảng X) bằng code (hạng mục 1.10).

Chỉ đọc Bảng số 01 (nhà thầu không phải nhà sản xuất: đa số nhà thầu TBYT). Mỗi ngưỡng kèm `block_id` + `quote`
nguyên văn để người duyệt kiểm. Không đọc được thì trả `None` (rules engine báo "thiếu dữ liệu", không đoán).
Ngưỡng có thể ghi đè bằng file `_parsed/extract/nguong_nlkn.json` (cùng cấu trúc) khi Bảng X bị vỡ dòng.
"""

from __future__ import annotations

import json
import re

from .goi import GoiDaParse

_SO = re.compile(r"\d{1,3}(?:\.\d{3})+")
_KHONG_HT = re.compile(r"Từ ngày \d{1,2} tháng \d{1,2} năm (\d{4})\s*\(2\).*?không có từ (\d+) hợp đồng trở lên")
_SO_NAM = re.compile(r"của (\d+)\s*\(6\)\s*năm tài chính")
_DOANH_THU = re.compile(r"giá trị tối thiểu là ([\d.\s]+?)\s*\(7\)\s*VND")
_DOANH_THU_X = re.compile(r"giá trị tối thiểu quy định tại bảng X", re.IGNORECASE)
_HD_SO = re.compile(r"hoàn thành tối thiểu (\d+) hợp đồng tương tự")
_HD_TU = re.compile(r"kể từ ngày \d{1,2} tháng \d{1,2} năm (\d{4})\s*\(9\)")
_QUY_MO = re.compile(r"quy mô \(giá trị\) tối thiểu:\s*([\d.\s]+?)\s*VND")
_QUY_MO_X = re.compile(r"quy mô \(giá trị\) tối thiểu quy định tại bảng X", re.IGNORECASE)
_TINH_CHAT = re.compile(r"Có tính chất tương tự:\s*(.+?)(?:\s*\(10\)|$)")
_MA_PHAN = re.compile(r"\b(PP\d{8,})\b")


def _so(s: str) -> int:
    return int(re.sub(r"[^\d]", "", s))


def _bang_01(goi: GoiDaParse) -> list[tuple[str, str]]:
    """Các khối (block_id, văn bản) của Bảng số 01: từ "không phải là nhà sản xuất" đến "là nhà sản xuất"."""
    ids = goi.chunks.get("02_nang_luc_kinh_nghiem", [])
    out, trong = [], False
    for i in ids:
        t = goi.khoi[i].van_ban
        if "Đối với nhà thầu không phải là nhà sản xuất" in t:
            trong = True
        elif trong and "Đối với nhà thầu là nhà sản xuất" in t:
            break
        if trong:
            out.append((i, t))
    return out


def _tim(rx: re.Pattern, khoi: list[tuple[str, str]]):
    for bid, t in khoi:
        m = rx.search(t)
        if m:
            return bid, m
    return None, None


def _nguon(bid, m, gia_tri) -> dict | None:
    return {"gia_tri": gia_tri, "block_id": bid, "quote": m.group(0)} if m else None


def _bang_x(goi: GoiDaParse) -> dict[str, dict]:
    """Bảng X (gói nhiều phần): mã phần → doanh thu bình quân, quy mô HĐ tương tự. Dòng không đủ 3 số thì bỏ."""
    out = {}
    for i in goi.chunks.get("02_nang_luc_kinh_nghiem", []):
        t = goi.khoi[i].van_ban
        for m in _MA_PHAN.finditer(t):
            sau = t[m.end():]
            n = _MA_PHAN.search(sau)
            dong = sau[: n.start()] if n else sau
            gon = re.sub(r"(?<=[\d.])\s+(?=[\d.])", "", dong)  # số bị chèn khoảng trắng: "1.571.428.57 1"
            so = _SO.findall(gon)
            if len(so) < 3:
                continue
            quote = (m.group(0) + dong)[:300].strip()
            out[m.group(1)] = {
                "gia_tri_uoc_tinh": _so(so[0]),
                "doanh_thu": {"gia_tri": _so(so[1]), "block_id": i, "quote": quote},
                "quy_mo": {"gia_tri": _so(so[2]), "block_id": i, "quote": quote},
            }
    return out


def doc_nguong(goi: GoiDaParse) -> dict:
    """Ngưỡng Bảng số 01. `theo_phan` chỉ có khi E-HSMT dẫn sang Bảng X."""
    b = _bang_01(goi)
    r: dict = {"ma_tbmt": goi.ma_tbmt, "bang": "Bảng số 01 (nhà thầu không phải nhà sản xuất)"}
    bid, m = _tim(_KHONG_HT, b)
    r["khong_hoan_thanh"] = m and {"tu_nam": int(m.group(1)), "toi_da_duoi": int(m.group(2)),
                                   "block_id": bid, "quote": m.group(0)}
    bid, m = _tim(_SO_NAM, b)
    r["so_nam_doanh_thu"] = _nguon(bid, m, m and int(m.group(1)))
    bid, m = _tim(_DOANH_THU, b)
    r["doanh_thu"] = _nguon(bid, m, m and _so(m.group(1)))
    bid, m = _tim(_HD_SO, b)
    r["so_hop_dong"] = _nguon(bid, m, m and int(m.group(1)))
    bid, m = _tim(_HD_TU, b)
    r["hop_dong_tu_nam"] = _nguon(bid, m, m and int(m.group(1)))
    bid, m = _tim(_QUY_MO, b)
    r["quy_mo"] = _nguon(bid, m, m and _so(m.group(1)))
    bid, m = _tim(_TINH_CHAT, b)
    r["tinh_chat"] = _nguon(bid, m, m and m.group(1).strip())
    dung_x = _tim(_DOANH_THU_X, b)[1] or _tim(_QUY_MO_X, b)[1]
    r["theo_phan"] = _bang_x(goi) if dung_x else {}
    r["dung_bang_x"] = bool(dung_x)
    return r


def nguong(goi: GoiDaParse, ghi_de: str | None = None) -> dict:
    """`doc_nguong` + ghi đè từ file JSON (người duyệt điền khi code không đọc được)."""
    r = doc_nguong(goi)
    if ghi_de:
        with open(ghi_de, encoding="utf-8") as f:
            gd = json.load(f)
        for k, v in gd.items():
            if k == "theo_phan":
                r["theo_phan"] = {**r["theo_phan"], **v}
            else:
                r[k] = v
        r["ghi_de"] = ghi_de
    return r
