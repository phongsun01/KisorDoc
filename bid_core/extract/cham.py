"""Chấm kết quả trích với golden set (bảng gán nhãn `Mau-gan-nhan-golden-set-HSMT-v1.1.xlsx`).

Khớp theo `block_id`: một dòng golden được tính là "bắt được" khi có yêu cầu/thông số trích ra phủ khối đó.
"Sau hàng đợi" tính thêm khối nằm trong hàng đợi duyệt (người duyệt sẽ thấy). Chỉ đọc file golden.

Lệch khối (người dùng chốt 10/12/2026): khi biết thứ tự khối (`vi_tri`), dòng golden không có ở đúng khối vẫn
tính là bắt được nếu máy trích ở khối liền kề (cùng tài liệu, cách ≤ 2 khối) và nguyên văn trùng nội dung
(yêu cầu) hoặc cùng là cờ (cờ). Số dòng lệch khối được báo riêng để sửa parser; recall "dung_khoi" giữ cách cũ.

Cùng nội dung ở hai chỗ của HSMT (người dùng chốt 16/12/2026: tính một lần, chỗ nào cũng được): ô block_id
của golden ghi các khối thay thế nối bằng "|" (vd `M4:27|WF:75.1`); máy trích ở khối nào trong đó cũng tính đúng.
"""

from __future__ import annotations

import re
from pathlib import Path

from .chuan_hoa import chuan_hoa
from .phuong_phap import _ky_thuat_cua, _tai_chinh_cua

LOAI_GOLDEN = {"Bắt buộc": "bat_buoc", "Điều kiện loại trừ": "dieu_kien_loai_tru",
               "Kỹ thuật cốt lõi": "ky_thuat_cot_loi", "Không bắt buộc": "khong_bat_buoc"}
TOAN_TU_GOLDEN = {">=": ">=", "<=": "<=", ">": ">", "<": "<", "=": "=", "bao phủ": "bao_phu",
                  "trong khoảng": "trong_khoang", "thuộc danh sách": "thuoc_danh_sach", "có": "co", "không": "khong"}
_NUM = re.compile(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?|\d+(?:[.,]\d+)?")


def doc_golden(path: str | Path, ma_tbmt: str) -> dict:
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)

    def rows(name: str) -> list[tuple]:
        if name not in wb.sheetnames:
            return []
        return [r for r in wb[name].iter_rows(min_row=2, values_only=True) if r and r[0] == ma_tbmt and r[1]]

    out = {
        "yeu_cau": [{"block_id": str(r[1]).strip(), "quote": r[2] or "", "loai": LOAI_GOLDEN.get(r[4], r[4])}
                    for r in rows("Yeu-cau-bat-buoc")],
        "thong_so": [{"block_id": str(r[1]).strip(), "tham_so": r[2] or "", "toan_tu": TOAN_TU_GOLDEN.get(r[3], r[3]),
                      "gia_tri": str(r[4] or ""), "don_vi": r[5] or ""} for r in rows("Thong-so")],
        "co": [{"block_id": str(r[1]).strip(), "co": r[3] or "", "muc": r[4] or ""} for r in rows("Co-phap-ly")],
        "phuong_phap": next((str(r[3] or "") for r in rows("Danh-sach-HSMT")), ""),
    }
    wb.close()
    return out


def _so(s: str) -> list[float]:
    """Số theo cách viết Việt Nam: dấu chấm phân nghìn (2.500 = 2500), dấu phẩy thập phân (5,5)."""
    out = []
    for x in _NUM.findall(s or ""):
        if re.fullmatch(r"\d{1,3}(?:\.\d{3})+(?:,\d+)?", x):
            x = x.replace(".", "")
        out.append(float(x.replace(",", ".")))
    return sorted(out)


def _khop_chuan_hoa(trich: dict, g: dict) -> bool | None:
    """So thông số trích với golden sau chuẩn hóa ("5 giờ 30 phút" = "5,5 giờ"). None nếu không so được."""
    # Luôn chuẩn hóa lại bằng code hiện hành: `chuan_hoa` lưu trong ket_qua.json có thể từ bản cũ hơn.
    a = chuan_hoa(trich["toan_tu"], trich["gia_tri"], trich.get("don_vi"), trich.get("tham_so", ""))
    b = chuan_hoa(g["toan_tu"], g["gia_tri"], g.get("don_vi") or None, g.get("tham_so", "").split("—")[-1].strip())
    so_duoc = {"so", "danh_sach", "kich_thuoc"}
    if a["trang_thai"] not in so_duoc or b["trang_thai"] not in so_duoc:
        return None
    if a["don_vi"] and b["don_vi"] and a["don_vi"] != b["don_vi"]:
        return False
    gan = lambda x, y: x == y or (x is not None and y is not None and abs(x - y) <= 1e-6 * max(1, abs(y)))
    ds = lambda c: sorted(c["danh_sach"]) if c["danh_sach"] else None
    return (a["toan_tu"] == b["toan_tu"] and gan(a["min"], b["min"]) and gan(a["max"], b["max"])
            and ds(a) == ds(b))


def _khop_thong_so(c: dict, g: dict) -> bool:
    k = _khop_chuan_hoa(c, g)
    if k is not None:
        return k
    return c["toan_tu"] == g["toan_tu"] and _so(c["gia_tri"]) == _so(g["gia_tri"])


def cham_phuong_phap(kq: dict, golden: dict) -> dict | None:
    """So phương pháp đánh giá code nhận diện với cột "Phương pháp đánh giá" của sheet Danh-sach-HSMT."""
    pp, gtext = kq.get("phuong_phap_danh_gia"), golden.get("phuong_phap")
    if not pp or not gtext:
        return None
    g = {"ky_thuat": _ky_thuat_cua(gtext), "tai_chinh": _tai_chinh_cua(gtext)}
    m = {k: pp[k]["gia_tri"] for k in g}
    return {"golden": gtext, "may": pp["mo_ta"], "dung": all(g[k] is None or g[k] == m[k] for k in g)}


_TU = re.compile(r"\w+", re.UNICODE)


def _trung_noi_dung(a: str, b: str, nguong: float = 0.6) -> bool:
    """Tỷ lệ từ của câu ngắn hơn có mặt trong câu dài hơn ≥ ngưỡng."""
    ta, tb = _TU.findall((a or "").lower()), _TU.findall((b or "").lower())
    if not ta or not tb:
        return False
    ngan, dai = (ta, set(tb)) if len(ta) <= len(tb) else (tb, set(ta))
    return sum(t in dai for t in ngan) / len(ngan) >= nguong


def _lien_ke(bid: str, khoi: set[str] | dict, vi_tri: dict | None, khoang: int) -> list[str]:
    """Các khối trong `khoi` nằm cùng tài liệu, cách `bid` không quá `khoang` khối."""
    if not vi_tri or bid not in vi_tri:
        return []
    tl, i = vi_tri[bid]
    return [b for b in khoi if b != bid and b in vi_tri and vi_tri[b][0] == tl and abs(vi_tri[b][1] - i) <= khoang]


def _ids(g: dict) -> list[str]:
    return [b.strip() for b in g["block_id"].split("|") if b.strip()]


def _ty_le(a: int, b: int) -> float | None:
    return round(a / b, 4) if b else None


def cham(kq: dict, golden: dict, vi_tri: dict[str, tuple[str, int]] | None = None, khoang: int = 2) -> dict:
    """`vi_tri`: block_id → (tài liệu, thứ tự khối) để nhận lệch khối; None thì chỉ khớp đúng block_id."""
    phu: dict[str, list[dict]] = {}
    ts_theo_khoi: dict[str, list[dict]] = {}
    for yc in kq["yeu_cau"]:
        phu.setdefault(yc["block_id"], []).append(yc)
        if yc.get("block_id_cuoi"):
            phu.setdefault(yc["block_id_cuoi"], []).append(yc)
        for ts in yc.get("thong_so", []):
            bid = ts.get("block_id") or yc["block_id"]
            phu.setdefault(bid, []).append(yc)
            ts_theo_khoi.setdefault(bid, []).append(ts)
    hang_doi = {h["block_id"] for h in kq.get("hang_doi_duyet", [])}

    # Yêu cầu bắt buộc (mọi loại trong sheet golden)
    sot, sot_sau, lech_yc = [], [], []
    theo_loai: dict[str, list[int]] = {}
    for g in golden["yeu_cau"]:
        hit = any(b in phu for b in _ids(g))
        if not hit:
            gan = [b for i in _ids(g) for b in _lien_ke(i, phu, vi_tri, khoang)
                   if any(_trung_noi_dung(g.get("quote", ""), y.get("quote", "") + " " + y.get("noi_dung", ""))
                          for y in phu[b])]
            if gan:
                hit = True
                lech_yc.append({**g, "may_o_khoi": gan})
        theo_loai.setdefault(g["loai"], [0, 0])
        theo_loai[g["loai"]][1] += 1
        theo_loai[g["loai"]][0] += hit
        if not hit:
            sot.append(g)
            if not any(b in hang_doi for b in _ids(g)):
                sot_sau.append(g)
    n = len(golden["yeu_cau"])
    cot_loi = [g for g in golden["yeu_cau"] if g["loai"] in ("dieu_kien_loai_tru", "ky_thuat_cot_loi")]
    sot_ids = {g["block_id"] for g in sot}

    # Thông số
    ts_hit, ts_sai, ts_sot = 0, [], []
    for g in golden["thong_so"]:
        cands = [c for b in _ids(g) for c in ts_theo_khoi.get(b, [])]
        if not cands:
            ts_sot.append(g)
            continue
        ts_hit += 1
        ok = any(_khop_thong_so(c, g) for c in cands)
        if not ok:
            ts_sai.append({**g, "trich": [{k: c.get(k) for k in ("tham_so", "toan_tu", "gia_tri", "don_vi")}
                                           for c in cands]})

    # Cờ
    co_khoi = {b for c in kq.get("co", []) for b in c.get("cac_khoi") or [c["block_id"]]}
    co_sot, lech_co = [], []
    for g in golden["co"]:
        if any(b in co_khoi for b in _ids(g)):
            continue
        gan = [b for i in _ids(g) for b in _lien_ke(i, co_khoi, vi_tri, khoang)]
        if gan:
            lech_co.append({**g, "may_o_khoi": gan})
        else:
            co_sot.append(g)

    # Cờ máy gắn mà golden không có ở cùng khối hay khối liền kề: ứng viên "cờ sai" (golden chỉ ghi cờ đúng,
    # nên đây là cận trên; người duyệt xác nhận từng dòng). Cờ cùng loại, cùng mức trong một gói (vd mỗi mặt hàng một cờ
    # xuất xứ) tính là một nhóm, liệt kê các khối; riêng loại "khac" mỗi khối là một cờ vì nội dung khác nhau.
    co_golden = {b for g in golden["co"] for b in _ids(g)}
    nhom_thua: dict[tuple, dict] = {}
    for c in kq.get("co", []):
        khoi_c = c.get("cac_khoi") or [c["block_id"]]
        if any(b in co_golden or _lien_ke(b, co_golden, vi_tri, khoang) for b in khoi_c):
            continue
        loai = c.get("loai_co")
        key = (loai, c["block_id"]) if loai == "khac" else (loai, c.get("muc"))
        if key in nhom_thua:
            nhom_thua[key]["cac_khoi"] += [b for b in khoi_c if b not in nhom_thua[key]["cac_khoi"]]
            continue
        nhom_thua[key] = {**{k: c.get(k) for k in ("block_id", "loai_co", "muc", "quote", "giai_thich")},
                          "cac_khoi": list(khoi_c)}
    co_thua = list(nhom_thua.values())

    # Dòng trích ra ở tài liệu golden có gán nhãn mà golden không có (tham khảo: golden còn là bản nháp)
    khoi_golden = {b for g in golden["yeu_cau"] + golden["thong_so"] for b in _ids(g)}
    tai_lieu_golden = {b.split(":")[0] for b in khoi_golden}
    thua = [{"block_id": y["block_id"], "noi_dung": y["noi_dung"]} for y in kq["yeu_cau"]
            if y["block_id"].split(":")[0] in tai_lieu_golden and y["block_id"] not in khoi_golden]

    tk = kq.get("thong_ke", {})
    return {
        "recall_yeu_cau_llm": _ty_le(n - len(sot), n),
        "recall_yeu_cau_sau_hang_doi": _ty_le(n - len(sot_sau), n),
        "recall_loai_tru_va_cot_loi_llm": _ty_le(sum(g["block_id"] not in sot_ids for g in cot_loi), len(cot_loi)),
        "recall_yeu_cau_llm_dung_khoi": _ty_le(n - len(sot) - len(lech_yc), n),
        "lech_khoi": {"yeu_cau": len(lech_yc), "co": len(lech_co)},
        "recall_theo_loai": {k: f"{v[0]}/{v[1]}" for k, v in theo_loai.items()},
        "thong_so": {"golden": len(golden["thong_so"]), "bat_duoc": ts_hit, "sai": len(ts_sai),
                     "ty_le_sai": _ty_le(len(ts_sai), ts_hit)},
        "ty_le_quote_khop": tk.get("ty_le_quote_khop"),
        "quote_khong_khop_ma_khong_needs_review": tk.get("quote_khong_khop_ma_khong_needs_review"),
        "co": {"golden": len(golden["co"]), "bat_duoc": len(golden["co"]) - len(co_sot), "thua": len(co_thua),
               "thua_theo_muc": {m: sum(c["muc"] == m for c in co_thua) for m in ("chan", "can_xem", "tham_khao")}},
        "phuong_phap_danh_gia": cham_phuong_phap(kq, golden),
        "so_yeu_cau_trich": len(kq["yeu_cau"]),
        "chi_tiet": {"yeu_cau_sot": sot, "yeu_cau_sot_sau_hang_doi": sot_sau, "thong_so_sot": ts_sot,
                     "thong_so_sai": ts_sai, "co_sot": co_sot, "co_thua": co_thua, "trich_them_ngoai_golden": thua,
                     "lech_khoi_yeu_cau": lech_yc, "lech_khoi_co": lech_co},
    }
