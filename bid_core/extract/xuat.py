"""Xuất bảng đáp ứng nháp (hạng mục 1.8, bản đầu).

- Luôn xuất `TSKT_SO_SANH.xlsx` theo quy chuẩn bóc tách: Checklist_NopThau, Audit_LamRo_HSMT, TSKT_SoSanh
  (12 cột chuẩn + cột kiểm), thêm Can_xem_lai và Yeu_cau.
- Sheet đầu `Can_xem` gom riêng việc người duyệt phải xem: yêu cầu `needs_review` (quote lệch, tin cậy thấp...),
  cờ chặn/cần xem, khối chưa gắn yêu cầu ưu tiên cao/trung bình. Dòng còn lại đã qua kiểm của code.
- HSMT có mẫu bảng đáp ứng riêng (ví dụ Mẫu số 21C) thì xuất thêm mỗi phần một file đúng bố cục mẫu đó.
Cột "Đề xuất chào" và "Đánh giá" để trống cho nhà thầu điền; code không tự kết luận đạt/không đạt.
"""

from __future__ import annotations

import re
import shutil
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from . import checklist
from .chuan_hoa import hien_thi
from .co import MUC_MO_TA
from .duyet import doc_quyet_dinh, ma_dong
from .goi import GoiDaParse

NHOM_YC = {"yeu_cau_chung": "Yêu cầu chung", "cau_hinh": "Cấu hình", "ky_thuat": "Kỹ thuật",
           "dich_vu_bao_hanh": "Dịch vụ & Bảo hành"}
NHOM_KY_THUAT = tuple(NHOM_YC)
TANG = {"A_truoc_dong_thau": "Tầng A - Trước đóng thầu", "B_doi_chieu_ky_hd": "Tầng B - Đối chiếu & Ký HĐ",
        "C_loai_thang": "Tầng C - Lỗi loại thẳng"}
HINH_THUC = {"webform": "Webform", "scan": "Scan đính kèm", "doi_chieu": "Bản gốc đối chiếu",
             "cam_ket": "Cam kết", "khong_nop": "Không nộp (đáp ứng bằng hàng hóa)"}
TOAN_TU = {"co": "Bắt buộc", "khong": "Không được", "bao_phu": "Min-Max", "trong_khoang": "Min-Max",
           "thuoc_danh_sach": "Thuộc danh sách"}
NHAN_21C = {"yeu_cau_chung": "Yêu cầu chung", "cau_hinh": "Yêu cầu cấu hình", "ky_thuat": "Yêu cầu kỹ thuật",
            "dich_vu_bao_hanh": "Các điều kiện khác (dịch vụ, bảo hành)"}
QUYET_DINH = ["Đúng", "Sai", "Sửa: ", "Hỏi CĐT: "]  # gợi ý cột quyết định ở Can_xem; vẫn gõ tự do được
DANH_GIA = ["Đạt", "Chấp nhận được", "Không đạt", "Cần làm rõ", "Không áp dụng (ghi lý do)"]
LOAI_CO = {
    "nhan_hieu_cu_the": "Nhãn hiệu cụ thể", "xuat_xu_cu_the": "Xuất xứ cụ thể / nhóm nước",
    "tuong_duong_thieu_noi_ham": "\"Tương đương\" thiếu nội hàm", "giay_phep_ban_hang": "Giấy phép bán hàng",
    "ho_so_ngoai_webform": "Hồ sơ ngoài webform", "khac": "Khác / hạn chế cạnh tranh",
    "bao_dam_du_thau_mau_thuan": "Mâu thuẫn bảo đảm dự thầu", "mau_04_thieu_tt134": "Mẫu 04A chưa theo TT 134",
    "phu_tung_bao_gia_an": "Phụ tùng / báo giá ẩn", "chi_phi_an_tron_goi": "Chi phí ẩn / điều chỉnh giá",
    "tien_do_dich_vu_dinh_tinh": "Tiến độ dịch vụ định tính",
    "mua_them_thieu_so_luong": "Tùy chọn mua thêm thiếu khối lượng",
    "phuong_phap_bi_loai": "Phương pháp đánh giá không phù hợp",
    "vuot_30_chap_nhan_duoc": "Tiêu chí \"chấp nhận được\" vượt 30%",
    "lech_cau_truc_tieu_chuan": "Lệch cấu trúc tiêu chuẩn kỹ thuật",
}

_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_HDR_FONT = Font(bold=True, color="FFFFFF")
_WRAP = Alignment(vertical="top", wrap_text=True)
_FILL = {"chan": "F8CBAD", "can_xem": "FFF2CC", "tham_khao": "E2EFDA", "review": "FCE4D6"}
_FORMULA_DANGER_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def _safe_append(ws, row_values: list) -> None:
    """Ghi 1 dòng vào worksheet và khóa các ô chuỗi bắt đầu bằng =, +, -, @, tab, CR để chống Formula Injection."""
    if not row_values:
        ws.append([])
        return
    r_idx = ws.max_row + 1
    if ws.max_row == 1 and ws.max_column == 1 and ws.cell(row=1, column=1).value is None:
        r_idx = 1
    for c_idx, val in enumerate(row_values, 1):
        cell = ws.cell(row=r_idx, column=c_idx)
        if isinstance(val, str):
            stripped = val.lstrip(" ")
            if val.startswith(_FORMULA_DANGER_PREFIXES) or stripped.startswith(_FORMULA_DANGER_PREFIXES):
                cell.value = val
                cell.data_type = "s"
                cell.quotePrefix = True
                continue
        cell.value = val


def _norm_key_part(v: object) -> str:
    if v is None:
        return ""
    return re.sub(r"\s+", " ", str(v)).strip()


_BRACKET_BID_RE = re.compile(r"\[([^\[\]]+)\]\s*$")


def _extract_block_id_from_nguon(nguon: object) -> str:
    s = _norm_key_part(nguon)
    m = _BRACKET_BID_RE.search(s)
    return m.group(1).strip() if m else s


def _extract_yc_block_id(ma: str) -> str | None:
    if not ma.startswith("yc:") or "|" not in ma:
        return None
    return ma[3:].split("|", 1)[0].strip() or None


def _text_sim(a: object, b: object) -> float:
    sa = _norm_key_part(a).lower()
    sb = _norm_key_part(b).lower()
    if not sa and not sb:
        return 1.0
    if not sa or not sb:
        return 0.0
    return SequenceMatcher(None, sa, sb).ratio()


def _sao_luu_truoc_ghi_de(path: Path, max_keep: int = 10) -> Path | None:
    """Sao lưu file Excel cũ trước khi ghi đè: giữ `.prev.xlsx` và xoay vòng nhiều đời trong `_backups/`."""
    if not path.is_file():
        return None
    prev_path = path.with_name(f"{path.stem}.prev{path.suffix}")
    shutil.copy2(path, prev_path)

    bdir = path.parent / "_backups"
    bdir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    seq = 1
    while True:
        cand = bdir / f"{path.stem}_{ts}_{seq:02d}{path.suffix}"
        if not cand.exists():
            break
        seq += 1
    shutil.copy2(path, cand)

    existing = sorted(
        bdir.glob(f"{path.stem}_*{path.suffix}"),
        key=lambda p: (p.stat().st_mtime, p.name),
    )
    if max_keep > 0 and len(existing) > max_keep:
        for old_file in existing[: len(existing) - max_keep]:
            old_file.unlink(missing_ok=True)
    return cand


def _doc_du_lieu_nguoi_dung(path: Path) -> dict:
    """Đọc lại toàn bộ phần người dùng đã điền trong `TSKT_SO_SANH.xlsx` cũ (Checklist, TSKT_SoSanh, Can_xem_lai, mồ côi cũ)."""
    saved: dict = {
        "checklist": [],
        "tskt": [],
        "can_xem_lai": [],
        "orphans": [],
        "has_any": False,
    }
    if not path.is_file():
        return saved
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return saved
    try:
        if "Checklist_NopThau" in wb.sheetnames:
            for r in wb["Checklist_NopThau"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 9:
                    continue
                phu_trach = "" if r[6] is None else str(r[6]).strip()
                trang_thai = "" if r[7] is None else str(r[7]).strip()
                han = "" if r[8] is None else str(r[8]).strip()
                if phu_trach or (trang_thai and trang_thai != "[ ]") or han:
                    saved["checklist"].append({
                        "tang": _norm_key_part(r[0]),
                        "noi_dung": _norm_key_part(r[1]),
                        "hinh_thuc": _norm_key_part(r[2]),
                        "nguon": _norm_key_part(r[3]),
                        "block_id": _extract_block_id_from_nguon(r[3]),
                        "quote": _norm_key_part(r[4]),
                        "val": (phu_trach, trang_thai or "[ ]", han),
                        "used": False,
                    })
                    saved["has_any"] = True

        if "TSKT_SoSanh" in wb.sheetnames:
            for r in wb["TSKT_SoSanh"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 14:
                    continue
                de_xuat = "" if r[11] is None else str(r[11]).strip()
                danh_gia = "" if r[12] is None else str(r[12]).strip()
                if de_xuat or danh_gia:
                    saved["tskt"].append({
                        "block_id": _norm_key_part(r[13]),
                        "tham_so": _norm_key_part(r[5]),
                        "gia_tri": _norm_key_part(r[7]),
                        "don_vi": _norm_key_part(r[8]),
                        "quote": _norm_key_part(r[9]),
                        "val": (de_xuat, danh_gia),
                        "used": False,
                    })
                    saved["has_any"] = True

        if "Can_xem_lai" in wb.sheetnames:
            for r in wb["Can_xem_lai"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 8:
                    continue
                qd = "" if r[7] is None else str(r[7]).strip()
                if qd:
                    saved["can_xem_lai"].append({
                        "loai": _norm_key_part(r[0]),
                        "block_id": _norm_key_part(r[2]),
                        "quote": _norm_key_part(r[4]),
                        "val": qd,
                        "used": False,
                    })
                    saved["has_any"] = True

        if "Du_lieu_cu_chua_khop" in wb.sheetnames:
            for r in wb["Du_lieu_cu_chua_khop"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 4:
                    continue
                dl = "" if r[3] is None else str(r[3]).strip()
                if dl:
                    saved["orphans"].append({
                        "sheet": _norm_key_part(r[0]),
                        "khoa": _norm_key_part(r[1]),
                        "noi_dung": _norm_key_part(r[2]),
                        "du_lieu": dl,
                    })
                    saved["has_any"] = True
    finally:
        wb.close()
    return saved



def _khoi_co(c: dict) -> str:
    """Khối của cờ; cờ gộp nhiều khối cùng loại thì liệt kê đủ."""
    ds = c.get("cac_khoi") or [c["block_id"]]
    return ", ".join(ds) if len(ds) <= 6 else ", ".join(ds[:6]) + f" … (+{len(ds) - 6} khối)"

def _sheet(wb: Workbook, title: str, header: list[str], widths: list[int], first: bool = False):
    ws = wb.active if first else wb.create_sheet(title)
    ws.title = title
    _safe_append(ws, header)
    for i, w in enumerate(widths, 1):
        c = ws.cell(row=1, column=i)
        c.fill, c.font = _HDR_FILL, _HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    return ws


def _finish(ws, fill_col: int | None = None) -> None:
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = _WRAP
        if fill_col is not None:
            key = row[fill_col].value
            if key in _FILL:
                for c in row:
                    c.fill = PatternFill("solid", fgColor=_FILL[key])


def _ten_phan(goi: GoiDaParse) -> dict[str, str]:
    return {x.get("code", ""): x.get("name", "") for x in goi.phan_lo}


def _dong_tskt(goi: GoiDaParse, kq: dict) -> list[dict]:
    """Mỗi thông số một dòng; yêu cầu kỹ thuật không có thông số thì một dòng 'Bắt buộc'."""
    ten = _ten_phan(goi)
    rows = []
    for yc in kq["yeu_cau"]:
        nhom_yc = yc["nhom"] if yc["nhom"] in NHOM_KY_THUAT else None
        ts_list = yc.get("thong_so") or []
        if not nhom_yc:  # ngưỡng ngoài kỹ thuật (bảo đảm dự thầu, doanh thu...) không vào bảng so sánh hàng hóa
            continue
        mh = yc.get("mat_hang")
        ten_hh = f"{mh['stt']}. {mh['ten']}" if mh else yc.get("hang_muc") or ""
        base = {
            "ma_phan": yc.get("phan_lo") or "", "ten_phan": ten.get(yc.get("phan_lo") or "", ten_hh),
            "nguon": f"{yc.get('nguon', '')} [{yc['block_id']}]", "yc": yc,
        }
        if not ts_list:
            rows.append({**base, "nhom": NHOM_YC.get(nhom_yc, ""), "nhom_phu": yc.get("nhom_phu") or "",
                         "tham_so": yc["noi_dung"], "toan_tu": "Bắt buộc", "gia_tri": "", "don_vi": "",
                         "nguyen_van": yc["quote"], "block_id": yc["block_id"], "kiem": yc["trang_thai_quote"],
                         "chuan_hoa": ""})
        for ts in ts_list:
            rows.append({**base, "nhom": NHOM_YC.get(ts.get("nhom_yc") or nhom_yc or "", ""),
                         "nhom_phu": ts.get("bo_phan") or yc.get("nhom_phu") or "", "tham_so": ts["tham_so"],
                         "toan_tu": TOAN_TU.get(ts["toan_tu"], ts["toan_tu"]), "gia_tri": ts["gia_tri"],
                         "don_vi": ts.get("don_vi") or "", "nguyen_van": ts["quote"],
                         "block_id": ts.get("block_id") or yc["block_id"], "kiem": ts["trang_thai_quote"],
                         "chuan_hoa": hien_thi(ts["chuan_hoa"]) if ts.get("chuan_hoa") else ""})
    return rows


_UU_TIEN = {"cao": "cao", "trung_binh": "trung bình", "thap": "thấp"}


def _ghop_can_xem(rows: list[list], qd_entries: list[dict]) -> tuple[list[str], list[dict]]:
    """Ghép quyết định cũ vào các dòng `Can_xem` mới:
    - Tầng 1: khớp chính xác `ma` (cột J).
    - Tầng 2: với dòng `yc:<block_id>|<hash>` khi AI trích lại lệch chữ trong `quote`, ghép theo cùng `block_id`
      và độ tương đồng nội dung + nguyên văn cao nhất.
    Trả về `(danh_sach_quyet_dinh_theo_dong, danh_sach_mo_coi)`.
    """
    assigned = [""] * len(rows)
    used_old = [False] * len(qd_entries)

    # Tầng 1: khớp chính xác mã dòng
    for n_idx, r in enumerate(rows):
        ma_new = r[0]
        for o_idx, q in enumerate(qd_entries):
            if not used_old[o_idx] and q["ma"] == ma_new:
                assigned[n_idx] = q["o"]
                used_old[o_idx] = True
                break

    # Tầng 2: khớp theo cùng block_id cho dòng yêu cầu (yc:<block_id>|...) khi quote bị lệch
    candidates: list[tuple[float, int, int]] = []
    for n_idx, r in enumerate(rows):
        if assigned[n_idx]:
            continue
        bid_new = _extract_yc_block_id(r[0])
        if not bid_new:
            continue
        for o_idx, q in enumerate(qd_entries):
            if used_old[o_idx]:
                continue
            bid_old = _extract_yc_block_id(q["ma"])
            if bid_old != bid_new:
                continue
            score = 0.5 * _text_sim(r[3], q.get("noi_dung_dong")) + 0.5 * _text_sim(r[4], q.get("quote_dong"))
            candidates.append((score, -n_idx, -o_idx))

    candidates.sort(reverse=True)
    for _, neg_n, neg_o in candidates:
        n_idx, o_idx = -neg_n, -neg_o
        if assigned[n_idx] or used_old[o_idx]:
            continue
        assigned[n_idx] = qd_entries[o_idx]["o"]
        used_old[o_idx] = True

    orphans: list[dict] = []
    for o_idx, q in enumerate(qd_entries):
        if not used_old[o_idx]:
            orphans.append({
                "sheet": "Can_xem",
                "khoa": q["ma"],
                "noi_dung": f"{_norm_key_part(q.get('noi_dung_dong'))} | {_norm_key_part(q.get('quote_dong'))}".strip(" |"),
                "du_lieu": q["o"],
            })
    return assigned, orphans


def _ghop_checklist(new_rows: list[dict], old_recs: list[dict]) -> list[tuple[str, str, str]]:
    """Ghép dữ liệu đã điền `(Phụ trách, Trạng thái, Hạn)` cho `Checklist_NopThau` qua 2 tầng (chính xác -> cùng Tầng + block_id)."""
    default_val = ("", "[ ]", "")
    assigned: list[tuple[str, str, str] | None] = [None] * len(new_rows)

    for n_idx, r in enumerate(new_rows):
        tang_lbl = _norm_key_part(TANG[r["tang"]])
        bid = _norm_key_part(r["block_id"])
        q_norm = _norm_key_part(r["quote"])
        for rec in old_recs:
            if not rec["used"] and rec["tang"] == tang_lbl and rec["block_id"] == bid and rec["quote"] == q_norm:
                assigned[n_idx] = rec["val"]
                rec["used"] = True
                break

    candidates: list[tuple[float, int, int]] = []
    for n_idx, r in enumerate(new_rows):
        if assigned[n_idx] is not None:
            continue
        tang_lbl = _norm_key_part(TANG[r["tang"]])
        bid = _norm_key_part(r["block_id"])
        hinh_thuc_lbl = HINH_THUC.get(r["hinh_thuc_nop"] or "", "")
        for o_idx, rec in enumerate(old_recs):
            if rec["used"] or rec["tang"] != tang_lbl or rec["block_id"] != bid:
                continue
            score = (
                0.55 * _text_sim(r["noi_dung"], rec["noi_dung"])
                + 0.20 * _text_sim(hinh_thuc_lbl, rec["hinh_thuc"])
                + 0.25 * _text_sim(r["quote"], rec["quote"])
            )
            candidates.append((score, -n_idx, -o_idx))

    candidates.sort(reverse=True)
    for _, neg_n, neg_o in candidates:
        n_idx, o_idx = -neg_n, -neg_o
        if assigned[n_idx] is not None or old_recs[o_idx]["used"]:
            continue
        assigned[n_idx] = old_recs[o_idx]["val"]
        old_recs[o_idx]["used"] = True

    return [v if v is not None else default_val for v in assigned]


def _ghop_tskt(new_rows: list[dict], old_recs: list[dict]) -> list[tuple[str, str]]:
    """Ghép dữ liệu đã điền `(Đề xuất chào, Đánh giá)` cho `TSKT_SoSanh` qua 3 tầng:
    1) Cùng `(block_id, tham_so, quote)`
    2) Cùng `(block_id, tham_so)` (bỏ qua khác biệt quote)
    3) Cùng `block_id` ghép theo độ tương đồng `(tham_so, gia_tri + don_vi, quote)` khi AI diễn đạt lại tên thông số.
    """
    default_val = ("", "")
    assigned: list[tuple[str, str] | None] = [None] * len(new_rows)

    # Tầng 1: khớp đủ block_id + tham_so + quote
    for n_idx, r in enumerate(new_rows):
        bid = _norm_key_part(r["block_id"])
        ts_norm = _norm_key_part(r["tham_so"])
        q_norm = _norm_key_part(r["nguyen_van"])
        for rec in old_recs:
            if not rec["used"] and rec["block_id"] == bid and rec["tham_so"] == ts_norm and rec["quote"] == q_norm:
                assigned[n_idx] = rec["val"]
                rec["used"] = True
                break

    # Tầng 2: khớp cùng block_id + tham_so (không phân biệt hoa thường, bỏ qua quote)
    for n_idx, r in enumerate(new_rows):
        if assigned[n_idx] is not None:
            continue
        bid = _norm_key_part(r["block_id"])
        ts_low = _norm_key_part(r["tham_so"]).lower()
        for rec in old_recs:
            if not rec["used"] and rec["block_id"] == bid and rec["tham_so"].lower() == ts_low:
                assigned[n_idx] = rec["val"]
                rec["used"] = True
                break

    # Tầng 3: cùng block_id khi AI sửa nhẹ cả quote lẫn tên thông số
    rem_new_by_bid: dict[str, list[int]] = {}
    for n_idx, r in enumerate(new_rows):
        if assigned[n_idx] is None:
            rem_new_by_bid.setdefault(_norm_key_part(r["block_id"]), []).append(n_idx)
    rem_old_by_bid: dict[str, list[int]] = {}
    for o_idx, rec in enumerate(old_recs):
        if not rec["used"]:
            rem_old_by_bid.setdefault(rec["block_id"], []).append(o_idx)

    for bid, n_indices in rem_new_by_bid.items():
        o_indices = rem_old_by_bid.get(bid)
        if not o_indices:
            continue
        single_pair = len(n_indices) == 1 and len(o_indices) == 1
        candidates: list[tuple[float, int, int]] = []
        for n_idx in n_indices:
            r = new_rows[n_idx]
            val_unit_new = f"{r['gia_tri']} {r['don_vi']}".strip()
            for o_idx in o_indices:
                rec = old_recs[o_idx]
                val_unit_old = f"{rec['gia_tri']} {rec['don_vi']}".strip()
                score = (
                    0.50 * _text_sim(r["tham_so"], rec["tham_so"])
                    + 0.30 * _text_sim(val_unit_new, val_unit_old)
                    + 0.20 * _text_sim(r["nguyen_van"], rec["quote"])
                )
                if single_pair or score >= 0.35:
                    candidates.append((score, -n_idx, -o_idx))
        candidates.sort(reverse=True)
        for _, neg_n, neg_o in candidates:
            n_idx, o_idx = -neg_n, -neg_o
            if assigned[n_idx] is not None or old_recs[o_idx]["used"]:
                continue
            assigned[n_idx] = old_recs[o_idx]["val"]
            old_recs[o_idx]["used"] = True

    return [v if v is not None else default_val for v in assigned]


def _ghop_can_xem_lai(new_items: list[tuple[str, str, str]], old_recs: list[dict]) -> list[str]:
    """Ghép cột quyết định cho `Can_xem_lai` qua 2 tầng: `(loai, block_id, quote)` -> `(loai, block_id)`."""
    assigned: list[str | None] = [None] * len(new_items)

    for n_idx, (loai, bid, q) in enumerate(new_items):
        l_n, b_n, q_n = _norm_key_part(loai), _norm_key_part(bid), _norm_key_part(q)
        for rec in old_recs:
            if not rec["used"] and rec["loai"] == l_n and rec["block_id"] == b_n and rec["quote"] == q_n:
                assigned[n_idx] = rec["val"]
                rec["used"] = True
                break

    candidates: list[tuple[float, int, int]] = []
    for n_idx, (loai, bid, q) in enumerate(new_items):
        if assigned[n_idx] is not None:
            continue
        l_n, b_n = _norm_key_part(loai), _norm_key_part(bid)
        for o_idx, rec in enumerate(old_recs):
            if rec["used"] or rec["loai"] != l_n or rec["block_id"] != b_n:
                continue
            candidates.append((_text_sim(q, rec["quote"]), -n_idx, -o_idx))

    candidates.sort(reverse=True)
    for _, neg_n, neg_o in candidates:
        n_idx, o_idx = -neg_n, -neg_o
        if assigned[n_idx] is not None or old_recs[o_idx]["used"]:
            continue
        assigned[n_idx] = old_recs[o_idx]["val"]
        old_recs[o_idx]["used"] = True

    return [v or "" for v in assigned]


def _ghi_sheet_mo_coi(wb: Workbook, orphans: list[dict]) -> None:
    """Nếu còn bất kỳ dòng người dùng đã điền nào không ghép được (ví dụ re-parse mất block_id), lưu vào sheet riêng."""
    deduped: list[dict] = []
    seen_keys: set[tuple[str, str, str, str]] = set()
    for item in orphans:
        sig = (item["sheet"], item["khoa"], item["noi_dung"], item["du_lieu"])
        if sig not in seen_keys:
            seen_keys.add(sig)
            deduped.append(item)
    if not deduped:
        return
    ws = _sheet(
        wb,
        "Du_lieu_cu_chua_khop",
        ["Sheet gốc", "Khóa / block_id", "Nội dung dòng cũ", "Dữ liệu người dùng đã điền"],
        [20, 24, 58, 46],
    )
    for item in deduped:
        _safe_append(ws, [item["sheet"], item["khoa"], item["noi_dung"], item["du_lieu"]])
    _finish(ws)


def _sheet_can_xem(wb: Workbook, kq: dict, co: list[dict], qd_entries: list[dict] | None = None) -> list[dict]:
    """Sheet đầu: chỉ những dòng cần người duyệt quyết định, kèm hướng dẫn ngắn ở đầu sheet.

    Cột J là mã dòng ổn định (`duyet.ma_dong`); quyết định bảng trước được ghép theo mã + dự phòng cùng `block_id`."""
    qd_entries = qd_entries or []
    ws = wb.active
    ws.title = "Can_xem"
    rows = []
    for yc in kq["yeu_cau"]:
        if yc["needs_review"]:
            rows.append([ma_dong("yeu_cau", block_id=yc["block_id"], quote=yc["quote"]), "Yêu cầu cần duyệt", "cao", yc["noi_dung"], yc["quote"],
                         f"{yc.get('nguon', '')} [{yc['block_id']}]", "; ".join(yc["ly_do_xem_lai"]),
                         f"Kiểm lại nội dung, phân loại và nguyên văn ở sheet Yeu_cau ({yc['id']})", "review"])
    for c in co:
        if c["muc"] == "tham_khao":
            continue
        ly_do = c["giai_thich"] + ("" if c["can_cu_da_kiem"] else " (căn cứ pháp lý chưa đối chiếu được)")
        rows.append([ma_dong("co", block_id=c["block_id"], loai_co=c["loai_co"]), "Cờ pháp lý", MUC_MO_TA[c["muc"]], LOAI_CO.get(c["loai_co"], c["loai_co"]), c["quote"][:600],
                     f"{c['nguon']} [{_khoi_co(c)}]", ly_do, c["de_xuat_lam_ro"], c["muc"]])
    pp = kq.get("phuong_phap_danh_gia")
    if pp and pp["needs_review"]:
        bc = (pp["ky_thuat"]["bang_chung"] or [{}])[0]
        rows.insert(0, [ma_dong("pp"), "Phương pháp đánh giá", "cao", pp["mo_ta"], bc.get("quote", "")[:600],
                        f"{bc.get('vi_tri', '')} [{bc.get('block_id', '')}]", "; ".join(pp["ly_do_xem_lai"]),
                        "Đọc E-BDL (Mục 29.1 E-CDNT) và Mục 3, 4 Chương III để chốt phương pháp", "chan"])
    for h in kq["hang_doi_duyet"]:
        if h["uu_tien"] in ("cao", "trung_binh"):
            rows.append([ma_dong("khoi", block_id=h["block_id"]), "Khối chưa gắn yêu cầu", _UU_TIEN[h["uu_tien"]], "Câu có dấu hiệu yêu cầu nhưng chưa trích", h["van_ban"], f"{h['nguon']} [{h['block_id']}]", h["ly_do"],
                         "Nếu là yêu cầu thật: thêm vào bảng; nếu không: ghi \"không phải yêu cầu\"", "can_xem"])
    tieu_de = f"CẦN XEM: {len(rows)} dòng. Chỉ cần duyệt các dòng dưới đây và ghi quyết định ở cột cuối."
    if pp:
        tieu_de += f" Phương pháp đánh giá (code đọc từ E-BDL): {pp['mo_ta']}."
    _safe_append(ws, [tieu_de])
    _safe_append(ws, [("Các sheet khác là bảng đầy đủ để tra cứu: mọi dòng ở đó đã khớp nguyên văn HSMT, trừ dòng tô "
                       "màu cam. Khối ưu tiên thấp nằm ở sheet Can_xem_lai, xem khi có thời gian. Cột cuối ghi: Đúng / Sai / "
                       "\"Sửa: ...\" / \"Hỏi CĐT: ...\"; chưa chắc thì để trống. Cột J là mã dòng của code, đừng sửa: chạy lại "
                       "bảng thì quyết định đã ghi được giữ theo mã này.")])
    ws["A1"].font = Font(bold=True, size=13)
    header = ["STT", "Loại việc", "Mức / Ưu tiên", "Nội dung cần xem", "Nguyên văn E-HSMT", "Nguồn [block_id]",
              "Vì sao cần xem", "Gợi ý xử lý / câu hỏi làm rõ", "Quyết định của người duyệt", "Mã dòng (code)"]
    _safe_append(ws, header)
    for i, w in enumerate([6, 18, 12, 36, 56, 28, 44, 44, 30, 14], 1):
        c = ws.cell(row=3, column=i)
        c.fill, c.font = _HDR_FILL, _HDR_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    seen: dict[str, int] = {}
    for r in rows:  # hai dòng trùng mã (cùng khối, cùng nguyên văn): thêm hậu tố #2, #3
        seen[r[0]] = seen.get(r[0], 0) + 1
        if seen[r[0]] > 1:
            r[0] = f"{r[0]}#{seen[r[0]]}"
    qd_assigned, can_xem_orphans = _ghop_can_xem(rows, qd_entries)
    for i, (r, qd_val) in enumerate(zip(rows, qd_assigned), 1):
        _safe_append(ws, [i, *r[1:-1], qd_val, r[0]])
        for c in ws[ws.max_row]:
            c.alignment = _WRAP
            c.fill = PatternFill("solid", fgColor=_FILL[r[-1]])
    if rows:
        dv = DataValidation(type="list", formula1='"' + ",".join(QUYET_DINH) + '"', allow_blank=True,
                            showErrorMessage=False, promptTitle="Quyết định",
                            prompt="Đúng / Sai / Sửa: <nội dung đúng> / Hỏi CĐT: <câu hỏi làm rõ>. Chưa chắc thì để trống.")
        ws.add_data_validation(dv)
        dv.add(f"I4:I{ws.max_row}")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:J{max(ws.max_row, 3)}"
    return can_xem_orphans


def xuat_tskt_so_sanh(goi: GoiDaParse, kq: dict, co: list[dict], path: Path) -> Path:
    qd_entries = doc_quyet_dinh(path)  # giữ quyết định đã ghi ở bảng trước
    du_lieu_cu = _doc_du_lieu_nguoi_dung(path)
    if path.is_file() and (qd_entries or du_lieu_cu.get("has_any")):
        _sao_luu_truoc_ghi_de(path)

    wb = Workbook()
    orphans: list[dict] = list(du_lieu_cu.get("orphans", []))
    orphans.extend(_sheet_can_xem(wb, kq, co, qd_entries))
    # 1. Checklist
    ws = _sheet(wb, "Checklist_NopThau",
                ["Tầng", "Hạng mục hồ sơ / yêu cầu", "Hình thức nộp", "Nguồn (E-HSMT)", "Yêu cầu nguyên văn",
                 "Tài liệu cần có", "Phụ trách", "Trạng thái", "Hạn", "Mã YC", "Cần xem lại", "Nguồn dòng"],
                [24, 44, 18, 30, 52, 30, 14, 12, 12, 10, 10, 14])
    cl_rows = checklist.lap(goi, kq)
    cl_matched = _ghop_checklist(cl_rows, du_lieu_cu["checklist"])
    for r, (phu_trach, trang_thai, han) in zip(cl_rows, cl_matched):
        tang_lbl = TANG[r["tang"]]
        nguon_lbl = f"{r['nguon']} [{r['block_id']}]"
        _safe_append(ws, [tang_lbl, r["noi_dung"], HINH_THUC.get(r["hinh_thuc_nop"] or "", ""),
                          nguon_lbl, r["quote"], "; ".join(r["tai_lieu_yeu_cau"]),
                          phu_trach, trang_thai, han, r["id"], "Có" if r["needs_review"] else "", r["nguon_dong"]])
    for rec in du_lieu_cu["checklist"]:
        if not rec["used"]:
            pt, tt, h = rec["val"]
            orphans.append({
                "sheet": "Checklist_NopThau",
                "khoa": f"{rec['tang']} | {rec['block_id']}",
                "noi_dung": f"{rec['noi_dung']} | {rec['quote']}".strip(" |"),
                "du_lieu": f"Phụ trách={pt}; Trạng thái={tt}; Hạn={h}",
            })
    _finish(ws)
    # 2. Audit
    ws = _sheet(wb, "Audit_LamRo_HSMT",
                ["STT", "Mức độ", "Nhóm vấn đề", "Nội dung bất thường", "Bằng chứng trích từ E-HSMT",
                 "Căn cứ pháp lý (đã tra law-wiki)", "Đề xuất câu hỏi làm rõ", "Căn cứ đã kiểm?", "Nguồn cờ", "muc"],
                [6, 11, 22, 40, 46, 56, 44, 12, 12, 2])
    for i, c in enumerate(co, 1):
        can_cu = "\n\n".join(
            f"{x['trich_dan']} ({x['trang_thai'] or 'chưa kiểm'}): {x['nguyen_van'][:700]}"
            + (f"\n[sửa đổi: {', '.join(x['sua_doi'])}]" if x.get("sua_doi") else "")
            for x in c["can_cu"]) or "Chưa có căn cứ đã kiểm"
        _safe_append(ws, [i, MUC_MO_TA[c["muc"]], LOAI_CO.get(c["loai_co"], c["loai_co"]), c["giai_thich"],
                          f"{c['quote'][:600]}\n— {c['nguon']} [{_khoi_co(c)}]", can_cu, c["de_xuat_lam_ro"],
                          "Có" if c["can_cu_da_kiem"] else "Chưa", "LLM" if c["nguon_co"] == "llm" else "Luật tất định",
                          c["muc"]])
    _finish(ws, fill_col=9)
    ws.column_dimensions["J"].hidden = True
    # 3. TSKT_SoSanh
    ws = _sheet(wb, "TSKT_SoSanh",
                ["STT", "Mã phần (lô)", "Tên phần (lô) / Hàng hóa", "Nhóm yêu cầu", "Nhóm phụ / Bộ phận",
                 "Tên thông số", "Toán tử", "Giá trị / Ngưỡng E-HSMT", "Đơn vị", "Yêu cầu nguyên văn (E-HSMT)",
                 "Nguồn tham chiếu", "Đề xuất chào thầu (Model + Giá trị + Trang Catalô)",
                 "Đánh giá (Đạt / Chấp nhận được / Không đạt) & Ghi chú", "block_id", "Kiểm quote",
                 "Giá trị chuẩn hóa (code)"],
                [6, 15, 26, 16, 20, 30, 10, 22, 9, 46, 30, 34, 26, 10, 11, 20])
    dong_tskt_list = _dong_tskt(goi, kq)
    tskt_matched = _ghop_tskt(dong_tskt_list, du_lieu_cu["tskt"])
    for i, (r, (de_xuat, danh_gia)) in enumerate(zip(dong_tskt_list, tskt_matched), 1):
        _safe_append(ws, [i, r["ma_phan"], r["ten_phan"], r["nhom"], r["nhom_phu"], r["tham_so"], r["toan_tu"],
                          r["gia_tri"], r["don_vi"], r["nguyen_van"], r["nguon"], de_xuat, danh_gia,
                          r["block_id"], r["kiem"], r["chuan_hoa"]])
    for rec in du_lieu_cu["tskt"]:
        if not rec["used"]:
            dx, dg = rec["val"]
            orphans.append({
                "sheet": "TSKT_SoSanh",
                "khoa": f"{rec['block_id']} | {rec['tham_so']}",
                "noi_dung": rec["quote"],
                "du_lieu": f"Đề xuất={dx}; Đánh giá={dg}".strip("; "),
            })
    if ws.max_row > 1:
        dv = DataValidation(type="list", formula1='"' + ",".join(DANH_GIA) + '"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"M2:M{ws.max_row}")
    _finish(ws)
    review = {r["block_id"] for r in dong_tskt_list if r["yc"]["needs_review"] or r["kiem"] != "khop"}
    for row in ws.iter_rows(min_row=2):
        if row[13].value in review:
            for c in row:
                c.fill = PatternFill("solid", fgColor=_FILL["review"])
    ws.column_dimensions.group("N", "P", hidden=True)  # cột kiểm của code: thu gọn, bấm "+" để mở
    # 4. Can_xem_lai
    ws = _sheet(wb, "Can_xem_lai", ["Loại", "Ưu tiên", "block_id", "Nguồn", "Nội dung / quote", "Lý do", "Mã YC",
                                    "Quyết định của người duyệt"],
                [16, 10, 10, 30, 60, 46, 10, 30])
    cxl_rows_meta: list[list] = []
    for yc in kq["yeu_cau"]:
        if yc["needs_review"]:
            cxl_rows_meta.append(["Yêu cầu cần duyệt", "cao", yc["block_id"], yc.get("nguon", ""), yc["quote"],
                                  "; ".join(yc["ly_do_xem_lai"]), yc["id"]])
    for h in kq["hang_doi_duyet"]:
        cxl_rows_meta.append(["Khối chưa gắn yêu cầu", h["uu_tien"], h["block_id"], h["nguon"], h["van_ban"],
                              h["ly_do"], ""])
    cxl_matched = _ghop_can_xem_lai([(m[0], m[2], m[4]) for m in cxl_rows_meta], du_lieu_cu["can_xem_lai"])
    for meta, qd_val in zip(cxl_rows_meta, cxl_matched):
        _safe_append(ws, [*meta, qd_val])
    for rec in du_lieu_cu["can_xem_lai"]:
        if not rec["used"]:
            orphans.append({
                "sheet": "Can_xem_lai",
                "khoa": f"{rec['loai']} | {rec['block_id']}",
                "noi_dung": rec["quote"],
                "du_lieu": rec["val"],
            })
    _finish(ws)
    # 5. Yeu_cau (đầy đủ)
    ws = _sheet(wb, "Yeu_cau", ["Mã YC", "block_id", "Chunk", "Nhóm", "Loại", "Tiêu chí", "Tầng", "Phần/lô",
                                "Nội dung", "Quote", "Kiểm quote", "Điểm khớp", "Nguồn", "Độ tin cậy", "Cần xem lại"],
                [10, 10, 22, 18, 18, 12, 18, 14, 44, 52, 11, 9, 30, 9, 9])
    for yc in kq["yeu_cau"]:
        _safe_append(ws, [yc["id"], yc["block_id"], yc.get("chunk"), yc["nhom"], yc["loai"], yc.get("loai_tieu_chi"),
                          yc.get("tang_checklist"), yc.get("phan_lo"), yc["noi_dung"], yc["quote"], yc["trang_thai_quote"],
                          yc["diem_khop"], yc.get("nguon"), yc.get("do_tin_cay"), "Có" if yc["needs_review"] else ""])
    _finish(ws)
    # 6. Sheet bảo toàn dữ liệu cũ chưa khớp (nếu có)
    _ghi_sheet_mo_coi(wb, orphans)
    path.parent.mkdir(parents=True, exist_ok=True)
    for w in wb.worksheets[1:]:
        if w.max_row > 1:
            w.auto_filter.ref = f"A1:{get_column_letter(w.max_column)}{w.max_row}"
    wb.save(path)
    return path


# ---------------------------------------------------------------- mẫu bảng đáp ứng của HSMT

_MAU_RE = re.compile(r"^\s*Mẫu\s+số\s+([0-9]+[A-ZĐ]?)", re.IGNORECASE)
_TIEU_DE_BANG_RE = re.compile(r"^\s*BẢNG\b.*ĐÁP\s+ỨNG", re.IGNORECASE)  # bảng tự đặt, không có "Mẫu số"


def _cells(goi: GoiDaParse, tai_lieu: str, bang: int) -> dict[tuple[int, int], str]:
    out: dict[tuple[int, int], str] = {}
    for k in goi.theo_tai_lieu[tai_lieu]:
        if k.bang == bang and k.hang is not None and k.cot is not None:
            key = (k.hang, k.cot)
            out[key] = (out[key] + " " + k.van_ban) if key in out else k.van_ban
    return out


def tim_mau_dap_ung(goi: GoiDaParse) -> dict | None:
    """Tìm bảng đáp ứng kỹ thuật do HSMT tự đưa (cột 'Yêu cầu ... E-HSMT' và '... E-HSDT')."""
    for tl, ds in goi.theo_tai_lieu.items():
        bangs = sorted({k.bang for k in ds if k.bang is not None})
        for b in bangs:
            cells = _cells(goi, tl, b)
            hdr = {c: v for (h, c), v in cells.items() if h == 1}
            low = " | ".join(hdr.values()).lower()
            if not ("e-hsmt" in low and "e-hsdt" in low):
                continue
            first = next(k for k in ds if k.bang == b)
            i0 = goi.vi_tri[first.block_id]
            ten_mau, tieu_de, bang_tt = None, "", None
            for j in range(i0 - 1, max(-1, i0 - 120), -1):
                k = ds[j]
                if k.bang is not None and k.bang != b and bang_tt is None:
                    bang_tt = k.bang
                if k.bang is not None:
                    continue
                m = _MAU_RE.match(k.van_ban)
                if m:
                    ten_mau = f"Mẫu số {m.group(1).upper()}"
                    tieu_de = ds[j + 1].van_ban if j + 1 < len(ds) else ""
                    break
                if _TIEU_DE_BANG_RE.match(k.van_ban) and len(k.van_ban) < 120:
                    ten_mau = tieu_de = k.van_ban.strip().capitalize()
                    break
            if not ten_mau:
                continue
            thong_tin = []
            if bang_tt is not None:
                tt = _cells(goi, tl, bang_tt)
                for h in sorted({h for h, _ in tt if h > 1}):
                    thong_tin.append((tt.get((h, 1), ""), tt.get((h, 2), "")))
            return {"ten_mau": ten_mau, "tieu_de": tieu_de, "tai_lieu": tl, "bang": b,
                    "cot": [hdr[c] for c in sorted(hdr)], "thong_tin_chung": thong_tin}
    return None


def _doc_mau_cu(path: Path) -> dict:
    """Đọc lại cột nhà thầu đã điền (cột C, D) kèm `block_id` trong comment ô B của file mẫu đáp ứng trước đó."""
    saved: dict = {"rows": [], "orphans": [], "has_any": False}
    if not path.is_file():
        return saved
    nhom_labels = set(NHAN_21C.values())
    try:
        wb = load_workbook(path, read_only=False, data_only=True)
    except Exception:
        return saved
    try:
        ws = wb.worksheets[0]
        cur_nhom = ""
        for row_cells in ws.iter_rows(min_row=1):
            if not row_cells or len(row_cells) < 2:
                continue
            v0 = row_cells[0].value
            v1 = _norm_key_part(row_cells[1].value)
            if (v0 is None or str(v0).strip() == "") and v1 in nhom_labels:
                cur_nhom = v1
                continue
            if len(row_cells) < 4 or not isinstance(v0, int):
                continue
            c3 = "" if row_cells[2].value is None else str(row_cells[2].value).strip()
            c4 = "" if row_cells[3].value is None else str(row_cells[3].value).strip()
            if not (c3 or c4):
                continue
            bid = ""
            cmt = row_cells[1].comment
            if cmt and cmt.text and "|" in cmt.text:
                parts = [x.strip() for x in cmt.text.split("|")]
                if len(parts) >= 2:
                    bid = parts[1]
            saved["rows"].append({
                "nhom": cur_nhom,
                "block_id": bid,
                "van_ban": v1,
                "val": (c3, c4),
                "used": False,
            })
            saved["has_any"] = True

        if "Du_lieu_cu_chua_khop" in wb.sheetnames:
            for r in wb["Du_lieu_cu_chua_khop"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 4:
                    continue
                dl = "" if r[3] is None else str(r[3]).strip()
                if dl:
                    saved["orphans"].append({
                        "sheet": _norm_key_part(r[0]),
                        "khoa": _norm_key_part(r[1]),
                        "noi_dung": _norm_key_part(r[2]),
                        "du_lieu": dl,
                    })
                    saved["has_any"] = True
    finally:
        wb.close()
    return saved


def _lay_gia_tri_mau_cu(mau_cu: dict, nhom_lbl: str, bid: str, vb: str) -> tuple[str, str]:
    """Ghép dòng mẫu đáp ứng qua 3 tầng: (nhóm, block_id) -> block_id -> văn bản nguyên văn."""
    vb_norm = _norm_key_part(vb)
    if bid:
        for rec in mau_cu["rows"]:
            if not rec["used"] and rec["block_id"] == bid and rec["nhom"] == nhom_lbl:
                rec["used"] = True
                return rec["val"]
        for rec in mau_cu["rows"]:
            if not rec["used"] and rec["block_id"] == bid:
                rec["used"] = True
                return rec["val"]
    for rec in mau_cu["rows"]:
        if not rec["used"] and rec["van_ban"] == vb_norm and (not rec["nhom"] or rec["nhom"] == nhom_lbl):
            rec["used"] = True
            return rec["val"]
    for rec in mau_cu["rows"]:
        if not rec["used"] and rec["van_ban"] == vb_norm:
            rec["used"] = True
            return rec["val"]
    return ("", "")


def xuat_mau_hsmt(goi: GoiDaParse, kq: dict, mau: dict, out_dir: Path) -> list[Path]:
    """Mỗi phần/lô một file theo bố cục mẫu của HSMT; cột E-HSMT điền nguyên văn, cột E-HSDT để trống."""
    ten = _ten_phan(goi)
    phans = [x.get("code") for x in goi.phan_lo] or [""]
    paths = []
    slug = (re.sub(r"\W+", "", mau["ten_mau"].replace("Mẫu số", "Mau")) if mau["ten_mau"].startswith("Mẫu số")
            else "Bang_dap_ung")
    for ma in phans:
        # Bao gồm cả yêu cầu chung / yêu cầu chưa gắn mã phần (`not y.get("phan_lo")`) để không bị sót khỏi mọi file phần
        yc_phan = [y for y in kq["yeu_cau"] if y["nhom"] in NHOM_KY_THUAT
                   and (not ma or not y.get("phan_lo") or y.get("phan_lo") == ma)
                   and y.get("chunk") in ("04_chuong_v_yeu_cau_chung", "05_chuong_v_tskt")]
        if not yc_phan:
            continue
        p = out_dir / f"{slug}_{ma or 'goi'}.xlsx"
        mau_cu = _doc_mau_cu(p)
        if p.is_file() and mau_cu.get("has_any"):
            _sao_luu_truoc_ghi_de(p)
        wb = Workbook()
        ws = wb.active
        ws.title = slug[:31]
        _safe_append(ws, [f"{mau['ten_mau']} — bản nháp do bid-assistant sinh, nhà thầu kiểm lại trước khi nộp"])
        _safe_append(ws, [mau["tieu_de"]])
        _safe_append(ws, ["Tên Nhà thầu: ..........................................................."])
        if ma:
            _safe_append(ws, [f"Phần/lô: {ma} {ten.get(ma, '')}".strip()])
        _safe_append(ws, [])
        hdr_rows = []
        if mau["thong_tin_chung"]:
            _safe_append(ws, ["1. Thông tin chung về kỹ thuật:"])
            _safe_append(ws, ["STT", "Nội dung", "Thông tin chi tiết"])
            hdr_rows.append(ws.max_row)
            for stt, nd in mau["thong_tin_chung"]:
                _safe_append(ws, [stt, nd, ten.get(ma, "") if "tên hàng hóa" in nd.lower() else ""])
            _safe_append(ws, [])
            _safe_append(ws, ["2. Đáp ứng tiêu chuẩn kĩ thuật chi tiết"])
        _safe_append(ws, mau["cot"])
        hdr_rows.append(ws.max_row)
        stt = 0
        for nhom in NHOM_KY_THUAT:
            # Mỗi dòng HSMT (block_id) một dòng mẫu, ghi nguyên văn cả dòng; các yêu cầu nguyên tử tách từ cùng
            # một dòng gộp lại trong ghi chú.
            theo_khoi: dict[str, list[dict]] = {}
            for y in yc_phan:
                if y["nhom"] == nhom:
                    theo_khoi.setdefault(y["block_id"], []).append(y)
            if not theo_khoi:
                continue
            nhom_lbl = NHAN_21C[nhom]
            _safe_append(ws, ["", nhom_lbl])
            ws.cell(row=ws.max_row, column=2).font = Font(bold=True)
            for bid, ys in theo_khoi.items():
                stt += 1
                k = goi.khoi.get(bid)
                vb = k.van_ban if k else ys[0]["quote"]
                old_c3, old_c4 = _lay_gia_tri_mau_cu(mau_cu, nhom_lbl, bid, vb)
                _safe_append(ws, [stt, vb, old_c3, old_c4])
                c = ws.cell(row=ws.max_row, column=2)
                review = any(y["needs_review"] for y in ys)
                unassigned = bool(ma) and all(not y.get("phan_lo") for y in ys)
                note_extra = (" | CHƯA GẮN PHẦN/LÔ (ÁP DỤNG CHUNG)" if unassigned else "") + (
                    " | CẦN XEM LẠI" if review else ""
                )
                c.comment = Comment(
                    f"{', '.join(y['id'] for y in ys)} | {bid} | {ys[0].get('nguon', '')}{note_extra}",
                    "bid-assistant",
                )
                if review or unassigned:
                    c.fill = PatternFill("solid", fgColor=_FILL["review"])
        for r in hdr_rows:
            for c in ws[r]:
                c.fill, c.font = _HDR_FILL, _HDR_FONT
        for col, w in zip("ABCD", (8, 60, 40, 30)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=hdr_rows[0]):
            for c in row:
                c.alignment = _WRAP
        mau_orphans = list(mau_cu.get("orphans", []))
        for rec in mau_cu["rows"]:
            if not rec["used"]:
                c3, c4 = rec["val"]
                mau_orphans.append({
                    "sheet": slug[:31],
                    "khoa": f"{rec['nhom']} | {rec['block_id']}".strip(" |"),
                    "noi_dung": rec["van_ban"],
                    "du_lieu": f"Đề xuất={c3}; Ghi chú={c4}".strip("; "),
                })
        _ghi_sheet_mo_coi(wb, mau_orphans)
        out_dir.mkdir(parents=True, exist_ok=True)
        wb.save(p)
        paths.append(p)
    return paths
