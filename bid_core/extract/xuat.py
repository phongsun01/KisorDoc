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


def _next_unique_key(seen: dict[str, int], raw_key: str) -> str:
    seen[raw_key] = seen.get(raw_key, 0) + 1
    return raw_key if seen[raw_key] == 1 else f"{raw_key}#{seen[raw_key]}"


def _doc_du_lieu_nguoi_dung(path: Path) -> dict[str, dict]:
    """Đọc lại toàn bộ phần người dùng đã điền trong `TSKT_SO_SANH.xlsx` cũ (Checklist, TSKT_SoSanh, Can_xem_lai)."""
    saved: dict[str, dict] = {"checklist": {}, "tskt": {}, "can_xem_lai": {}, "has_any": False}
    if not path.is_file():
        return saved
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return saved
    try:
        if "Checklist_NopThau" in wb.sheetnames:
            seen: dict[str, int] = {}
            for r in wb["Checklist_NopThau"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 9:
                    continue
                key = _next_unique_key(
                    seen,
                    f"{_norm_key_part(r[0])}|{_norm_key_part(r[3])}|{_norm_key_part(r[4])}",
                )
                phu_trach = "" if r[6] is None else str(r[6]).strip()
                trang_thai = "" if r[7] is None else str(r[7]).strip()
                han = "" if r[8] is None else str(r[8]).strip()
                if phu_trach or (trang_thai and trang_thai != "[ ]") or han:
                    saved["checklist"][key] = (phu_trach, trang_thai or "[ ]", han)
                    saved["has_any"] = True

        if "TSKT_SoSanh" in wb.sheetnames:
            seen = {}
            for r in wb["TSKT_SoSanh"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 14:
                    continue
                key = _next_unique_key(
                    seen,
                    f"{_norm_key_part(r[13])}|{_norm_key_part(r[5])}|{_norm_key_part(r[9])}",
                )
                de_xuat = "" if r[11] is None else str(r[11]).strip()
                danh_gia = "" if r[12] is None else str(r[12]).strip()
                if de_xuat or danh_gia:
                    saved["tskt"][key] = (de_xuat, danh_gia)
                    saved["has_any"] = True

        if "Can_xem_lai" in wb.sheetnames:
            seen = {}
            for r in wb["Can_xem_lai"].iter_rows(min_row=2, values_only=True):
                if not r or len(r) < 8:
                    continue
                key = _next_unique_key(
                    seen,
                    f"{_norm_key_part(r[0])}|{_norm_key_part(r[2])}|{_norm_key_part(r[4])}",
                )
                qd = "" if r[7] is None else str(r[7]).strip()
                if qd:
                    saved["can_xem_lai"][key] = qd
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


def _sheet_can_xem(wb: Workbook, kq: dict, co: list[dict], qd_cu: dict[str, str] | None = None) -> None:
    """Sheet đầu: chỉ những dòng cần người duyệt quyết định, kèm hướng dẫn ngắn ở đầu sheet.

    Cột J là mã dòng ổn định (`duyet.ma_dong`); `qd_cu` {mã: ô quyết định} của bảng trước được chép lại."""
    qd_cu = qd_cu or {}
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
    for i, r in enumerate(rows, 1):
        _safe_append(ws, [i, *r[1:-1], qd_cu.get(r[0], ""), r[0]])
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


def xuat_tskt_so_sanh(goi: GoiDaParse, kq: dict, co: list[dict], path: Path) -> Path:
    qd_cu = {q["ma"]: q["o"] for q in doc_quyet_dinh(path)}  # giữ quyết định đã ghi ở bảng trước
    du_lieu_cu = _doc_du_lieu_nguoi_dung(path)
    if path.is_file() and (qd_cu or du_lieu_cu.get("has_any")):
        backup_path = path.with_name(f"{path.stem}.prev{path.suffix}")
        shutil.copy2(path, backup_path)

    wb = Workbook()
    _sheet_can_xem(wb, kq, co, qd_cu)
    # 1. Checklist
    ws = _sheet(wb, "Checklist_NopThau",
                ["Tầng", "Hạng mục hồ sơ / yêu cầu", "Hình thức nộp", "Nguồn (E-HSMT)", "Yêu cầu nguyên văn",
                 "Tài liệu cần có", "Phụ trách", "Trạng thái", "Hạn", "Mã YC", "Cần xem lại", "Nguồn dòng"],
                [24, 44, 18, 30, 52, 30, 14, 12, 12, 10, 10, 14])
    seen_cl: dict[str, int] = {}
    for r in checklist.lap(goi, kq):
        tang_lbl = TANG[r["tang"]]
        nguon_lbl = f"{r['nguon']} [{r['block_id']}]"
        cl_key = _next_unique_key(
            seen_cl,
            f"{_norm_key_part(tang_lbl)}|{_norm_key_part(nguon_lbl)}|{_norm_key_part(r['quote'])}",
        )
        phu_trach, trang_thai, han = du_lieu_cu["checklist"].get(cl_key, ("", "[ ]", ""))
        _safe_append(ws, [tang_lbl, r["noi_dung"], HINH_THUC.get(r["hinh_thuc_nop"] or "", ""),
                          nguon_lbl, r["quote"], "; ".join(r["tai_lieu_yeu_cau"]),
                          phu_trach, trang_thai, han, r["id"], "Có" if r["needs_review"] else "", r["nguon_dong"]])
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
    seen_tskt: dict[str, int] = {}
    dong_tskt_list = _dong_tskt(goi, kq)
    for i, r in enumerate(dong_tskt_list, 1):
        tskt_key = _next_unique_key(
            seen_tskt,
            f"{_norm_key_part(r['block_id'])}|{_norm_key_part(r['tham_so'])}|{_norm_key_part(r['nguyen_van'])}",
        )
        de_xuat, danh_gia = du_lieu_cu["tskt"].get(tskt_key, ("", ""))
        _safe_append(ws, [i, r["ma_phan"], r["ten_phan"], r["nhom"], r["nhom_phu"], r["tham_so"], r["toan_tu"],
                          r["gia_tri"], r["don_vi"], r["nguyen_van"], r["nguon"], de_xuat, danh_gia,
                          r["block_id"], r["kiem"], r["chuan_hoa"]])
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
    seen_cxl: dict[str, int] = {}
    for yc in kq["yeu_cau"]:
        if yc["needs_review"]:
            cxl_key = _next_unique_key(
                seen_cxl,
                f"Yêu cầu cần duyệt|{_norm_key_part(yc['block_id'])}|{_norm_key_part(yc['quote'])}",
            )
            _safe_append(ws, ["Yêu cầu cần duyệt", "cao", yc["block_id"], yc.get("nguon", ""), yc["quote"],
                              "; ".join(yc["ly_do_xem_lai"]), yc["id"], du_lieu_cu["can_xem_lai"].get(cxl_key, "")])
    for h in kq["hang_doi_duyet"]:
        cxl_key = _next_unique_key(
            seen_cxl,
            f"Khối chưa gắn yêu cầu|{_norm_key_part(h['block_id'])}|{_norm_key_part(h['van_ban'])}",
        )
        _safe_append(ws, ["Khối chưa gắn yêu cầu", h["uu_tien"], h["block_id"], h["nguon"], h["van_ban"],
                          h["ly_do"], "", du_lieu_cu["can_xem_lai"].get(cxl_key, "")])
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


def _doc_mau_cu(path: Path) -> dict[str, tuple[str, str]]:
    """Đọc lại cột nhà thầu đã điền (cột C, D) trong file mẫu đáp ứng trước đó."""
    saved: dict[str, tuple[str, str]] = {}
    if not path.is_file():
        return saved
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        seen: dict[str, int] = {}
        for r in ws.iter_rows(min_row=1, values_only=True):
            if not r or len(r) < 4 or not isinstance(r[0], int):
                continue
            key = _next_unique_key(seen, _norm_key_part(r[1]))
            c3 = "" if r[2] is None else str(r[2]).strip()
            c4 = "" if r[3] is None else str(r[3]).strip()
            if c3 or c4:
                saved[key] = (c3, c4)
        wb.close()
    except Exception:
        pass
    return saved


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
        seen_mau: dict[str, int] = {}
        for nhom in NHOM_KY_THUAT:
            # Mỗi dòng HSMT (block_id) một dòng mẫu, ghi nguyên văn cả dòng; các yêu cầu nguyên tử tách từ cùng
            # một dòng gộp lại trong ghi chú.
            theo_khoi: dict[str, list[dict]] = {}
            for y in yc_phan:
                if y["nhom"] == nhom:
                    theo_khoi.setdefault(y["block_id"], []).append(y)
            if not theo_khoi:
                continue
            _safe_append(ws, ["", NHAN_21C[nhom]])
            ws.cell(row=ws.max_row, column=2).font = Font(bold=True)
            for bid, ys in theo_khoi.items():
                stt += 1
                k = goi.khoi.get(bid)
                vb = k.van_ban if k else ys[0]["quote"]
                m_key = _next_unique_key(seen_mau, _norm_key_part(vb))
                old_c3, old_c4 = mau_cu.get(m_key, ("", ""))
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
        out_dir.mkdir(parents=True, exist_ok=True)
        wb.save(p)
        paths.append(p)
    return paths
