"""Cờ bất thường khi đọc HSMT (phần đầu của hạng mục 1.7): luật tất định + cờ LLM đề xuất.

Cờ là cờ, không phải kết luận. Mức (chan / can_xem / tham_khao) do code gán. Mỗi căn cứ được tra nguyên
văn và trạng thái hiệu lực qua `bid_core.law` lúc chạy; tra không được thì ghi rõ "chưa kiểm được căn cứ".
"""

from __future__ import annotations

import re

from .goi import GoiDaParse
from .quote import KHONG_KHOP, verify_quote

CHAN, CAN_XEM, THAM_KHAO = "chan", "can_xem", "tham_khao"
MUC_MO_TA = {CHAN: "Chặn", CAN_XEM: "Cần xem", THAM_KHAO: "Tham khảo"}

# (văn bản, Điều, khoản, điểm) — điểm chỉ để ghi nhãn; nguyên văn lấy theo khoản cho đủ ngữ cảnh.
# Căn cứ trong mẫu E-HSMT: ("Mẫu 4A", "E-CDNT" | "E-BDL", mục, tiểu mục) — tra qua `bid_core.law.mau`.
# Đã rà soát tay đối chiếu văn bản hợp nhất Luật Đấu thầu (22/2023 + 57/2024 + 90/2025), NĐ 214/2025, TT 79/2025, TT 134/2026.
CAN_CU = {
    "nhan_hieu": [
        ("Luật Đấu thầu", "16", "6", "i"),
        ("NĐ 214/2025", "26", "9", "a"),
        ("NĐ 214/2025", "26", "9", "c"),
    ],
    "tuong_duong": [
        ("NĐ 214/2025", "26", "9", "c"),
        ("Mẫu 4A", "E-CDNT", "15", "11"),
    ],
    "xuat_xu": [
        ("Luật Đấu thầu", "44", "2", None),
        ("NĐ 214/2025", "26", "9", "a"),
        ("NĐ 214/2025", "26", "9", "b"),
        ("Mẫu 4A", "E-CDNT", "15", "6"),
    ],
    "giay_phep_ban_hang": [
        ("NĐ 214/2025", "26", "12", None),
        ("Mẫu 4A", "E-CDNT", "16", "2"),
        ("Mẫu 4A", "E-BDL", "16", "2"),
    ],
    "han_che_canh_tranh": [
        ("Luật Đấu thầu", "44", "3", None),
        ("NĐ 214/2025", "26", "2", None),
        ("NĐ 214/2025", "29", "1", None),
        ("TT 79/2025", "26", "5", None),
    ],
    "ngoai_webform": [
        ("TT 79/2025", "26", "3", None),
        ("TT 79/2025", "27", "1", "a"),
        ("TT 79/2025", "27", "1", "b"),
    ],
    "mau_04a_tt134": [("TT 134/2026", "6", "3", "a")],
    "bao_dam_du_thau": [("Mẫu 4A", "E-CDNT", "18", "8")],
    "phu_tung": [
        ("Mẫu 4A", "E-CDNT", "15", "10"),
        ("Mẫu 4A", "E-BDL", "15", "10"),
    ],
    "hop_dong_tron_goi": [
        ("Luật Đấu thầu", "64", "1", "c"),
        ("Luật Đấu thầu", "64", "1", "b"),
    ],
    "hop_dong_tron_goi_gia": [("Luật Đấu thầu", "64", "1", "c")],
    "hop_dong_tron_goi_chi_phi": [("Luật Đấu thầu", "64", "1", "b")],
    "tuy_chon_mua_them": [
        ("Luật Đấu thầu", "39", "8", "b"),
        ("Mẫu 4A", "E-BDL", "34", "2"),
    ],
    "phuong_phap_danh_gia": [
        ("NĐ 214/2025", "26", "7", None),
        ("Luật Đấu thầu", "58", "3", "a"),
    ],
    "tieu_chuan_ky_thuat": [("NĐ 214/2025", "26", "4", "b")],
    "thong_tin_khong_ro": [("TT 79/2025", "26", "2", None)],
}
CAN_CU_THEO_LOAI_CO = {
    "nhan_hieu_cu_the": "nhan_hieu",
    "tuong_duong_thieu_noi_ham": "tuong_duong",
    "xuat_xu_cu_the": "xuat_xu",
    "giay_phep_ban_hang": "giay_phep_ban_hang",
    "ho_so_ngoai_webform": "ngoai_webform",
    "mau_04_thieu_tt134": "mau_04a_tt134",
    "bao_dam_du_thau_mau_thuan": "bao_dam_du_thau",
    "phu_tung_bao_gia_an": "phu_tung",
    "chi_phi_an_tron_goi": "hop_dong_tron_goi",
    "mua_them_thieu_so_luong": "tuy_chon_mua_them",
    "phuong_phap_bi_loai": "phuong_phap_danh_gia",
    "vuot_30_chap_nhan_duoc": "tieu_chuan_ky_thuat",
    "lech_cau_truc_tieu_chuan": "tieu_chuan_ky_thuat",
    "tien_do_dich_vu_dinh_tinh": "thong_tin_khong_ro",
    "khac": "han_che_canh_tranh",
}

# Nhãn hiệu hay gặp trong HSMT thiết bị y tế và CNTT kèm theo. Danh sách mồi: LLM bổ sung cờ ngoài danh sách.
NHAN_HIEU = [
    "Philips", "Siemens", "GE Healthcare", "General Electric", "Fujifilm", "Canon", "Toshiba", "Shimadzu",
    "Hitachi", "Samsung", "Mindray", "Nihon Kohden", "Dräger", "Drager", "Draeger", "Edan", "Comen", "Masimo",
    "Nellcor", "Covidien", "Medtronic", "Olympus", "Pentax", "Karl Storz", "Storz", "Stryker", "Agfa",
    "Carestream", "Konica", "Hologic", "Esaote", "Biolight", "B. Braun", "Terumo", "Fresenius", "Baxter",
    "Roche", "Abbott", "Beckman", "Sysmex", "Horiba", "Getinge", "Maquet", "Hamilton", "Datex", "Ohmeda",
    "Spacelabs", "Welch Allyn", "Omron", "PiCCO", "Picco", "Pulsion", "Intel", "AMD", "Windows", "Win dow",
    "Microsoft", "Dell", "Lenovo", "HP", "Apple", "NVIDIA", "Varex", "Trixell", "Vieworks", "DRTECH", "Rayence",
    "Sedecal", "Carestream", "Bard", "Vygon", "Arrow", "Teleflex", "Smiths", "Zoll", "Schiller", "Cardinal",
]
# Tên viết hoa toàn bộ (HP, AMD, GE...) so đúng hoa thường; tên khác không phân biệt hoa thường ("intel").
_NHAN_HIEU_RE = re.compile(
    r"(?<![\w])(" + "|".join(
        re.escape(x) if x.isupper() else "(?i:" + re.escape(x) + ")"
        for x in sorted(set(NHAN_HIEU), key=len, reverse=True)) + r")(?![\w])")
_TM_RE = re.compile(r"[™®]")
_TUONG_DUONG = re.compile(r"hoặc\s+tương\s+đương", re.IGNORECASE)
_XUAT_XU = re.compile(r"xuất\s+xứ", re.IGNORECASE)
_NHOM_NUOC = re.compile(r"\b(G7|G20|EU|OECD|châu Âu|Châu Âu|Bắc Mỹ|Tây Âu|Nhật Bản|Hoa Kỳ|Mỹ|Đức|Anh|Pháp|Ý)\b")
_HUONG_DAN_KE_KHAI = re.compile(r"không ghi chung chung|kê khai|ghi rõ", re.IGNORECASE)
_GPBH = re.compile(r"giấy phép bán hàng|ủy quyền bán hàng|uỷ quyền bán hàng|giấy ủy quyền của (nhà|hãng) sản xuất|"
                   r"chứng nhận quan hệ đối tác|cam kết hỗ trợ kỹ thuật[^.]{0,60}(nhà|hãng) sản xuất", re.IGNORECASE)
_DIA_BAN = re.compile(r"(trên|tại) địa bàn|có (văn phòng|chi nhánh|trụ sở|kho)[^.]{0,40}tại|trụ sở (đặt )?tại",
                      re.IGNORECASE)
_MAU_RIENG_NANG_LUC = re.compile(r"(mẫu|biểu mẫu)\s*(số\s*)?21[AB]\b|báo cáo tài chính|đăng ký kinh doanh",
                                 re.IGNORECASE)

# Bộ lọc kiểm toán chuyển từ `project-docs/boc-tach-hsmt/split_ehsmt.py` (run_automated_audit), mức theo script:
# HIGH/MEDIUM → cần xem, INFO → tham khảo. Căn cứ nằm trong mẫu E-HSMT (Mẫu 4A TT 79) chưa tra được qua `law_*`
# thì để trống `nhom_can_cu` → cờ ghi "chưa kiểm được căn cứ".
NGUONG_BDDT = 50_000_000  # E-CDNT 18.8 Mẫu 4A TT 79: dưới mức này nhà thầu cam kết trong đơn dự thầu
_SO_TIEN = re.compile(r"\d{1,3}(?:\.\d{3})+")
_BDDT_GIA_TRI = re.compile(r"Giá trị bảo đảm dự thầu:\s*(\d{1,3}(?:\.\d{3})+)", re.IGNORECASE)
_BAO_LANH = re.compile(r"04A|04B|bảo lãnh dự thầu|chứng nhận bảo hiểm bảo lãnh", re.IGNORECASE)
_E_CDNT = re.compile(r"^E-CDNT\s+\d")
_01E_KHONG = re.compile(r"Có yêu cầu cụ thể về vật tư, phụ tùng thay thế:\s*Không", re.IGNORECASE)
_BAO_GIA_AN = re.compile(r"báo giá (chi tiết )?(các )?(phụ kiện|vật tư)|báo giá chi phí bảo trì", re.IGNORECASE)
_DIEU_CHINH_GIA = re.compile(r"thương lượng[^.]{0,40}điều chỉnh[^.]{0,10}giá|xem xét điều chỉnh (lại )?giá",
                             re.IGNORECASE)
_KIEM_DINH = re.compile(r"kiểm định|an toàn bức xạ", re.IGNORECASE)
_NGHIA_VU = re.compile(r"nhà thầu|phải|cam kết", re.IGNORECASE)
_PHU_DINH = re.compile(r"không có cam kết|không đáp ứng", re.IGNORECASE)
_QUY_CACH = re.compile(r"highlight|sub-?folder|tách riêng (từng )?(file|mặt hàng)", re.IGNORECASE)
_01D_DINH_TINH = re.compile(r"cho đến khi thiết bị đưa vào sử dụng", re.IGNORECASE)

CHUNK_KY_THUAT = {"03_pham_vi_va_tieu_chuan", "04_chuong_v_yeu_cau_chung", "05_chuong_v_tskt"}


def _tra_mot(vb: str, dieu: str, khoan: str, diem: str | None) -> dict:
    if dieu == "E-CDNT":
        from bid_core.law.mau import get_muc

        art = get_muc(vb.split()[-1], khoan, diem)
        return {**art, "nguyen_van_sua_doi": []}
    if dieu == "E-BDL":
        from bid_core.law.mau import get_ebdl

        art = get_ebdl(vb.split()[-1], khoan, diem)
        return {**art, "nguyen_van_sua_doi": []}
    from bid_core.law.tra_cuu import get_article

    return get_article(vb, dieu, khoan, diem)


def tra_can_cu(nhom: str) -> list[dict]:
    """Tra nguyên văn + trạng thái từng căn cứ. Không bao giờ ném lỗi: lỗi ghi vào `da_doi_chieu=False`."""
    out = []
    for vb, dieu, khoan, diem in CAN_CU.get(nhom, []):
        if dieu == "E-CDNT":
            ref = f"Mục {khoan}{'.' + diem if diem else ''} E-CDNT {vb}"
        elif dieu == "E-BDL":
            ref = f"Mục E-CDNT {khoan}{'.' + diem if diem else ''} E-BDL {vb}"
        else:
            ref = f"{'điểm ' + diem + ' ' if diem else ''}khoản {khoan} Điều {dieu} {vb}"
        try:
            art = _tra_mot(vb, dieu, khoan, diem)
            nv = art.get("nguyen_van") or ""
            ok = bool(nv) and art.get("trang_thai") in ("active", "amended")
            out.append({
                "trich_dan": art.get("trich_dan") or ref, "trang_thai": art.get("trang_thai"),
                "nguyen_van": nv, "sua_doi": [x["trich_dan"] for x in art.get("nguyen_van_sua_doi", [])],
                "da_doi_chieu": ok, "canh_bao": art.get("canh_bao", []),
            })
        except Exception as e:  # noqa: BLE001 — thiếu law-wiki, sai số Điều...
            out.append({"trich_dan": ref, "trang_thai": None, "nguyen_van": "", "da_doi_chieu": False,
                        "canh_bao": [f"chưa kiểm được căn cứ: {type(e).__name__}: {e}"]})
    return out


def _co(loai_co: str, muc: str, goi: GoiDaParse, bid: str, quote: str, giai_thich: str, de_xuat: str,
        nhom_can_cu: str | None, nguon: str = "luat_tat_dinh") -> dict:
    k = goi.khoi.get(bid)
    return {
        "loai_co": loai_co, "muc": muc, "block_id": bid, "quote": quote, "giai_thich": giai_thich,
        "de_xuat_lam_ro": de_xuat, "nhom_can_cu": nhom_can_cu, "nguon_co": nguon,
        "nguon": k.nguon if k else "", "chunk": goi.chunk_of(bid),
    }


def _co_tat_dinh(goi: GoiDaParse) -> list[dict]:
    out: list[dict] = []
    ky_thuat = [b for c in CHUNK_KY_THUAT for b in goi.chunks.get(c, [])]
    for bid in ky_thuat:
        t = goi.khoi[bid].van_ban
        hits = sorted({m.group(1) for m in _NHAN_HIEU_RE.finditer(t)})
        if hits or _TM_RE.search(t):
            ten = ", ".join(hits) or "ký hiệu ™/®"
            if _TUONG_DUONG.search(t):
                out.append(_co("nhan_hieu_cu_the", THAM_KHAO, goi, bid, t,
                               f"Nêu nhãn hiệu ({ten}) có kèm \"hoặc tương đương\". Kiểm HSMT đã quy định nội hàm "
                               "tương đương chưa.", "", "tuong_duong"))
            else:
                out.append(_co("nhan_hieu_cu_the", CAN_XEM, goi, bid, t,
                               f"Nêu nhãn hiệu/tên thương mại ({ten}) mà không có \"hoặc tương đương\" ngay tại dòng.",
                               f"Đề nghị chủ đầu tư làm rõ yêu cầu \"{ten}\" có chấp nhận sản phẩm tương đương "
                               "không và nội hàm tương đương là gì.", "nhan_hieu"))
        if _XUAT_XU.search(t) and _NHOM_NUOC.search(t) and not _HUONG_DAN_KE_KHAI.search(t):
            nhom = _NHOM_NUOC.search(t).group(1)
            out.append(_co("xuat_xu_cu_the", CAN_XEM, goi, bid, t,
                           f"Yêu cầu xuất xứ theo nhóm nước/quốc gia ({nhom}). Được nêu theo nhóm nước, nhưng nếu "
                           "không gồm Việt Nam thì hàng xuất xứ Việt Nam vẫn được xem xét, đánh giá.",
                           "Đề nghị làm rõ yêu cầu xuất xứ áp dụng cho máy chính hay cả phụ kiện, và xác nhận hàng "
                           "hóa xuất xứ Việt Nam vẫn được đánh giá.", "xuat_xu"))
    for c in ("01_e_bdl", "02_nang_luc_kinh_nghiem", *sorted(CHUNK_KY_THUAT)):
        for bid in goi.chunks.get(c, []):
            t = goi.khoi[bid].van_ban
            if _GPBH.search(t):
                out.append(_co("giay_phep_ban_hang", CAN_XEM, goi, bid, t,
                               "Có yêu cầu giấy phép bán hàng/ủy quyền của nhà sản xuất. Chỉ được yêu cầu với hàng "
                               "hóa đặc thù, phức tạp; kiểm có bị đòi nộp ngay trong E-HSDT hoặc dọa loại không.",
                               "Đề nghị làm rõ giấy phép bán hàng nộp trước khi ký hợp đồng, không phải căn cứ loại "
                               "E-HSDT.", "giay_phep_ban_hang"))
            if c in ("02_nang_luc_kinh_nghiem", "03_pham_vi_va_tieu_chuan") and _DIA_BAN.search(t):
                out.append(_co("khac", CAN_XEM, goi, bid, t,
                               "Yêu cầu gắn với địa bàn/văn phòng tại địa phương: dấu hiệu hạn chế cạnh tranh.",
                               "Đề nghị làm rõ hoặc bỏ yêu cầu về địa bàn.", "han_che_canh_tranh"))
    for bid in goi.chunks.get("01_e_bdl", []) + goi.chunks.get("04_chuong_v_yeu_cau_chung", []):
        t = goi.khoi[bid].van_ban
        if _MAU_RIENG_NANG_LUC.search(t) and re.search(r"theo mẫu|kê khai|scan|file", t, re.IGNORECASE):
            out.append(_co("ho_so_ngoai_webform", CAN_XEM, goi, bid, t,
                           "Yêu cầu kê khai/scan thông tin nhà thầu, hợp đồng tương tự hoặc tài chính theo mẫu riêng "
                           "ngoài webform. Phần năng lực, kinh nghiệm không số hóa webform không phải đáp ứng, nhưng "
                           "nên nộp kèm để tránh bị đánh giá nhầm.",
                           "Đề nghị làm rõ: nếu file đính kèm lệch webform thì lấy webform làm căn cứ.",
                           "ngoai_webform"))
    out += _co_kiem_toan(goi)
    return out


def _khoi_trang(goi: GoiDaParse, ten: str) -> list:
    """Khối PDF hệ thống (`WF`) thuộc một vùng trang của `ban_do_trang` (Mẫu 04A, Mẫu 01... nằm ngoài 6 chunk)."""
    r = (goi.summary.get("ban_do_trang") or {}).get(ten)
    if not r:
        return []
    return [k for k in goi.khoi.values() if k.tai_lieu == "WF" and k.trang and r["tu"] <= k.trang <= r["den"]]


def _gia_tri_bddt(goi: GoiDaParse) -> list[int]:
    """Giá trị bảo đảm dự thầu từng phần (VND): từ danh sách phần/lô, gói một phần thì từ dòng E-BDL."""
    so = [int(p["bid_security_vnd"].replace(".", "")) for p in goi.phan_lo
          if _SO_TIEN.fullmatch(p.get("bid_security_vnd") or "")]
    if so:
        return so
    for bid in goi.chunks.get("01_e_bdl", []):
        m = _BDDT_GIA_TRI.search(goi.khoi[bid].van_ban)
        if m:
            return [int(m.group(1).replace(".", ""))]
    return []


def _muc_10_8(goi: GoiDaParse) -> list[str]:
    """Các khối của E-BDL mục E-CDNT 10.8 (tài liệu nộp cùng E-HSDT), tới tiêu đề E-CDNT kế tiếp."""
    ids = goi.chunks.get("01_e_bdl", [])
    out: list[str] = []
    for i, bid in enumerate(ids):
        if goi.khoi[bid].van_ban.strip().startswith("E-CDNT 10.8"):
            for b in ids[i + 1:]:
                if _E_CDNT.match(goi.khoi[b].van_ban.strip()):
                    break
                out.append(b)
            break
    return out


def _co_kiem_toan(goi: GoiDaParse) -> list[dict]:
    out: list[dict] = []
    bddt = _gia_tri_bddt(goi)
    deu_nho = bool(bddt) and all(x < NGUONG_BDDT for x in bddt)
    ds_bddt = ", ".join(f"{x:,}".replace(",", ".") for x in bddt)

    # 1. Bảo đảm dự thầu < 50 triệu nhưng E-BDL 10.8 vẫn đòi thư bảo lãnh / Mẫu 04A
    if deu_nho:
        for bid in _muc_10_8(goi):
            t = goi.khoi[bid].van_ban
            if _BAO_LANH.search(t):
                out.append(_co("bao_dam_du_thau_mau_thuan", CAN_XEM, goi, bid, t,
                               f"Giá trị bảo đảm dự thầu ({ds_bddt} đồng) dưới 50 triệu: theo E-CDNT 18.8 Mẫu 4A "
                               "(TT 79/2025) nhà thầu chỉ cam kết trong đơn dự thầu, nhưng E-BDL 10.8 vẫn liệt kê "
                               "thư bảo lãnh / Mẫu 04A.",
                               "Đề nghị chủ đầu tư xác nhận nhà thầu không thuộc diện vi phạm (nộp gấp 3 lần) thì "
                               "không phải nộp thư bảo lãnh dự thầu Mẫu 04A/04B.", "bao_dam_du_thau"))
                break

    # 2. Mẫu 04A trong E-HSMT chưa theo TT 134/2026 (thiếu cam kết số 5 về thương thảo hợp đồng)
    m04 = _khoi_trang(goi, "mau_04a")
    if m04:
        t = " ".join(k.van_ban for k in m04).lower()
        thieu = [x for x, ok in (("chứng nhận bảo hiểm bảo lãnh", "chứng nhận bảo hiểm bảo lãnh" in t),
                                 ("cam kết khi từ chối thương thảo hợp đồng (mục 5)", "thương thảo hợp đồng" in t))
                 if not ok]
        if thieu:
            out.append(_co("mau_04_thieu_tt134", THAM_KHAO if deu_nho else CAN_XEM, goi, m04[0].block_id,
                           m04[0].van_ban,
                           f"Mẫu số 04A trong E-HSMT chưa cập nhật theo TT 134/2026, thiếu: {'; '.join(thieu)}."
                           + (" Bảo đảm dự thầu dưới 50 triệu nên thường không phải nộp thư bảo lãnh." if deu_nho
                              else ""),
                           "Nếu phải nộp thư bảo lãnh, đề nghị dùng mẫu 04A theo TT 134/2026 và báo ngân hàng "
                           "phát hành đủ các cam kết.", "mau_04a_tt134"))

    ky_thuat = [b for c in sorted(CHUNK_KY_THUAT) for b in goi.chunks.get(c, [])]

    # 3. Mẫu 01E "Không" nhưng Chương V đòi báo giá phụ kiện / bảo trì
    m01e = next((k for k in _khoi_trang(goi, "chuong_4_mau_01") if _01E_KHONG.search(k.van_ban)), None)
    if m01e:
        truoc: tuple[str, int] | None = None  # hai dòng báo giá liền nhau (phụ kiện + bảo trì) gộp một cờ
        for bid in ky_thuat:
            t = goi.khoi[bid].van_ban
            if _BAO_GIA_AN.search(t):
                k, i = goi.khoi[bid], goi.vi_tri[bid]
                lien_ke = truoc is not None and truoc[0] == k.tai_lieu and 0 <= i - truoc[1] <= 3
                truoc = (k.tai_lieu, i)
                if lien_ke:
                    continue
                out.append(_co("phu_tung_bao_gia_an", CAN_XEM, goi, bid, t,
                               f"Mẫu 01E ghi không yêu cầu vật tư, phụ tùng thay thế [{m01e.block_id}] nhưng Chương V "
                               "đòi kèm bảng báo giá phụ kiện / chi phí bảo trì.",
                               "Đề nghị làm rõ bảng báo giá này nộp trong E-HSDT (ở mục nào) hay chỉ cam kết khi "
                               "thương thảo, và không cộng vào giá dự thầu.", "phu_tung"))

    # 4. Chi phí ẩn và điều khoản điều chỉnh giá trái hợp đồng trọn gói
    for bid in ky_thuat:
        t = goi.khoi[bid].van_ban
        if _DIEU_CHINH_GIA.search(t):
            out.append(_co("chi_phi_an_tron_goi", CAN_XEM, goi, bid, t,
                           "Điều khoản thương lượng điều chỉnh lại giá: hợp đồng trọn gói có giá cố định trong suốt "
                           "thời gian thực hiện.",
                           "Đề nghị làm rõ loại hợp đồng và căn cứ điều chỉnh giá.", "hop_dong_tron_goi_gia"))
        elif _KIEM_DINH.search(t) and _NGHIA_VU.search(t) and not _PHU_DINH.search(t):
            out.append(_co("chi_phi_an_tron_goi", THAM_KHAO, goi, bid, t,
                           "Nghĩa vụ kiểm định / an toàn bức xạ do nhà thầu chịu: tính đủ chi phí vào giá chào.",
                           "", "hop_dong_tron_goi_chi_phi"))

    # 5. Quy cách trình bày hồ sơ kỹ thuật (tách thư mục, highlight catalogue)
    for bid in goi.chunks.get("03_pham_vi_va_tieu_chuan", []) + goi.chunks.get("04_chuong_v_yeu_cau_chung", []):
        t = goi.khoi[bid].van_ban
        if _QUY_CACH.search(t):
            out.append(_co("khac", THAM_KHAO, goi, bid, t,
                           "Yêu cầu quy cách trình bày hồ sơ kỹ thuật (tách thư mục/file theo mặt hàng, đánh dấu "
                           "highlight trên catalogue): đưa vào việc kiểm trước khi nộp.", "", None))

    # 6. Ngày hoàn thành dịch vụ ở Mẫu 01D ghi định tính
    for k in _khoi_trang(goi, "chuong_4_mau_01"):
        if _01D_DINH_TINH.search(k.van_ban):
            out.append(_co("tien_do_dich_vu_dinh_tinh", THAM_KHAO, goi, k.block_id, k.van_ban,
                           "Ngày hoàn thành dịch vụ ở Mẫu 01D ghi định tính, chưa có số ngày cụ thể.",
                           "Đề nghị làm rõ lắp đặt, chạy thử, đào tạo nằm trong tổng thời gian thực hiện gói thầu "
                           "hay tính thêm sau ngày giao hàng.", "thong_tin_khong_ro"))
            break
    return out


def _gop_lien_ke(goi: GoiDaParse, ds: list[dict], khoang: int = 3) -> list[dict]:
    """Một đoạn văn dài (ví dụ chỉ dẫn E-BDL 16.2) trúng cùng luật ở nhiều khối liền nhau: giữ cờ khối đầu."""
    out: list[dict] = []
    cuoi: dict[tuple[str, str], int] = {}  # (loại cờ, tài liệu) → vị trí khối trúng gần nhất
    for c in sorted(ds, key=lambda c: (goi.khoi[c["block_id"]].tai_lieu, goi.vi_tri[c["block_id"]])):
        k = goi.khoi[c["block_id"]]
        key = (c["loai_co"], k.tai_lieu)
        i = goi.vi_tri[c["block_id"]]
        if k.bang is not None:  # dòng bảng TSKT: mỗi dòng một yêu cầu riêng, không gộp
            out.append(c)
            continue
        if key in cuoi and i - cuoi[key] <= khoang:
            cuoi[key] = i
            continue
        cuoi[key] = i
        out.append(c)
    return out


def _gop_cung_loai(ds: list[dict], order: dict[str, int]) -> list[dict]:
    """Cờ cùng loại, cùng mức ở nhiều khối (vd mỗi mặt hàng một cờ xuất xứ) gộp thành một cờ ở khối đầu, `cac_khoi`
    liệt kê mọi khối (người dùng chốt 16/12/2026). Loại "khac" giữ mỗi khối một cờ vì nội dung từng cờ khác nhau."""
    out: list[dict] = []
    dau: dict[tuple[str, str], dict] = {}
    for c in sorted(ds, key=lambda c: order.get(c["block_id"], 10**9)):
        c.setdefault("cac_khoi", [c["block_id"]])
        key = (c["loai_co"], c["muc"])
        x = dau.get(key)
        if c["loai_co"] == "khac" or x is None:
            out.append(c)
            if c["loai_co"] != "khac":
                dau[key] = c
            continue
        if c["block_id"] not in x["cac_khoi"]:
            x["cac_khoi"].append(c["block_id"])
        if c.get("de_xuat_lam_ro") and not x.get("de_xuat_lam_ro"):
            x["de_xuat_lam_ro"] = c["de_xuat_lam_ro"]
    return out


def lap_co(goi: GoiDaParse, co_llm: list[dict]) -> list[dict]:
    """Gộp cờ tất định và cờ LLM (khử trùng theo block_id + loại cờ), kiểm quote, tra căn cứ."""
    ds = _gop_lien_ke(goi, _co_tat_dinh(goi))
    seen = {(c["block_id"], c["loai_co"]) for c in ds}
    for c in co_llm:
        key = (c["block_id"], c["loai_co"])
        if key in seen:
            for x in ds:  # bổ sung giải thích của LLM vào cờ đã có
                if (x["block_id"], x["loai_co"]) == key and c.get("de_xuat_lam_ro") and not x["de_xuat_lam_ro"]:
                    x["de_xuat_lam_ro"] = c["de_xuat_lam_ro"]
            continue
        seen.add(key)
        nhom = CAN_CU_THEO_LOAI_CO.get(c["loai_co"])
        muc = CAN_XEM
        if c["loai_co"] == "nhan_hieu_cu_the" and _TUONG_DUONG.search(c.get("quote", "")):
            muc = THAM_KHAO
        ds.append(_co(c["loai_co"], muc, goi, c["block_id"], c.get("quote", ""), c.get("giai_thich", ""),
                      c.get("de_xuat_lam_ro", ""), nhom, nguon="llm"))
    cache: dict[str, list[dict]] = {}
    order = {b: i for i, b in enumerate(goi.khoi)}
    ds = _gop_cung_loai(ds, order)
    ds.sort(key=lambda c: ({CHAN: 0, CAN_XEM: 1, THAM_KHAO: 2}[c["muc"]], order.get(c["block_id"], 10**9)))
    for i, c in enumerate(ds, 1):
        c["id"] = f"CO-{i:03d}"
        k = goi.khoi.get(c["block_id"])
        if k is None:
            c["trang_thai_quote"] = KHONG_KHOP
        else:
            r = verify_quote(c["quote"], c["block_id"], goi.theo_tai_lieu[k.tai_lieu], goi.vi_tri)
            c["trang_thai_quote"] = r.trang_thai
        nhom = c.pop("nhom_can_cu")
        if nhom:
            cache.setdefault(nhom, tra_can_cu(nhom))
        c["can_cu"] = cache.get(nhom, []) if nhom else []
        c["can_cu_da_kiem"] = bool(c["can_cu"]) and all(x["da_doi_chieu"] for x in c["can_cu"])
        c["needs_review"] = c["trang_thai_quote"] == KHONG_KHOP or not c["can_cu_da_kiem"]
    return ds
