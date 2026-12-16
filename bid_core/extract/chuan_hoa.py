"""Chuẩn hóa giá trị và đơn vị của thông số kỹ thuật (hạng mục 1.6).

Đưa `gia_tri` + `don_vi` nguyên văn của HSMT về số và đơn vị chuẩn để so được với cấu hình chào (2.4):
"≥ 5 giờ 30 phút" và "5,5 giờ" cùng ra 5,5 h; "12 tháng" và "1 năm" cùng ra 12 tháng; "17 inch" ra mm.
Số viết kiểu Việt Nam: dấu chấm phân nghìn (2.500), dấu phẩy thập phân (5,5); "25, 50" (phẩy + cách) là danh sách.

Không dùng `pint`: đơn vị trong HSMT thiết bị y tế cần bảng bí danh tiếng Việt (giờ, nhịp/phút, điểm ảnh...)
và vài đơn vị không nằm trong SI (mAs, HU, lp/mm), nên một bảng nhỏ trong file này đủ và dễ kiểm hơn.
Đơn vị lạ thì ghi `khong_ro_don_vi`, không đoán. Code không kết luận đạt/không đạt ở bước này.
"""

from __future__ import annotations

import re
import unicodedata

# đại lượng → (đơn vị chuẩn, {bí danh: hệ số nhân về đơn vị chuẩn}). Bí danh viết thường, không khoảng trắng.
_BANG: dict[str, tuple[str, dict[str, float]]] = {
    "thoi_gian": ("h", {"ms": 1 / 3_600_000, "s": 1 / 3600, "giây": 1 / 3600, "sec": 1 / 3600, "phút": 1 / 60,
                        "min": 1 / 60, "giờ": 1, "h": 1, "hr": 1, "hrs": 1, "hour": 1, "hours": 1, "tiếng": 1,
                        "ngày": 24, "tuần": 168}),
    "thoi_han": ("tháng", {"tháng": 1, "month": 1, "months": 1, "quý": 3, "năm": 12, "year": 12, "years": 12}),
    "dien_ap": ("V", {"mv": 1e-3, "v": 1, "kv": 1e3, "vac": 1, "vdc": 1}),
    "dong_dien": ("mA", {"µa": 1e-3, "ua": 1e-3, "ma": 1, "a": 1e3}),
    "dien_luong": ("mAs", {"mas": 1, "µas": 1e-3}),
    "cong_suat": ("W", {"mw": 1e-3, "w": 1, "kw": 1e3}),
    "cong_suat_bieu_kien": ("VA", {"va": 1, "kva": 1e3}),
    "nhiet_dung": ("HU", {"hu": 1, "khu": 1e3, "mhu": 1e6}),
    "chieu_dai": ("mm", {"nm": 1e-6, "µm": 1e-3, "um": 1e-3, "micron": 1e-3, "mm": 1, "cm": 10, "dm": 100,
                         "m": 1000, "inch": 25.4, "inchs": 25.4, "inches": 25.4, "in": 25.4, "\"": 25.4, "″": 25.4}),
    "khoi_luong": ("kg", {"mg": 1e-6, "g": 1e-3, "kg": 1, "tấn": 1000}),
    "the_tich": ("ml", {"µl": 1e-3, "ul": 1e-3, "ml": 1, "cc": 1, "l": 1000, "lít": 1000}),
    "tan_so": ("Hz", {"hz": 1, "khz": 1e3, "mhz": 1e6, "ghz": 1e9}),
    "du_lieu": ("GB", {"kb": 1e-6, "mb": 1e-3, "gb": 1, "tb": 1e3}),
    "do_sau_bit": ("bit", {"bit": 1, "bits": 1}),
    "ap_suat": ("mmHg", {"mmhg": 1, "kpa": 7.50062, "cmh2o": 0.735559, "bar": 750.062, "mbar": 0.750062,
                         "psi": 51.7149}),
    "nhiet_do": ("°C", {"°c": 1, "ºc": 1, "độc": 1, "oc": 1}),
    "phan_tram": ("%", {"%": 1}),
    "tan_suat": ("/phút", {"nhịp/phút": 1, "bpm": 1, "lần/phút": 1, "lầnthở/phút": 1, "nhịpthở/phút": 1,
                           "rpm": 1, "/phút": 1, "nhịp/giây": 60}),
    "toc_do": ("mm/s", {"mm/s": 1, "mm/giây": 1, "mm/sec": 1, "cm/s": 10, "cm/giây": 10, "m/s": 1000}),
    "luu_luong": ("ml/h", {"ml/h": 1, "ml/giờ": 1, "ml/phút": 60, "ml/min": 60, "l/phút": 60_000,
                           "l/min": 60_000, "lít/phút": 60_000, "lpm": 60_000}),
    "do_phan_giai_khong_gian": ("lp/mm", {"lp/mm": 1, "lp/cm": 0.1}),
    "diem_anh": ("pixel", {"pixel": 1, "pixels": 1, "px": 1, "điểmảnh": 1, "megapixel": 1e6, "mp": 1e6}),
    "do_phan_giai_in": ("dpi", {"dpi": 1}),
    "khung_hinh": ("fps", {"fps": 1, "hình/giây": 1, "khunghình/giây": 1, "ảnh/giây": 1}),
    "am_luong": ("dB", {"db": 1, "dba": 1}),
    "lieu_chieu": ("mGy", {"µgy": 1e-3, "ugy": 1e-3, "mgy": 1, "gy": 1e3}),
    "do_cap": ("độ", {"°": 1}),
    "tu_truong": ("T", {"t": 1, "tesla": 1, "mt": 1e-3}),
    # vật tư tiêu hao (IB2600617857)
    "do_roi": ("lux", {"lux": 1, "lx": 1}),
    "luc": ("N", {"n": 1, "kn": 1e3}),
    "ung_suat": ("MPa", {"mpa": 1, "gpa": 1e3}),
    "do_cung": ("HV", {"hv": 1, "vpn": 1}),
    "nong_do_mol": ("mmol/L", {"mmol/l": 1}),
    "dinh_luong": ("g/m2", {"g/m2": 1, "g/m²": 1, "gsm": 1}),
    "mat_do_be_mat": ("mg/dm2", {"mg/dm2": 1, "mg/dm²": 1, "µg/dm2": 1e-3, "µg/dm²": 1e-3}),
    "ty_le_ngam": ("g/g", {"g/g": 1}),
    # quang phổ (IB2600579327): số sóng, không phải chiều dài
    "so_song": ("cm-1", {"cm-1": 1, "cm⁻¹": 1, "/cm": 1}),
}
# đơn vị đếm: giữ nguyên, không quy đổi chéo (cái ≠ bộ)
_DEM = {"cái", "chiếc", "bộ", "tấm", "cuộn", "lọ", "hộp", "túi", "vỉ", "ống", "chai", "can", "kênh", "cổng",
        "màn hình", "đầu dò", "khay", "test", "lần", "người", "máy", "góc", "bước", "mức", "loại", "chế độ",
        "kiểu", "ngôn ngữ", "miếng", "sợi", "đôi", "tờ", "bản in", "kết quả", "ngày làm việc"}

_ALIAS: dict[str, tuple[str, float]] = {}
for _dl, (_chuan, _m) in _BANG.items():
    for _a, _f in _m.items():
        _ALIAS[_a] = (_dl, _f)


def _khoa(s: str) -> str:
    s = unicodedata.normalize("NFC", s).lower().replace(" ", "").replace("μ", "µ")
    s = re.sub(r"\((?:w/w|v/v|w/v|kl/kl|tt/tt)\)", "", s)  # "% (w/w)" là phần trăm khối lượng
    return s.strip(".,;:()")


def tra_don_vi(don_vi: str | None) -> tuple[str, str, float] | None:
    """'giờ' → ('thoi_gian', 'h', 1.0); đơn vị đếm → ('dem', đơn vị, 1.0); lạ → None."""
    if not don_vi:
        return None
    k = _khoa(don_vi)
    if k in _ALIAS:
        dl, f = _ALIAS[k]
        return dl, _BANG[dl][0], f
    if unicodedata.normalize("NFC", don_vi).strip().lower() in _DEM:
        return "dem", don_vi.strip().lower(), 1.0
    return None


# số: -12,5 | 2.500 | 1.5 | 0,1 ; phần nghìn chỉ khi nhóm đầu khác 0
_SO = r"[-−]?\d+(?:[.,]\d+)*"
_TOKEN = re.compile(rf"(?P<so>{_SO})\s*(?P<dv>[^\d\s,;≥≤<>=~÷–\-+()]+(?:/[^\d\s,;()]+)?)?")
_TEN_DON_VI = sorted(_ALIAS, key=len, reverse=True)


def doc_so(s: str) -> float | None:
    """'2.500' → 2500; '5,5' → 5.5; '1.5' → 1.5; '0.025' → 0.025; '1.234.567,8' → 1234567.8."""
    s = s.strip().replace("−", "-")
    neg = s.startswith("-")
    s = s.lstrip("-")
    if re.fullmatch(r"[1-9]\d{0,2}(?:\.\d{3})+(?:,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?", s) and (s.count(",") > 1 or s.endswith(",000")):
        s = s.replace(",", "")  # 1,234,567 hoặc 50,000 kiểu Anh (phần thập phân ",000" không ai viết)
    elif re.fullmatch(r"\d+,\d+", s):
        s = s.replace(",", ".")
    try:
        v = float(s)
    except ValueError:
        return None
    return -v if neg else v


def _don_vi_dau(text: str) -> tuple[str | None, int]:
    """Đơn vị đứng ngay đầu chuỗi (sau số). Trả (đơn vị gốc, độ dài) theo bí danh dài nhất."""
    t = unicodedata.normalize("NFC", text).lower().replace("μ", "µ")
    gon = t.replace(" ", "")
    for a in _TEN_DON_VI:
        if gon.startswith(a):
            # độ dài trên chuỗi gốc (có khoảng trắng)
            n, dem = 0, 0
            while dem < len(a) and n < len(t):
                if t[n] != " ":
                    dem += 1
                n += 1
            sau = t[n:n + 1]
            if a.isalpha() and sau.isalpha():  # "m" trong "mm", "h" trong "hz"
                continue
            if a == "g" and text.lstrip()[:1] == "G":  # 27G là cỡ kim (gauge), không phải gam
                continue
            return text[:n].strip(), n
    for d in sorted(_DEM, key=len, reverse=True):
        if t.startswith(d) and not t[len(d):len(d) + 1].isalpha():
            return text[:len(d)], len(d)
    return None, 0


def _cap_so_don_vi(text: str) -> list[tuple[float, str | None, int, int]]:
    """Các cặp (số, đơn vị gốc, vị trí đầu, vị trí cuối) theo thứ tự trong chuỗi."""
    out = []
    for m in re.finditer(_SO, text):
        a = m.start()
        so = m.group(0)
        # "40-110": dấu trừ là gạch nối khoảng, không phải số âm
        if so.startswith(("-", "−")) and a > 0 and text[:a].rstrip()[-1:].isdigit():
            so, a = so[1:], a + 1
        elif a > 0 and (text[a - 1].isalnum() or text[a - 1] in "._/"):
            continue  # số dính chữ: "SpO2", "H2O", "DA4"
        v = doc_so(so)
        if v is None:
            continue
        dv, n = _don_vi_dau(text[m.end():].lstrip())
        cuoi = m.end() + (len(text[m.end():]) - len(text[m.end():].lstrip()) + n if dv else 0)
        out.append((v, dv, a, cuoi))
    return out


def _quy(v: float, dv: str | None, mac_dinh: tuple | None) -> tuple[float, str | None, str | None]:
    """Quy một số về đơn vị chuẩn. Trả (giá trị, đại lượng, đơn vị chuẩn)."""
    t = tra_don_vi(dv) if dv else mac_dinh
    if t is None:
        return v, None, None
    dl, chuan, f = t
    return v * f, dl, chuan


def _gon(x: float) -> float:
    r = round(x, 6)
    return int(r) if r == int(r) else r


_HOP_THOI_GIAN = {"thoi_gian", "thoi_han"}


def chuan_hoa(toan_tu: str, gia_tri: str, don_vi: str | None, tham_so: str = "") -> dict:
    """Chuẩn hóa một thông số. Trả dict:

    - `trang_thai`: `so` | `danh_sach` | `kich_thuoc` | `chu` (giá trị chữ) | `hoac` (hai ngưỡng thay thế) |
      `tinh_nang` | `khong_ro_don_vi` | `can_tach` (một dòng hai thông số) | `khong_doc_duoc`
    - `toan_tu`: toán tử dùng để so (có thể khác LLM, lý do ở `ghi_chu`)
    - `min`, `max`: theo đơn vị chuẩn (None nếu không áp dụng); `danh_sach`: các giá trị (số hoặc chữ)
    - `don_vi`, `dai_luong`: đơn vị chuẩn và đại lượng; `ghi_chu`: danh sách ghi chú cho người duyệt
    """
    gt = unicodedata.normalize("NFC", (gia_tri or "").strip())
    out: dict = {"trang_thai": None, "toan_tu": toan_tu, "min": None, "max": None, "danh_sach": None,
                 "don_vi": None, "dai_luong": None, "ghi_chu": []}
    # "1315 ±2%", "520 ~ 810 ±10mm": sai số cho phép không phải ngưỡng (người dùng chốt 11/12/2026) → tách ra
    sai_so = re.search(r"\s*(?:\(\s*)?(?:±|\+\s*/\s*-)\s*[≤<]?\s*\d+(?:[.,]\d+)?\s*(?:%|[^\d\s,;()]+)?\s*\)?\s*$", gt)
    if sai_so and re.search(r"\d", gt[:sai_so.start()]):
        out["ghi_chu"].append(f"sai số cho phép '{sai_so.group().strip()}' (không tính vào ngưỡng)")
        gt = gt[:sai_so.start()].strip()
    # "60 000" (khoảng trắng phân nghìn) → "60000"; "1500x1500", "140 × 180" → "1500 x 1500" (IB2600467487)
    gt = re.sub(r"(?<![\d.,])\d{1,3}(?: \d{3})+(?![\d.,])", lambda m: m.group().replace(" ", ""), gt)
    gt = re.sub(r"(\d)\s*[x×]\s*(?=\d)", r"\1 x ", gt)
    mac_dinh = tra_don_vi(don_vi)
    if don_vi and mac_dinh is None:
        # "V, Hz": hai đơn vị trong một ô → một dòng hai thông số
        phan = [p for p in re.split(r"[,;]| và ", don_vi) if p.strip()]
        if len(phan) > 1 and all(tra_don_vi(p) for p in phan):
            out["trang_thai"] = "can_tach"
            out["ghi_chu"].append(f"một dòng hai thông số (đơn vị '{don_vi}'): tách thành hai yêu cầu")
            return out
    cap = _cap_so_don_vi(gt)

    if toan_tu in ("co", "khong") and not cap:
        out["trang_thai"] = "tinh_nang"
        return out
    if toan_tu in ("=", "thuoc_danh_sach") and not cap:
        # giá trị chữ: "CsI hoặc tương đương", "Halogen hoặc LED" → so bằng chữ, người duyệt xét "tương đương"
        ds = [p.strip() for p in re.split(r"\s+hoặc\s+|[;/]|,\s+", gt) if p.strip()]
        out["trang_thai"] = "chu"
        out["danh_sach"] = [p for p in ds if not re.fullmatch(r"(?:các\s+)?(?:loại\s+)?tương đương", p, re.IGNORECASE)]
        if len(out["danh_sach"]) < len(ds):
            out["ghi_chu"].append("HSMT chấp nhận tương đương")
        return out
    if not cap:
        out["trang_thai"] = "khong_doc_duoc"
        out["ghi_chu"].append("không tìm thấy số trong giá trị")
        return out

    # quy từng số; số không có đơn vị dùng đơn vị của cột don_vi hoặc của số liền sau ("40-110 kV")
    quy = []
    for i, (v, dv, a, b) in enumerate(cap):
        md = mac_dinh
        if dv is None:
            sau = next((c[1] for c in cap[i + 1:] if c[1]), None)
            if sau and tra_don_vi(sau) and (mac_dinh is None or tra_don_vi(sau)[0] == mac_dinh[0]):
                md = tra_don_vi(sau)
        quy.append((*_quy(v, dv, md), dv, a, b))
    dai_luong = {q[1] for q in quy if q[1]}
    nhieu_nguong = len(re.findall(r"[≥≤<>]", gt)) > 1
    if re.search(r"\s+hoặc\s+", gt) and (len(dai_luong) > 1 or (nhieu_nguong and toan_tu == "thuoc_danh_sach")):
        # "≤ 2 nhịp/phút hoặc 1%": hai ngưỡng thay thế nhau, máy chào đạt một trong hai
        out["trang_thai"] = "hoac"
        out["danh_sach"] = [f"{_gon(q[0])} {q[2]}" if q[2] else str(_gon(q[0])) for q in quy]
        out["ghi_chu"].append("hai ngưỡng nối bằng 'hoặc': đạt một trong hai")
        return out
    if len(dai_luong) > 1 and not dai_luong <= _HOP_THOI_GIAN:
        out["trang_thai"] = "can_tach"
        out["ghi_chu"].append(f"giá trị có nhiều đại lượng ({', '.join(sorted(dai_luong))}): tách thành hai yêu cầu")
        return out

    # "5 giờ 30 phút": các cặp liền nhau cùng đại lượng thời gian, đơn vị giảm dần → cộng lại
    if len(quy) > 1 and all(q[1] == "thoi_gian" and q[3] for q in quy):
        giua = [gt[quy[i][5]:quy[i + 1][4]].strip() for i in range(len(quy) - 1)]
        if all(g in ("", "và") for g in giua):
            quy = [(sum(q[0] for q in quy), "thoi_gian", "h", None, quy[0][4], quy[-1][5])]
            out["ghi_chu"].append(f"cộng thời gian '{gt}'")

    dl = next((q[1] for q in quy if q[1]), None)
    chuan = next((q[2] for q in quy if q[2]), None)
    if dl == "thoi_han" or (dl == "thoi_gian" and "thoi_han" in dai_luong):
        chuan = "tháng"
    out["dai_luong"], out["don_vi"] = dl, chuan
    so = [_gon(q[0]) for q in quy]

    kich_thuoc = len(so) >= 2 and re.search(rf"{_SO}\s*\S*\s*[x×*]\s*{_SO}", gt, re.IGNORECASE)
    khoang = len(so) == 2 and re.search(r"\d\s*\S*\s*(?:-|–|÷|~|đến|tới|to)\s*[≥>]?\s*[-−]?\d", gt, re.IGNORECASE)
    if kich_thuoc:
        out["trang_thai"] = "kich_thuoc"
        out["danh_sach"] = so
    elif toan_tu in ("trong_khoang", "bao_phu") or khoang:
        if len(so) != 2:
            out["trang_thai"] = "khong_doc_duoc"
            out["ghi_chu"].append(f"toán tử khoảng nhưng có {len(so)} số")
            return out
        out["trang_thai"] = "so"
        out["min"], out["max"] = min(so), max(so)
        if toan_tu not in ("trong_khoang", "bao_phu"):
            out["ghi_chu"].append(f"giá trị là khoảng nhưng toán tử '{toan_tu}'")
        if toan_tu == "trong_khoang" and re.match(r"\s*(dải|phạm vi đo|khoảng đo)", tham_so, re.IGNORECASE):
            out["toan_tu"] = "bao_phu"
            out["ghi_chu"].append("đổi trong_khoang → bao_phu: thông số là dải đo, máy chào phải phủ cả dải")
    elif len(so) > 1:
        out["trang_thai"] = "danh_sach"
        out["danh_sach"] = so
        if toan_tu in (">=", "<=", ">", "<", "="):
            out["ghi_chu"].append(f"nhiều giá trị nhưng toán tử '{toan_tu}': kiểm lại (có thể một dòng hai thông số)")
    else:
        out["trang_thai"] = "so"
        v = so[0]
        if toan_tu in (">=", ">"):
            out["min"] = v
        elif toan_tu in ("<=", "<"):
            out["max"] = v
        else:
            out["min"] = out["max"] = v
    if dl is None:
        out["trang_thai"] = "khong_ro_don_vi" if (don_vi or any(q[3] for q in quy)) else out["trang_thai"]
        if don_vi:
            out["ghi_chu"].append(f"đơn vị '{don_vi}' chưa có trong bảng chuẩn hóa")
    return out


def quy_doi(gia_tri: str, don_vi: str | None = None) -> tuple[float | None, str | None]:
    """Một giá trị đơn (ví dụ thông số máy chào "5,5 h", "330 phút") → (số theo đơn vị chuẩn, đơn vị chuẩn)."""
    r = chuan_hoa("=", gia_tri, don_vi)
    return (r["min"], r["don_vi"]) if r["trang_thai"] == "so" else (None, r["don_vi"])


def hien_thi(c: dict) -> str:
    """Chuỗi ngắn cho bảng Excel: '≥ 5.5 h', '40–110 kV (phủ)', '[25, 50] mm/s'."""
    dv = f" {c['don_vi']}" if c.get("don_vi") and c["dai_luong"] != "dem" else (
        f" {c['don_vi']}" if c.get("don_vi") else "")
    tt = c["trang_thai"]
    if tt == "so":
        if c["min"] is not None and c["max"] is not None and c["min"] != c["max"]:
            return f"{c['min']}–{c['max']}{dv}" + (" (phủ cả dải)" if c["toan_tu"] == "bao_phu" else "")
        kh = {">=": "≥ ", ">": "> ", "<=": "≤ ", "<": "< "}.get(c["toan_tu"], "")
        return f"{kh}{c['min'] if c['min'] is not None else c['max']}{dv}"
    if tt in ("chu", "hoac"):
        return " hoặc ".join(str(x) for x in c["danh_sach"] or [])
    if tt in ("danh_sach", "kich_thuoc"):
        noi = " x " if tt == "kich_thuoc" else ", "
        return f"[{noi.join(str(x) for x in c['danh_sach'] or [])}]{dv}"
    return {"tinh_nang": "", "can_tach": "cần tách", "khong_ro_don_vi": "đơn vị chưa chuẩn hóa",
            "khong_doc_duoc": "chưa đọc được"}.get(tt, "")
