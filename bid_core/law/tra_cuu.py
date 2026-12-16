"""Tra luật theo Điều (hạng mục 0.6): `get_article`, `check_status`, `verify_quote`.

Đọc thẳng file nguyên văn qua `corpus` (không RAG). Không hợp nhất văn bản: trả nguyên văn gốc cùng
nguyên văn phần sửa đổi để người duyệt đọc cả hai. Mọi kết quả kèm nguồn (repo + commit law-wiki).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from difflib import SequenceMatcher

from bid_core.law.corpus import SUA_DOI, VAN_BAN, Dieu, Kho, load_kho, resolve_van_ban

NGUON_REPO = "phongsun01/law-wiki-bidding-v2"
NGUONG_QUOTE = 0.95

_QUOTED = re.compile(r"\"[^\"]*\"|“[^”]*”")
_DIEU_REF = re.compile(r"Điều\s+(\d+[a-zđ]?)")
_KHOAN_REF = re.compile(r"khoản\s+(\d+[a-zđ]?)")


@dataclass
class SuaDoi:
    van_ban: str  # văn bản sửa
    dieu: str  # Điều của văn bản sửa
    dich: str  # văn bản bị sửa
    dieu_dich: str
    khoan_dich: tuple[str, ...] | None  # None = chưa xác định được khoản
    khoan_nguon: dict[str, tuple[str, ...]]  # khoản của Điều sửa -> các khoản đích nó sửa


def _intro(s: str) -> str:
    """Phần mô tả thao tác sửa (trước 'như sau'), bỏ cụm trong ngoặc kép."""
    s = s.split("như sau")[0]
    return _QUOTED.sub("", s)


def _parse_amendment(vb_id: str, d: Dieu, dich: str) -> list[SuaDoi]:
    title = _QUOTED.sub("", d.tieu_de)
    title_targets = _DIEU_REF.findall(title)
    if title_targets:  # Điều sửa một Điều cụ thể (NĐ 349 Điều 1–18, 20–26)
        target = title_targets[-1]
        khoan_dich = set(_KHOAN_REF.findall(title))
        khoan_nguon: dict[str, tuple[str, ...]] = {}
        for k in d.khoan.values():
            first = _intro(k.lines[0]) if k.lines else ""
            ks = tuple(_KHOAN_REF.findall(first))
            if ks:
                khoan_nguon[k.so] = ks
                khoan_dich.update(ks)
        return [SuaDoi(vb_id, d.so, dich, target, tuple(sorted(khoan_dich)) or None, khoan_nguon)]
    # Điều thay/bãi bỏ cụm từ ở nhiều Điều (NĐ 349 Điều 19): đọc dòng đầu từng khoản, tách theo ';'
    found: dict[str, set[str]] = {}
    src: dict[str, dict[str, set[str]]] = {}
    for k in d.khoan.values():
        first = _intro(k.lines[0]) if k.lines else ""
        for seg in first.split(";"):
            targets = _DIEU_REF.findall(seg)
            if not targets:
                continue
            t = targets[-1]
            ks = set(_KHOAN_REF.findall(seg))
            found.setdefault(t, set()).update(ks)
            src.setdefault(t, {}).setdefault(k.so, set()).update(ks)
    return [
        SuaDoi(vb_id, d.so, dich, t, tuple(sorted(ks)) or None,
               {kn: tuple(sorted(v)) for kn, v in src[t].items()})
        for t, ks in found.items()
    ]


def _build_amendments(kho: Kho) -> dict[tuple[str, str], list[SuaDoi]]:
    out: dict[tuple[str, str], list[SuaDoi]] = {}
    for vb_id, targets in SUA_DOI.items():
        for dich, rng in targets.items():
            for n in rng:
                d = kho.get(vb_id, str(n))
                if d is None:
                    continue
                for sd in _parse_amendment(vb_id, d, dich):
                    out.setdefault((sd.dich, sd.dieu_dich), []).append(sd)
    return out


def amendments_of(van_ban: str, dieu: str, kho: Kho | None = None) -> list[SuaDoi]:
    kho = kho or load_kho()
    if "sua_doi" not in kho.cache:
        kho.cache["sua_doi"] = _build_amendments(kho)
    return kho.cache["sua_doi"].get((van_ban, str(dieu)), [])


def _nguon(kho: Kho) -> dict:
    return {"repo": NGUON_REPO, "commit": kho.commit}


def _vb_info(vb_id: str) -> dict:
    v = VAN_BAN[vb_id]
    return {"id": v.id, "so_hieu": v.so_hieu, "ten_ngan": v.ten_ngan, "trang_thai": v.trang_thai,
            "ngay_hieu_luc": v.ngay_hieu_luc}


def _chu_thich(kho: Kho, d: Dieu, tu: int | None = None, den: int | None = None) -> list[str]:
    """Chú thích sửa đổi của bản hợp nhất nằm trong Điều (hoặc trong khoảng dòng của khoản/điểm)."""
    notes = kho.chu_thich.get(d.van_ban, {})
    return [notes[n] for i, n in d.chu_thich
            if n in notes and (tu is None or tu <= i <= (den if den is not None else tu))]


def check_status(van_ban: str, dieu: str | int, khoan: str | int | None = None, ngay: str | None = None,
                 kho: Kho | None = None) -> dict:
    """Trạng thái hiệu lực theo Điều (và khoản nếu có).

    `ngay` (YYYY-MM-DD): mốc của gói thầu (ví dụ ngày phát hành HSMT) để cảnh báo chuyển tiếp.
    trang_thai: active | amended | superseded | khong_co.
    """
    kho = kho or load_kho()
    vb = resolve_van_ban(van_ban)
    dieu, khoan = str(dieu), (str(khoan) if khoan is not None else None)
    canh_bao: list[str] = list(vb.ghi_chu)
    res: dict = {"van_ban": _vb_info(vb.id), "dieu": dieu, "khoan": khoan, "sua_doi": [],
                 "canh_bao": canh_bao, "nguon": _nguon(kho)}

    if vb.trang_thai == "superseded":
        moi = VAN_BAN[vb.bi_thay_the_boi]
        res["trang_thai"] = "superseded"
        res["thay_the_boi"] = _vb_info(moi.id)
        canh_bao.append(f"{vb.ten_ngan} hết hiệu lực từ {vb.ngay_het_hieu_luc}, thay bởi {moi.ten_ngan}. "
                        "Không trích làm căn cứ, trừ khi đối chiếu chuyển tiếp.")
        if ngay and ngay < (vb.ngay_het_hieu_luc or ""):
            canh_bao.append(f"Mốc {ngay} trước ngày hết hiệu lực: xét điều khoản chuyển tiếp của {moi.ten_ngan}.")
        return res

    d = kho.get(vb.id, dieu)
    if d is None:
        res["trang_thai"] = "khong_co"
        canh_bao.append(f"Không tìm thấy Điều {dieu} {vb.ten_ngan} trong law-wiki.")
        return res
    if d.bai_bo:
        res["trang_thai"] = "bai_bo"
        res["chu_thich_sua_doi"] = _chu_thich(kho, d)
        canh_bao.append(f"Điều {dieu} {vb.ten_ngan} đã bị bãi bỏ. Không trích làm căn cứ.")
        return res
    if khoan is not None and khoan not in d.khoan:
        res["trang_thai"] = "khong_co"
        canh_bao.append(f"Không tìm thấy khoản {khoan} Điều {dieu} {vb.ten_ngan}.")
        return res

    if ngay and ngay < vb.ngay_hieu_luc:
        canh_bao.append(f"Mốc {ngay} trước ngày {vb.ten_ngan} có hiệu lực ({vb.ngay_hieu_luc}).")

    # Điều của văn bản sửa đổi: cho biết nó sửa Điều nào
    for dich, rng in SUA_DOI.get(vb.id, {}).items():
        if dieu.isdigit() and int(dieu) in rng:
            sds = _parse_amendment(vb.id, d, dich)
            res["sua_cho"] = [{"van_ban": sd.dich, "dieu": sd.dieu_dich, "khoan": list(sd.khoan_dich or [])}
                              for sd in sds]

    sds = amendments_of(vb.id, dieu, kho)
    trang_thai = "amended" if sds else "active"
    for sd in sds:
        vsd = VAN_BAN[sd.van_ban]
        dsd = kho.get(sd.van_ban, sd.dieu)
        res["sua_doi"].append({
            "van_ban": sd.van_ban, "so_hieu": vsd.so_hieu, "dieu": sd.dieu, "tieu_de": dsd.tieu_de,
            "ngay_hieu_luc": vsd.ngay_hieu_luc, "khoan_bi_sua": list(sd.khoan_dich) if sd.khoan_dich else None,
            "anchor": dsd.anchor,
            "trich_dan": f"Điều {sd.dieu} {vsd.ten_ngan}",
        })
        if ngay and ngay < vsd.ngay_hieu_luc:
            canh_bao.append(f"Mốc {ngay} trước ngày {vsd.ten_ngan} có hiệu lực ({vsd.ngay_hieu_luc}): nguyên văn "
                            f"gốc có thể còn áp dụng theo điều khoản chuyển tiếp của {vsd.ten_ngan}; cần người duyệt xét.")

    if khoan is not None and sds:
        known = [sd for sd in sds if sd.khoan_dich is not None]
        if any(khoan in (sd.khoan_dich or ()) for sd in sds):
            res["khoan_trang_thai"] = "bi_sua"
        elif len(known) == len(sds):
            res["khoan_trang_thai"] = "khong_bi_sua"
            trang_thai = "active"
            canh_bao.append(f"Điều {dieu} có khoản khác bị sửa; khoản {khoan} giữ nguyên theo dữ liệu đã tách.")
        else:
            res["khoan_trang_thai"] = "chua_xac_dinh"
            canh_bao.append("Chưa xác định được khoản bị sửa: đọc toàn văn Điều sửa đổi.")
    res["trang_thai"] = trang_thai
    if trang_thai == "amended":
        canh_bao.append("Khi trích phải ghi kèm văn bản sửa đổi: " + "; ".join(x["trich_dan"] for x in res["sua_doi"]))
    return res


def get_article(van_ban: str, dieu: str | int, khoan: str | int | None = None, diem: str | None = None,
                ngay: str | None = None, kho: Kho | None = None) -> dict:
    """Nguyên văn Điều/khoản/điểm + vị trí + trạng thái + nguyên văn phần sửa đổi (nếu có)."""
    kho = kho or load_kho()
    st = check_status(van_ban, dieu, khoan, ngay=ngay, kho=kho)
    if st["trang_thai"] in ("superseded", "khong_co", "bai_bo"):
        return {**st, "nguyen_van": None}
    vb_id = st["van_ban"]["id"]
    d = kho.get(vb_id, str(dieu))
    node, anchor = d, d.anchor
    trich = f"Điều {d.so} {VAN_BAN[vb_id].ten_ngan}"
    if khoan is not None:
        node = d.khoan[str(khoan)]
        anchor += f"/khoan-{node.so}"
        trich = f"khoản {node.so} " + trich
        if diem is not None:
            if diem not in node.diem:
                return {**st, "trang_thai": "khong_co", "nguyen_van": None,
                        "canh_bao": st["canh_bao"] + [f"Không tìm thấy điểm {diem}."]}
            node = node.diem[diem]
            anchor += f"/diem-{node.so}"
            trich = f"điểm {node.so} " + trich
    out = {
        **st,
        "tieu_de": d.tieu_de,
        "trich_dan": trich,
        "nguyen_van": node.nguyen_van,
        "vi_tri": {"file": d.file, "dong": node.dong, "dong_cuoi": node.dong_cuoi, "anchor": anchor},
        "nguyen_van_sua_doi": [],
    }
    ct = _chu_thich(kho, d, *((node.dong, node.dong_cuoi) if node is not d else (None, None)))
    if ct:
        out["chu_thich_sua_doi"] = ct  # bản hợp nhất: nguyen_van đã gồm phần sửa đổi
    for sd in amendments_of(vb_id, d.so, kho):
        dsd = kho.get(sd.van_ban, sd.dieu)
        parts = None
        if khoan is not None and sd.khoan_nguon:
            hit = [kn for kn, ks in sd.khoan_nguon.items() if str(khoan) in ks]
            if hit:
                parts = [dsd.khoan[kn] for kn in hit]
        if khoan is not None and sd.khoan_dich is not None and str(khoan) not in sd.khoan_dich:
            continue  # sửa khoản khác
        text = "\n".join(p.nguyen_van for p in parts) if parts else dsd.nguyen_van
        out["nguyen_van_sua_doi"].append({
            "van_ban": sd.van_ban, "dieu": sd.dieu, "khoan": [p.so for p in parts] if parts else None,
            "trich_dan": f"Điều {sd.dieu} {VAN_BAN[sd.van_ban].ten_ngan}", "nguyen_van": text,
            "vi_tri": {"file": dsd.file, "dong": dsd.dong, "dong_cuoi": dsd.dong_cuoi, "anchor": dsd.anchor},
        })
    if out["nguyen_van_sua_doi"]:
        out["luu_y"] = "Chưa hợp nhất: nguyen_van là bản gốc; đọc cùng nguyen_van_sua_doi."
    return out


# ---------------------------------------------------------------- kiểm trích dẫn


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFC", s)
    s = s.replace("“", '"').replace("”", '"').replace("‘", "'").replace("’", "'")
    return re.sub(r"\s+", " ", s).strip().lower()


def similarity(quote: str, text: str) -> float:
    q, t = _norm(quote), _norm(text)
    if not q:
        return 0.0
    if q in t:
        return 1.0
    qw, tw = q.split(" "), t.split(" ")
    n = len(qw)
    best = 0.0
    for size in {max(1, n - 2), n, n + 2}:
        for i in range(max(1, len(tw) - size + 1)):
            r = SequenceMatcher(None, q, " ".join(tw[i:i + size]), autojunk=False).ratio()
            best = max(best, r)
    return best


def verify_quote(van_ban: str, dieu: str | int, quote: str, khoan: str | int | None = None,
                 diem: str | None = None, kho: Kho | None = None) -> dict:
    """Kiểm `quote` có trong nguyên văn (gốc hoặc sửa đổi) không, khớp mờ ≥ 0,95."""
    art = get_article(van_ban, dieu, khoan, diem, kho=kho)
    if not art.get("nguyen_van"):
        return {"khop": False, "diem_khop": 0.0, "trang_thai": art["trang_thai"], "canh_bao": art["canh_bao"]}
    candidates = [("goc", art["trich_dan"], art["nguyen_van"])]
    candidates += [("sua_doi", x["trich_dan"], x["nguyen_van"]) for x in art["nguyen_van_sua_doi"]]
    scored = [(similarity(quote, txt), kind, ref) for kind, ref, txt in candidates]
    score, kind, ref = max(scored)
    return {
        "khop": score >= NGUONG_QUOTE,
        "diem_khop": round(score, 4),
        "khop_voi": kind,
        "trich_dan": ref,
        "trang_thai": art["trang_thai"],
        "canh_bao": art["canh_bao"],
        "nguon": art["nguon"],
    }
