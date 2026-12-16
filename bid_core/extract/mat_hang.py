"""Ranh giới mặt hàng trong Chương V dạng PDF (hạng mục 1.6).

Bảng yêu cầu kỹ thuật của gói nhiều mặt hàng (ví dụ IB2600617857, 73 mặt hàng vật tư) khi đọc từ PDF bị dồn dòng:
một khối có thể chứa đuôi mặt hàng trước và đầu mặt hàng sau ("100 cái/hộp 2 Chổi đánh bóng..."). Code lấy danh
mục từ Biểu phạm vi cung cấp (Chương IV webform: "<STT> <Tên> <ĐVT> <KL> Theo quy định tại Chương V"), rồi tìm
"<STT> <hai từ đầu của tên>" theo đúng thứ tự trong Chương V. Không thấy thì bỏ qua mặt hàng đó, không đoán.
"""

from __future__ import annotations

import re
import unicodedata

from .goi import GoiDaParse

_DVT_KL = re.compile(r"\s+\S+\s+[\d.,]+\s*$")  # "... Cái 5.100" ở cuối tên
# Mẫu 01A gói nhiều phần: "<STT> <Mã phần lô> <Tên phần lô> <Danh mục hàng hóa> ..."; mã PP có thể bị ngắt dòng
_MA_PHAN = re.compile(r"^PP\d{3,}(?:\s\d{1,6})?\s+")
_TIEN_TO_PHAN = re.compile(r"^Phần\s+\d+\s*[.:]?\s*", re.IGNORECASE)
_NHIN_TRUOC = 4
# mục sau bảng TSKT ("1.3. Các yêu cầu khác", "Mục 2. Bản vẽ", "* Ghi chú: ...", "BIỂU MẪU DỰ THẦU VỀ MẶT KỸ THUẬT"):
# mặt hàng cuối dừng trước đó
_HET_BANG = re.compile(r"^\s*(?:1\.[3-9]\.?\s|Mục\s+[2-9]\b|\*\s*Ghi\s+chú\b|BIỂU\s+MẪU\s+DỰ\s+THẦU)")


def _nfc(s: str) -> str:
    return unicodedata.normalize("NFC", " ".join(s.split()))


def _bo_lap(ten: str) -> str:
    """Tên phần lô và danh mục hàng hóa trùng nhau ("Phần 1. X Phần 1. X <ĐVT>") → giữ một lần.

    Đuôi ĐVT nhiều từ ("Hệ thống 1") có thể chỉ bị cắt một phần, nên so lặp ở đầu tên, không đòi đúng hai nửa.
    """
    tu = ten.split()
    for n in range(len(tu) // 2, 1, -1):
        if tu[:n] == tu[n:2 * n]:
            return " ".join(tu[:n])
    return ten


def _mau_tu_dau(ten: str) -> str:
    """Regex cho từ đầu của tên (bỏ "Phần n."), chịu được khoảng trắng chèn giữa chữ của PDF ("Đ èn")."""
    goc = _TIEN_TO_PHAN.sub("", ten).split() or ten.split()
    return r"\s?".join(re.escape(c) for c in goc[0])


def danh_muc_pham_vi(goi: GoiDaParse) -> list[dict]:
    """[{stt, ten}] theo Biểu phạm vi cung cấp của webform; rỗng nếu không đọc được."""
    bd = (goi.summary.get("ban_do_trang") or {}).get("chuong_4_mau_01")
    if not bd or "WF" not in goi.theo_tai_lieu:
        return []
    txt = _nfc(" ".join(k.van_ban for k in goi.theo_tai_lieu["WF"]
                        if k.trang and bd["tu"] <= k.trang <= bd["den"]))
    out, pos, stt = [], 0, 1
    while True:
        so = re.compile(rf"(?<![\d.,/])0?{stt}\s+(?=\S)")
        m = so.search(txt, pos)
        het = txt.find("Theo quy", m.end()) if m else -1
        if not m or het < 0:
            break
        # "12 tháng (Giao hàng...) 12 Chỉ khâu": lấy lần xuất hiện STT cuối cùng trước "Theo quy"
        dau = [x for x in so.finditer(txt, m.start(), het)][-1]
        ten = _bo_lap(_MA_PHAN.sub("", _DVT_KL.sub("", txt[dau.end():het]).strip()))
        out.append({"stt": stt, "ten": ten})
        pos, stt = het, stt + 1
    return out


def ranh_gioi(goi: GoiDaParse, tai_lieu: str = "CV") -> list[dict]:
    """[{stt, ten, block_dau, block_cuoi, giua_khoi}] cho Chương V PDF; rỗng nếu Chương V không phải PDF."""
    khoi = goi.theo_tai_lieu.get(tai_lieu) or []
    if not khoi or all(k.trang is None for k in khoi):
        return []  # DOCX: bảng có ô STT riêng, parser 1.1 đã tách theo hàng
    dm = danh_muc_pham_vi(goi)
    if len(dm) < 2:
        return []
    out: list[dict] = []
    i = 0  # chỉ số mặt hàng đang tìm
    truoc = None  # khối liền trước
    for k in khoi:
        t = _nfc(k.van_ban)
        pos = 0
        # STT nằm riêng một khối, tên ở khối sau ("1" | "MÁY X" | "QUANG K..."): mặt hàng bắt đầu từ khối STT
        if truoc is not None and i < len(dm) and re.fullmatch(rf"0?{dm[i]['stt']}", _nfc(truoc.van_ban)) \
                and re.match(_mau_tu_dau(dm[i]["ten"]), t, re.IGNORECASE):
            out.append({"stt": dm[i]["stt"], "ten": dm[i]["ten"], "block_dau": truoc.block_id, "giua_khoi": False,
                        "vi_tri": 0})
            i += 1
        truoc = k
        while i < len(dm):
            # thử mặt hàng đang tìm và vài mặt hàng sau (tên ở Chương V có thể khác Biểu phạm vi: bỏ qua, không đoán)
            tim = []
            for j in range(i, min(i + _NHIN_TRUOC, len(dm))):
                tu_dau = _mau_tu_dau(dm[j]["ten"])
                m = re.compile(rf"(?:^|(?<=\s))0?{dm[j]['stt']}\s+{tu_dau}", re.IGNORECASE).search(t, pos)
                if m:
                    tim.append((m.start(), j, m))
            if not tim:
                break
            _, j, m = min(tim)
            out.append({"stt": dm[j]["stt"], "ten": dm[j]["ten"], "block_dau": k.block_id, "giua_khoi": m.start() > 0,
                        "vi_tri": m.start()})
            pos, i = m.end(), j + 1
    ids = [k.block_id for k in khoi]
    tskt = [b for b in goi.chunks.get("05_chuong_v_tskt", []) if b in set(ids)]
    het = tskt[-1] if tskt else ids[-1]  # mặt hàng cuối dừng ở cuối chunk TSKT, không ôm phần ghi chú sau bảng
    if out:
        sau = ids[ids.index(out[-1]["block_dau"]) + 1:ids.index(het) + 1]
        dau_muc = next((b for b in sau if _HET_BANG.match(goi.khoi[b].van_ban)), None)
        if dau_muc:
            het = ids[ids.index(dau_muc) - 1]
    for a, b in zip(out, out[1:] + [None]):
        if b is None:
            a["block_cuoi"] = het if ids.index(het) >= ids.index(a["block_dau"]) else ids[-1]
        else:
            j = ids.index(b["block_dau"])
            a["block_cuoi"] = b["block_dau"] if b["giua_khoi"] else ids[max(j - 1, ids.index(a["block_dau"]))]
    return out


def gan_mat_hang(goi: GoiDaParse, rg: list[dict], block_id: str, quote: str = "") -> dict | None:
    """Mặt hàng chứa dòng (block_id, quote). Khối giáp ranh có hai mặt hàng: xét vị trí quote trong khối."""
    if not rg or block_id not in goi.khoi:
        return None
    k = goi.khoi[block_id]
    k0 = goi.khoi.get(rg[0]["block_dau"])
    if k0 is None or k.tai_lieu != k0.tai_lieu:
        return None
    vt = goi.vi_tri
    t = _nfc(k.van_ban)
    q = t.find(_nfc(quote)[:40]) if quote else -1
    chon = None
    for mh in rg:
        a, b = vt[mh["block_dau"]], vt[mh["block_cuoi"]]
        if not a <= vt[block_id] <= b:
            continue
        if mh["block_dau"] == block_id and mh["giua_khoi"] and q >= 0 and q < mh["vi_tri"]:
            continue  # quote nằm trước điểm bắt đầu mặt hàng này trong khối
        chon = mh
    return {"stt": chon["stt"], "ten": chon["ten"]} if chon else None
