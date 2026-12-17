"""Kiểm `quote` bằng code (hạng mục 1.3): chuẩn hóa, khớp chính xác hoặc khớp mờ ≥ 0,95, trả offset.

`quote` có thể kéo sang vài khối liền sau trong cùng tài liệu (PDF ngắt dòng, ô bảng DOCX): khi đó
trả thêm `block_id_cuoi`. Không khớp thì tìm thử trong cả tài liệu để gợi ý khối đúng, nhưng dòng vẫn
`khong_khop` (bắt buộc `needs_review`).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from difflib import SequenceMatcher
from functools import lru_cache

NGUONG_KHOP_MO = 0.95
SO_KHOI_NOI_TIEP = 4  # quote được kéo tối đa sang 4 khối liền sau

KHOP = "khop"
KHOP_MO = "khop_mo"
KHONG_KHOP = "khong_khop"

_TRANS = str.maketrans({
    "“": '"', "”": '"', "„": '"', "‘": "'", "’": "'", "–": "-", "—": "-", "‑": "-", "−": "-",
    " ": " ", "\u200b": "", "﻿": "", "…": "...",
})


_DIGIT_TOKEN_RE = re.compile(r"\d+(?:[.,]\d+)*")


@lru_cache(maxsize=8192)
def _norm_map_cached(s: str) -> tuple[str, tuple[int, ...]]:
    """Bộ đệm chuẩn hóa theo khối văn bản để không tính lại hàng nghìn lần khi rà gói lớn."""
    s = unicodedata.normalize("NFC", s)
    out: list[str] = []
    idx: list[int] = []
    prev_space = True
    for i, ch in enumerate(s):
        t = ch.translate(_TRANS)
        for c in t:
            if c.isspace():
                if prev_space:
                    continue
                out.append(" ")
                idx.append(i)
                prev_space = True
            else:
                for c2 in c.lower():
                    out.append(c2)
                    idx.append(i)
                prev_space = False
    if out and out[-1] == " ":
        out.pop()
        idx.pop()
    return "".join(out), tuple(idx)


def norm_map(s: str) -> tuple[str, list[int]]:
    """Chuỗi chuẩn hóa (NFC, gộp khoảng trắng, chữ thường, ký tự đồng nghĩa) + bản đồ vị trí về chuỗi gốc."""
    txt, idx = _norm_map_cached(s)
    return txt, list(idx)


def norm(s: str) -> str:
    return _norm_map_cached(s)[0]


def _digit_tokens(s: str) -> list[str]:
    return [tok.replace(",", ".") for tok in _DIGIT_TOKEN_RE.findall(s)]


@dataclass
class KetQuaQuote:
    trang_thai: str
    diem: float
    bat_dau: int | None = None  # offset trong văn bản khối đầu (hoặc chuỗi nối)
    ket_thuc: int | None = None
    block_id_cuoi: str | None = None
    block_id_goi_y: str | None = None

    @property
    def khop(self) -> bool:
        return self.trang_thai in (KHOP, KHOP_MO)

    def to_dict(self) -> dict:
        d = {"trang_thai_quote": self.trang_thai, "diem_khop": round(self.diem, 4)}
        if self.bat_dau is not None:
            d["offset"] = [self.bat_dau, self.ket_thuc]
        if self.block_id_cuoi:
            d["block_id_cuoi"] = self.block_id_cuoi
        if self.block_id_goi_y:
            d["block_id_goi_y"] = self.block_id_goi_y
        return d


def _fuzzy(q: str, t: str) -> tuple[float, int, int]:
    """Điểm tốt nhất của q so với một đoạn liên tục của t (cửa sổ theo ranh giới từ)."""
    if not q or not t:
        return 0.0, 0, 0
    if len(t) <= len(q) * 1.1:
        return SequenceMatcher(None, q, t, autojunk=False).ratio(), 0, len(t)
    n = len(q)
    min_rem = max(1, int(n * NGUONG_KHOP_MO) - 2)
    starts = [0] + [m.end() for m in re.finditer(" ", t)]
    best = (0.0, 0, 0)
    sm = SequenceMatcher(None, "", q, autojunk=False)
    sizes = (n - max(2, n // 20), n, n + max(2, n // 20))
    for s in starts:
        if len(t) - s < min_rem:
            break
        for size in sizes:
            e = min(len(t), s + size)
            sm.set_seq1(t[s:e])
            threshold = max(best[0], NGUONG_KHOP_MO - 0.15)
            if sm.real_quick_ratio() <= threshold or sm.quick_ratio() <= threshold:
                continue
            r = sm.ratio()
            if r > best[0]:
                best = (r, s, e)
        if best[0] == 1.0:
            break
    return best


def match_text(quote: str, text: str) -> tuple[str, float, int | None, int | None]:
    """So `quote` với một văn bản. Trả (trạng thái, điểm, offset đầu, offset cuối) theo văn bản gốc."""
    q = norm(quote)
    t, idx = _norm_map_cached(text)
    if not q:
        return KHONG_KHOP, 0.0, None, None
    pos = t.find(q)
    if pos >= 0:
        return KHOP, 1.0, idx[pos], idx[pos + len(q) - 1] + 1
    score, s, e = _fuzzy(q, t)
    if score >= NGUONG_KHOP_MO and e > s:
        # Không cho phép khớp mờ nếu làm sai lệch chữ số (ví dụ '≥ 100 kW' thành '≥ 10 kW')
        if _digit_tokens(q) != _digit_tokens(t[s:e]):
            return KHONG_KHOP, score, None, None
        return KHOP_MO, score, idx[s], idx[e - 1] + 1
    return KHONG_KHOP, score, None, None


def verify_quote(quote: str, block_id: str, doc_blocks: list, pos: dict[str, int]) -> KetQuaQuote:
    """Kiểm `quote` tại `block_id`. `doc_blocks` là danh sách khối của tài liệu chứa khối đó (theo thứ tự),
    `pos` ánh xạ block_id → chỉ số trong `doc_blocks`."""
    i = pos.get(block_id)
    if i is None:
        return KetQuaQuote(KHONG_KHOP, 0.0)
    best = KetQuaQuote(KHONG_KHOP, 0.0)
    joined = ""
    for k in range(SO_KHOI_NOI_TIEP + 1):
        if i + k >= len(doc_blocks):
            break
        joined = doc_blocks[i].van_ban if k == 0 else joined + " " + doc_blocks[i + k].van_ban
        st, sc, a, b = match_text(quote, joined)
        if st != KHONG_KHOP and k and (a or 0) >= len(doc_blocks[i].van_ban):
            st = KHONG_KHOP  # quote phải bắt đầu trong khối block_id, chỉ được kéo sang khối sau
        if st != KHONG_KHOP:
            # khớp trọn trong khối đầu thì không ghi block_id_cuoi
            cuoi = doc_blocks[i + k].block_id if k and (b or 0) > len(doc_blocks[i].van_ban) else None
            res = KetQuaQuote(st, sc, a, b, cuoi)
            if st == KHOP:
                return res
            if sc > best.diem:
                best = res
        elif sc > best.diem and best.trang_thai == KHONG_KHOP:
            best = KetQuaQuote(KHONG_KHOP, sc)
        if len(joined) > len(quote) * 3 + 200:
            break
    if best.khop:
        return best
    # gợi ý: quote có nguyên văn ở khối khác của cùng tài liệu
    q = norm(quote)
    for b in doc_blocks:
        if q and q in norm(b.van_ban):
            best.block_id_goi_y = b.block_id
            break
    return best
