"""Đọc DOCX thành khối, theo đúng thứ tự văn bản (đoạn ngoài bảng và đoạn trong ô bảng).

`block_id` = `<mã>:<n>`, n là số thứ tự đoạn không rỗng (sau chuẩn hóa), đếm từ 1, bỏ ô gộp dọc
(vMerge tiếp nối) vì ô đó không có nội dung riêng. Cách đánh số này khớp golden set nháp
IB2600622367 (`CV:n`, `M3:n`).
"""

from __future__ import annotations

from pathlib import Path

import docx
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from .models import Block
from .text import normalize_line

_W_P = qn("w:p")
_W_TBL = qn("w:tbl")
_W_TR = qn("w:tr")
_W_TC = qn("w:tc")
_W_SDT = qn("w:sdt")
_W_SDT_CONTENT = qn("w:sdtContent")
_W_CUSTOM_XML = qn("w:customXml")


def _children(el):
    """Con trực tiếp, đi xuyên qua content control (sdt) và customXml."""
    for ch in el.iterchildren():
        if ch.tag in (_W_SDT, _W_CUSTOM_XML):
            inner = ch.find(_W_SDT_CONTENT) if ch.tag == _W_SDT else ch
            if inner is not None:
                yield from _children(inner)
        else:
            yield ch


def _is_heading(p: Paragraph) -> bool:
    try:
        name = (p.style.name or "").lower() if p.style is not None else ""
    except (KeyError, AttributeError, ValueError):  # style hỏng trong file
        name = ""
    return name.startswith(("heading", "title", "tiêu đề"))


def _grid_span(tc) -> int:
    tcpr = tc.tcPr
    if tcpr is not None and tcpr.gridSpan is not None and tcpr.gridSpan.val:
        return int(tcpr.gridSpan.val)
    return 1


def _is_vmerge_continue(tc) -> bool:
    tcpr = tc.tcPr
    if tcpr is None:
        return False
    vm = tcpr.find(qn("w:vMerge"))
    if vm is None:
        return False
    return vm.get(qn("w:val")) in (None, "continue")


def _is_header_row(tr) -> bool:
    trpr = tr.find(qn("w:trPr"))
    return trpr is not None and trpr.find(qn("w:tblHeader")) is not None


def read_docx(path: Path, ma: str) -> list[Block]:
    d = docx.Document(str(path))
    blocks: list[Block] = []
    counter = {"n": 0, "bang": 0}

    def add(p_el, parent, bang=None, hang=None, cot=None, header=False):
        p = Paragraph(p_el, parent)
        t = normalize_line(p.text)
        if not t:
            return
        counter["n"] += 1
        loai = "tieu_de" if _is_heading(p) else ("o_bang" if bang is not None else "doan")
        blocks.append(
            Block(
                block_id=f"{ma}:{counter['n']}",
                loai=loai,
                van_ban=t,
                bang=bang,
                hang=hang,
                cot=cot,
                hang_tieu_de=header,
            )
        )

    def walk(container_el, parent, ctx=None):
        for ch in _children(container_el):
            if ch.tag == _W_P:
                if ctx:
                    add(ch, parent, *ctx)
                else:
                    add(ch, parent)
            elif ch.tag == _W_TBL:
                walk_table(ch, parent)

    def walk_table(tbl, parent):
        counter["bang"] += 1
        bang = counter["bang"]
        hang = 0
        for tr in _children(tbl):
            if tr.tag != _W_TR:
                continue
            hang += 1
            header = _is_header_row(tr)
            cot = 1
            for tc in _children(tr):
                if tc.tag != _W_TC:
                    continue
                span = _grid_span(tc)
                if not _is_vmerge_continue(tc):
                    walk(tc, parent, (bang, hang, cot, header))
                cot += span

    walk(d.element.body, d._body)
    return blocks
