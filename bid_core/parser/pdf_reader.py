"""Đọc PDF có lớp chữ bằng pypdfium2 (Apache-2.0/BSD, thay PyMuPDF AGPL của script gốc).

PDF không có lớp chữ (bản scan) → trạng thái `can_ocr`; MVP không làm OCR HSMT.
`block_id` = `<mã>:<trang>.<n>`: khối thứ n trên trang (từ 1), khối không vắt qua trang.
"""

from __future__ import annotations

from contextlib import contextmanager
from contextvars import ContextVar
import re
from pathlib import Path
from typing import Callable

import pypdfium2 as pdfium

from .models import Block
from .text import normalize

PageOcrFn = Callable[[Path, list[int]], dict[int, str]]
_PAGE_OCR_FN: ContextVar[PageOcrFn | None] = ContextVar("bid_core_page_ocr_fn", default=None)


@contextmanager
def with_page_ocr(fn: PageOcrFn | None):
    """Bật tạm thời callback OCR cho các trang thiếu lớp chữ trong `read_pdf_pages`."""
    token = _PAGE_OCR_FN.set(fn)
    try:
        yield
    finally:
        _PAGE_OCR_FN.reset(token)

EGP_FOOTER_RE = re.compile(
    r"(?m)^\s*Tài liệu được in từ Hệ thống e-GP tại địa chỉ https?://muasamcong\.mof\.gov\.vn/?(?:\s+\d{1,4})?\s*$"
)

# Ngưỡng nhận biết lớp chữ: trang có ít hơn MIN_CHARS ký tự chữ/số coi như không có chữ.
MIN_CHARS_PER_PAGE = 25
# Tỉ lệ trang có chữ tối thiểu để coi cả tài liệu là "có lớp chữ".
MIN_TEXT_PAGE_RATIO = 0.5

_BULLET_RE = re.compile(r"^[\-\+\*•·●▪◦–]\s*")
_START_RE = re.compile(
    r"^(?:"
    r"\d{1,3}(?:\.\d{1,3})*[\.\)]\s"  # 1. / 1.2. / 1)
    r"|[a-zđ][\)\.]\s"  # a) / b.
    r"|[IVXLC]{1,6}\.\s"  # II.
    r"|(?:Chương|Mục|Mẫu số|Phần|Điều|Bảng|Ghi chú)\b"
    r"|E-(?:CDNT|BDL|ĐKC|ĐKCT|TBMT)\b"
    r"|PP\d{8,12}\b"
    r")"
)


def clean_page_text(text: str) -> str:
    """Bỏ chân trang e-GP và số trang đứng riêng ở cuối trang."""
    text = EGP_FOOTER_RE.sub("", normalize(text))
    lines = text.split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    if lines and re.fullmatch(r"\d{1,4}", lines[-1].strip()):
        lines.pop()
    return "\n".join(lines).strip()


def _count_alnum(s: str) -> int:
    return sum(1 for c in s if c.isalnum())


def read_pdf_pages(path: Path) -> list[str]:
    """Văn bản thô (đã chuẩn hóa NFC, chưa bỏ chân trang) của từng trang."""
    doc = pdfium.PdfDocument(str(path))
    try:
        pages = []
        for i in range(len(doc)):
            page = doc[i]
            tp = page.get_textpage()
            try:
                pages.append(normalize(tp.get_text_range()))
            finally:
                tp.close()
                page.close()
    finally:
        doc.close()

    ocr_fn = _PAGE_OCR_FN.get()
    if ocr_fn is not None and pages:
        empty_pages = pages_without_text(pages)
        if empty_pages:
            rescued = ocr_fn(path, empty_pages) or {}
            for pno, ocr_txt in rescued.items():
                if 1 <= pno <= len(pages) and ocr_txt and ocr_txt.strip():
                    pages[pno - 1] = normalize(ocr_txt)
    return pages


def pages_without_text(pages: list[str]) -> list[int]:
    """Số trang (từ 1) không có lớp chữ."""
    return [i + 1 for i, t in enumerate(pages) if _count_alnum(t) < MIN_CHARS_PER_PAGE]


def needs_ocr(pages: list[str]) -> bool:
    if not pages:
        return True
    empty = len(pages_without_text(pages))
    return (len(pages) - empty) / len(pages) < MIN_TEXT_PAGE_RATIO


def _is_upper_heading(s: str) -> bool:
    letters = [c for c in s if c.isalpha()]
    return len(letters) >= 4 and all(c.isupper() for c in letters)


def segment_page(text: str) -> list[str]:
    """Ghép các dòng của một trang thành đoạn.

    Ngắt đoạn khi: dòng trống; dòng mới bắt đầu bằng gạch đầu dòng, đánh số, "Chương/Mục/Mẫu số...",
    E-CDNT/E-BDL, mã phần PP...; dòng trước kết thúc bằng . : ; ! ?; dòng trước hoặc dòng mới
    là tiêu đề viết hoa.
    """
    paras: list[str] = []
    cur: list[str] = []
    prev = ""
    for ln in text.split("\n"):
        s = ln.strip()
        if not s:
            if cur:
                paras.append(" ".join(cur))
                cur = []
            prev = ""
            continue
        new = (
            not cur
            or _BULLET_RE.match(s) is not None
            or _START_RE.match(s) is not None
            or prev.endswith((".", ":", ";", "!", "?"))
            or _is_upper_heading(s)
            or _is_upper_heading(prev)
        )
        if new and cur:
            paras.append(" ".join(cur))
            cur = []
        cur.append(s)
        prev = s
    if cur:
        paras.append(" ".join(cur))
    return paras


def blocks_from_pages(pages: list[str], ma: str) -> list[Block]:
    blocks: list[Block] = []
    for pno, raw in enumerate(pages, 1):
        for n, para in enumerate(segment_page(clean_page_text(raw)), 1):
            loai = "tieu_de" if _is_upper_heading(para) and len(para) < 160 else "doan"
            blocks.append(Block(block_id=f"{ma}:{pno}.{n}", loai=loai, van_ban=para, trang=pno))
    return blocks
