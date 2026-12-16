"""Đọc một file HSMT (DOCX / PDF có lớp chữ / XLSX) thành `ParsedDocument`."""

from __future__ import annotations

import hashlib
import unicodedata
from pathlib import Path

from . import models
from .docx_reader import read_docx
from .models import ParsedDocument
from .pdf_reader import blocks_from_pages, needs_ocr, pages_without_text, read_pdf_pages
from .xlsx_reader import read_xlsx


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_document(path: Path, ma: str, vai_tro: str = "khac", rel: str | None = None) -> ParsedDocument:
    path = Path(path)
    ext = path.suffix.lower().lstrip(".")
    doc = ParsedDocument(
        ma=ma,
        ten_file=unicodedata.normalize("NFC", path.name),
        duong_dan=unicodedata.normalize("NFC", rel or path.name),
        sha256=sha256_file(path),
        dinh_dang=ext,
        vai_tro=vai_tro,
    )
    try:
        if ext == "docx":
            doc.blocks = read_docx(path, ma)
        elif ext == "pdf":
            pages = read_pdf_pages(path)
            doc.so_trang = len(pages)
            doc.trang_khong_chu = pages_without_text(pages)
            if needs_ocr(pages):
                doc.trang_thai = models.CAN_OCR
                doc.ghi_chu = (
                    f"PDF không có lớp chữ ({len(doc.trang_khong_chu)}/{len(pages)} trang không có chữ): "
                    "cần OCR. MVP chưa làm OCR HSMT; xin bản DOCX hoặc PDF có lớp chữ."
                )
            else:
                doc.blocks = blocks_from_pages(pages, ma)
                if doc.trang_khong_chu:
                    doc.ghi_chu = f"Có {len(doc.trang_khong_chu)} trang không có chữ (ảnh/scan): cần xem tay."
        elif ext in ("xlsx", "xlsm"):
            doc.blocks = read_xlsx(path, ma)
        else:
            doc.trang_thai = models.KHONG_HO_TRO
            hint = " Mở bằng Word rồi lưu lại dạng .docx." if ext == "doc" else ""
            doc.ghi_chu = f"Định dạng .{ext} chưa hỗ trợ.{hint}"
    except Exception as ex:  # noqa: BLE001 — file hỏng: ghi nhận, không dừng cả gói
        doc.trang_thai = models.LOI
        doc.ghi_chu = f"Không đọc được ({type(ex).__name__}: {ex})"
        doc.blocks = []
    doc.finalize()
    return doc
