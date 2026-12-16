"""Parser HSMT (hạng mục 1.1): DOCX và PDF có lớp chữ → khối có `block_id` ổn định.

PDF không có lớp chữ → trạng thái `can_ocr` (MVP không làm OCR HSMT).
"""

from .document import parse_document
from .models import CAN_OCR, KHONG_HO_TRO, LOI, OK, Block, ParsedDocument
from .package import PARSER_VERSION, ParsedPackage, format_report, parse_package, write_outputs
from .tskt import SpecRow, classify_line, extract_spec_rows, parse_operator_and_value

__all__ = [
    "CAN_OCR", "KHONG_HO_TRO", "LOI", "OK", "PARSER_VERSION", "Block", "ParsedDocument", "ParsedPackage",
    "SpecRow", "classify_line", "extract_spec_rows", "format_report", "parse_document", "parse_operator_and_value",
    "parse_package", "write_outputs",
]
