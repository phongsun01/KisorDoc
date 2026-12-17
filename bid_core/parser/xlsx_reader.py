"""Đọc XLSX đính kèm (ví dụ mẫu bảng đáp ứng 21C): mỗi ô có chữ là một khối `o_bang`.

`block_id` = `<mã>:<sheet>!<ô>` (ví dụ `F1:1!B12`; sheet đánh số từ 1 để tránh ký tự lạ trong tên).
"""

from __future__ import annotations

from datetime import date, datetime, time
import math
from pathlib import Path

import openpyxl

from .models import Block
from .text import normalize_line


def _format_xlsx_cell_value(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if val.is_integer():
            return str(int(val))
        return f"{val:g}"
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%d/%m/%Y")
        return val.strftime("%d/%m/%Y %H:%M")
    if isinstance(val, date):
        return val.strftime("%d/%m/%Y")
    if isinstance(val, time):
        return val.strftime("%H:%M:%S")
    return str(val)


def read_xlsx(path: Path, ma: str) -> list[Block]:
    # Đọc song song bản công thức (data_only=False) để không bỏ sót lặng lẽ các ô công thức chưa có giá trị cache
    formula_cells: dict[tuple[int, str], str] = {}
    try:
        wb_f = openpyxl.load_workbook(str(path), data_only=False, read_only=True)
        try:
            for si, ws_f in enumerate(wb_f.worksheets, 1):
                for row in ws_f.iter_rows():
                    for c in row:
                        coord = getattr(c, "coordinate", None)
                        if coord and isinstance(c.value, str) and c.value.startswith("="):
                            formula_cells[(si, coord)] = c.value
        finally:
            wb_f.close()
    except Exception:
        formula_cells = {}

    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    blocks: list[Block] = []
    try:
        for si, ws in enumerate(wb.worksheets, 1):
            for row in ws.iter_rows():
                for c in row:
                    coord = getattr(c, "coordinate", None)
                    if coord is None:  # EmptyCell trong chế độ read_only
                        continue
                    raw_val = c.value
                    if raw_val is None:
                        raw_formula = formula_cells.get((si, coord))
                        if not raw_formula:
                            continue
                        formatted = f"[Công thức chưa có giá trị cache: {raw_formula}]"
                    else:
                        formatted = _format_xlsx_cell_value(raw_val)
                    t = normalize_line(formatted)
                    if not t:
                        continue
                    blocks.append(
                        Block(
                            block_id=f"{ma}:{si}!{coord}",
                            loai="o_bang",
                            van_ban=t,
                            bang=si,
                            hang=c.row,
                            cot=c.column,
                        )
                    )
    finally:
        wb.close()
    return blocks
