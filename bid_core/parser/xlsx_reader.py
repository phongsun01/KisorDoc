"""Đọc XLSX đính kèm (ví dụ mẫu bảng đáp ứng 21C): mỗi ô có chữ là một khối `o_bang`.

`block_id` = `<mã>:<sheet>!<ô>` (ví dụ `F1:1!B12`; sheet đánh số từ 1 để tránh ký tự lạ trong tên).
"""

from __future__ import annotations

from pathlib import Path

import openpyxl

from .models import Block
from .text import normalize_line


def read_xlsx(path: Path, ma: str) -> list[Block]:
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    blocks: list[Block] = []
    try:
        for si, ws in enumerate(wb.worksheets, 1):
            for row in ws.iter_rows():
                for c in row:
                    if c.value is None:
                        continue
                    t = normalize_line(str(c.value))
                    if not t:
                        continue
                    coord = getattr(c, "coordinate", None)
                    if coord is None:  # EmptyCell trong chế độ read_only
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
