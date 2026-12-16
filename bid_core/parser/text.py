"""Chuẩn hóa văn bản dùng chung cho parser và bước kiểm `quote`."""

from __future__ import annotations

import re
import unicodedata

_SPACE_RE = re.compile("[ \\t\\u00a0\\u2000-\\u200b\\u202f\\u205f\\u3000\\ufeff]+")
_CTRL_RE = re.compile("[\\u0000-\\u0008\\u000b\\u000c\\u000e-\\u001f\\u007f\\u00ad\\ufffe\\uffff]")
_NEWLINES = {"\r\n": "\n", "\r": "\n", chr(0x2028): "\n", chr(0x2029): "\n", chr(0x0B): "\n", chr(0x0C): "\n"}


def normalize(text: str) -> str:
    """NFC, bỏ ký tự điều khiển, gộp khoảng trắng trong dòng, bỏ trắng đầu/cuối.

    Giữ xuống dòng (\\n) để nơi gọi tự quyết định tách khối.
    """
    if not text:
        return ""
    text = unicodedata.normalize("NFC", text)
    for k, v in _NEWLINES.items():
        text = text.replace(k, v)
    text = _CTRL_RE.sub("", text)
    lines = [_SPACE_RE.sub(" ", ln).strip() for ln in text.split("\n")]
    return "\n".join(lines).strip()


def normalize_line(text: str) -> str:
    """Như `normalize` nhưng gộp mọi xuống dòng thành một dấu cách."""
    return " ".join(ln for ln in normalize(text).split("\n") if ln)
