"""Trích yêu cầu HSMT (hạng mục 1.2–1.6, phần đầu 1.7 và 1.8).

Luồng: `bid parse` → `prepare` (chia lô) → LLM trong phiên Claude Code đọc từng lô, gọi `save_lo`
→ `check` (gộp, kiểm quote, kiểm độ phủ, cờ + căn cứ luật, xuất bảng). Lõi chỉ làm việc tất định.
"""

from __future__ import annotations

import json
from pathlib import Path

from . import checklist
from .co import lap_co
from .goi import load_goi
from .kiem import gop_ket_qua, save_lo
from .lo import PHIEN_BAN_PROMPT, extract_dir, prepare
from .phuong_phap import nhan_dien
from .tom_tat import xuat_tom_tat
from .xuat import tim_mau_dap_ung, xuat_mau_hsmt, xuat_tskt_so_sanh

__all__ = ["PHIEN_BAN_PROMPT", "check", "prepare", "save_lo"]


def check(pkg_dir: str | Path) -> dict:
    """Gộp kết quả các lô, kiểm, lập cờ, ghi `extract/ket_qua.json` và bảng Excel. Trả tóm tắt."""
    goi = load_goi(pkg_dir)
    kq = gop_ket_qua(pkg_dir)
    co = lap_co(goi, kq.pop("co_llm"))
    kq["co"] = co
    kq["phuong_phap_danh_gia"] = pp = nhan_dien(goi)
    kq["thong_ke"]["pham_vi_mvp"] = pp["pham_vi_mvp"]
    kq["thong_ke"]["so_co"] = {m: sum(c["muc"] == m for c in co) for m in ("chan", "can_xem", "tham_khao")}
    cl = checklist.lap(goi, kq)
    kq["thong_ke"]["checklist"] = {t: sum(r["tang"] == t for r in cl) for t in checklist.TANG}
    kq["thong_ke"]["co_chua_kiem_can_cu"] = sum(not c["can_cu_da_kiem"] for c in co)
    ed = extract_dir(goi)
    (ed / "ket_qua.json").write_text(json.dumps(kq, ensure_ascii=False, indent=1), encoding="utf-8")
    files = [str(xuat_tskt_so_sanh(goi, kq, co, ed / "TSKT_SO_SANH.xlsx")),
             str(xuat_tom_tat(kq, co, cl, ed / "TOM_TAT.html"))]
    mau = tim_mau_dap_ung(goi)
    if mau:
        files += [str(p) for p in xuat_mau_hsmt(goi, kq, mau, ed)]
    return {"ma_tbmt": kq["ma_tbmt"], "phuong_phap_danh_gia": pp["mo_ta"], "thong_ke": kq["thong_ke"],
            "mau_hsmt": mau and mau["ten_mau"],
            "file": [str(ed / "ket_qua.json"), *files]}
