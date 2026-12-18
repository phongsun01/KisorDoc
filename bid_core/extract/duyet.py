"""Duyệt qua XLSX hai chiều (hạng mục 1.16): đọc quyết định người duyệt ghi ở cột I sheet `Can_xem`.

Mỗi dòng `Can_xem` có mã ổn định ở cột J (không đổi giữa các lần chạy lại `extract-check`), nên:
- chạy lại `extract-check` thì quyết định đã ghi được chép sang bảng mới theo mã;
- `bid duyet-nhap` ghi quyết định vào bảng `nhat_ky` của SQLite (chỉ ghi thêm) và `quyet_dinh.json`.
Quyết định là ghi nhận của người duyệt; code không tự sửa yêu cầu/cờ theo quyết định.
"""

from __future__ import annotations

import hashlib
import json
import re
from datetime import datetime
from pathlib import Path

COT_QUYET_DINH, COT_MA = 9, 10  # I, J
DONG_DAU = 4  # dòng 1–2 hướng dẫn, dòng 3 tiêu đề

_HANH_DONG = [  # (regex, hành động) — so khớp đầu ô, không phân biệt hoa thường
    (re.compile(r"^đúng\b\s*:?\s*", re.IGNORECASE), "dung"),
    (re.compile(r"^sai\b\s*:?\s*", re.IGNORECASE), "sai"),
    (re.compile(r"^sửa\b\s*:?\s*", re.IGNORECASE), "sua"),
    (re.compile(r"^hỏi\s*(cđt|chủ đầu tư)\b\s*:?\s*", re.IGNORECASE), "hoi_cdt"),
]


def ma_dong(loai: str, **k) -> str:
    """Mã ổn định của một dòng Can_xem: theo block_id + loại, không theo số thứ tự."""
    if loai == "yeu_cau":  # id YC-… là số thứ tự, trích lại có thể lệch: dùng block_id + băm nguyên văn
        h = hashlib.sha1(re.sub(r"\s+", " ", k["quote"]).strip().encode("utf-8")).hexdigest()[:8]
        return f"yc:{k['block_id']}|{h}"
    if loai == "co":
        return f"co:{k['block_id']}|{k['loai_co']}"
    if loai == "khoi":
        return f"khoi:{k['block_id']}"
    return "pp"


def phan_tich(o: str) -> tuple[str, str]:
    """Ô quyết định → (hành động, nội dung). Gõ tự do không theo quy ước → ("khac", nguyên văn)."""
    s = re.sub(r"\s+", " ", str(o)).strip()
    for rx, hd in _HANH_DONG:
        m = rx.match(s)
        if m:
            return hd, s[m.end():].strip()
    return "khac", s


def doc_quyet_dinh(xlsx: str | Path) -> list[dict]:
    """Đọc các dòng có quyết định ở Can_xem. File cũ chưa có cột mã thì trả rỗng."""
    from openpyxl import load_workbook

    p = Path(xlsx)
    if not p.exists():
        return []
    wb = load_workbook(p, read_only=True, data_only=True)
    if "Can_xem" not in wb.sheetnames:
        return []
    out = []
    for r in wb["Can_xem"].iter_rows(min_row=DONG_DAU, values_only=True):
        if len(r) < COT_MA or not r[COT_MA - 1]:
            continue
        o = r[COT_QUYET_DINH - 1]
        if o is None or not str(o).strip():
            continue
        hd, nd = phan_tich(o)
        out.append({
            "ma": str(r[COT_MA - 1]),
            "o": str(o).strip(),
            "hanh_dong": hd,
            "noi_dung": nd,
            "loai_viec": r[1],
            "noi_dung_dong": r[3],
            "quote_dong": "" if len(r) < 5 or r[4] is None else str(r[4]),
            "nguon_dong": "" if len(r) < 6 or r[5] is None else str(r[5]),
        })
    wb.close()
    return out


def nhap(pkg_dir: str | Path, db: str | Path, nguoi: str = "nguoi_duyet") -> dict:
    """Ghi quyết định vào `nhat_ky` (bang='can_xem', dong_id='<IB>:<mã>'), bỏ qua dòng đã ghi y hệt lần trước."""
    from bid_core.db import connect

    from .goi import load_goi
    from .lo import extract_dir

    goi = load_goi(pkg_dir)
    ed = extract_dir(goi)
    qd = doc_quyet_dinh(ed / "TSKT_SO_SANH.xlsx")
    conn = connect(db)
    moi = trung = 0
    with conn:
        for q in qd:
            dong_id = f"{goi.ma_tbmt}:{q['ma']}"
            cuoi = conn.execute("SELECT hanh_dong, gia_tri_moi FROM nhat_ky WHERE bang='can_xem' AND dong_id=? "
                                "ORDER BY id DESC LIMIT 1", (dong_id,)).fetchone()
            if cuoi == (q["hanh_dong"], q["noi_dung"]):
                trung += 1
                continue
            conn.execute("INSERT INTO nhat_ky (bang, dong_id, hanh_dong, gia_tri_cu, gia_tri_moi, ly_do, nguoi) "
                         "VALUES ('can_xem', ?, ?, ?, ?, ?, ?)",
                         (dong_id, q["hanh_dong"], q["noi_dung_dong"], q["noi_dung"], q["o"], nguoi))
            moi += 1
    conn.close()
    (ed / "quyet_dinh.json").write_text(json.dumps(
        {"ma_tbmt": goi.ma_tbmt, "luc": datetime.now().astimezone().isoformat(timespec="seconds"), "quyet_dinh": qd},
        ensure_ascii=False, indent=1), encoding="utf-8")
    dem: dict[str, int] = {}
    for q in qd:
        dem[q["hanh_dong"]] = dem.get(q["hanh_dong"], 0) + 1
    return {"ma_tbmt": goi.ma_tbmt, "so_quyet_dinh": len(qd), "theo_hanh_dong": dem, "ghi_moi": moi,
            "da_co": trung, "db": str(db), "file": str(ed / "quyet_dinh.json")}
