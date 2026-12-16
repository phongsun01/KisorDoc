"""Trang tóm tắt một gói (hạng mục 1.12): `TOM_TAT.html` tự chứa, mở bằng trình duyệt hoặc đăng làm artifact.

Chỉ trình bày lại `ket_qua.json` + checklist: không thêm kết luận. Bảng làm việc vẫn là `TSKT_SO_SANH.xlsx`.
"""

from __future__ import annotations

from html import escape
from pathlib import Path

from .co import MUC_MO_TA
from .xuat import LOAI_CO

TEN_TANG = {"C_loai_thang": "Tầng C: sai là bị loại ngay", "A_truoc_dong_thau": "Tầng A: nộp trước đóng thầu",
            "B_doi_chieu_ky_hd": "Tầng B: đối chiếu, ký hợp đồng, giao hàng"}

_CSS = """
:root{--bg:#fff;--fg:#1d1d1f;--mu:#6e6e73;--bd:#d9d9de;--c:#b42318;--x:#b54708;--t:#067647;--card:#f6f6f8}
@media (prefers-color-scheme:dark){:root:not([data-theme=light]){--bg:#161618;--fg:#f2f2f4;--mu:#a1a1a6;
--bd:#3a3a3e;--c:#f97066;--x:#fdb022;--t:#47cd89;--card:#202023}}
body{background:var(--bg);color:var(--fg);font:15px/1.5 system-ui,sans-serif;margin:0 auto;max-width:1100px;
padding:16px}h1{font-size:22px;margin:0 0 4px}h2{font-size:18px;margin:28px 0 8px}.mu{color:var(--mu)}
.kpi{display:flex;flex-wrap:wrap;gap:8px;margin:12px 0}.kpi div{background:var(--card);border:1px solid var(--bd);
border-radius:8px;padding:8px 12px}.kpi b{display:block;font-size:20px}table{border-collapse:collapse;width:100%}
td,th{border-bottom:1px solid var(--bd);padding:6px 8px;text-align:left;vertical-align:top}th{color:var(--mu);
font-weight:600}.wrap{overflow-x:auto}details summary{cursor:pointer}q{color:var(--mu)}code{font-size:12px}
.chan{color:var(--c)}.can_xem{color:var(--x)}.tham_khao{color:var(--t)}
"""


def _e(s) -> str:
    return escape(str(s if s is not None else ""))


def xuat_tom_tat(kq: dict, co: list[dict], cl: list[dict], path: Path) -> Path:
    tk, pp = kq["thong_ke"], kq.get("phuong_phap_danh_gia") or {}
    kpi = [("Yêu cầu", tk["so_yeu_cau"]), ("Thông số", tk["so_thong_so"]),
           ("Quote khớp", f"{tk['so_quote_khop']}/{tk['so_quote']}"), ("Yêu cầu cần duyệt", tk["so_needs_review"]),
           ("Cờ cần xem", tk["so_co"]["chan"] + tk["so_co"]["can_xem"]),
           ("Cờ chưa kiểm căn cứ", tk.get("co_chua_kiem_can_cu", 0))]
    h = [(f"<!doctype html><html lang=vi><head><meta charset=utf-8><meta name=viewport content='width=device-width,"
          f"initial-scale=1'><title>Tóm tắt {_e(kq['ma_tbmt'])}</title><style>{_CSS}</style></head><body>"),
         f"<h1>Tóm tắt HSMT {_e(kq['ma_tbmt'])}</h1>",
         (f"<div class=mu>Bản dự thảo do máy lập; người duyệt quyết định. Phương pháp đánh giá (code đọc từ E-BDL): "
          f"{_e(pp.get('mo_ta', 'chưa rõ'))}. Prompt {_e(kq.get('phien_ban_prompt'))}.</div>"),
         "<div class=kpi>" + "".join(f"<div><b>{_e(v)}</b>{_e(k)}</div>" for k, v in kpi) + "</div>"]
    if tk.get("lo_chua_co_ket_qua"):
        h.append(f"<p class=chan>Còn {len(tk['lo_chua_co_ket_qua'])} lô chưa trích: "
                 f"{_e(', '.join(tk['lo_chua_co_ket_qua']))}. Kết quả dưới đây chưa đủ.</p>")

    h.append("<h2>Cờ pháp lý cần xem</h2><div class=wrap><table><tr><th>Mức</th><th>Loại</th><th>Nguyên văn HSMT"
             "</th><th>Vì sao / đề xuất làm rõ</th><th>Căn cứ</th></tr>")
    for c in co:
        if c["muc"] == "tham_khao":
            continue
        cc = "; ".join(x["trich_dan"] for x in c["can_cu"]) if c["can_cu_da_kiem"] else "chưa kiểm được căn cứ"
        h.append(f"<tr><td class={c['muc']}>{_e(MUC_MO_TA[c['muc']])}</td><td>{_e(LOAI_CO.get(c['loai_co'], c['loai_co']))}</td>"
                 f"<td><q>{_e(c['quote'][:300])}</q><br><code>{_e(c['block_id'])}</code></td>"
                 f"<td>{_e(c['giai_thich'])}<br><i>{_e(c['de_xuat_lam_ro'])}</i></td><td>{_e(cc)}</td></tr>")
    h.append("</table></div>")

    h.append("<h2>Checklist nộp thầu</h2>")
    for tang in ("C_loai_thang", "A_truoc_dong_thau", "B_doi_chieu_ky_hd"):
        ds = [r for r in cl if r["tang"] == tang]
        h.append(f"<details{' open' if tang == 'C_loai_thang' else ''}><summary><b>{_e(TEN_TANG[tang])}</b> "
                 f"({len(ds)})</summary><div class=wrap><table><tr><th>#</th><th>Việc</th><th>Nguyên văn HSMT</th></tr>")
        for i, r in enumerate(ds, 1):
            h.append(f"<tr><td>{i}</td><td>{_e(r['noi_dung'])}</td><td><q>{_e(r['quote'][:240])}</q><br>"
                     f"<code>{_e(r['block_id'])}</code></td></tr>")
        h.append("</table></div></details>")
    h.append("<p class=mu>Bảng làm việc: <code>TSKT_SO_SANH.xlsx</code> (sheet Can_xem ghi quyết định ở cột I, "
             "rồi <code>bid duyet-nhap</code>).</p></body></html>")
    path.write_text("\n".join(h), encoding="utf-8")
    return path
