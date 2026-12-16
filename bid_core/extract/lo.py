"""Chia các chunk của HSMT thành lô khối (batch) cho bước LLM đọc toàn văn (hạng mục 1.2).

Không dùng RAG: mỗi lô là một đoạn liên tục của một chunk, cắt ở ranh giới khối, đủ nhỏ để đọc trọn.
LLM (trong phiên Claude Code) đọc từng lô và trả JSON theo `references/hsmt_extract.schema.json`.
"""

from __future__ import annotations

import json
from pathlib import Path

from bid_core.parser.package import CHUNK_TITLES

from .goi import GoiDaParse, load_goi
from .mat_hang import ranh_gioi
from .phuong_phap import nhan_dien

PHIEN_BAN_PROMPT = "trich-yeu-cau/v6"
HUONG_DAN = "bid_core/references/trich-yeu-cau.md"
NGAN_SACH_KY_TU = 30_000  # ~10k token tiếng Việt mỗi lô


def extract_dir(goi: GoiDaParse) -> Path:
    return goi.parsed_dir / "extract"


def chia_lo(goi: GoiDaParse, ngan_sach: int = NGAN_SACH_KY_TU) -> list[dict]:
    los: list[dict] = []
    for chunk, ids in goi.chunks.items():
        ids = [b for b in ids if b in goi.khoi]
        if not ids:
            continue
        nhom: list[list[str]] = [[]]
        size = 0
        for bid in ids:
            n = len(goi.khoi[bid].van_ban) + len(bid) + 4
            if nhom[-1] and size + n > ngan_sach:
                nhom.append([])
                size = 0
            nhom[-1].append(bid)
            size += n
        for i, g in enumerate(nhom, 1):
            los.append({
                "id": f"{chunk}__{i}", "chunk": chunk, "block_ids": g,
                "so_ky_tu": sum(len(goi.khoi[b].van_ban) for b in g),
            })
    return los


def _lo_markdown(goi: GoiDaParse, lo: dict, tong: int, mat_hang: list[dict] | None = None) -> str:
    lots = "; ".join(f"{x.get('code')} – {x.get('name', '')[:80]}" for x in goi.phan_lo) or "không chia phần"
    out = [
        f"# Lô trích `{lo['id']}` — {goi.ma_tbmt}",
        "",
        f"- Chunk: {CHUNK_TITLES.get(lo['chunk'], lo['chunk'])} (`{lo['chunk']}`)",
        f"- Khối: {len(lo['block_ids'])}, lô {lo['id'].rsplit('__', 1)[1]}/{tong} của chunk",
        f"- Phần/lô của gói: {lots}",
        f"- Hướng dẫn: `{HUONG_DAN}` ({PHIEN_BAN_PROMPT}); schema `bid_core/references/hsmt_extract.schema.json`",
        f"- Ghi kết quả: `hsmt_extract_save(pkg_dir, lo=\"{lo['id']}\", data=...)`",
        "",
        "> Mỗi dòng mở đầu bằng `[block_id]`. `quote` phải chép nguyên văn từ đúng khối đó.",
        "",
    ]
    bat_dau: dict[str, list[dict]] = {}
    for mh in mat_hang or []:
        bat_dau.setdefault(mh["block_dau"], []).append(mh)
    dau = lo["block_ids"][0]
    for mh in mat_hang or []:  # lô bắt đầu giữa một mặt hàng: nhắc tên mặt hàng đang dở
        k_dau, k_mh = goi.khoi[dau], goi.khoi.get(mh["block_dau"])
        if k_mh and k_mh.tai_lieu == k_dau.tai_lieu and \
                goi.vi_tri[mh["block_dau"]] < goi.vi_tri[dau] <= goi.vi_tri[mh["block_cuoi"]]:
            out.append(f"### (tiếp) Mặt hàng {mh['stt']}: {mh['ten']}")
    cur_doc = cur_page = None
    for bid in lo["block_ids"]:
        k = goi.khoi[bid]
        if k.tai_lieu != cur_doc:
            out += ["", f"## {k.file} (`{k.tai_lieu}`)", ""]
            cur_doc, cur_page = k.tai_lieu, None
        if k.trang is not None and k.trang != cur_page:
            out.append(f"<!-- trang {k.trang} -->")
            cur_page = k.trang
        for mh in bat_dau.get(bid, []):
            out.append(f"### Mặt hàng {mh['stt']}: {mh['ten']}" + (" (bắt đầu giữa khối dưới)" if mh["giua_khoi"] else ""))
        out.append(f"[{bid}] {k.van_ban}")
    return "\n".join(out) + "\n"


def prepare(pkg_dir: str | Path, ngan_sach: int = NGAN_SACH_KY_TU) -> dict:
    """Ghi `_parsed/extract/lo/<id>.md` + `manifest.json`; trả danh sách lô cần LLM đọc."""
    goi = load_goi(pkg_dir)
    ed = extract_dir(goi)
    (ed / "lo").mkdir(parents=True, exist_ok=True)
    (ed / "llm").mkdir(exist_ok=True)
    los = chia_lo(goi, ngan_sach)
    mat_hang = ranh_gioi(goi)
    (ed / "mat_hang.json").write_text(json.dumps(mat_hang, ensure_ascii=False, indent=1), encoding="utf-8")
    pp = nhan_dien(goi)
    dem: dict[str, int] = {}
    for lo in los:
        dem[lo["chunk"]] = dem.get(lo["chunk"], 0) + 1
    for lo in los:
        p = ed / "lo" / f"{lo['id']}.md"
        p.write_text(_lo_markdown(goi, lo, dem[lo["chunk"]], mat_hang), encoding="utf-8")
        lo["file"] = str(p)
        lo["da_co_ket_qua"] = (ed / "llm" / f"{lo['id']}.json").exists()
    manifest = {
        "ma_tbmt": goi.ma_tbmt, "phien_ban_prompt": PHIEN_BAN_PROMPT, "huong_dan": HUONG_DAN,
        "phan_lo": goi.phan_lo, "lo": los,
    }
    (ed / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8")
    return {
        "ma_tbmt": goi.ma_tbmt, "phien_ban_prompt": PHIEN_BAN_PROMPT, "huong_dan": HUONG_DAN,
        "thu_muc": str(ed),
        "phuong_phap_danh_gia": pp["mo_ta"], "pham_vi_mvp": pp["pham_vi_mvp"],
        "so_mat_hang_chuong_v_pdf": len(mat_hang),
        "lo": [{k: lo[k] for k in ("id", "chunk", "file", "so_ky_tu", "da_co_ket_qua")} | {"so_khoi": len(lo["block_ids"])}
               for lo in los],
    }


def load_manifest(goi: GoiDaParse) -> dict:
    p = extract_dir(goi) / "manifest.json"
    if not p.exists():
        raise FileNotFoundError(f"Chưa chia lô. Chạy trước: bid extract-prepare {goi.parsed_dir.parent}")
    return json.loads(p.read_text(encoding="utf-8"))
