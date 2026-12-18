"""Chia các chunk của HSMT thành lô khối (batch) cho bước LLM đọc toàn văn (hạng mục 1.2).

Không dùng RAG: mỗi lô là một đoạn liên tục của một chunk, cắt ở ranh giới khối, đủ nhỏ để đọc trọn.
LLM (trong phiên Claude Code) đọc từng lô và trả JSON theo `references/hsmt_extract.schema.json`.
"""

from __future__ import annotations

import hashlib
import json
import shutil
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


def compute_lo_sha256(goi: GoiDaParse, block_ids: list[str]) -> str:
    """Băm tất định nội dung khối + cấu hình phần/lô + phiên bản prompt của một lô."""
    payload = {
        "phien_ban_prompt": PHIEN_BAN_PROMPT,
        "phan_lo": goi.phan_lo,
        "blocks": [[bid, goi.khoi[bid].van_ban] for bid in block_ids if bid in goi.khoi],
    }
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def is_cached_lo_valid(llm_json_path: Path, expected_sha256: str) -> bool:
    """Kiểm tra file cache `llm/<lo>.json` có đọc được và khớp đúng `content_sha256` của lô hiện tại không."""
    if not llm_json_path.is_file() or not expected_sha256:
        return False
    try:
        data = json.loads(llm_json_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return False
    if not isinstance(data, dict):
        return False
    return data.get("lo_sha256") == expected_sha256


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
                "content_sha256": compute_lo_sha256(goi, g),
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
    lo_dir = ed / "lo"
    llm_dir = ed / "llm"
    lo_dir.mkdir(parents=True, exist_ok=True)
    llm_dir.mkdir(exist_ok=True)
    los = chia_lo(goi, ngan_sach)
    valid_lo_map = {lo["id"]: lo["content_sha256"] for lo in los}

    # Dọn các file lo/*.md mồ côi khi số lô giảm và chuyển kết quả llm/*.json cũ/lệch hash sang _stale
    for old_md in lo_dir.glob("*.md"):
        if old_md.stem not in valid_lo_map:
            old_md.unlink(missing_ok=True)
    for old_json in llm_dir.glob("*.json"):
        exp_sha = valid_lo_map.get(old_json.stem)
        if not exp_sha or not is_cached_lo_valid(old_json, exp_sha):
            stale_dir = llm_dir / "_stale"
            stale_dir.mkdir(exist_ok=True)
            shutil.move(str(old_json), str(stale_dir / old_json.name))

    mat_hang = ranh_gioi(goi)
    (ed / "mat_hang.json").write_text(json.dumps(mat_hang, ensure_ascii=False, indent=1), encoding="utf-8")
    pp = nhan_dien(goi)
    dem: dict[str, int] = {}
    for lo in los:
        dem[lo["chunk"]] = dem.get(lo["chunk"], 0) + 1
    for lo in los:
        p = lo_dir / f"{lo['id']}.md"
        p.write_text(_lo_markdown(goi, lo, dem[lo["chunk"]], mat_hang), encoding="utf-8")
        lo["file"] = str(p)
        lo["da_co_ket_qua"] = is_cached_lo_valid(llm_dir / f"{lo['id']}.json", lo["content_sha256"])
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
        "lo": [
            {k: lo[k] for k in ("id", "chunk", "file", "so_ky_tu", "da_co_ket_qua", "content_sha256")}
            | {"so_khoi": len(lo["block_ids"])}
            for lo in los
        ],
    }


def load_manifest(goi: GoiDaParse) -> dict:
    p = extract_dir(goi) / "manifest.json"
    if not p.exists():
        raise FileNotFoundError(f"Chưa chia lô. Chạy trước: bid extract-prepare {goi.parsed_dir.parent}")
    return json.loads(p.read_text(encoding="utf-8"))


def kiem_manifest_khop_goi(goi: GoiDaParse, man: dict) -> None:
    """Đảm bảo `manifest.json` đồng bộ 100% với bản `_parsed/` hiện tại (cấu trúc khối, phần/lô, phiên bản prompt, hash lô)."""
    if man.get("phien_ban_prompt") != PHIEN_BAN_PROMPT:
        raise ValueError(
            f"Phiên bản hướng dẫn trong manifest.json ({man.get('phien_ban_prompt')}) khác phiên bản hiện tại "
            f"({PHIEN_BAN_PROMPT}). Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
        )
    if (man.get("phan_lo") or []) != (goi.phan_lo or []):
        raise ValueError(
            "Danh sách phần/lô của gói đã thay đổi so với lần Chia lô trước. "
            "Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
        )
    man_blocks_by_chunk: dict[str, list[str]] = {}
    for lo in man.get("lo", []):
        bids = list(lo.get("block_ids") or [])
        missing = [b for b in bids if b not in goi.khoi]
        if missing:
            raise ValueError(
                f"Danh sách lô trong manifest.json không khớp với bản parse hiện tại (lô '{lo.get('id')}' có khối "
                f"{missing[0]} không còn tồn tại). Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
            )
        live_sha = compute_lo_sha256(goi, bids)
        if not lo.get("content_sha256") or lo.get("content_sha256") != live_sha:
            raise ValueError(
                f"Nội dung lô '{lo.get('id')}' trong manifest.json không có hoặc lệch mã băm so với bản parse hiện tại. "
                "Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
            )
        man_blocks_by_chunk.setdefault(lo.get("chunk", ""), []).extend(bids)

    live_blocks_by_chunk = {
        chunk: [b for b in ids if b in goi.khoi]
        for chunk, ids in goi.chunks.items()
        if any(b in goi.khoi for b in ids)
    }
    if man_blocks_by_chunk != live_blocks_by_chunk:
        raise ValueError(
            "Tập khối các chunk của bản parse hiện tại đã thay đổi so với manifest.json. "
            "Vui lòng chạy lại bước Chia lô (/hsmt/prepare)."
        )
