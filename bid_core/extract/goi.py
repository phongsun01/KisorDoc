"""Đọc lại kết quả `bid parse` (thư mục `_parsed/`) cho bước trích yêu cầu, không parse lại HSMT."""

from __future__ import annotations

import csv
import json
from dataclasses import dataclass, field
from pathlib import Path


@dataclass
class Khoi:
    block_id: str
    tai_lieu: str
    file: str
    van_ban: str
    loai: str = "doan"
    trang: int | None = None
    bang: int | None = None
    hang: int | None = None
    cot: int | None = None
    duong_dan: str = ""

    @property
    def nguon(self) -> str:
        """Nguồn tham chiếu cho người đọc: tên file + trang/bảng/hàng."""
        return f"{self.file} | {self.duong_dan}" if self.duong_dan else self.file


@dataclass
class GoiDaParse:
    parsed_dir: Path
    summary: dict
    khoi: dict[str, Khoi]
    theo_tai_lieu: dict[str, list[Khoi]]
    vi_tri: dict[str, int]  # block_id → chỉ số trong danh sách khối của tài liệu
    chunks: dict[str, list[str]]
    dong_tskt: list[dict] = field(default_factory=list)

    @property
    def ma_tbmt(self) -> str:
        meta = self.summary.get("meta") or {}
        return meta.get("ma_tbmt") or self.summary.get("goi", "")

    @property
    def phan_lo(self) -> list[dict]:
        return self.summary.get("phan_lo") or []

    def chunk_of(self, block_id: str) -> str | None:
        for c, ids in self.chunks.items():
            if block_id in ids:
                return c
        return None


def parsed_dir_of(pkg_dir: str | Path) -> Path:
    p = Path(pkg_dir)
    return p if (p / "blocks.jsonl").exists() else p / "_parsed"


def load_goi(pkg_dir: str | Path) -> GoiDaParse:
    d = parsed_dir_of(pkg_dir)
    if not (d / "blocks.jsonl").exists():
        raise FileNotFoundError(f"Chưa có kết quả parse ở {d}. Chạy trước: bid parse {pkg_dir}")
    if not (d / "chunks.json").exists():
        raise FileNotFoundError(f"{d} thiếu chunks.json (parser cũ). Chạy lại: bid parse {pkg_dir}")
    summary = json.loads((d / "package.json").read_text(encoding="utf-8"))
    khoi: dict[str, Khoi] = {}
    theo: dict[str, list[Khoi]] = {}
    with open(d / "blocks.jsonl", encoding="utf-8") as f:
        for line in f:
            r = json.loads(line)
            k = Khoi(
                block_id=r["block_id"], tai_lieu=r["tai_lieu"], file=r.get("file", ""), van_ban=r["van_ban"],
                loai=r.get("loai", "doan"), trang=r.get("trang"), bang=r.get("bang"), hang=r.get("hang"),
                cot=r.get("cot"), duong_dan=r.get("duong_dan", ""),
            )
            khoi[k.block_id] = k
            theo.setdefault(k.tai_lieu, []).append(k)
    vi_tri = {k.block_id: i for ds in theo.values() for i, k in enumerate(ds)}
    chunks = json.loads((d / "chunks.json").read_text(encoding="utf-8"))
    dong_tskt: list[dict] = []
    if (d / "tskt_tho.csv").exists():
        with open(d / "tskt_tho.csv", encoding="utf-8-sig", newline="") as f:
            dong_tskt = list(csv.DictReader(f))
    return GoiDaParse(d, summary, khoi, theo, vi_tri, chunks, dong_tskt)
