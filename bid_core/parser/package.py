"""Đọc trọn một bộ E-HSMT (PDF webform + File_IB*.zip) → khối có `block_id`, bản đồ trang, phần/lô,
6 chunk theo quy chuẩn bóc tách và dòng TSKT thô.

Thay cho `process_package` của `project-docs/boc-tach-hsmt/split_ehsmt.py` (phần đọc/chia).
8 bộ lọc kiểm toán (hạng mục 1.7) và file Excel TSKT_SO_SANH (1.8) chưa chuyển; script gốc vẫn dùng được.
"""

from __future__ import annotations

import csv
import json
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from . import models
from .attachments import classify_attachment, extract_attachments
from .document import parse_document, sha256_file
from .egp import (
    CHUNKS,
    LOT_CODE_RE,
    SECTION_CHUNK,
    detect_sections,
    detect_sections_with_warnings,
    extract_lots,
    parse_cover_metadata,
)
from .models import ParsedDocument
from .pdf_reader import blocks_from_pages, clean_page_text, needs_ocr, pages_without_text, read_pdf_pages
from .tskt import SpecRow, classify_line, extract_spec_rows, spec_table_ids

PARSER_VERSION = "1.1.0"

CHUNK_TITLES = {
    "01_e_bdl": "Chunk 1: Bảng dữ liệu đấu thầu (E-BDL, Chương II)",
    "02_nang_luc_kinh_nghiem": "Chunk 2: Tiêu chuẩn năng lực và kinh nghiệm (Chương III Mục 2)",
    "03_pham_vi_va_tieu_chuan": "Chunk 3: Phạm vi cung cấp (Mẫu 01) và tiêu chuẩn đánh giá (Mục 3, 4 Chương III)",
    "04_chuong_v_yeu_cau_chung": "Chunk 4: Chương V — yêu cầu chung và biểu mẫu bổ sung",
    "05_chuong_v_tskt": "Chunk 5: Chương V — thông số kỹ thuật chi tiết",
    "06_e_dkct": "Chunk 6: Điều kiện cụ thể của hợp đồng (E-ĐKCT, Chương VII)",
}
# Số trang đầu luôn giữ khi lọc theo phần/lô (như script gốc)
KEEP_HEAD_PAGES = {"chuong_2_ebdl": 5, "chuong_3_muc_2": 4, "chuong_4_mau_01": 2}
_CODE_OF_ROLE = {"chuong_5": "CV", "muc_3": "M3", "muc_4": "M4"}


@dataclass
class ParsedPackage:
    pkg_dir: Path
    meta: dict[str, str] = field(default_factory=dict)
    sections: dict[str, tuple[int, int]] = field(default_factory=dict)
    lots: list[dict[str, str]] = field(default_factory=list)
    selected_lots: list[str] = field(default_factory=list)
    documents: list[ParsedDocument] = field(default_factory=list)
    chunks: dict[str, list[str]] = field(default_factory=dict)  # chunk → block_id
    spec_rows: list[SpecRow] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def webform(self) -> ParsedDocument | None:
        return next((d for d in self.documents if d.vai_tro == "webform"), None)

    def block_index(self) -> dict:
        return {b.block_id: (d, b) for d in self.documents for b in d.blocks}

    def summary(self) -> dict:
        return {
            "parser_version": PARSER_VERSION,
            "goi": self.pkg_dir.name,
            "meta": self.meta,
            "ban_do_trang": {k: {"tu": v[0] + 1, "den": v[1] + 1} for k, v in self.sections.items()},
            "phan_lo": self.lots,
            "loc_phan_lo": self.selected_lots,
            "tai_lieu": [d.summary() for d in self.documents],
            "chunk": {k: len(v) for k, v in self.chunks.items()},
            "so_dong_tskt": len(self.spec_rows),
            "canh_bao": self.warnings,
        }


def find_webform_pdf(pkg_dir: Path) -> Path | None:
    pdfs = sorted(pkg_dir.glob("*.pdf"))
    if not pdfs:
        return None
    for p in pdfs:
        if "mời thầu" in unicodedata.normalize("NFC", p.name).lower():
            return p
    return pdfs[0]


def _ban_chuyen_doi(pkg_dir: Path, f: Path) -> Path | None:
    """File .doc (chưa hỗ trợ) có bản .docx cùng tên trong `<gói>/chuyen_doi/` thì trả bản đó."""
    if f.suffix.lower() != ".doc":
        return None
    p = pkg_dir / "chuyen_doi" / (f.stem + ".docx")
    return p if p.is_file() else None


def _assign_codes(files: list[tuple[Path, str]]) -> list[str]:
    used: dict[str, int] = {}
    codes = []
    k_other = 0
    for _, role in files:
        if role in _CODE_OF_ROLE:
            base = _CODE_OF_ROLE[role]
            used[base] = used.get(base, 0) + 1
            codes.append(base if used[base] == 1 else f"{base}{used[base]}")
        else:
            k_other += 1
            codes.append(f"F{k_other}")
    return codes


def _webform_chunks(pkg: ParsedPackage, pages: list[str], wf: ParsedDocument) -> None:
    by_page: dict[int, list[str]] = {}
    for b in wf.blocks:
        by_page.setdefault(b.trang, []).append(b.block_id)
    for sec, chunk in SECTION_CHUNK.items():
        if sec not in pkg.sections:
            continue
        s, e = pkg.sections[sec]
        total = e - s + 1
        keep_head = KEEP_HEAD_PAGES.get(sec)
        for p in range(s, e + 1):
            if pkg.selected_lots and keep_head is not None and total > 15 and (p - s) >= keep_head:
                txt = clean_page_text(pages[p])
                if LOT_CODE_RE.search(txt) and not any(lot in txt for lot in pkg.selected_lots):
                    continue
            pkg.chunks[chunk].extend(by_page.get(p + 1, []))


def parse_package(pkg_dir: Path, out_dir: Path | None = None, selected_lots: list[str] | None = None) -> ParsedPackage:
    pkg_dir = Path(pkg_dir).resolve()
    out_dir = Path(out_dir) if out_dir else pkg_dir / "_parsed"
    pkg = ParsedPackage(pkg_dir=pkg_dir, selected_lots=list(selected_lots or []))
    pkg.chunks = {c: [] for c in CHUNKS}

    # 1. PDF webform
    all_pdfs = sorted(pkg_dir.glob("*.pdf"))
    pdf = find_webform_pdf(pkg_dir)
    if pdf is None:
        pkg.warnings.append(f"Không thấy file PDF hồ sơ mời thầu trong {pkg_dir.name}")
    else:
        if "mời thầu" not in unicodedata.normalize("NFC", pdf.name).lower():
            extra_note = f" (trong {len(all_pdfs)} file PDF)" if len(all_pdfs) > 1 else ""
            pkg.warnings.append(
                f"Không thấy PDF có cụm 'mời thầu' trong tên{extra_note}; tạm chọn '{pdf.name}' làm PDF webform — vui lòng kiểm tra lại."
            )
        wf = ParsedDocument(
            ma="WF",
            ten_file=unicodedata.normalize("NFC", pdf.name),
            duong_dan=unicodedata.normalize("NFC", pdf.name),
            sha256=sha256_file(pdf),
            dinh_dang="pdf",
            vai_tro="webform",
        )
        try:
            pages = read_pdf_pages(pdf)
        except Exception as exc:  # noqa: BLE001 — PDF hỏng / đặt mật khẩu: ghi nhận lỗi, tiếp tục xử lý đính kèm
            wf.trang_thai = models.LOI
            wf.ghi_chu = f"Không đọc được PDF webform ({type(exc).__name__}: {exc})"
            pkg.warnings.append(f"{pdf.name}: {wf.ghi_chu}")
            pages = None

        if pages is not None:
            wf.so_trang = len(pages)
            wf.trang_khong_chu = pages_without_text(pages)
            if needs_ocr(pages):
                wf.trang_thai = models.CAN_OCR
                wf.ghi_chu = "PDF webform không có lớp chữ: cần OCR (MVP chưa làm)."
                pkg.warnings.append(f"{pdf.name}: cần OCR")
            else:
                wf.blocks = blocks_from_pages(pages, "WF")
                pkg.meta = parse_cover_metadata(pages[0]) if pages else {}
                pkg.sections, sec_warns = detect_sections_with_warnings(pages)
                pkg.warnings.extend(sec_warns)
                if "chuong_2_ebdl" in pkg.sections:
                    pkg.lots = extract_lots(pages, pkg.sections["chuong_2_ebdl"])
                for need in ("chuong_2_ebdl", "chuong_3_muc_2", "chuong_4_mau_01", "chuong_7_edkct"):
                    if need not in pkg.sections:
                        pkg.warnings.append(f"Không nhận ra phần `{need}` trong PDF webform: cần xem tay")
                _webform_chunks(pkg, pages, wf)
                for sec, chunk_key in SECTION_CHUNK.items():
                    if sec in pkg.sections and not pkg.chunks.get(chunk_key):
                        pkg.warnings.append(f"Phần `{sec}` (`{chunk_key}`) không trích được khối văn bản nào: cần xem tay")
        wf.finalize()
        pkg.documents.append(wf)

    # 2. File đính kèm
    files, warns = extract_attachments(pkg_dir, out_dir / "attachments_extracted")
    pkg.warnings.extend(warns)
    root = out_dir / "attachments_extracted"
    roles = [(f, classify_attachment(f)) for f in files]
    if not any(r == "chuong_5" for _, r in roles):  # không nhận ra Chương V: coi file khác là Chương V
        roles = [(f, "chuong_5" if r == "khac" and f.suffix.lower() in (".docx", ".pdf") else r) for f, r in roles]
    for (f, role), code in zip(roles, _assign_codes(roles)):
        thay = _ban_chuyen_doi(pkg_dir, f)
        if thay:  # .doc chưa đọc được: người dùng đã lưu lại .docx vào <gói>/chuyen_doi/
            d = parse_document(thay, code, role, rel=thay.relative_to(pkg_dir).as_posix())
            d.ghi_chu = f"Bản chuyển đổi thủ công từ {f.name}. {d.ghi_chu}".strip()
            pkg.warnings.append(f"{f.relative_to(root).as_posix()}: dùng {d.duong_dan} (chuyển đổi thủ công từ {f.name})")
        else:
            d = parse_document(f, code, role, rel=f.relative_to(root).as_posix())
        pkg.documents.append(d)
        if d.trang_thai != models.OK:
            pkg.warnings.append(f"{d.duong_dan}: {models.TRANG_THAI_MO_TA[d.trang_thai]}. {d.ghi_chu}")

    # 3. Chunk 3–5 và dòng TSKT
    for d in pkg.documents:
        if d.vai_tro in ("muc_3", "muc_4"):
            pkg.chunks["03_pham_vi_va_tieu_chuan"].extend(b.block_id for b in d.blocks)
        elif d.vai_tro == "chuong_5":
            rows = extract_spec_rows(d, pkg.lots, pkg.selected_lots)
            pkg.spec_rows.extend(rows)
            row_ids = {r.block_id for r in rows}
            tids = spec_table_ids(d) if d.dinh_dang in ("docx", "xlsx", "xlsm") else set()
            if d.dinh_dang in ("xlsx", "xlsm"):
                kept_rows = {(idx_b.bang, idx_b.hang) for idx_b in d.blocks if idx_b.block_id in row_ids}
                in_spec = {
                    b.block_id for b in d.blocks
                    if b.bang in tids and (not pkg.selected_lots or (b.bang, b.hang) in kept_rows)
                }
            elif d.dinh_dang == "docx":
                in_spec = {
                    b.block_id
                    for b in d.blocks
                    if b.bang in tids
                    and (not pkg.selected_lots or b.block_id in row_ids or classify_line(b.van_ban)[0] != "thong_so")
                }
            else:
                in_spec = row_ids
            for b in d.blocks:
                if b.block_id in in_spec:
                    pkg.chunks["05_chuong_v_tskt"].append(b.block_id)
                elif b.bang not in tids or b.bang is None:
                    pkg.chunks["04_chuong_v_yeu_cau_chung"].append(b.block_id)
        elif d.vai_tro == "khac":
            pkg.chunks["04_chuong_v_yeu_cau_chung"].extend(b.block_id for b in d.blocks)
    return pkg


# ---------------------------------------------------------------------------
# Ghi kết quả
# ---------------------------------------------------------------------------


def _chunk_markdown(pkg: ParsedPackage, chunk: str, idx: dict) -> str:
    ma = pkg.meta.get("ma_tbmt") or pkg.pkg_dir.name
    out = [f"# {CHUNK_TITLES[chunk]} — {ma}", "", "> Mỗi dòng mở đầu bằng `[block_id]`; trích dẫn phải ghi đúng block_id.", ""]
    cur_doc = None
    cur_page = None
    for bid in pkg.chunks[chunk]:
        d, b = idx[bid]
        if d is not cur_doc:
            out += ["", f"## {d.duong_dan} (`{d.ma}`)", ""]
            cur_doc, cur_page = d, None
        if b.trang is not None and b.trang != cur_page:
            out += [f"<!-- trang {b.trang} -->"]
            cur_page = b.trang
        out.append(f"[{b.block_id}] {b.van_ban}")
    return "\n".join(out) + "\n"


def write_outputs(pkg: ParsedPackage, out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    p = out_dir / "package.json"
    p.write_text(json.dumps(pkg.summary(), ensure_ascii=False, indent=2), encoding="utf-8")
    written.append(p)

    p = out_dir / "blocks.jsonl"
    with open(p, "w", encoding="utf-8", newline="\n") as f:
        for d in pkg.documents:
            for b in d.blocks:
                row = {"tai_lieu": d.ma, "file": d.duong_dan, **b.to_dict()}
                f.write(json.dumps(row, ensure_ascii=False) + "\n")
    written.append(p)

    p = out_dir / "chunks.json"  # chunk → block_id, cho bước trích yêu cầu (bid_core.extract)
    p.write_text(json.dumps(pkg.chunks, ensure_ascii=False, indent=0), encoding="utf-8")
    written.append(p)

    idx = pkg.block_index()
    chunk_dir = out_dir / "chunks"
    chunk_dir.mkdir(exist_ok=True)
    for c in CHUNKS:
        p = chunk_dir / f"{c}.md"
        p.write_text(_chunk_markdown(pkg, c, idx), encoding="utf-8")
        written.append(p)

    p = out_dir / "tskt_tho.csv"
    cols = list(SpecRow.__dataclass_fields__)
    with open(p, "w", encoding="utf-8-sig", newline="") as f:  # BOM để Excel mở đúng tiếng Việt
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in pkg.spec_rows:
            w.writerow(r.to_dict())
    written.append(p)
    return written


def format_report(pkg: ParsedPackage) -> str:
    s = pkg.summary()
    lines = [f"Gói {s['goi']} | {pkg.meta.get('ma_tbmt', '')} | {pkg.meta.get('ten_goi_thau', '')}"]
    wf = pkg.webform
    if wf:
        lines.append(f"PDF webform: {wf.so_trang} trang, {len(wf.blocks)} khối, trạng thái: {models.TRANG_THAI_MO_TA[wf.trang_thai]}")
    for k, v in s["ban_do_trang"].items():
        lines.append(f"  {k}: trang {v['tu']}–{v['den']}")
    lines.append(f"Phần/lô: {len(pkg.lots)}")
    for d in pkg.documents:
        if d.vai_tro != "webform":
            lines.append(f"  [{d.ma}] {d.duong_dan} ({d.vai_tro}): {len(d.blocks)} khối, {models.TRANG_THAI_MO_TA[d.trang_thai]}")
    lines.append("Chunk: " + ", ".join(f"{k}={v}" for k, v in s["chunk"].items()))
    lines.append(f"Dòng TSKT thô: {len(pkg.spec_rows)}")
    for w in pkg.warnings:
        lines.append(f"CẢNH BÁO: {w}")
    return "\n".join(lines)
