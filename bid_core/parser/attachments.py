"""Giải nén file đính kèm E-HSMT (File_IB*.zip, kể cả .zip/.rar lồng bên trong) và phân loại."""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import unicodedata
import zipfile
from pathlib import Path

ARCHIVE_EXTS = (".zip", ".rar", ".7z")


def decode_zip_filename(info: zipfile.ZipInfo) -> str:
    name = info.filename
    if not info.flag_bits & 0x800:  # không đánh dấu UTF-8: zipfile đã giải bằng cp437
        try:
            name = name.encode("cp437").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
    return unicodedata.normalize("NFC", name)


def _unique_target(folder: Path, name: str) -> Path:
    """Tên đích không trùng, tất định (`a.docx`, `a_2.docx`, ...)."""
    target = folder / name
    k = 2
    while target.exists():
        target = folder / f"{Path(name).stem}_{k}{Path(name).suffix}"
        k += 1
    return target


def _extract_zip(zpath: Path, dest: Path) -> None:
    with zipfile.ZipFile(zpath, "r") as zf:
        infos = sorted((i for i in zf.infolist() if not i.is_dir()), key=decode_zip_filename)
        for info in infos:
            name = Path(decode_zip_filename(info).replace("\\", "/")).name  # chặn zip-slip
            if not name:
                continue
            _unique_target(dest, name).write_bytes(zf.read(info))


def _extract_other(arc: Path, dest: Path) -> bool:
    """Giải nén .rar/.7z bằng UnRAR / 7-Zip / tar (bsdtar có sẵn trên Windows 10+)."""
    cands: list[list[str]] = []
    for b in (shutil.which("unrar"), r"C:\Program Files\WinRAR\UnRAR.exe",
              r"C:\Program Files (x86)\WinRAR\UnRAR.exe"):
        if b and Path(b).exists():
            cands.append([b, "x", "-y", "-o+", str(arc), str(dest) + os.sep])
    for b in (shutil.which("7z"), r"C:\Program Files\7-Zip\7z.exe", r"C:\Program Files (x86)\7-Zip\7z.exe"):
        if b and Path(b).exists():
            cands.append([b, "x", "-y", f"-o{dest}", str(arc)])
    if shutil.which("tar"):
        cands.append(["tar", "-xf", str(arc), "-C", str(dest)])
    for cmd in cands:
        try:
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=600, check=False)
        except (OSError, subprocess.TimeoutExpired):
            continue
        if res.returncode == 0 and any(p.is_file() for p in dest.rglob("*")):
            return True
    return False


def extract_attachments(pkg_dir: Path, extract_root: Path) -> tuple[list[Path], list[str]]:
    """Giải nén mọi *.zip trong thư mục gói và file nén lồng. Trả (danh sách file, cảnh báo)."""
    if extract_root.exists():
        shutil.rmtree(extract_root)
    extract_root.mkdir(parents=True)
    warnings: list[str] = []

    for zpath in sorted(pkg_dir.glob("*.zip")):
        try:
            _extract_zip(zpath, extract_root)
        except zipfile.BadZipFile:
            warnings.append(f"File nén hỏng: {zpath.name}")

    # File nén lồng (1 cấp, như script gốc; thêm 1 vòng nữa nếu bên trong lại có file nén)
    done: set[Path] = set()
    for _ in range(2):
        nested = sorted(p for p in extract_root.rglob("*") if p.suffix.lower() in ARCHIVE_EXTS and p not in done)
        for arc in nested:
            done.add(arc)
            sub = arc.with_name(arc.stem)
            sub.mkdir(parents=True, exist_ok=True)
            ok = False
            if arc.suffix.lower() == ".zip":
                try:
                    _extract_zip(arc, sub)
                    ok = True
                except zipfile.BadZipFile:
                    ok = False
            else:
                ok = _extract_other(arc, sub)
            if not ok:
                warnings.append(
                    f"Không giải nén được file nén lồng: {arc.name} (cài WinRAR/7-Zip hoặc giải nén thủ công)"
                )

    files = [
        f
        for f in sorted(extract_root.rglob("*"), key=lambda p: unicodedata.normalize("NFC", p.as_posix()))
        if f.is_file() and not f.name.startswith("~$") and f.suffix.lower() not in ARCHIVE_EXTS
    ]
    return files, warnings


_MUC3_RE = re.compile(r"m[ụu]c[\s_\-]*3|ti[êe]u[\s_\-]*chu[ẩa]n[\s_\-]*(đ|d)[áa]nh[\s_\-]*gi[áa][\s_\-]*(v[ềe][\s_\-]*)?k[ỹy]", re.IGNORECASE)
_MUC4_RE = re.compile(r"m[ụu]c[\s_\-]*4", re.IGNORECASE)
_C5_RE = re.compile(
    r"ch[ươu]+ng[\s_\-]*(v(?![ivx])|5\b)|y[êe]u[\s_\-]*c[ầa]u[\s_\-]*(v[ềe][\s_\-]*)?k[ỹy][\s_\-]*thu[ậa]t"
    r"|th[ôo]ng[\s_\-]*s[ốo][\s_\-]*k[ỹy][\s_\-]*thu[ậa]t|tskt",
    re.IGNORECASE,
)


def classify_attachment(f: Path) -> str:
    """muc_3 | muc_4 | chuong_5 | khac — theo tên file và thư mục cha (NFC, không phân biệt hoa thường)."""
    low = unicodedata.normalize("NFC", f"{f.parent.name}/{f.stem}").lower()
    stem = unicodedata.normalize("NFC", f.stem).lower()
    if _MUC3_RE.search(stem):
        return "muc_3"
    if _MUC4_RE.search(stem):
        return "muc_4"
    if _C5_RE.search(stem) or _C5_RE.search(low):
        return "chuong_5"
    return "khac"
