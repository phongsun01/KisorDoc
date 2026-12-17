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
MAX_EXTRACTED_FILES = 500
MAX_SINGLE_FILE_BYTES = 200 * 1024 * 1024  # 200 MB / file
MAX_TOTAL_EXTRACTED_BYTES = 500 * 1024 * 1024  # 500 MB tổng toàn gói
_COPY_CHUNK_SIZE = 256 * 1024


class ArchiveLimitError(RuntimeError):
    """Ném khi gói nén vượt giới hạn số lượng file hoặc tổng dung lượng giải nén."""


class ArchivePasswordError(RuntimeError):
    """Ném khi file nén đặt mật khẩu."""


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


def _extract_zip(zpath: Path, dest: Path, budget: dict[str, int]) -> None:
    with zipfile.ZipFile(zpath, "r") as zf:
        infos = sorted((i for i in zf.infolist() if not i.is_dir()), key=decode_zip_filename)
        for info in infos:
            if info.flag_bits & 0x1:
                raise ArchivePasswordError(f"File nén có đặt mật khẩu: {zpath.name}")
            name = Path(decode_zip_filename(info).replace("\\", "/")).name  # chặn zip-slip
            if not name:
                continue
            if budget["files"] + 1 > MAX_EXTRACTED_FILES:
                raise ArchiveLimitError(
                    f"Vượt quá giới hạn {MAX_EXTRACTED_FILES} tệp giải nén (dừng tại {zpath.name})"
                )
            if info.file_size > MAX_SINGLE_FILE_BYTES:
                raise ArchiveLimitError(
                    f"Tệp '{name}' trong {zpath.name} vượt quá {max(1, MAX_SINGLE_FILE_BYTES // (1024 * 1024))} MB ({MAX_SINGLE_FILE_BYTES:,} byte)"
                )
            if budget["bytes"] + info.file_size > MAX_TOTAL_EXTRACTED_BYTES:
                raise ArchiveLimitError(
                    f"Tổng dung lượng giải nén vượt quá {MAX_TOTAL_EXTRACTED_BYTES // (1024 * 1024)} MB"
                )

            out_path = _unique_target(dest, name)
            written = 0
            try:
                with zf.open(info, "r") as src, open(out_path, "wb") as dst:
                    while True:
                        chunk = src.read(_COPY_CHUNK_SIZE)
                        if not chunk:
                            break
                        written += len(chunk)
                        if written > MAX_SINGLE_FILE_BYTES or (budget["bytes"] + written) > MAX_TOTAL_EXTRACTED_BYTES:
                            raise ArchiveLimitError(
                                f"Tổng dung lượng giải nén thực tế vượt giới hạn an toàn ({MAX_TOTAL_EXTRACTED_BYTES // (1024 * 1024)} MB)"
                            )
                        dst.write(chunk)
            except ArchiveLimitError:
                out_path.unlink(missing_ok=True)
                raise
            except RuntimeError as exc:
                out_path.unlink(missing_ok=True)
                low = str(exc).lower()
                if "password" in low or "encrypted" in low:
                    raise ArchivePasswordError(f"File nén có đặt mật khẩu: {zpath.name}") from exc
                raise

            budget["files"] += 1
            budget["bytes"] += written


def _sanitize_extracted_tree(dest: Path, budget: dict[str, int]) -> None:
    """Kiểm tra cây thư mục sau khi công cụ ngoài (.rar/.7z) giải nén: chặn symlink/path-traversal và kẹp dung lượng."""
    dest_resolved = dest.resolve()
    for p in sorted(dest.rglob("*")):
        try:
            is_link = p.is_symlink()
            resolved = p.resolve()
        except OSError:
            p.unlink(missing_ok=True)
            continue
        if is_link or (resolved != dest_resolved and dest_resolved not in resolved.parents):
            if p.is_dir() and not is_link:
                shutil.rmtree(p, ignore_errors=True)
            else:
                p.unlink(missing_ok=True)
            continue
        if p.is_file():
            sz = p.stat().st_size
            if budget["files"] + 1 > MAX_EXTRACTED_FILES or sz > MAX_SINGLE_FILE_BYTES or (budget["bytes"] + sz) > MAX_TOTAL_EXTRACTED_BYTES:
                p.unlink(missing_ok=True)
                raise ArchiveLimitError(
                    f"Giải nén vượt giới hạn an toàn ({MAX_EXTRACTED_FILES} tệp / {MAX_TOTAL_EXTRACTED_BYTES // (1024 * 1024)} MB)"
                )
            budget["files"] += 1
            budget["bytes"] += sz


def _extract_other(arc: Path, dest: Path, budget: dict[str, int]) -> bool:
    """Giải nén .rar/.7z bằng UnRAR / 7-Zip / tar (bsdtar có sẵn trên Windows 10+)."""
    cands: list[list[str]] = []
    for b in (shutil.which("unrar"), r"C:\Program Files\WinRAR\UnRAR.exe",
              r"C:\Program Files (x86)\WinRAR\UnRAR.exe"):
        if b and Path(b).exists():
            cands.append([b, "x", "-y", "-p-", "-o+", str(arc), str(dest) + os.sep])
    for b in (shutil.which("7z"), r"C:\Program Files\7-Zip\7z.exe", r"C:\Program Files (x86)\7-Zip\7z.exe"):
        if b and Path(b).exists():
            cands.append([b, "x", "-y", "-p-", f"-o{dest}", str(arc)])
    if shutil.which("tar"):
        cands.append(["tar", "-xf", str(arc), "-C", str(dest)])
    for cmd in cands:
        try:
            res = subprocess.run(
                cmd,
                stdin=subprocess.DEVNULL,
                capture_output=True,
                text=True,
                timeout=60,
                check=False,
            )
        except (OSError, subprocess.TimeoutExpired):
            continue
        if res.returncode == 0 and any(p.is_file() for p in dest.rglob("*")):
            _sanitize_extracted_tree(dest, budget)
            return any(p.is_file() for p in dest.rglob("*"))
    return False


def extract_attachments(pkg_dir: Path, extract_root: Path) -> tuple[list[Path], list[str]]:
    """Giải nén mọi *.zip trong thư mục gói và file nén lồng. Trả (danh sách file, cảnh báo)."""
    if extract_root.exists():
        shutil.rmtree(extract_root)
    extract_root.mkdir(parents=True)
    warnings: list[str] = []
    budget = {"files": 0, "bytes": 0}
    limit_exceeded = False

    for zpath in sorted(pkg_dir.glob("*.zip")):
        if limit_exceeded:
            break
        try:
            _extract_zip(zpath, extract_root, budget)
        except ArchivePasswordError:
            warnings.append(f"File nén đặt mật khẩu, không thể giải nén tự động: {zpath.name}")
        except ArchiveLimitError as exc:
            warnings.append(f"Dừng giải nén để bảo vệ hệ thống: {exc}")
            limit_exceeded = True
        except (zipfile.BadZipFile, zipfile.LargeZipFile, RuntimeError, NotImplementedError, OSError) as exc:
            warnings.append(f"File nén hỏng hoặc không hỗ trợ ({zpath.name}): {exc}")

    # File nén lồng (1 cấp, như script gốc; thêm 1 vòng nữa nếu bên trong lại có file nén)
    done: set[Path] = set()
    for _ in range(2):
        if limit_exceeded:
            break
        nested = sorted(p for p in extract_root.rglob("*") if p.suffix.lower() in ARCHIVE_EXTS and p not in done)
        for arc in nested:
            if limit_exceeded:
                break
            done.add(arc)
            sub = arc.with_name(arc.stem)
            sub.mkdir(parents=True, exist_ok=True)
            ok = False
            if arc.suffix.lower() == ".zip":
                try:
                    _extract_zip(arc, sub, budget)
                    ok = True
                except ArchivePasswordError:
                    warnings.append(f"File nén lồng đặt mật khẩu, bỏ qua: {arc.name}")
                    continue
                except ArchiveLimitError as exc:
                    warnings.append(f"Dừng giải nén file lồng để bảo vệ hệ thống: {exc}")
                    limit_exceeded = True
                    break
                except (zipfile.BadZipFile, zipfile.LargeZipFile, RuntimeError, NotImplementedError, OSError):
                    ok = False
            else:
                try:
                    ok = _extract_other(arc, sub, budget)
                except ArchiveLimitError as exc:
                    warnings.append(f"Dừng giải nén file lồng để bảo vệ hệ thống: {exc}")
                    limit_exceeded = True
                    break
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
