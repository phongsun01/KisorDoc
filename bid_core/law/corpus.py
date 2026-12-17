"""Tách Điều/khoản/điểm cho nghị định, thông tư lấy từ law-wiki-bidding-v2 (hạng mục 0.5).

Tách lúc chạy, chỉ trong bộ nhớ: law-wiki cố ý không tách văn bản dưới luật theo Điều, nên module này
không ghi file nào vào law-wiki; nguồn trích dẫn luôn là file nguyên văn của wiki (đường dẫn + dòng).

Nguồn đọc: chỉ dùng file **nguyên văn**. Kiểm 01/12/2026 ở commit `9fff129`:
- NĐ 214/2025: `wiki/documents/nd-214-2025/chuong-*.md` là nguyên văn (law-wiki không có bản raw).
- NĐ 349/2026, TT 79/2025, TT 134/2026: dùng `raw/*.md`. Bản trong `wiki/documents/` của TT 79 và
  TT 134 là **tóm tắt** (diễn giải, có dấu "→"), không được dùng để trích dẫn.

Kiểm lại 02/12/2026 ở commit `815241c` (law-wiki v2.4.2): wiki thêm anchor `{#dieu-X}`/`{#muc-Y}` và mục lục đầu
chương vào file chương NĐ 214; `clean()` đã bỏ anchor, nguyên văn và khoản/điểm của cả 216 Điều không đổi
(chỉ số dòng dịch đi).

Không có LLM ở đây: tách bằng quy tắc tất định trên dòng tiêu đề `Điều N.`.
"""

from __future__ import annotations

import re
import subprocess
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from bid_core.paths import law_wiki_dir

# ---------------------------------------------------------------- văn bản


@dataclass(frozen=True)
class VanBan:
    id: str
    so_hieu: str
    ten_ngan: str
    ten: str
    loai: str  # nghi_dinh | thong_tu
    ngay_ban_hanh: str
    ngay_hieu_luc: str
    files: tuple[str, ...] = ()  # đường dẫn tương đối trong law-wiki; rỗng = chưa có nguyên văn
    trang_thai: str = "active"  # active | superseded
    bi_thay_the_boi: str | None = None
    ngay_het_hieu_luc: str | None = None
    ghi_chu: tuple[str, ...] = ()


VAN_BAN: dict[str, VanBan] = {
    v.id: v
    for v in [
        VanBan(
            id="luat-22-2023",
            so_hieu="22/2023/QH15",
            ten_ngan="Luật Đấu thầu",
            ten="Luật Đấu thầu (hợp nhất Luật số 22/2023/QH15, 57/2024/QH15, 90/2025/QH15)",
            loai="luat",
            ngay_ban_hanh="2023-06-23",
            ngay_hieu_luc="2024-01-01",
            files=("raw/luat-dau-thau-22-57-90.md",),
            ghi_chu=(
                (
                    "Bản hợp nhất trong law-wiki (Luật 22/2023 sửa bởi Luật 57/2024, Luật 90/2025), chưa đối "
                    "chiếu với Công báo. Phần gạch ngang (đã bãi bỏ) không có trong nguyên văn; chú thích sửa "
                    "đổi của law-wiki ghi ở `chu_thich_sua_doi`."
                ),
            ),
        ),
        VanBan(
            id="nd-214-2025",
            so_hieu="214/2025/NĐ-CP",
            ten_ngan="NĐ 214/2025",
            ten="Nghị định quy định chi tiết một số điều và biện pháp thi hành Luật Đấu thầu về lựa chọn nhà thầu",
            loai="nghi_dinh",
            ngay_ban_hanh="2025-08-04",
            ngay_hieu_luc="2025-10-01",
            files=tuple(f"wiki/documents/nd-214-2025/chuong-{i:02d}.md" for i in range(1, 15)),
            ghi_chu=(
                "Nguyên văn lấy từ file chương của law-wiki, chưa đối chiếu với Công báo.",
            ),
        ),
        VanBan(
            id="nd-349-2026",
            so_hieu="349/2026/NĐ-CP",
            ten_ngan="NĐ 349/2026",
            ten="Nghị định sửa đổi, bổ sung một số điều của các Nghị định quy định chi tiết một số điều và "
            "biện pháp thi hành Luật Đấu thầu về lựa chọn nhà thầu",
            loai="nghi_dinh",
            ngay_ban_hanh="2026-09-09",
            ngay_hieu_luc="2026-09-09",
            files=("raw/nd-349.md",),
        ),
        VanBan(
            id="tt-79-2025",
            so_hieu="79/2025/TT-BTC",
            ten_ngan="TT 79/2025",
            ten="Thông tư hướng dẫn việc cung cấp, đăng tải thông tin về đấu thầu và mẫu hồ sơ đấu thầu "
            "trên Hệ thống mạng đấu thầu quốc gia",
            loai="thong_tu",
            ngay_ban_hanh="2025-08-04",
            ngay_hieu_luc="2025-08-04",
            files=("raw/tt-79-btc.md",),
            ghi_chu=(
                (
                    "Khoản 3 Điều 6 TT 134/2026 sửa Mẫu số 04A, 04B và thay \"50 triệu đồng\" bằng "
                    "\"100 triệu đồng\" tại Mẫu số 2A ban hành kèm TT 79/2025 (sửa mẫu, không sửa Điều)."
                ),
            ),
        ),
        VanBan(
            id="tt-134-2026",
            so_hieu="134/2026/TT-BTC",
            ten_ngan="TT 134/2026",
            ten="Thông tư quy định chi tiết mẫu hồ sơ yêu cầu áp dụng hình thức chỉ định thầu, báo cáo đánh giá, "
            "báo cáo thẩm định, kiểm tra, giám sát, báo cáo tình hình thực hiện hoạt động đấu thầu",
            loai="thong_tu",
            ngay_ban_hanh="2026-09-09",
            ngay_hieu_luc="2026-09-09",
            files=("raw/tt-134-btc.md",),
        ),
        # Văn bản đã hết hiệu lực: chỉ giữ trạng thái để chặn trích dẫn nhầm, không nạp nguyên văn.
        VanBan(
            id="nd-24-2024",
            so_hieu="24/2024/NĐ-CP",
            ten_ngan="NĐ 24/2024",
            ten="Nghị định quy định chi tiết một số điều và biện pháp thi hành Luật Đấu thầu về lựa chọn nhà thầu",
            loai="nghi_dinh",
            ngay_ban_hanh="2024-02-27",
            ngay_hieu_luc="2024-02-27",
            trang_thai="superseded",
            bi_thay_the_boi="nd-214-2025",
            ngay_het_hieu_luc="2025-10-01",
        ),
        VanBan(
            id="tt-80-2025",
            so_hieu="80/2025/TT-BTC",
            ten_ngan="TT 80/2025",
            ten="Thông tư quy định chi tiết mẫu hồ sơ yêu cầu, báo cáo đánh giá, báo cáo thẩm định, kiểm tra, "
            "giám sát, báo cáo tình hình thực hiện hoạt động đấu thầu",
            loai="thong_tu",
            ngay_ban_hanh="2025-08-04",
            ngay_hieu_luc="2025-08-04",
            trang_thai="superseded",
            bi_thay_the_boi="tt-134-2026",
            ngay_het_hieu_luc="2026-09-09",
        ),
    ]
}

# NĐ 165/2026 và NĐ 170/2026 cũng sửa NĐ 214/2025 (nêu tại khoản 2 Điều 27 NĐ 349/2026) nhưng không
# nạp và không cảnh báo: người dùng chốt 01/12/2026 là hai văn bản này ít liên quan đến đấu thầu.

# NĐ 349/2026: Chương I (Điều 1–19) sửa NĐ 214/2025; Chương II (Điều 20–26) sửa NĐ 32/2019 (ngoài kho).
SUA_DOI: dict[str, dict[str, range]] = {
    "nd-349-2026": {"nd-214-2025": range(1, 20), "nd-32-2019": range(20, 27)},
}


def _strip_marks(s: str) -> str:
    import unicodedata

    s = unicodedata.normalize("NFD", s.lower())
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.replace("đ", "d")


def resolve_van_ban(ref: str) -> VanBan:
    """Nhận 'nd-214-2025', '214/2025/NĐ-CP', 'NĐ 214/2025', 'Nghị định 214/2025', 'TT 79/2025'..."""
    if ref in VAN_BAN:
        return VAN_BAN[ref]
    s = _strip_marks(ref)
    if "luat dau thau" in s:
        return VAN_BAN["luat-22-2023"]
    m = re.search(r"(\d{1,4})\s*/\s*(\d{4})", s) or re.search(r"(\d{1,4})-(\d{4})", s)
    if not m:
        raise KeyError(f"Không nhận ra văn bản: {ref!r}")
    so, nam = m.group(1), m.group(2)
    if re.search(r"\btt\b|thong tu|tt-", s):
        loai = "tt"
    elif re.search(r"\bnd\b|nghi dinh|nd-", s):
        loai = "nd"
    else:
        loai = None
    hits = [v for v in VAN_BAN.values() if v.id.split("-")[1:] == [so, nam] and (loai is None or v.id.startswith(loai))]
    if len(hits) != 1:
        raise KeyError(f"Không nhận ra văn bản: {ref!r}")
    return hits[0]


# ---------------------------------------------------------------- tách Điều

_HEADER = re.compile(r"^(?:#{1,6}\s*)?\*\*\s*Điều\s+(\d+[a-zđ]?)\.\s*(.*)$|^#{1,6}\s*Điều\s+(\d+[a-zđ]?)\.\s*(.*)$")
_KHOAN = re.compile(r"^(\d+[a-zđ]?)\\?\.(?!\d)\s*\S")
_DIEM = re.compile(r"^([a-zđ]\d?)\)\s")
_OPEN_QUOTE = ("“", '"', "\u201d")
_HEADING_TAIL = re.compile(r"^(Chương\s+[IVXLC\d]+|Mục\s+\d+|MỤC\s+\d+|CHƯƠNG\s+[IVXLC\d]+)")


_CHU_THICH_REF = re.compile(r"\[\[(\d+)\]\]\(#footnote-\d+\)")
_GACH_NGANG = re.compile(r"~~[^~]*~~")
_CHU_THICH_DONG = re.compile(r"^(\d+)\.\s+(.*?)\s*\[↑\]\(#footnote-ref-\d+\)\s*$")


def tach_chu_thich(text: str) -> tuple[str, dict[str, str]]:
    """Bản hợp nhất có chú thích cuối file ("1. Khoản này được sửa đổi... [↑](#footnote-ref-1)"):
    cắt phần chú thích khỏi thân văn bản, trả {số: nội dung}."""
    lines = text.splitlines()
    for i, ln in enumerate(lines):
        if _CHU_THICH_DONG.match(ln.strip()):
            notes = {}
            for x in lines[i:]:
                m = _CHU_THICH_DONG.match(x.strip())
                if m:
                    notes[m.group(1)] = m.group(2)
            return "\n".join(lines[:i]), notes
    return text, {}


def clean(line: str) -> str:
    """Bỏ định dạng markdown, giữ nguyên chữ. Bỏ phần gạch ngang (đã bãi bỏ) và dấu chú thích."""
    s = _GACH_NGANG.sub("", line)
    s = _CHU_THICH_REF.sub("", s)
    s = s.replace("&nbsp;", " ")
    s = re.sub(r"\{#[^}]*\}", "", s)
    s = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s)
    s = re.sub(r"^#{1,6}\s*", "", s)
    s = s.replace("**", "")
    s = re.sub(r"\\([.\-\[\]*_()#])", r"\1", s)
    s = re.sub(r"<br\s*/?>", " ", s)
    return re.sub(r"[ \t]+", " ", s).strip()


@dataclass
class Diem:
    so: str
    dong: int  # dòng bắt đầu (1-based) trong file
    dong_cuoi: int
    lines: list[str] = field(default_factory=list)

    @property
    def nguyen_van(self) -> str:
        return "\n".join(x for x in self.lines if x)


@dataclass
class Khoan:
    so: str
    dong: int
    dong_cuoi: int
    lines: list[str] = field(default_factory=list)
    diem: dict[str, Diem] = field(default_factory=dict)

    @property
    def nguyen_van(self) -> str:
        return "\n".join(x for x in self.lines if x)


@dataclass
class Dieu:
    van_ban: str
    so: str
    tieu_de: str
    file: str
    dong: int
    dong_cuoi: int
    lines: list[str] = field(default_factory=list)
    khoan: dict[str, Khoan] = field(default_factory=dict)
    chu_thich: list[tuple[int, str]] = field(default_factory=list)  # (dòng, số chú thích sửa đổi) bản hợp nhất
    bai_bo: bool = False  # tiêu đề gạch ngang trong bản hợp nhất: cả Điều đã bị bãi bỏ

    @property
    def nguyen_van(self) -> str:
        return "\n".join(x for x in self.lines if x)

    @property
    def anchor(self) -> str:
        return f"{self.van_ban}/dieu-{self.so}"


def _num_key(so: str) -> tuple[int, str]:
    m = re.match(r"(\d+)(.*)", so)
    return (int(m.group(1)), m.group(2)) if m else (0, so)


def split_articles(text: str, van_ban: str, file: str) -> list[Dieu]:
    """Tách một file thành các Điều. Bỏ dòng `Điều N.` nằm trong ngoặc kép (nội dung sửa đổi)."""
    raw = text.splitlines()
    out: list[Dieu] = []
    cur: Dieu | None = None
    for i, line in enumerate(raw, start=1):
        st = line.strip()
        if "Nơi nhận" in st:
            if cur:
                out.append(cur)
            cur = None
            break
        m = None if st.startswith(_OPEN_QUOTE) else _HEADER.match(_CHU_THICH_REF.sub("", st).replace("~~", ""))
        if m:
            so = m.group(1) or m.group(3)
            # chỉ nhận tiêu đề có số Điều tăng dần (loại Điều trích dẫn của văn bản khác)
            if out or cur:
                last = (cur or out[-1]).so
                if _num_key(so) <= _num_key(last):
                    m = None
        if m:
            if cur:
                out.append(cur)
            so = m.group(1) or m.group(3)
            title = clean((m.group(2) if m.group(1) else m.group(4)).replace("~~", ""))
            title = title.rstrip("*").strip()
            cur = Dieu(van_ban, so, title, file, i, i, chu_thich=[(i, n) for n in _CHU_THICH_REF.findall(line)],
                       bai_bo=bool(re.search(r"~~\s*Điều", st)))
            continue
        if cur is not None:
            cur.chu_thich += [(i, n) for n in _CHU_THICH_REF.findall(line)]
            # callout `> [!NOTE]` là chú thích law-wiki tự thêm, không phải nguyên văn: giữ dòng trống
            cur.lines.append("" if st.startswith(">") else clean(line))
            cur.dong_cuoi = i
    if cur:
        out.append(cur)
    for d in out:
        _trim_tail(d)
        _split_clauses(d)
    return out


def _trim_tail(d: Dieu) -> None:
    """Bỏ dòng trống, tiêu đề Chương/Mục và bảng chữ ký ở cuối Điều."""
    while d.lines:
        last = d.lines[-1]
        is_caps_heading = len(last) > 3 and last == last.upper() and re.search(r"[A-ZĐ]", last)
        if not last or last.startswith("|") or last == "---" or _HEADING_TAIL.match(last) or is_caps_heading:
            d.lines.pop()
            d.dong_cuoi -= 1
        else:
            break


def _split_clauses(d: Dieu) -> None:
    in_quote = False
    k: Khoan | None = None
    p: Diem | None = None
    for off, line in enumerate(d.lines):
        lineno = d.dong + 1 + off
        if not in_quote and line:
            mk = _KHOAN.match(line)
            mp = _DIEM.match(line)
            if mk:
                k = Khoan(mk.group(1), lineno, lineno)
                if k.so not in d.khoan:
                    d.khoan[k.so] = k
                else:  # trùng số khoản: giữ khoản đầu, nối tiếp vào đó
                    k = d.khoan[k.so]
                p = None
            elif mp and k is not None:
                p = Diem(mp.group(1), lineno, lineno)
                k.diem.setdefault(p.so, p)
                p = k.diem[p.so]
        if k is not None:
            k.lines.append(line)
            k.dong_cuoi = lineno
            if p is not None:
                p.lines.append(line)
                p.dong_cuoi = lineno
        if line:
            opens = line.startswith(_OPEN_QUOTE)
            closes = bool(re.search(r"[\"”]\s*\.?$|[\"”]\.\s*$", line)) and not (opens and len(line) < 2)
            if opens and not closes:
                in_quote = True
            elif in_quote and closes:
                in_quote = False


# ---------------------------------------------------------------- kho


@dataclass
class Kho:
    root: Path
    commit: str
    dieu: dict[tuple[str, str], Dieu]
    cache: dict = field(default_factory=dict)
    chu_thich: dict[str, dict[str, str]] = field(default_factory=dict)  # văn bản → {số: nội dung}

    def get(self, van_ban: str, so: str) -> Dieu | None:
        return self.dieu.get((van_ban, str(so)))

    def list(self, van_ban: str) -> list[Dieu]:
        return sorted((d for (v, _), d in self.dieu.items() if v == van_ban), key=lambda d: _num_key(d.so))


def _commit_of(root: Path) -> str:
    try:
        return subprocess.run(
            ["git", "-C", str(root), "rev-parse", "HEAD"], capture_output=True, text=True, check=True
        ).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return "khong-ro"


def _kho_fingerprint(base: Path) -> tuple:
    """Dấu vân tay nhẹ theo thời điểm sửa đổi các file văn bản trong law-wiki để tự nạp lại khi kho cập nhật."""
    stamps: list[tuple[str, int]] = []
    git_head = base / ".git" / "HEAD"
    if git_head.is_file():
        try:
            stamps.append(("HEAD", git_head.stat().st_mtime_ns))
        except OSError:
            pass
    for vb in VAN_BAN.values():
        for rel in vb.files:
            fp = base / rel
            try:
                stamps.append((rel, fp.stat().st_mtime_ns))
            except OSError:
                stamps.append((rel, -1))
    return tuple(stamps)


@lru_cache(maxsize=4)
def _load_kho_by_fingerprint(base_str: str, _fingerprint: tuple) -> Kho:
    base = Path(base_str)
    dieu: dict[tuple[str, str], Dieu] = {}
    chu_thich: dict[str, dict[str, str]] = {}
    for vb in VAN_BAN.values():
        for rel in vb.files:
            fp = base / rel
            if not fp.is_file():
                continue  # thiếu lẻ 1 file chương không làm sập toàn bộ kho văn bản còn lại
            text, notes = tach_chu_thich(fp.read_text(encoding="utf-8-sig"))
            if notes:
                chu_thich.setdefault(vb.id, {}).update(notes)
            for d in split_articles(text, vb.id, rel):
                dieu.setdefault((vb.id, d.so), d)
    return Kho(base, _commit_of(base), dieu, chu_thich=chu_thich)


def load_kho(root: str | None = None) -> Kho:
    base = Path(root) if root else law_wiki_dir()
    if not (base / "wiki").is_dir():
        raise FileNotFoundError(
            f"Không thấy law-wiki ở {base}. Đặt BID_LAW_WIKI_DIR (hoặc BID_HOME có vendor/law-wiki-bidding-v2), "
            "hoặc chạy: git submodule update --init vendor/law-wiki-bidding-v2"
        )
    return _load_kho_by_fingerprint(str(base.resolve()), _kho_fingerprint(base))


load_kho.cache_clear = _load_kho_by_fingerprint.cache_clear  # type: ignore[attr-defined]


def build_index(kho: Kho | None = None) -> list[dict]:
    """Chỉ mục {văn bản, Điều, khoản, điểm} → vị trí (file, dòng). Trạng thái gắn ở tầng tra cứu."""
    kho = kho or load_kho()
    rows: list[dict] = []
    for (vb, _), d in sorted(kho.dieu.items(), key=lambda x: (x[0][0], _num_key(x[0][1]))):
        rows.append({"van_ban": vb, "dieu": d.so, "khoan": None, "diem": None, "tieu_de": d.tieu_de,
                     "file": d.file, "dong": d.dong, "dong_cuoi": d.dong_cuoi, "anchor": d.anchor})
        for k in d.khoan.values():
            rows.append({"van_ban": vb, "dieu": d.so, "khoan": k.so, "diem": None, "file": d.file,
                         "dong": k.dong, "dong_cuoi": k.dong_cuoi, "anchor": f"{d.anchor}/khoan-{k.so}"})
            for p in k.diem.values():
                rows.append({"van_ban": vb, "dieu": d.so, "khoan": k.so, "diem": p.so, "file": d.file,
                             "dong": p.dong, "dong_cuoi": p.dong_cuoi,
                             "anchor": f"{d.anchor}/khoan-{k.so}/diem-{p.so}"})
    return rows
