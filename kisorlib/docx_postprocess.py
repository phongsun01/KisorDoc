"""
kisorlib/docx_postprocess.py
────────────────────────────
Đợt 3.2 — Chuẩn hóa thể thức NĐ 30/2020/NĐ-CP & Soát chính tả tiếng Việt 2 lớp cho .docx:
- Tái sử dụng dữ liệu từ điển chuẩn hành chính từ xlvp (common_typos.json, exceptions.json, office_terms.txt)
  kèm bộ kiểm tra cấu trúc âm tiết tiếng Việt (âm đầu + vần + vị trí dấu thanh) 100% offline.
- Rà soát & chuẩn hóa NĐ 30/2020 (A4 2-2-3-1.5 cm, Times New Roman, Quốc hiệu - Tiêu ngữ,
  địa danh ngày tháng, số ký hiệu, khối chữ ký, dọn khoảng trắng/đoạn trống cuối, chuyển mã TCVN3/VNI -> Unicode NFC).
- Mọi thao tác sửa file đều có xem trước (dry-run), khóa expected_sha256 và chụp Checkpoint hoàn tác 1 click.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
import unicodedata
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

import docx
from docx.shared import Mm

from .ai_client import call_ai, validate_ai_file_limits
from .ai_extract import _extract_json_object
from .checkpoint import (
    _check_writable,
    _sha256_file,
    create_checkpoint,
    delete_checkpoint,
    record_post_write,
)
from .config import AppConfig
from .excel_cleaner import convert_legacy_vn_to_unicode

_DATA_DIR = Path(__file__).resolve().parent / "spellcheck_data"

_DOC_CODE_RE = re.compile(r"\b\d+(?:[-/][A-Za-zÀ-ỹđĐ0-9]+)+\b", re.UNICODE)
_URL_EMAIL_RE = re.compile(
    r"(?:https?://\S+|\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b)",
    re.UNICODE,
)
_JINJA_TAG_RE = re.compile(r"(\{\{.*?\}\}|\{%.*?%\}|<<.*?>>)", re.DOTALL)
_WORD_RE = re.compile(r"\b[^\W\d_]+\b", re.UNICODE)
_ROMAN_NUMERAL_RE = re.compile(r"^[IVXLCDM]+$")

# ──────────────────────────────────────────────────────────────────────────────
# Bộ kiểm tra cấu trúc âm tiết tiếng Việt (Offline, pure Python)
# ──────────────────────────────────────────────────────────────────────────────

_VN_DIACRITIC_RE = re.compile(
    r"[ăâđêôơưĂÂĐÊÔƠƯàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ"
    r"ÀÁẢÃẠẰẮẲẴẶẦẤẨẪẬÈÉẺẼẸỀẾỂỄỆÌÍỈĨỊÒÓỎÕỌỒỐỔỖỘỜỚỞỠỢÙÚỦŨỤỪỨỬỮỰỲÝỶỸỴ]"
)

# Bảng tách ký tự có dấu -> (ký_tự_gốc_không_thanh, thanh_điệu: 0=ngang,1=huyền,2=hỏi,3=ngã,4=sắc,5=nặng)
_TONE_MAP: Dict[str, Tuple[str, int]] = {}
_TONE_GROUPS = [
    ("a", "àảãáạ"),
    ("ă", "ằẳẵắặ"),
    ("â", "ầẩẫấậ"),
    ("e", "èẻẽéẹ"),
    ("ê", "ềểễếệ"),
    ("i", "ìỉĩíị"),
    ("o", "òỏõóọ"),
    ("ô", "ồổỗốộ"),
    ("ơ", "ờởỡớợ"),
    ("u", "ùủũúụ"),
    ("ư", "ừửữứự"),
    ("y", "ỳỷỹýỵ"),
]
for _base, _variants in _TONE_GROUPS:
    _TONE_MAP[_base] = (_base, 0)
    for _tone_idx, _ch in enumerate(_variants, start=1):
        _TONE_MAP[_ch] = (_base, _tone_idx)

_VALID_ONSETS = {
    "", "b", "c", "ch", "d", "đ", "g", "gh", "gi", "h", "k", "kh",
    "l", "m", "n", "ng", "ngh", "nh", "p", "ph", "qu", "r", "s",
    "t", "th", "tr", "v", "x",
}

# Tập vần chuẩn tiếng Việt (chữ cái cơ sở không thanh điệu)
_VALID_RHYMES = {
    # Nguyên âm đơn & vần đóng
    "a", "ac", "ach", "ai", "am", "an", "ang", "anh", "ao", "ap", "at", "au", "ay",
    "ăc", "ăm", "ăn", "ăng", "ăp", "ăt",
    "âc", "âm", "ân", "âng", "âp", "ât", "âu", "ây",
    "e", "ec", "em", "en", "eng", "eo", "ep", "et",
    "ê", "êch", "êm", "ên", "ênh", "êp", "êt", "êu",
    "i", "ia", "ich", "iêc", "iêm", "iên", "iêng", "iêp", "iêt", "iêu", "im", "in", "inh", "ip", "it", "iu",
    "o", "oa", "oac", "oach", "oai", "oam", "oan", "oang", "oanh", "oao", "oap", "oat", "oay",
    "oăc", "oăm", "oăn", "oăng", "oăt",
    "oc", "oe", "oen", "oeo", "oet", "oi", "om", "on", "ong", "ooc", "oong", "op", "ot",
    "ô", "ôc", "ôi", "ôm", "ôn", "ông", "ôp", "ôt",
    "ơ", "ơi", "ơm", "ơn", "ơp", "ơt",
    "u", "ua", "uân", "uâng", "uât", "uây", "uc", "uê", "uêch", "uên", "uênh", "uêt", "uêu",
    "ui", "um", "un", "ung", "uôc", "uôi", "uôm", "uôn", "uông", "uôt",
    "uơ", "up", "ut", "uy", "uya", "uych", "uyên", "uyêt", "uyn", "uynh", "uyp", "uyt", "uyu",
    "ư", "ưa", "ưc", "ưi", "ưm", "ưn", "ưng", "ươc", "ươi", "ươm", "ươn", "ương", "ươp", "ươt", "ươu", "ưt", "ưu",
    "y", "yêm", "yên", "yêng", "yêt", "yêu",
}
_STOP_CODAS = ("c", "ch", "p", "t")


def is_valid_vietnamese_syllable(word: str) -> Tuple[bool, str]:
    """
    Kiểm tra một từ đơn có hợp lệ theo âm vị học tiếng Việt hay không.
    Trả về (hợp_lệ, lý_do_nếu_sai).
    """
    w = unicodedata.normalize("NFC", (word or "").strip()).lower()
    if not w or len(w) <= 1:
        return True, ""

    has_vn = bool(_VN_DIACRITIC_RE.search(w))
    if not has_vn:
        # Từ thuần ASCII: chỉ bắt các mẫu lỗi gõ phím Telex/VNI rõ ràng (VD: "thhu", "đinhj" đã có đ, "baocao" do từ điển bắt)
        if re.search(r"([bcdfghklmnpqrstvwxz])\1\1", w) or re.search(r"(thh|chh|nhh|khh|phh|trr|nghh)", w):
            return False, "Lặp phụ âm bất thường do lỗi gõ phím"
        if w.endswith(("j", "z")) and len(w) >= 3:
            return False, "Ký tự cuối 'j'/'z' (khả năng gõ nhầm dấu nặng/ngã Telex)"
        return True, ""

    # Tách âm đầu (onset)
    onset = ""
    rest = w
    # Thử phụ âm đầu dài trước (3 -> 2 -> 1 ký tự)
    for cand_len in (3, 2, 1):
        prefix = w[:cand_len]
        if prefix in _VALID_ONSETS:
            # Trường hợp đặc biệt: "gi" đứng trước nguyên âm khác (VD: "giá", "giờ", "giấy") vs "gì", "giêng"
            if prefix == "gi" and len(w) > 2:
                onset = "gi"
                rest = w[2:]
                break
            elif prefix != "gi":
                onset = prefix
                rest = w[cand_len:]
                break

    # Nếu sau 'gi' không còn nguyên âm (VD: "gì", "gìn", "giữ" -> thật ra chữ 'i' là phần vần của âm đầu 'g' + 'i')
    if onset == "gi" and rest and _TONE_MAP.get(rest[0], (rest[0], 0))[0] not in "aăâeêioôơuưy":
        onset = "g"
        rest = w[1:]

    if not rest:
        return False, "Thiếu phần vần tiếng Việt"

    # Bỏ dấu thanh khỏi phần vần để kiểm tra âm vị & đếm số dấu thanh
    rhyme_chars: List[str] = []
    tones_found: List[int] = []
    for ch in rest:
        if ch in _TONE_MAP:
            base_ch, t_idx = _TONE_MAP[ch]
            rhyme_chars.append(base_ch)
            if t_idx > 0:
                tones_found.append(t_idx)
        else:
            rhyme_chars.append(ch)

    if len(tones_found) > 1:
        return False, "Có nhiều hơn 1 dấu thanh trong cùng 1 âm tiết"

    tone = tones_found[0] if tones_found else 0
    rhyme_base = "".join(rhyme_chars)

    # Xử lý 'qu' + vần (VD: 'quả' -> onset='qu', rhyme='a'; 'quốc' -> 'uôc' vì chữ u nằm trong 'qu')
    if onset == "qu" and rhyme_base not in _VALID_RHYMES:
        if ("u" + rhyme_base) in _VALID_RHYMES:
            rhyme_base = "u" + rhyme_base
        elif rhyme_base.startswith("i") and ("uy" + rhyme_base[1:]) in _VALID_RHYMES:
            rhyme_base = "uy" + rhyme_base[1:]

    # Kiểm tra quy tắc 'gi' + 'iê...' -> 'giêng' (onset='gi', rest='êng' -> rhyme='iêng')
    if onset == "gi" and rhyme_base not in _VALID_RHYMES and ("i" + rhyme_base) in _VALID_RHYMES:
        rhyme_base = "i" + rhyme_base

    if rhyme_base not in _VALID_RHYMES:
        return False, f"Vần '{rest}' không hợp lệ trong tiếng Việt"

    # Âm tiết kết thúc bằng phụ âm tắc (c, ch, p, t) CHỈ được mang thanh sắc (4) hoặc nặng (5)
    if rhyme_base.endswith(_STOP_CODAS) and tone not in (4, 5):
        return False, "Âm tiết kết thúc bằng c/ch/p/t chỉ có thể mang thanh sắc hoặc nặng"

    return True, ""


# ──────────────────────────────────────────────────────────────────────────────
# Từ điển hành chính & Tự học (tái sử dụng dữ liệu từ xlvp)
# ──────────────────────────────────────────────────────────────────────────────

def _nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def _match_case(source: str, suggestion: str) -> str:
    if not source or not suggestion:
        return suggestion
    if source.isupper():
        return suggestion.upper()
    if source[0].isupper():
        return suggestion[0].upper() + suggestion[1:]
    return suggestion


def default_learned_spell_path(cfg: Optional[AppConfig] = None) -> Path:
    if cfg is not None:
        return Path(cfg.ProjectPath) / ".kisordoc_spell_learned.json"
    return Path.home() / ".kisordoc" / "spellcheck_learned.json"


class LearnedSpellStore:
    def __init__(self, store_path: Path) -> None:
        self.store_path = store_path
        self.typos: Dict[str, str] = {}
        self.exceptions: Set[str] = set()
        self.load()

    def load(self) -> None:
        if not self.store_path.is_file():
            self.typos = {}
            self.exceptions = set()
            return
        try:
            data = json.loads(self.store_path.read_text(encoding="utf-8"))
        except Exception:
            self.typos = {}
            self.exceptions = set()
            return
        self.typos = {
            _nfc(str(k)).strip().lower(): _nfc(str(v)).strip()
            for k, v in (data.get("typos") or {}).items()
            if _nfc(str(k)).strip().lower() != _nfc(str(v)).strip().lower()
        }
        self.exceptions = {
            _nfc(str(x)).strip().lower() for x in (data.get("exceptions") or []) if str(x).strip()
        }

    def save(self) -> None:
        self.store_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "typos": dict(sorted(self.typos.items())),
            "exceptions": sorted(self.exceptions),
        }
        tmp = self.store_path.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, self.store_path)

    def learn_exception(self, term: str) -> None:
        t_norm = _nfc(term).strip().lower()
        if not t_norm:
            return
        self.exceptions.add(t_norm)
        self.typos.pop(t_norm, None)
        self.save()


class SpellDictionary:
    def __init__(self, learned_store_path: Path) -> None:
        self.builtin_typos = self._load_typos(_DATA_DIR / "common_typos.json")
        self.builtin_exceptions = self._load_exceptions(_DATA_DIR / "exceptions.json")
        self.office_terms = self._load_terms(_DATA_DIR / "office_terms.txt")
        self.learned = LearnedSpellStore(learned_store_path)

    @staticmethod
    def _load_typos(path: Path) -> Dict[str, str]:
        if not path.is_file():
            return {}
        raw = json.loads(path.read_text(encoding="utf-8"))
        return {
            _nfc(str(k)).strip().lower(): _nfc(str(v)).strip()
            for k, v in raw.items()
            if _nfc(str(k)).strip().lower() != _nfc(str(v)).strip().lower()
        }

    @staticmethod
    def _load_exceptions(path: Path) -> Set[str]:
        if not path.is_file():
            return set()
        raw = json.loads(path.read_text(encoding="utf-8"))
        return {_nfc(str(x)).strip().lower() for x in raw if str(x).strip()}

    @staticmethod
    def _load_terms(path: Path) -> Set[str]:
        if not path.is_file():
            return set()
        terms: Set[str] = set()
        for line in path.read_text(encoding="utf-8").splitlines():
            clean = _nfc(line).strip().lower()
            if clean and not clean.startswith("#"):
                terms.add(clean)
        return terms

    def all_exceptions(self) -> Set[str]:
        return self.builtin_exceptions | self.learned.exceptions

    def all_typos(self) -> Dict[str, Tuple[str, str]]:
        merged = {k: (v, "builtin") for k, v in self.builtin_typos.items()}
        for k, v in self.learned.typos.items():
            merged[k] = (v, "learned")
        return merged


@dataclass(frozen=True)
class SpellIssue:
    kind: str  # "typo" | "invalid_syllable" | "duplicate_word"
    token: str
    suggestion: str
    reason: str
    location: str
    context: str
    source: str  # "builtin" | "learned" | "syllable" | "rule" | "ai"

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _masked_spans(text: str, exceptions: Set[str]) -> List[Tuple[int, int]]:
    spans: List[Tuple[int, int]] = []
    for rx in (_JINJA_TAG_RE, _URL_EMAIL_RE, _DOC_CODE_RE):
        for m in rx.finditer(text):
            spans.append((m.start(), m.end()))
    lower = text.lower()
    for exc in exceptions:
        if any(ch in exc for ch in ("/", "-", ".")):
            start = 0
            while True:
                idx = lower.find(exc, start)
                if idx == -1:
                    break
                spans.append((idx, idx + len(exc)))
                start = idx + len(exc)
    return spans


def _in_spans(start: int, end: int, spans: List[Tuple[int, int]]) -> bool:
    return any(start < s_end and end > s_start for s_start, s_end in spans)


def check_vietnamese_text(
    text: str,
    location: str = "",
    dictionary: Optional[SpellDictionary] = None,
) -> List[SpellIssue]:
    """Kiểm tra chính tả tiếng Việt 3 tầng offline: từ điển lỗi hay gặp, âm tiết tiếng Việt, lặp từ."""
    if not text or not text.strip():
        return []

    dic = dictionary or SpellDictionary(default_learned_spell_path())
    norm = _nfc(text)
    exceptions = dic.all_exceptions()
    typos = dic.all_typos()
    skip_spans = _masked_spans(norm, exceptions)
    occupied: List[Tuple[int, int]] = []
    issues: List[SpellIssue] = []

    def _ctx(s: int, e: int) -> str:
        left = max(0, s - 28)
        right = min(len(norm), e + 28)
        return norm[left:right].strip()

    # 1. Cụm từ sai nhiều âm tiết (VD: "bàn dao", "báo cáu", "sử lý")
    multi_typos = sorted(
        ((k, v) for k, v in typos.items() if " " in k),
        key=lambda item: len(item[0]),
        reverse=True,
    )
    for wrong, (correct, src) in multi_typos:
        pat = re.compile(rf"(?<!\w){re.escape(wrong)}(?!\w)", re.IGNORECASE | re.UNICODE)
        for m in pat.finditer(norm):
            if _in_spans(m.start(), m.end(), skip_spans) or _in_spans(m.start(), m.end(), occupied):
                continue
            tok = m.group(0)
            if tok.lower() in exceptions:
                continue
            issues.append(
                SpellIssue(
                    kind="typo",
                    token=tok,
                    suggestion=_match_case(tok, correct),
                    reason="Từ thường viết sai chính tả hành chính",
                    location=location,
                    context=_ctx(m.start(), m.end()),
                    source=src,
                )
            )
            occupied.append((m.start(), m.end()))

    # 2. Quét từng từ đơn: từ điển typo đơn + cấu trúc âm tiết tiếng Việt + lặp từ liên tiếp
    prev_word_lower = ""
    prev_end = -1
    for m in _WORD_RE.finditer(norm):
        s, e = m.start(), m.end()
        if _in_spans(s, e, skip_spans):
            prev_word_lower = ""
            continue
        tok = m.group(0)
        tok_low = tok.lower()

        # Lặp từ liên tiếp (VD: "của của", "theo theo")
        if prev_word_lower and tok_low == prev_word_lower and len(tok_low) >= 2:
            gap = norm[prev_end:s]
            if gap.strip() == "" and "\n" not in gap:
                issues.append(
                    SpellIssue(
                        kind="duplicate_word",
                        token=f"{norm[prev_end - len(tok):prev_end]} {tok}",
                        suggestion=tok,
                        reason="Lặp từ liên tiếp",
                        location=location,
                        context=_ctx(s - len(tok) - 1, e),
                        source="rule",
                    )
                )
        prev_word_lower = tok_low
        prev_end = e

        if _in_spans(s, e, occupied) or tok_low in exceptions:
            continue
        if tok.isupper() and len(tok) <= 8:
            continue
        if _ROMAN_NUMERAL_RE.fullmatch(tok):
            continue

        if tok_low in typos:
            correct, src = typos[tok_low]
            issues.append(
                SpellIssue(
                    kind="typo",
                    token=tok,
                    suggestion=_match_case(tok, correct),
                    reason="Lỗi gõ chính tả / viết tắt sai",
                    location=location,
                    context=_ctx(s, e),
                    source=src,
                )
            )
            occupied.append((s, e))
            continue

        # Kiểm tra cấu trúc âm tiết tiếng Việt (không kiểm tra từ ghép có dấu gạch nối hoặc từ ngoại)
        ok_syl, syl_reason = is_valid_vietnamese_syllable(tok)
        if not ok_syl:
            issues.append(
                SpellIssue(
                    kind="invalid_syllable",
                    token=tok,
                    suggestion="",
                    reason=syl_reason,
                    location=location,
                    context=_ctx(s, e),
                    source="syllable",
                )
            )
            occupied.append((s, e))

    return issues


# ──────────────────────────────────────────────────────────────────────────────
# Rà soát & Chuẩn hóa NĐ 30/2020/NĐ-CP Offline (.docx)
# ──────────────────────────────────────────────────────────────────────────────

def _resolve_docx_path(docx_path: str | Path) -> Path:
    p = Path(str(docx_path or "").strip()).resolve()
    if not p.is_file() or p.suffix.lower() != ".docx":
        raise FileNotFoundError(f"Không tìm thấy tệp Word (.docx): {p.name}")
    return p


def _iter_all_docx_paragraphs(doc: docx.Document):
    """Duyệt các đoạn văn ở body và bên trong các bảng biểu kèm nhãn vị trí."""
    for idx, p in enumerate(doc.paragraphs, start=1):
        yield f"Đoạn {idx}", p
    for t_idx, tbl in enumerate(doc.tables, start=1):
        for r_idx, row in enumerate(tbl.rows, start=1):
            for c_idx, cell in enumerate(row.cells, start=1):
                for p_idx, p in enumerate(cell.paragraphs, start=1):
                    yield f"Bảng {t_idx} (H{r_idx}C{c_idx})", p


def preview_docx_nd30(docx_path: str | Path) -> Dict[str, Any]:
    """
    Kiểm tra toàn diện thể thức văn bản hành chính theo Nghị định 30/2020/NĐ-CP (offline 100%).
    Trả về danh sách lỗi/cảnh báo, file_sha256 và số liệu thống kê có thể tự động sửa.
    """
    p = _resolve_docx_path(docx_path)
    file_sha256 = _sha256_file(p)
    doc = docx.Document(str(p))

    blockers: List[Dict[str, str]] = []
    advisories: List[Dict[str, str]] = []

    # 1. Kiểm tra khổ giấy A4 & lề NĐ 30 (20-25mm trên/dưới, 30-35mm trái, 15-20mm phải)
    non_a4_or_bad_margin_sections = 0
    for s_idx, sec in enumerate(doc.sections, start=1):
        pw = round(sec.page_width.mm, 1) if sec.page_width else 0.0
        ph = round(sec.page_height.mm, 1) if sec.page_height else 0.0
        top = round(sec.top_margin.mm, 1) if sec.top_margin else 0.0
        bot = round(sec.bottom_margin.mm, 1) if sec.bottom_margin else 0.0
        left = round(sec.left_margin.mm, 1) if sec.left_margin else 0.0
        right = round(sec.right_margin.mm, 1) if sec.right_margin else 0.0
        loc = f"Trang/Section {s_idx}"

        sec_bad = False
        is_portrait_a4 = abs(pw - 210.0) <= 2.5 and abs(ph - 297.0) <= 2.5
        is_landscape_a4 = abs(pw - 297.0) <= 2.5 and abs(ph - 210.0) <= 2.5
        if not (is_portrait_a4 or is_landscape_a4):
            sec_bad = True
            blockers.append(
                {
                    "category": "LAYOUT",
                    "location": loc,
                    "message": f"Khổ giấy chưa chuẩn A4 ({pw}x{ph}mm, chuẩn A4: 210x297mm).",
                }
            )
        if not (20.0 <= top <= 25.5 and 20.0 <= bot <= 25.5 and 30.0 <= left <= 35.5 and 15.0 <= right <= 20.5):
            sec_bad = True
            blockers.append(
                {
                    "category": "LAYOUT",
                    "location": loc,
                    "message": (
                        f"Lề trang ({top}/{bot}/{left}/{right} mm) chưa khớp chuẩn NĐ 30 "
                        "(Trên/Dưới 20–25mm, Trái 30–35mm, Phải 15–20mm)."
                    ),
                }
            )
        if sec_bad:
            non_a4_or_bad_margin_sections += 1

    # 2. Kiểm tra font Times New Roman & nội dung hành chính NĐ 30
    non_tnr_runs = 0
    legacy_encoding_paras = 0
    whitespace_fixable_paras = 0
    all_texts: List[str] = []

    normal_font = None
    try:
        normal_font = doc.styles["Normal"].font.name
    except Exception:
        pass
    if normal_font and normal_font.lower() != "times new roman":
        advisories.append(
            {
                "category": "FONT",
                "location": "Style Normal",
                "message": f"Style mặc định đang dùng font '{normal_font}' (NĐ 30 quy định 'Times New Roman').",
            }
        )

    for loc, para in _iter_all_docx_paragraphs(doc):
        txt = para.text or ""
        if txt.strip():
            all_texts.append(txt.strip())

        for r in para.runs:
            if r.text and r.text.strip() and r.font.name and r.font.name.lower() != "times new roman":
                non_tnr_runs += 1

        if _JINJA_TAG_RE.search(txt):
            continue

        _, enc_used = convert_legacy_vn_to_unicode(txt)
        if enc_used:
            legacy_encoding_paras += 1
            blockers.append(
                {
                    "category": "ENCODING",
                    "location": loc,
                    "message": f"Phát hiện đoạn văn bản dùng bảng mã cũ {enc_used} cần chuyển sang Unicode.",
                }
            )

        if (
            "\u00a0" in txt
            or re.search(r"[ \t]{2,}", txt.strip())
            or re.search(r"\s+[.,;:!?]", txt)
            or "—" in txt
        ):
            whitespace_fixable_paras += 1

        if re.search(r"\s+[.,;:!?]", txt):
            advisories.append(
                {
                    "category": "PUNCTUATION",
                    "location": loc,
                    "message": "Có khoảng trắng dư trước dấu câu (.,;:!?).",
                }
            )

        # Kiểm tra chữ HOA ở ngày tháng địa danh NĐ 30 (chuẩn phải viết thường 'ngày ... tháng ... năm ...')
        if re.search(r",\s*(?:Ngày|NGÀY)\s+\d{1,2}\s+(?:Tháng|THÁNG)\s+\d{1,2}\s+(?:Năm|NĂM)\s+\d{4}", txt):
            advisories.append(
                {
                    "category": "ND30_DATE",
                    "location": loc,
                    "message": "Ngày tháng địa danh theo NĐ 30 phải viết thường chữ 'ngày ... tháng ... năm ...'.",
                }
            )

    if non_tnr_runs > 0:
        advisories.append(
            {
                "category": "FONT",
                "location": "Toàn văn bản",
                "message": f"Có {non_tnr_runs} đoạn/run chữ đang dùng font khác 'Times New Roman'.",
            }
        )

    # Đếm đoạn trống ở cuối tài liệu (gây ra trang trắng thừa) & đoạn trống liên tiếp
    trailing_empty_paras = 0
    for p_body in reversed(doc.paragraphs):
        if not (p_body.text or "").strip() and not p_body._element.xpath(".//w:drawing|.//w:pict"):
            trailing_empty_paras += 1
        else:
            break
    if trailing_empty_paras > 0:
        advisories.append(
            {
                "category": "WHITESPACE",
                "location": "Cuối văn bản",
                "message": f"Có {trailing_empty_paras} dòng trống ở cuối văn bản (dễ gây trang trắng thừa khi in).",
            }
        )

    consecutive_blanks = 0
    blank_streak = 0
    for p_body in doc.paragraphs:
        if not (p_body.text or "").strip() and not p_body._element.xpath(".//w:drawing|.//w:pict"):
            blank_streak += 1
            if blank_streak >= 2:
                consecutive_blanks += 1
        else:
            blank_streak = 0
    if consecutive_blanks > 0:
        advisories.append(
            {
                "category": "WHITESPACE",
                "location": "Thân văn bản",
                "message": f"Có {consecutive_blanks} vị trí thừa từ 2 dòng trống liên tiếp trở lên.",
            }
        )

    # 3. Kiểm tra các thành phần thể thức Quốc hiệu - Tiêu ngữ - Số ký hiệu (tư vấn)
    joined_upper = re.sub(r"\s+", " ", "\n".join(all_texts).upper())
    has_quoc_hieu = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in joined_upper or "CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM" in joined_upper
    has_tieu_ngu = "ĐỘC LẬP - TỰ DO - HẠNH PHÚC" in joined_upper or "ĐỘC LẬP – TỰ DO – HẠNH PHÚC" in joined_upper
    if has_quoc_hieu and not has_tieu_ngu:
        blockers.append(
            {
                "category": "ND30_HEADER",
                "location": "Phần đầu văn bản",
                "message": "Có Quốc hiệu nhưng thiếu Tiêu ngữ 'Độc lập - Tự do - Hạnh phúc'.",
            }
        )
    if has_tieu_ngu and not has_quoc_hieu:
        blockers.append(
            {
                "category": "ND30_HEADER",
                "location": "Phần đầu văn bản",
                "message": "Có Tiêu ngữ nhưng thiếu Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'.",
            }
        )

    return {
        "ok": True,
        "file_name": p.name,
        "file_path": str(p),
        "file_sha256": file_sha256,
        "blockers": blockers,
        "advisories": advisories,
        "summary_counts": {
            "sections_need_margin_fix": non_a4_or_bad_margin_sections,
            "non_tnr_runs": non_tnr_runs + (1 if normal_font and normal_font.lower() != "times new roman" else 0),
            "legacy_encoding_paras": legacy_encoding_paras,
            "whitespace_fixable_paras": whitespace_fixable_paras,
            "trailing_empty_paras": trailing_empty_paras,
            "consecutive_blanks": consecutive_blanks,
        },
    }


def _clean_paragraph_runs_preserving_format(para) -> bool:
    """
    Chuẩn hóa NFC, chuyển TCVN3/VNI, bỏ NBSP & khoảng trắng thừa trên các run của paragraph
    mà vẫn giữ nguyên in đậm/nghiêng/cỡ chữ, bỏ qua đoạn chứa tag Jinja2.
    """
    full_txt = para.text or ""
    if not full_txt or _JINJA_TAG_RE.search(full_txt):
        return False

    changed = False
    conv, enc_used = convert_legacy_vn_to_unicode(full_txt)
    if enc_used and para.runs:
        # Ghi chuỗi Unicode đã chuyển về run đầu, giữ nguyên style của run đầu
        para.runs[0].text = _nfc(conv)
        for r in para.runs[1:]:
            r.text = ""
        changed = True

    for r in para.runs:
        t = r.text
        if not t:
            continue
        new_t = _nfc(t).replace("\u00a0", " ")
        new_t = re.sub(r"[ \t]{2,}", " ", new_t)
        new_t = re.sub(r"[ \t]+([.,;:!?])", r"\1", new_t)
        if "—" in new_t:
            new_t = new_t.replace("—", " - ")
            new_t = re.sub(r"[ \t]{2,}", " ", new_t)
        if new_t != t:
            r.text = new_t
            changed = True

    # Sửa chữ viết hoa 'Ngày ... Tháng ... Năm ...' trong địa danh về viết thường theo NĐ 30
    cur_full = para.text or ""
    m_date = re.search(r"(,\s*)(Ngày|NGÀY)(\s+\d{1,2}\s+)(Tháng|THÁNG)(\s+\d{1,2}\s+)(Năm|NĂM)(\s+\d{4})", cur_full)
    if m_date and len(para.runs) == 1:
        para.runs[0].text = re.sub(
            r"(,\s*)(?:Ngày|NGÀY)(\s+\d{1,2}\s+)(?:Tháng|THÁNG)(\s+\d{1,2}\s+)(?:Năm|NĂM)(\s+\d{4})",
            r"\1ngày\2tháng\3năm\4",
            cur_full,
        )
        changed = True

    return changed


def apply_docx_nd30(
    cfg: AppConfig,
    docx_path: str | Path,
    fix_margins_a4: bool = True,
    fix_font_tnr: bool = True,
    clean_whitespace: bool = True,
    expected_sha256: str = "",
) -> Dict[str, Any]:
    """
    Chuẩn hóa file .docx theo NĐ 30/2020/NĐ-CP (100% offline):
    - Kiểm tra expected_sha256 & quyền ghi file.
    - Chụp bản sao lưu Checkpoint trước khi ghi đè để hoàn tác 1 click.
    """
    p = _resolve_docx_path(docx_path)
    if expected_sha256 and _sha256_file(p) != expected_sha256:
        raise ValueError(
            f"Tệp '{p.name}' đã bị thay đổi trên đĩa sau khi quét xem trước. Vui lòng quét lại!"
        )
    _check_writable(p, p.name)

    with tempfile.TemporaryDirectory(prefix="kisordoc_nd30_") as tmp_dir:
        staged = Path(tmp_dir) / p.name
        shutil.copy2(p, staged)
        doc = docx.Document(str(staged))

        fixed_sections = 0
        fixed_fonts = 0
        fixed_paras = 0
        removed_empty_paras = 0

        if fix_margins_a4:
            for sec in doc.sections:
                pw = round(sec.page_width.mm, 1) if sec.page_width else 0.0
                ph = round(sec.page_height.mm, 1) if sec.page_height else 0.0
                if pw > ph and pw > 0:
                    # Giữ trang ngang A4 (297 x 210)
                    sec.page_width = Mm(297)
                    sec.page_height = Mm(210)
                else:
                    sec.page_width = Mm(210)
                    sec.page_height = Mm(297)
                sec.top_margin = Mm(20)
                sec.bottom_margin = Mm(20)
                sec.left_margin = Mm(30)
                sec.right_margin = Mm(15)
                fixed_sections += 1

        if fix_font_tnr:
            try:
                normal_style = doc.styles["Normal"]
                if normal_style.font.name != "Times New Roman":
                    normal_style.font.name = "Times New Roman"
                    fixed_fonts += 1
            except Exception:
                pass
            for _, para in _iter_all_docx_paragraphs(doc):
                for r in para.runs:
                    if r.text and r.font.name and r.font.name.lower() != "times new roman":
                        r.font.name = "Times New Roman"
                        fixed_fonts += 1

        if clean_whitespace:
            for _, para in _iter_all_docx_paragraphs(doc):
                if _clean_paragraph_runs_preserving_format(para):
                    fixed_paras += 1

            # Xóa các đoạn trống dư ở cuối văn bản (giữ tối thiểu 1 đoạn nội dung)
            while len(doc.paragraphs) > 1:
                last_p = doc.paragraphs[-1]
                if not (last_p.text or "").strip() and not last_p._element.xpath(".//w:drawing|.//w:pict"):
                    last_p._element.getparent().remove(last_p._element)
                    removed_empty_paras += 1
                else:
                    break

            # Gộp từ 2 đoạn trống liên tiếp xuống tối đa 1 đoạn trống (chỉ trên body để không phá bảng)
            streak = 0
            to_remove = []
            for b_p in doc.paragraphs:
                is_empty = not (b_p.text or "").strip() and not b_p._element.xpath(".//w:drawing|.//w:pict")
                if is_empty:
                    streak += 1
                    if streak >= 2:
                        to_remove.append(b_p._element)
                else:
                    streak = 0
            for el in to_remove:
                el.getparent().remove(el)
                removed_empty_paras += 1

        doc.save(str(staged))

        cp_meta = create_checkpoint(
            paths=[p],
            label=f"Chuẩn hóa NĐ 30: {p.name}",
            backup_dir=cfg.checkpoint_path,
        )
        cp_id = cp_meta["checkpoint_id"]
        tmp_target = p.parent / f".{p.name}.kisortmp_{uuid.uuid4().hex[:6]}"
        try:
            shutil.copy2(staged, tmp_target)
            os.replace(tmp_target, p)
        except PermissionError as exc:
            if tmp_target.exists():
                tmp_target.unlink(missing_ok=True)
            delete_checkpoint(cp_id, cfg.checkpoint_path)
            raise PermissionError(
                f"Không thể lưu '{p.name}' vì file đang được mở trong Microsoft Word!"
            ) from exc
        except Exception:
            if tmp_target.exists():
                tmp_target.unlink(missing_ok=True)
            delete_checkpoint(cp_id, cfg.checkpoint_path)
            raise

        record_post_write(cp_id, cfg.checkpoint_path)

    return {
        "ok": True,
        "file_name": p.name,
        "file_path": str(p),
        "checkpoint_id": cp_id,
        "new_sha256": _sha256_file(p),
        "fixed_sections": fixed_sections,
        "fixed_fonts": fixed_fonts,
        "fixed_paragraphs": fixed_paras,
        "removed_empty_paragraphs": removed_empty_paras,
    }


# ──────────────────────────────────────────────────────────────────────────────
# Soát chính tả 2 lớp cho .docx
# ──────────────────────────────────────────────────────────────────────────────

def spellcheck_docx(
    cfg: AppConfig,
    docx_path: str | Path,
    include_ai: bool = False,
    provider: str = "gemini",
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    max_file_mb: int = 15,
) -> Dict[str, Any]:
    """
    Soát chính tả tiếng Việt 2 lớp trên tệp .docx:
    - Lớp 1 (Offline, miễn phí): Từ điển lỗi hay gặp + Kiểm tra cấu trúc âm tiết tiếng Việt + Lặp từ + Từ điển tự học.
    - Lớp 2 (AI tùy chọn): Kiểm tra diễn đạt lủng củng, lặp ý hoặc sai ngữ cảnh hành chính sau khi trộn biến.
    """
    p = _resolve_docx_path(docx_path)
    doc = docx.Document(str(p))
    dic = SpellDictionary(default_learned_spell_path(cfg))

    issues: List[Dict[str, Any]] = []
    para_lines: List[str] = []
    checked_paras = 0

    for loc, para in _iter_all_docx_paragraphs(doc):
        txt = (para.text or "").strip()
        if not txt:
            continue
        checked_paras += 1
        para_lines.append(f"[{loc}] {txt}")
        for iss in check_vietnamese_text(txt, location=loc, dictionary=dic):
            issues.append(iss.to_dict())

    usage_dict: Optional[Dict[str, Any]] = None
    ai_summary = ""

    if include_ai and para_lines:
        validate_ai_file_limits(p, max_file_mb=max_file_mb)
        system_prompt = (
            "Bạn là biên tập viên văn bản hành chính & đấu thầu Việt Nam. "
            "Hãy rà soát văn bản để tìm lỗi diễn đạt lủng củng, sai ngữ cảnh hành chính, "
            "sai chính tả theo ngữ nghĩa (VD: 'sáp nhập' vs 'sát nhập', 'dành cho' vs 'giành cho') "
            "hoặc cụm từ bị ghép biến lỗi sau khi trộn mẫu Word. "
            "Trả về DUY NHẤT một đối tượng JSON hợp lệ."
        )
        doc_snippet = "\n".join(para_lines[:180])[:35000]
        user_prompt = f"""Kiểm tra ngữ nghĩa và văn phong hành chính cho tệp '{p.name}':

NỘI DUNG VĂN BẢN:
{doc_snippet}

ĐỊNH DẠNG JSON TRẢ VỀ:
{{
  "summary": "Nhận xét tổng quan 1 câu về chất lượng chính tả & văn phong của văn bản",
  "issues": [
    {{
      "token": "cụm từ hoặc câu có vấn đề",
      "suggestion": "gợi ý sửa lại cho chuẩn",
      "reason": "lý do ngắn gọn",
      "location": "vị trí trong [Đoạn X] hoặc [Bảng X]"
    }}
  ]
}}"""

        ai_res = call_ai(
            provider=provider,
            api_key=api_key,
            base_url=base_url,
            model=model,
            prompt=user_prompt,
            system_prompt=system_prompt,
            json_mode=True,
            max_tokens=2048,
            temperature=0.0,
            timeout_sec=60.0,
        )
        usage_dict = ai_res.to_dict()
        parsed = _extract_json_object(ai_res.text)
        ai_summary = str(parsed.get("summary") or "").strip()
        for raw_it in parsed.get("issues") or []:
            if not isinstance(raw_it, dict):
                continue
            tok = str(raw_it.get("token") or "").strip()
            if not tok:
                continue
            issues.append(
                {
                    "kind": "ai_style",
                    "token": tok,
                    "suggestion": str(raw_it.get("suggestion") or "").strip(),
                    "reason": str(raw_it.get("reason") or "Gợi ý sửa diễn đạt/ngữ cảnh").strip(),
                    "location": str(raw_it.get("location") or "Toàn văn bản").strip(),
                    "context": tok,
                    "source": "ai",
                }
            )

    if not ai_summary:
        ai_summary = (
            "Không phát hiện lỗi chính tả hay lặp từ nào."
            if not issues
            else f"Phát hiện {len(issues)} mục cần kiểm tra lại."
        )

    return {
        "ok": True,
        "file_name": p.name,
        "file_path": str(p),
        "checked_paragraphs": checked_paras,
        "issues_count": len(issues),
        "summary": ai_summary,
        "issues": issues,
        "usage": usage_dict,
    }


def add_spell_exception(cfg: AppConfig, term: str) -> Dict[str, Any]:
    clean = _nfc(term or "").strip()
    if not clean:
        raise ValueError("Từ ngoại lệ không được để trống.")
    store = LearnedSpellStore(default_learned_spell_path(cfg))
    store.learn_exception(clean)
    return {
        "ok": True,
        "term": clean.lower(),
        "total_learned_exceptions": len(store.exceptions),
    }
