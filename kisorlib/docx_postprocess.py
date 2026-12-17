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
from .ai_template import ensure_valid_docx_file
from .checkpoint import (
    _check_writable,
    _sha256_file,
    create_checkpoint,
    delete_checkpoint,
    record_post_write,
)
from .config import AppConfig
from .excel_cleaner import _TCVN3_TRANS, _VNI_MAP, _VNI_TOKEN_RE, convert_legacy_vn_to_unicode
from .text_migrator import NAMESPACES, W, _is_inside_mc_fallback, _set_t_node_text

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
    # Cụm phụ âm đầu địa danh Tây Nguyên / dân tộc thiểu số phổ biến trong văn bản hành chính Việt Nam
    "bl", "br", "đr", "gr", "kl", "kr", "pl", "pr",
}

# Tập vần chuẩn tiếng Việt + vần địa danh hành chính Việt Nam (Đắk Lắk, Pác Nặm, Krông Búk, Chư Păh...)
_VALID_RHYMES = {
    # Nguyên âm đơn & vần đóng
    "a", "ac", "ach", "ai", "ak", "am", "an", "ang", "anh", "ao", "ap", "at", "au", "ay",
    "ăc", "ăh", "ăk", "ăm", "ăn", "ăng", "ăp", "ăt",
    "âc", "âm", "ân", "âng", "âp", "ât", "âu", "ây",
    "e", "ec", "em", "en", "eng", "eo", "ep", "et",
    "ê", "êch", "êh", "êm", "ên", "ênh", "êp", "êt", "êu",
    "i", "ia", "ich", "iêc", "iêm", "iên", "iêng", "iêp", "iêt", "iêu", "ik", "im", "in", "inh", "ip", "it", "iu",
    "o", "oa", "oac", "oach", "oai", "oam", "oan", "oang", "oanh", "oao", "oap", "oat", "oay",
    "oăc", "oăm", "oăn", "oăng", "oăt",
    "oc", "oe", "oen", "oeo", "oet", "oi", "ok", "om", "on", "ong", "ooc", "oong", "op", "ot",
    "ô", "ôc", "ôi", "ôk", "ôm", "ôn", "ông", "ôp", "ôt",
    "ơ", "ơi", "ơm", "ơn", "ơp", "ơt",
    "u", "ua", "uân", "uâng", "uât", "uây", "uc", "uê", "uêch", "uên", "uênh", "uêt", "uêu",
    "ui", "uk", "um", "un", "ung", "uôc", "uôi", "uôm", "uôn", "uông", "uôt",
    "uơ", "up", "ut", "uy", "uya", "uych", "uyên", "uyêt", "uyn", "uynh", "uyp", "uyt", "uyu",
    "ư", "ưa", "ưc", "ưh", "ưi", "ưm", "ưn", "ưng", "ươc", "ươi", "ươm", "ươn", "ương", "ươp", "ươt", "ươu", "ưt", "ưu",
    "y", "yêm", "yên", "yêng", "yêt", "yêu",
}
_STOP_CODAS = ("c", "ch", "k", "p", "t")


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
        # Ánh xạ thuật ngữ dính liền thiếu dấu cách (VD: 'góithầu' -> 'gói thầu', 'nghiệmthu' -> 'nghiệm thu')
        self.joined_office_terms: Dict[str, str] = {
            t.replace(" ", ""): t for t in self.office_terms if " " in t
        }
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
        return self.builtin_exceptions | self.office_terms | self.learned.exceptions

    def all_typos(self) -> Dict[str, Tuple[str, str]]:
        merged = {k: (v, "builtin") for k, v in self.builtin_typos.items()}
        for k, v in self.joined_office_terms.items():
            merged.setdefault(k, (v, "office_terms"))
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


# Điều kiện loại trừ theo ngữ cảnh để các cụm từ đúng ngữ pháp không bị báo oan là lỗi chính tả
_CONTEXTUAL_TYPO_GUARDS: Dict[str, Tuple[Optional[re.Pattern[str]], Optional[re.Pattern[str]]]] = {
    # "chú ý kiến nghị", "chú ý kiến thức", "chú ý kiến trúc" là đúng; chỉ gợi ý khi không đi trước nghị/thức/trúc
    "chú ý kiến": (None, re.compile(r"^\s+(?:nghị|thức|trúc)\b", re.IGNORECASE | re.UNICODE)),
    # "tín hiệu qua vệ tinh", "ký hiệu qua mạng" là đúng
    "hiệu qua": (
        re.compile(r"\b(?:tín|ký|kí|số|nhãn|thương|danh|báo|cờ|ánh)\s+$", re.IGNORECASE | re.UNICODE),
        re.compile(r"^\s+(?:đường|mạng|cổng|kênh|vệ|hệ|trạm|cầu|sông|cửa|bộ)\b", re.IGNORECASE | re.UNICODE),
    ),
    # "chỉ dao động", "chỉ dao mổ", "chỉ dao phẫu thuật" là đúng
    "chỉ dao": (None, re.compile(r"^\s+(?:động|mổ|phẫu|cắt)\b", re.IGNORECASE | re.UNICODE)),
    # "thực tê liệt"
    "thực tê": (None, re.compile(r"^\s+(?:liệt|bì)\b", re.IGNORECASE | re.UNICODE)),
}


def _is_contextually_valid_phrase(norm_text: str, start: int, end: int, wrong_key: str) -> bool:
    guard = _CONTEXTUAL_TYPO_GUARDS.get(wrong_key)
    if not guard:
        return False
    prev_pat, next_pat = guard
    if prev_pat is not None and prev_pat.search(norm_text[max(0, start - 24) : start]):
        return True
    if next_pat is not None and next_pat.search(norm_text[end : min(len(norm_text), end + 24)]):
        return True
    return False


def _masked_spans(text: str, exceptions: Set[str]) -> List[Tuple[int, int]]:
    spans: List[Tuple[int, int]] = []
    for rx in (_JINJA_TAG_RE, _URL_EMAIL_RE, _DOC_CODE_RE):
        for m in rx.finditer(text):
            spans.append((m.start(), m.end()))
    # Che cả cụm ngoại lệ chứa dấu câu (/, -, ., ') LẪN cụm ngoại lệ nhiều từ có khoảng trắng ("ban qlda", "krông ana", từ tự học...)
    phrase_excs = sorted(
        (exc for exc in exceptions if any(ch in exc for ch in ("/", "-", ".", "'", " "))),
        key=len,
        reverse=True,
    )
    for exc in phrase_excs:
        pat = re.compile(rf"(?<!\w){re.escape(exc)}(?!\w)", re.IGNORECASE | re.UNICODE)
        for m in pat.finditer(text):
            spans.append((m.start(), m.end()))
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
        if wrong in exceptions:
            continue
        pat = re.compile(rf"(?<!\w){re.escape(wrong)}(?!\w)", re.IGNORECASE | re.UNICODE)
        for m in pat.finditer(norm):
            if _in_spans(m.start(), m.end(), skip_spans) or _in_spans(m.start(), m.end(), occupied):
                continue
            if _is_contextually_valid_phrase(norm, m.start(), m.end(), wrong):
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
    return ensure_valid_docx_file(docx_path)


def _iter_table_paragraphs(tbl, label_prefix: str, seen_tcs: Set[Any], seen_ps: Set[Any]):
    """Duyệt đệ quy các bảng (bao gồm bảng lồng trong ô) và khử trùng ô gộp theo phần tử XML `cell._tc`."""
    for r_idx, row in enumerate(tbl.rows, start=1):
        for c_idx, cell in enumerate(row.cells, start=1):
            tc_el = cell._tc
            if tc_el in seen_tcs:
                continue
            seen_tcs.add(tc_el)
            cell_label = f"{label_prefix} (H{r_idx}C{c_idx})"
            for p in cell.paragraphs:
                p_el = p._p
                if p_el in seen_ps or _is_inside_mc_fallback(p_el):
                    continue
                seen_ps.add(p_el)
                yield cell_label, p
            for sub_idx, sub_tbl in enumerate(cell.tables, start=1):
                yield from _iter_table_paragraphs(
                    sub_tbl, f"{cell_label}/BảngCon{sub_idx}", seen_tcs, seen_ps
                )


def _iter_all_docx_paragraphs(doc: docx.Document):
    """Duyệt toàn bộ đoạn văn ở Header, Body, Bảng (kể cả bảng lồng, khử trùng ô gộp) và Footer."""
    # Lưu trực tiếp đối tượng lxml Element (không dùng id(p._p) vì proxy tạm thời bị GC tái sử dụng địa chỉ nhớ!)
    seen_tcs: Set[Any] = set()
    seen_ps: Set[Any] = set()

    # 1. Headers của các section (khử trùng khi liên kết section trước)
    for s_idx, sec in enumerate(doc.sections, start=1):
        header_variants = [("Header", sec.header)]
        if getattr(sec, "different_first_page_header_footer", False):
            header_variants.append(("HeaderTrangĐầu", sec.first_page_header))
        for h_name, hdr in header_variants:
            if hdr is None or (s_idx > 1 and getattr(hdr, "is_linked_to_previous", True)):
                continue
            for p_idx, p in enumerate(hdr.paragraphs, start=1):
                p_el = p._p
                if p_el in seen_ps or _is_inside_mc_fallback(p_el):
                    continue
                seen_ps.add(p_el)
                yield f"{h_name} S{s_idx}#Đ{p_idx}", p
            for t_idx, tbl in enumerate(hdr.tables, start=1):
                yield from _iter_table_paragraphs(tbl, f"{h_name} S{s_idx}/Bảng {t_idx}", seen_tcs, seen_ps)

    # 2. Thân văn bản (Body) & Bảng biểu
    for idx, p in enumerate(doc.paragraphs, start=1):
        p_el = p._p
        if p_el in seen_ps or _is_inside_mc_fallback(p_el):
            continue
        seen_ps.add(p_el)
        yield f"Đoạn {idx}", p

    for t_idx, tbl in enumerate(doc.tables, start=1):
        yield from _iter_table_paragraphs(tbl, f"Bảng {t_idx}", seen_tcs, seen_ps)

    # 3. Footers của các section
    for s_idx, sec in enumerate(doc.sections, start=1):
        footer_variants = [("Footer", sec.footer)]
        if getattr(sec, "different_first_page_header_footer", False):
            footer_variants.append(("FooterTrangĐầu", sec.first_page_footer))
        for f_name, ftr in footer_variants:
            if ftr is None or (s_idx > 1 and getattr(ftr, "is_linked_to_previous", True)):
                continue
            for p_idx, p in enumerate(ftr.paragraphs, start=1):
                p_el = p._p
                if p_el in seen_ps or _is_inside_mc_fallback(p_el):
                    continue
                seen_ps.add(p_el)
                yield f"{f_name} S{s_idx}#Đ{p_idx}", p
            for t_idx, tbl in enumerate(ftr.tables, start=1):
                yield from _iter_table_paragraphs(tbl, f"{f_name} S{s_idx}/Bảng {t_idx}", seen_tcs, seen_ps)


def _is_removable_blank_paragraph(para) -> bool:
    """
    Chỉ coi là đoạn trống có thể xóa nếu:
    - Không có chữ hiển thị
    - Không chứa hình ảnh/shape (w:drawing, w:pict, mc:AlternateContent)
    - Không chứa ngắt section (w:sectPr — cấu hình khổ ngang/lề của section trước!)
    - Không chứa ngắt trang / ngắt cột (w:br[@w:type='page' or @w:type='column'], w:pageBreakBefore)
    - Không chứa trường động (w:fldChar, w:fldSimple) hoặc bookmark (w:bookmarkStart)
    """
    if (para.text or "").strip():
        return False
    el = para._element
    protected_xpath = (
        ".//w:drawing|.//w:pict|.//w:sectPr|.//w:fldChar|.//w:fldSimple|"
        ".//w:bookmarkStart|.//w:pageBreakBefore|"
        ".//w:br[@w:type='page' or @w:type='column']"
    )
    if el.xpath(protected_xpath):
        return False
    if any(isinstance(sub.tag, str) and sub.tag.endswith("}AlternateContent") for sub in el.iter()):
        return False
    return True


def _effective_run_font_name(run, para, default_normal_font: Optional[str]) -> Optional[str]:
    if run.font and run.font.name:
        return run.font.name
    try:
        if run.style and run.style.font and run.style.font.name:
            return run.style.font.name
    except Exception:
        pass
    st = getattr(para, "style", None)
    visited = 0
    while st is not None and visited < 6:
        visited += 1
        try:
            if st.font and st.font.name:
                return st.font.name
            st = st.base_style
        except Exception:
            break
    return default_normal_font


def _effective_run_font_pt(run, para, default_normal_pt: Optional[float]) -> Optional[float]:
    try:
        if run.font and run.font.size:
            return round(run.font.size.pt, 1)
    except Exception:
        pass
    try:
        if run.style and run.style.font and run.style.font.size:
            return round(run.style.font.size.pt, 1)
    except Exception:
        pass
    st = getattr(para, "style", None)
    visited = 0
    while st is not None and visited < 6:
        visited += 1
        try:
            if st.font and st.font.size:
                return round(st.font.size.pt, 1)
            st = st.base_style
        except Exception:
            break
    return default_normal_pt


def _is_section_margins_nd30_ok(pw: float, ph: float, top: float, bot: float, left: float, right: float) -> Tuple[bool, bool]:
    """Trả về (khổ_giấy_A4_đúng, lề_NĐ30_đúng) hỗ trợ cả trang dọc A4 và phụ lục trang ngang A4."""
    is_portrait_a4 = abs(pw - 210.0) <= 2.5 and abs(ph - 297.0) <= 2.5
    is_landscape_a4 = abs(pw - 297.0) <= 2.5 and abs(ph - 210.0) <= 2.5
    size_ok = is_portrait_a4 or is_landscape_a4
    portrait_margins_ok = (
        20.0 <= top <= 25.5 and 20.0 <= bot <= 25.5 and 30.0 <= left <= 35.5 and 15.0 <= right <= 20.5
    )
    # Với trang ngang A4 (xoay 90 độ đóng gáy mép trên): cho phép lề xoay (Trên 30-35, Dưới 15-20, Trái/Phải 20-25) hoặc lề chuẩn
    landscape_margins_ok = is_landscape_a4 and (
        30.0 <= top <= 35.5 and 15.0 <= bot <= 20.5 and 20.0 <= left <= 25.5 and 20.0 <= right <= 25.5
    )
    return size_ok, (portrait_margins_ok or landscape_margins_ok)


# Bảo vệ khoảng trắng chừa chỗ điền tay trước dấu '/' ("Số:      /QĐ-BVSN", "   /   /2026")
# và trước từ "tháng"/"năm"/"giờ"/"phút" trong mẫu ngày tháng để trống ("ngày     tháng     năm 2026").
# Lưu ý `(?! )` đứng đầu lookahead để cấm regex backtrack cắt bớt chuỗi dấu cách!
_REDUNDANT_SPACES_RE = re.compile(
    r"(?<=\S)[ ]{2,}(?! )(?!/(?!\s)|(?:tháng|năm|giờ|phút|THÁNG|NĂM)\b)",
    re.UNICODE,
)


def _collapse_inline_spaces_safe(text: str, replace_em_dash: bool = False) -> str:
    """
    Gộp khoảng trắng gõ đúp giữa các từ nhưng GIỮ NGUYÊN:
    - Ký tự Tab (\t) căn cột
    - Khoảng đệm đầu dòng (căn lề khối chữ ký / nơi nhận)
    - Khoảng trắng chừa điền tay trước '/' hoặc trước 'tháng'/'năm' ('Số:      /QĐ-...', 'ngày     tháng     năm 2026')
    """
    new_t = _nfc(text).replace("\u00a0", " ")
    new_t = _REDUNDANT_SPACES_RE.sub(" ", new_t)
    new_t = re.sub(r"[ ]+([.,;:!?])", r"\1", new_t)
    if replace_em_dash and "—" in new_t:
        new_t = new_t.replace("—", " - ")
        new_t = _REDUNDANT_SPACES_RE.sub(" ", new_t)
    return new_t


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

    # 1. Kiểm tra khổ giấy A4 & lề NĐ 30 (20-25mm trên/dưới, 30-35mm trái, 15-20mm phải; hỗ trợ cả trang ngang A4)
    non_a4_or_bad_margin_sections = 0
    for s_idx, sec in enumerate(doc.sections, start=1):
        pw = round(sec.page_width.mm, 1) if sec.page_width else 0.0
        ph = round(sec.page_height.mm, 1) if sec.page_height else 0.0
        top = round(sec.top_margin.mm, 1) if sec.top_margin else 0.0
        bot = round(sec.bottom_margin.mm, 1) if sec.bottom_margin else 0.0
        left = round(sec.left_margin.mm, 1) if sec.left_margin else 0.0
        right = round(sec.right_margin.mm, 1) if sec.right_margin else 0.0
        loc = f"Trang/Section {s_idx}"

        size_ok, margin_ok = _is_section_margins_nd30_ok(pw, ph, top, bot, left, right)
        if not size_ok:
            blockers.append(
                {
                    "category": "LAYOUT",
                    "location": loc,
                    "message": f"Khổ giấy chưa chuẩn A4 ({pw}x{ph}mm, chuẩn A4: 210x297mm).",
                }
            )
        if not margin_ok:
            blockers.append(
                {
                    "category": "LAYOUT",
                    "location": loc,
                    "message": (
                        f"Lề trang ({top}/{bot}/{left}/{right} mm) chưa khớp chuẩn NĐ 30 "
                        "(Trang dọc: Trên/Dưới 20–25mm, Trái 30–35mm, Phải 15–20mm)."
                    ),
                }
            )
        if not (size_ok and margin_ok):
            non_a4_or_bad_margin_sections += 1

    # 2. Kiểm tra font Times New Roman (kể cả kế thừa từ Style), cỡ chữ 13–14pt & nội dung hành chính NĐ 30
    non_tnr_runs = 0
    small_body_size_runs = 0
    legacy_encoding_paras = 0
    whitespace_fixable_paras = 0
    all_texts: List[str] = []

    normal_font = None
    normal_pt: Optional[float] = None
    try:
        normal_font = doc.styles["Normal"].font.name
        if doc.styles["Normal"].font.size:
            normal_pt = round(doc.styles["Normal"].font.size.pt, 1)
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

        is_body_para = loc.startswith("Đoạn ")
        for r in para.runs:
            if not (r.text and r.text.strip()):
                continue
            eff_font = _effective_run_font_name(r, para, normal_font)
            if eff_font and eff_font.lower() != "times new roman":
                non_tnr_runs += 1
            if is_body_para:
                eff_pt = _effective_run_font_pt(r, para, normal_pt)
                if eff_pt is not None and eff_pt < 12.5 and not txt.strip().lower().startswith(("nơi nhận", "- như trên", "lưu:")):
                    small_body_size_runs += 1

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

        if _collapse_inline_spaces_safe(txt, replace_em_dash=False) != _nfc(txt):
            whitespace_fixable_paras += 1

        if re.search(r"[ ]+[.,;:!?]", txt):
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
                "message": f"Có {non_tnr_runs} đoạn/run chữ đang dùng font khác 'Times New Roman' (kể cả qua Style).",
            }
        )
    if small_body_size_runs > 0:
        advisories.append(
            {
                "category": "FONT_SIZE",
                "location": "Thân văn bản",
                "message": (
                    f"Có {small_body_size_runs} đoạn/run ở thân văn bản cỡ chữ nhỏ hơn 13pt "
                    "(NĐ 30 quy định văn bản hành chính dùng cỡ chữ 13–14pt)."
                ),
            }
        )

    # Đếm đoạn trống ở cuối tài liệu (chỉ các đoạn thực sự rỗng, không chứa ngắt trang/section/field/bookmark)
    trailing_empty_paras = 0
    for p_body in reversed(doc.paragraphs):
        if _is_removable_blank_paragraph(p_body):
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
        if _is_removable_blank_paragraph(p_body):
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

    # 3. Kiểm tra các thành phần thể thức Quốc hiệu - Tiêu ngữ (kết hợp cả Header/Bảng/Body)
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
    if has_quoc_hieu and has_tieu_ngu and "SỐ:" not in joined_upper and "SỐ :" not in joined_upper:
        advisories.append(
            {
                "category": "ND30_SYMBOL",
                "location": "Phần đầu văn bản",
                "message": "Chưa thấy mục 'Số: ...' / ký hiệu văn bản hành chính (bỏ qua nếu là phụ lục/biểu mẫu).",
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


def _clean_paragraph_runs_preserving_format(para, replace_em_dash: bool = False) -> bool:
    """
    Chuẩn hóa NFC, chuyển TCVN3/VNI, bỏ NBSP & khoảng trắng thừa trực tiếp trên từng thẻ <w:t> của từng run:
    - KHÔNG gộp các run về run[0] và KHÔNG gán `run.text = ...` (bảo toàn 100% in đậm/nghiêng/cỡ chữ từng run,
      hình ảnh neo w:drawing, ký tự w:tab và ngắt dòng w:br bên trong run!).
    - Giữ nguyên khoảng trắng chừa điền tay ('Số:      /QĐ-...', 'ngày     tháng     năm 2026').
    """
    full_txt = para.text or ""
    if not full_txt or _JINJA_TAG_RE.search(full_txt):
        return False

    t_nodes = para._element.xpath(".//w:t")
    if not t_nodes:
        return False

    changed = False
    # 1. Chuyển mã TCVN3/VNI trên TỪNG thẻ <w:t> trước (xử lý được cả đoạn có run đầu Unicode 'Đơn vị:' + run sau dán chữ TCVN3/VNI!)
    for t_el in t_nodes:
        old_s = t_el.text or ""
        if not old_s:
            continue
        conv_s, run_enc = convert_legacy_vn_to_unicode(old_s)
        if run_enc and _nfc(conv_s) != old_s:
            _set_t_node_text(t_el, _nfc(conv_s))
            changed = True

    # 2. Dự phòng khi chuỗi 2 ký tự VNI bị Word cắt qua biên 2 thẻ <w:t> liên tiếp
    rejoined_txt = "".join((t_el.text or "") for t_el in t_nodes)
    _, para_enc = convert_legacy_vn_to_unicode(rejoined_txt)
    if para_enc == "TCVN3":
        for t_el in t_nodes:
            old_s = t_el.text or ""
            if not old_s:
                continue
            new_s = _nfc(old_s.translate(_TCVN3_TRANS))
            if new_s != old_s:
                _set_t_node_text(t_el, new_s)
                changed = True
    elif para_enc == "VNI":
        for idx in range(len(t_nodes) - 1):
            left_s = t_nodes[idx].text or ""
            right_s = t_nodes[idx + 1].text or ""
            if left_s and right_s:
                pair = left_s[-1] + right_s[0]
                if pair in _VNI_MAP:
                    _set_t_node_text(t_nodes[idx], left_s[:-1] + _VNI_MAP[pair])
                    _set_t_node_text(t_nodes[idx + 1], right_s[1:])
                    changed = True
        for t_el in t_nodes:
            old_s = t_el.text or ""
            if not old_s:
                continue
            new_s = _nfc(_VNI_TOKEN_RE.sub(lambda m: _VNI_MAP[m.group(0)], old_s))
            if new_s != old_s:
                _set_t_node_text(t_el, new_s)
                changed = True

    # Làm sạch khoảng trắng an toàn trên từng <w:t>
    for t_el in t_nodes:
        old_s = t_el.text
        if not old_s:
            continue
        new_s = _collapse_inline_spaces_safe(old_s, replace_em_dash=replace_em_dash)
        if new_s != old_s:
            _set_t_node_text(t_el, new_s)
            changed = True

    # Xóa khoảng trắng dư ở cuối <w:t> trước khi <w:t> kế tiếp bắt đầu ngay bằng dấu câu (.,;:!?)
    for idx in range(len(t_nodes) - 1):
        left_s = t_nodes[idx].text or ""
        right_s = t_nodes[idx + 1].text or ""
        if left_s.endswith(" ") and right_s[:1] in ".,;:!?":
            trimmed = left_s.rstrip(" ")
            _set_t_node_text(t_nodes[idx], trimmed)
            changed = True

    # Sửa chữ viết hoa 'Ngày ... Tháng ... Năm ...' trong địa danh về viết thường theo NĐ 30 (hỗ trợ cả đoạn nhiều run)
    cur_full = "".join((t_el.text or "") for t_el in t_nodes)
    m_date = re.search(
        r",\s*(?:Ngày|NGÀY)\s+\d{1,2}\s+(?:Tháng|THÁNG)\s+\d{1,2}\s+(?:Năm|NĂM)\s+\d{4}",
        cur_full,
    )
    if m_date:
        for t_el in t_nodes:
            old_s = t_el.text or ""
            if not old_s:
                continue
            new_s = re.sub(r"\b(?:Ngày|NGÀY)\b(?=\s+\d{1,2})", "ngày", old_s)
            new_s = re.sub(r"\b(?:Tháng|THÁNG)\b(?=\s+\d{1,2})", "tháng", new_s)
            new_s = re.sub(r"\b(?:Năm|NĂM)\b(?=\s+\d{4})", "năm", new_s)
            if new_s != old_s:
                _set_t_node_text(t_el, new_s)
                changed = True

    return changed


def apply_docx_nd30(
    cfg: AppConfig,
    docx_path: str | Path,
    fix_margins_a4: bool = True,
    fix_font_tnr: bool = True,
    clean_whitespace: bool = True,
    expected_sha256: str = "",
    replace_em_dash: bool = False,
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
                top = round(sec.top_margin.mm, 1) if sec.top_margin else 0.0
                bot = round(sec.bottom_margin.mm, 1) if sec.bottom_margin else 0.0
                left = round(sec.left_margin.mm, 1) if sec.left_margin else 0.0
                right = round(sec.right_margin.mm, 1) if sec.right_margin else 0.0
                size_ok, margin_ok = _is_section_margins_nd30_ok(pw, ph, top, bot, left, right)
                if size_ok and margin_ok:
                    continue  # Section đã đạt chuẩn A4 & lề NĐ 30 -> không ép sửa, không đếm khống

                if pw > ph and pw > 0:
                    # Trang ngang A4 (297 x 210): đóng gáy mép trên 30mm, dưới 15mm, trái/phải 20mm để bảng rộng không tràn trang
                    sec.page_width = Mm(297)
                    sec.page_height = Mm(210)
                    sec.top_margin = Mm(30)
                    sec.bottom_margin = Mm(15)
                    sec.left_margin = Mm(20)
                    sec.right_margin = Mm(20)
                else:
                    sec.page_width = Mm(210)
                    sec.page_height = Mm(297)
                    sec.top_margin = Mm(20)
                    sec.bottom_margin = Mm(20)
                    sec.left_margin = Mm(30)
                    sec.right_margin = Mm(15)
                fixed_sections += 1

        if fix_font_tnr:
            normal_font = None
            try:
                normal_style = doc.styles["Normal"]
                normal_font = normal_style.font.name
                if normal_font != "Times New Roman":
                    normal_style.font.name = "Times New Roman"
                    normal_font = "Times New Roman"
                    fixed_fonts += 1
            except Exception:
                pass
            for _, para in _iter_all_docx_paragraphs(doc):
                for r in para.runs:
                    if not (r.text and r.text.strip()):
                        continue
                    eff_font = _effective_run_font_name(r, para, normal_font)
                    if eff_font and eff_font.lower() != "times new roman":
                        r.font.name = "Times New Roman"
                        fixed_fonts += 1

        if clean_whitespace:
            for _, para in _iter_all_docx_paragraphs(doc):
                if _clean_paragraph_runs_preserving_format(para, replace_em_dash=replace_em_dash):
                    fixed_paras += 1

            # Xóa các đoạn trống dư ở cuối văn bản (loại trừ đoạn chứa ngắt trang/section/field/bookmark/ảnh)
            while len(doc.paragraphs) > 1:
                last_p = doc.paragraphs[-1]
                if _is_removable_blank_paragraph(last_p):
                    last_p._element.getparent().remove(last_p._element)
                    removed_empty_paras += 1
                else:
                    break

            # Gộp từ 2 đoạn trống liên tiếp xuống tối đa 1 đoạn trống (loại trừ ngắt trang/section/field/bookmark)
            streak = 0
            to_remove = []
            for b_p in doc.paragraphs:
                if _is_removable_blank_paragraph(b_p):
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

        try:
            record_post_write(cp_id, cfg.checkpoint_path)
        except Exception:
            pass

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
    warnings: List[str] = []
    truncated = False

    if include_ai and para_lines:
        validate_ai_file_limits(p, max_file_mb=max_file_mb)
        max_spell_paras = 180
        max_spell_chars = 35000
        joined_head = "\n".join(para_lines[:max_spell_paras])
        truncated = len(para_lines) > max_spell_paras or len(joined_head) > max_spell_chars
        if truncated:
            warnings.append(
                f"Văn bản dài ({len(para_lines)} đoạn); lớp AI ngữ nghĩa chỉ kiểm tra {min(len(para_lines), max_spell_paras)} đoạn đầu "
                f"(tối đa {max_spell_chars:,} ký tự). Lớp 1 (chính tả offline) vẫn quét trọn 100% văn bản."
            )
        system_prompt = (
            "Bạn là biên tập viên văn bản hành chính & đấu thầu Việt Nam. "
            "Hãy rà soát văn bản để tìm lỗi diễn đạt lủng củng, sai ngữ cảnh hành chính, "
            "sai chính tả theo ngữ nghĩa (VD: 'sáp nhập' vs 'sát nhập', 'dành cho' vs 'giành cho') "
            "hoặc cụm từ bị ghép biến lỗi sau khi trộn mẫu Word. "
            "Trả về DUY NHẤT một đối tượng JSON hợp lệ."
        )
        doc_snippet = joined_head[:max_spell_chars]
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
        "truncated": truncated,
        "warnings": warnings,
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
