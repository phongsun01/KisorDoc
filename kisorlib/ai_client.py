"""
kisorlib/ai_client.py
─────────────────────
AI Client đa nhà cung cấp theo mô hình BYOK cho KisorDoc (Đợt 2A):
- Hỗ trợ Google Gemini REST API & chuẩn OpenAI-compatible (DeepSeek, Groq, OpenAI, Ollama Local).
- Không dùng SDK nặng (chỉ dùng httpx sẵn có), không truyền API Key trên URL query string.
- Tự động che (redact) API Key khỏi mọi chuỗi thông báo lỗi.
- Đo lường token (prompt / completion / total) và ước tính chi phí USD theo bảng giá tham khảo.
- Kiểm tra giới hạn dung lượng file (MB) và số trang PDF trước khi gửi (không dùng thư viện AGPL).
"""

from __future__ import annotations

import base64
import re
import time
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from urllib.parse import urlparse

import httpx

PROVIDER_DEFAULTS: Dict[str, Dict[str, Any]] = {
    "gemini": {
        "label": "Google Gemini",
        "base_url": "https://generativelanguage.googleapis.com/v1beta",
        "default_model": "gemini-3.5-flash-lite",
        "requires_key": True,
    },
    "deepseek": {
        "label": "DeepSeek",
        "base_url": "https://api.deepseek.com/v1",
        "default_model": "deepseek-chat",
        "requires_key": True,
    },
    "groq": {
        "label": "Groq",
        "base_url": "https://api.groq.com/openai/v1",
        "default_model": "llama-3.3-70b-versatile",
        "requires_key": True,
    },
    "openai_compatible": {
        "label": "OpenAI-compatible",
        "base_url": "https://api.openai.com/v1",
        "default_model": "gpt-4o-mini",
        "requires_key": True,
    },
    "ollama": {
        "label": "Ollama (Local)",
        "base_url": "http://127.0.0.1:11434/v1",
        "default_model": "qwen2.5:7b",
        "requires_key": False,
    },
}

# Bảng giá tham khảo (USD trên 1.000.000 tokens): (input_per_1m, output_per_1m)
# Khớp theo thứ tự ưu tiên từ tên cụ thể đến prefix chung
_MODEL_PRICING_PER_1M: List[Tuple[str, Tuple[float, float]]] = [
    ("gemini-4-hydrogen", (1.25, 10.00)),
    ("gemini-4-neon", (0.30, 2.50)),
    ("gemini-3.5-flash-lite", (0.10, 0.40)),
    ("gemini-2.5-flash-lite", (0.10, 0.40)),
    ("gemini-2.5-flash", (0.30, 2.50)),
    ("gemini-2.5-pro", (1.25, 10.00)),
    ("gemini-2.0-flash-lite", (0.075, 0.30)),
    ("gemini-2.0-flash", (0.10, 0.40)),
    ("gemini-1.5-flash", (0.075, 0.30)),
    ("gemini-1.5-pro", (1.25, 5.00)),
    ("deepseek-reasoner", (0.55, 2.19)),
    ("deepseek-chat", (0.27, 1.10)),
    ("llama-3.3-70b-versatile", (0.59, 0.79)),
    ("llama-3.1-8b-instant", (0.05, 0.08)),
    ("gpt-4.1-nano", (0.10, 0.40)),
    ("gpt-4.1-mini", (0.40, 1.60)),
    ("gpt-4.1", (2.00, 8.00)),
    ("gpt-4o-mini", (0.15, 0.60)),
    ("gpt-4o", (2.50, 10.00)),
]


class AiClientError(RuntimeError):
    """Lỗi gọi AI đã được chuẩn hóa tiếng Việt và loại bỏ thông tin nhạy cảm."""

    def __init__(self, message: str, status_code: int = 502):
        super().__init__(message)
        self.status_code = status_code


@dataclass
class AiAttachment:
    mime_type: str
    data_bytes: bytes
    filename: str = ""


@dataclass
class AiResponse:
    provider: str
    model: str
    text: str
    prompt_tokens: int
    completion_tokens: int
    total_tokens: int
    estimated_cost_usd: float
    cost_known: bool
    is_cloud: bool
    latency_ms: int

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _redact_secret(text: str, secret: str) -> str:
    if not text:
        return ""
    s = (secret or "").strip()
    if len(s) >= 4:
        text = text.replace(s, "***REDACTED***")
    return text


def normalize_provider_config(
    provider: str,
    base_url: str = "",
    model: str = "",
) -> Tuple[str, str, str]:
    p = (provider or "gemini").strip().lower()
    if p not in PROVIDER_DEFAULTS:
        raise ValueError(
            f"Nhà cung cấp AI không hợp lệ: '{provider}'. Hỗ trợ: {', '.join(PROVIDER_DEFAULTS)}."
        )
    defaults = PROVIDER_DEFAULTS[p]
    resolved_url = (base_url or "").strip().rstrip("/") or str(defaults["base_url"]).rstrip("/")
    parsed = urlparse(resolved_url)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        raise ValueError(f"Base URL không hợp lệ: '{resolved_url}' (phải bắt đầu bằng http:// hoặc https://).")

    resolved_model = (model or "").strip() or str(defaults["default_model"])
    return p, resolved_url, resolved_model


def is_cloud_endpoint(provider: str, base_url: str = "") -> bool:
    p, resolved_url, _ = normalize_provider_config(provider, base_url)
    host = (urlparse(resolved_url).hostname or "").lower()
    if host in ("127.0.0.1", "localhost", "::1"):
        return False
    return True


def estimate_cost_usd(
    provider: str,
    model: str,
    prompt_tokens: int,
    completion_tokens: int,
    base_url: str = "",
) -> Tuple[float, bool]:
    """Trả về (chi_phí_ước_tính_usd, có_bảng_giá_hay_không)."""
    if not is_cloud_endpoint(provider, base_url):
        return 0.0, True

    m_low = (model or "").strip().lower()
    for prefix, (in_rate, out_rate) in _MODEL_PRICING_PER_1M:
        if m_low == prefix or m_low.startswith(prefix):
            cost = (max(0, prompt_tokens) * in_rate + max(0, completion_tokens) * out_rate) / 1_000_000.0
            return round(cost, 6), True

    return 0.0, False


def count_pdf_pages_fast(pdf_bytes: bytes) -> int:
    """
    Đếm số trang PDF không dùng thư viện AGPL (ưu tiên pypdf nếu có, fallback đếm cấu trúc /Type /Page).
    """
    try:
        import io
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(io.BytesIO(pdf_bytes))
        return len(reader.pages)
    except Exception:
        matches = re.findall(rb"/Type\s*/Page\b(?!s)", pdf_bytes)
        return max(1, len(matches)) if pdf_bytes.startswith(b"%PDF") else 0


HARD_MAX_AI_FILE_MB = 15
HARD_MAX_AI_PDF_PAGES = 20


def validate_ai_file_limits(
    file_path: Path | str,
    max_file_mb: int = HARD_MAX_AI_FILE_MB,
    max_pdf_pages: int = HARD_MAX_AI_PDF_PAGES,
) -> Dict[str, Any]:
    """Kiểm tra dung lượng file và số trang PDF trước khi gửi lên AI (luôn kẹp trần cứng phía server)."""
    p = Path(file_path)
    if not p.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {p.name}")

    limit_mb = min(HARD_MAX_AI_FILE_MB, max(1, int(max_file_mb or HARD_MAX_AI_FILE_MB)))
    limit_pages = min(HARD_MAX_AI_PDF_PAGES, max(1, int(max_pdf_pages or HARD_MAX_AI_PDF_PAGES)))
    size_bytes = p.stat().st_size
    max_bytes = limit_mb * 1024 * 1024

    if size_bytes > max_bytes:
        actual_mb = size_bytes / (1024 * 1024)
        raise ValueError(
            f"File '{p.name}' nặng {actual_mb:.2f} MB, vượt giới hạn cho phép ({limit_mb} MB)."
        )

    pages: Optional[int] = None
    if p.suffix.lower() == ".pdf":
        data = p.read_bytes()
        pages = count_pdf_pages_fast(data)
        if pages > limit_pages:
            raise ValueError(
                f"File PDF '{p.name}' có {pages} trang, vượt giới hạn cho phép ({limit_pages} trang)."
            )

    return {"name": p.name, "size_bytes": size_bytes, "pdf_pages": pages}


def _translate_http_error(
    provider: str,
    status_code: int,
    body_text: str,
    api_key: str,
) -> AiClientError:
    clean_body = _redact_secret(body_text[:300].strip(), api_key)
    label = PROVIDER_DEFAULTS.get(provider, {}).get("label", provider)

    if status_code in (401, 403) or "API_KEY_INVALID" in clean_body:
        return AiClientError(
            f"API Key cho {label} không hợp lệ hoặc bị từ chối quyền truy cập (HTTP {status_code}).",
            status_code=401,
        )
    if status_code == 404:
        return AiClientError(
            f"Không tìm thấy model hoặc sai đường dẫn Base URL trên {label} (HTTP 404). Chi tiết: {clean_body}",
            status_code=400,
        )
    if status_code == 429:
        return AiClientError(
            f"Tài khoản {label} đã vượt giới hạn tần suất gọi hoặc hết hạn mức quota (HTTP 429).",
            status_code=429,
        )
    if status_code == 400:
        return AiClientError(
            f"Yêu cầu gửi tới {label} không hợp lệ (HTTP 400): {clean_body}",
            status_code=400,
        )
    return AiClientError(
        f"Máy chủ {label} trả về lỗi HTTP {status_code}: {clean_body}",
        status_code=502,
    )


def _call_gemini(
    base_url: str,
    model: str,
    api_key: str,
    prompt: str,
    system_prompt: str,
    attachments: Sequence[AiAttachment],
    json_mode: bool,
    max_tokens: int,
    temperature: float,
    timeout_sec: float,
) -> Tuple[str, int, int, int]:
    url = f"{base_url}/models/{model}:generateContent"
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": api_key,
    }

    parts: List[Dict[str, Any]] = []
    for att in attachments:
        parts.append(
            {
                "inline_data": {
                    "mime_type": att.mime_type,
                    "data": base64.b64encode(att.data_bytes).decode("ascii"),
                }
            }
        )
    parts.append({"text": prompt})

    gen_cfg: Dict[str, Any] = {
        "temperature": temperature,
        "maxOutputTokens": max_tokens,
    }
    if json_mode:
        gen_cfg["responseMimeType"] = "application/json"

    payload: Dict[str, Any] = {
        "contents": [{"role": "user", "parts": parts}],
        "generationConfig": gen_cfg,
    }
    if system_prompt.strip():
        payload["systemInstruction"] = {"parts": [{"text": system_prompt.strip()}]}

    with httpx.Client(timeout=timeout_sec) as client:
        resp = client.post(url, headers=headers, json=payload)

    if resp.status_code >= 400:
        raise _translate_http_error("gemini", resp.status_code, resp.text, api_key)

    data = resp.json()
    candidates = data.get("candidates") or []
    text_parts: List[str] = []
    if candidates:
        content = (candidates[0] or {}).get("content") or {}
        for pt in content.get("parts") or []:
            if isinstance(pt, dict) and "text" in pt:
                text_parts.append(str(pt["text"]))

    usage = data.get("usageMetadata") or {}
    p_tok = int(usage.get("promptTokenCount") or 0)
    c_tok = int(usage.get("candidatesTokenCount") or 0)
    t_tok = int(usage.get("totalTokenCount") or (p_tok + c_tok))
    return "\n".join(text_parts).strip(), p_tok, c_tok, t_tok


def _call_openai_compatible(
    provider: str,
    base_url: str,
    model: str,
    api_key: str,
    prompt: str,
    system_prompt: str,
    attachments: Sequence[AiAttachment],
    json_mode: bool,
    max_tokens: int,
    temperature: float,
    timeout_sec: float,
) -> Tuple[str, int, int, int]:
    url = f"{base_url}/chat/completions"
    headers: Dict[str, str] = {"Content-Type": "application/json"}
    if api_key.strip():
        headers["Authorization"] = f"Bearer {api_key.strip()}"

    messages: List[Dict[str, Any]] = []
    if system_prompt.strip():
        messages.append({"role": "system", "content": system_prompt.strip()})

    if attachments:
        content_blocks: List[Dict[str, Any]] = [{"type": "text", "text": prompt}]
        for att in attachments:
            if att.mime_type.startswith("image/"):
                b64 = base64.b64encode(att.data_bytes).decode("ascii")
                content_blocks.append(
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{att.mime_type};base64,{b64}"},
                    }
                )
            else:
                raise ValueError(
                    f"Đính kèm '{att.mime_type}' trực tiếp chỉ hỗ trợ trên Gemini Vision; với {provider}, hãy dùng chế độ OCR Offline sang văn bản trước."
                )
        messages.append({"role": "user", "content": content_blocks})
    else:
        messages.append({"role": "user", "content": prompt})

    payload: Dict[str, Any] = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": max_tokens,
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}

    with httpx.Client(timeout=timeout_sec) as client:
        resp = client.post(url, headers=headers, json=payload)

    if resp.status_code >= 400:
        raise _translate_http_error(provider, resp.status_code, resp.text, api_key)

    data = resp.json()
    choices = data.get("choices") or []
    reply_text = ""
    if choices:
        msg = (choices[0] or {}).get("message") or {}
        reply_text = str(msg.get("content") or "").strip()

    usage = data.get("usage") or {}
    p_tok = int(usage.get("prompt_tokens") or 0)
    c_tok = int(usage.get("completion_tokens") or 0)
    t_tok = int(usage.get("total_tokens") or (p_tok + c_tok))
    return reply_text, p_tok, c_tok, t_tok


def call_ai(
    provider: str,
    prompt: str,
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    system_prompt: str = "",
    attachments: Optional[Sequence[AiAttachment]] = None,
    json_mode: bool = False,
    max_tokens: int = 2048,
    temperature: float = 0.1,
    timeout_sec: float = 45.0,
) -> AiResponse:
    """Điểm gọi thống nhất cho mọi nhà cung cấp AI (Gemini, DeepSeek, Groq, OpenAI, Ollama)."""
    norm_provider, norm_url, norm_model = normalize_provider_config(provider, base_url, model)
    clean_key = (api_key or "").strip()

    if PROVIDER_DEFAULTS[norm_provider]["requires_key"] and not clean_key:
        label = PROVIDER_DEFAULTS[norm_provider]["label"]
        raise ValueError(f"Chưa có API Key cho {label}. Vui lòng nhập và lưu API Key trong Cài đặt.")

    atts = list(attachments or [])
    t0 = time.perf_counter()
    try:
        if norm_provider == "gemini":
            text, p_tok, c_tok, t_tok = _call_gemini(
                base_url=norm_url,
                model=norm_model,
                api_key=clean_key,
                prompt=prompt,
                system_prompt=system_prompt,
                attachments=atts,
                json_mode=json_mode,
                max_tokens=max_tokens,
                temperature=temperature,
                timeout_sec=timeout_sec,
            )
        else:
            text, p_tok, c_tok, t_tok = _call_openai_compatible(
                provider=norm_provider,
                base_url=norm_url,
                model=norm_model,
                api_key=clean_key,
                prompt=prompt,
                system_prompt=system_prompt,
                attachments=atts,
                json_mode=json_mode,
                max_tokens=max_tokens,
                temperature=temperature,
                timeout_sec=timeout_sec,
            )
    except (AiClientError, ValueError):
        raise
    except httpx.TimeoutException as exc:
        raise AiClientError(
            f"Quá thời gian chờ phản hồi từ {PROVIDER_DEFAULTS[norm_provider]['label']} ({timeout_sec:.0f}s).",
            status_code=504,
        ) from exc
    except httpx.ConnectError as exc:
        if norm_provider == "ollama":
            raise AiClientError(
                f"Không kết nối được tới Ollama cục bộ tại {norm_url}. Hãy kiểm tra Ollama đã bật chưa!",
                status_code=502,
            ) from exc
        raise AiClientError(
            f"Không thể kết nối mạng tới {PROVIDER_DEFAULTS[norm_provider]['label']} ({norm_url}).",
            status_code=502,
        ) from exc
    except Exception as exc:
        safe_msg = _redact_secret(str(exc), clean_key)
        raise AiClientError(f"Lỗi gọi AI ({norm_provider}): {safe_msg}", status_code=502) from exc

    elapsed_ms = int((time.perf_counter() - t0) * 1000)
    cost_usd, cost_known = estimate_cost_usd(
        provider=norm_provider,
        model=norm_model,
        prompt_tokens=p_tok,
        completion_tokens=c_tok,
        base_url=norm_url,
    )
    return AiResponse(
        provider=norm_provider,
        model=norm_model,
        text=text,
        prompt_tokens=p_tok,
        completion_tokens=c_tok,
        total_tokens=t_tok,
        estimated_cost_usd=cost_usd,
        cost_known=cost_known,
        is_cloud=is_cloud_endpoint(norm_provider, norm_url),
        latency_ms=elapsed_ms,
    )


def ping_ai_connection(
    provider: str,
    api_key: str = "",
    base_url: str = "",
    model: str = "",
) -> Dict[str, Any]:
    """Gửi 1 yêu cầu ping cực ngắn để xác thực API Key, Model và đo độ trễ + token."""
    res = call_ai(
        provider=provider,
        api_key=api_key,
        base_url=base_url,
        model=model,
        prompt="Reply with the single word: OK",
        max_tokens=16,
        temperature=0.0,
        timeout_sec=20.0,
    )
    out = res.to_dict()
    out["ok"] = True
    out["reply"] = res.text[:80]
    return out


def list_provider_models(
    provider: str,
    api_key: str = "",
    base_url: str = "",
) -> Dict[str, Any]:
    """Lấy danh sách các model khả dụng thực tế từ tài khoản API của người dùng."""
    norm_provider, norm_url, _ = normalize_provider_config(provider, base_url)
    clean_key = (api_key or "").strip()

    if PROVIDER_DEFAULTS[norm_provider]["requires_key"] and not clean_key:
        label = PROVIDER_DEFAULTS[norm_provider]["label"]
        raise ValueError(f"Chưa có API Key cho {label}. Vui lòng nhập API Key trước khi tải danh sách model.")

    try:
        with httpx.Client(timeout=15.0) as client:
            if norm_provider == "gemini":
                resp = client.get(
                    f"{norm_url}/models",
                    params={"pageSize": 100},
                    headers={"x-goog-api-key": clean_key},
                )
                if resp.status_code >= 400:
                    raise _translate_http_error("gemini", resp.status_code, resp.text, clean_key)
                raw_models = resp.json().get("models") or []
                models: List[str] = []
                for item in raw_models:
                    if not isinstance(item, dict):
                        continue
                    methods = item.get("supportedGenerationMethods") or []
                    if methods and "generateContent" not in methods:
                        continue
                    name = str(item.get("name") or "")
                    if name.startswith("models/"):
                        name = name[len("models/"):]
                    if name:
                        models.append(name)
                return {"provider": norm_provider, "models": models}

            headers: Dict[str, str] = {}
            if clean_key:
                headers["Authorization"] = f"Bearer {clean_key}"
            resp = client.get(f"{norm_url}/models", headers=headers)
            if resp.status_code >= 400:
                raise _translate_http_error(norm_provider, resp.status_code, resp.text, clean_key)
            raw_data = resp.json().get("data") or resp.json().get("models") or []
            models = []
            for item in raw_data:
                if isinstance(item, dict):
                    mid = str(item.get("id") or item.get("name") or "").strip()
                    if mid:
                        models.append(mid)
            models.sort()
            return {"provider": norm_provider, "models": models}
    except (AiClientError, ValueError):
        raise
    except httpx.ConnectError as exc:
        if norm_provider == "ollama":
            raise AiClientError(
                f"Không kết nối được tới Ollama cục bộ tại {norm_url}. Hãy kiểm tra Ollama đã bật chưa!",
                status_code=502,
            ) from exc
        raise AiClientError(
            f"Không thể kết nối mạng tới {PROVIDER_DEFAULTS[norm_provider]['label']}.",
            status_code=502,
        ) from exc
    except Exception as exc:
        raise AiClientError(
            f"Lỗi tải danh sách model: {_redact_secret(str(exc), clean_key)}",
            status_code=502,
        ) from exc
