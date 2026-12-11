import json
from unittest.mock import MagicMock, patch

import httpx
import pytest
from fastapi import HTTPException
from fastapi.testclient import TestClient

import api
from kisorlib.ai_client import (
    AiAttachment,
    AiClientError,
    call_ai,
    estimate_cost_usd,
    ping_ai_connection,
    validate_ai_file_limits,
)

client = TestClient(api.app)


def _fake_http_client(resp_status: int, payload_or_text):
    resp = MagicMock()
    resp.status_code = resp_status
    if isinstance(payload_or_text, (dict, list)):
        resp.text = json.dumps(payload_or_text)
        resp.json.return_value = payload_or_text
    else:
        resp.text = str(payload_or_text)
        resp.json.side_effect = ValueError("not json")

    fake_client = MagicMock()
    fake_client.post.return_value = resp
    cm = MagicMock()
    cm.__enter__.return_value = fake_client
    cm.__exit__.return_value = False
    return cm, fake_client


def test_gemini_call_uses_header_not_url_and_estimates_tokens():
    gemini_payload = {
        "candidates": [{"content": {"parts": [{"text": "OK"}]}}],
        "usageMetadata": {
            "promptTokenCount": 1000,
            "candidatesTokenCount": 200,
            "totalTokenCount": 1200,
        },
    }
    cm, fake_http = _fake_http_client(200, gemini_payload)
    secret = "AIzaSySuperSecretKey999"

    with patch("kisorlib.ai_client.httpx.Client", return_value=cm):
        res = call_ai(
            provider="gemini",
            api_key=secret,
            model="gemini-2.5-flash",
            prompt="Xin chào",
            system_prompt="Bạn là trợ lý đấu thầu",
            attachments=[AiAttachment(mime_type="application/pdf", data_bytes=b"%PDF-1.4")],
            json_mode=True,
        )

    called_url = fake_http.post.call_args[0][0]
    called_headers = fake_http.post.call_args[1]["headers"]
    assert secret not in called_url
    assert called_headers["x-goog-api-key"] == secret
    assert res.text == "OK"
    assert res.prompt_tokens == 1000
    assert res.completion_tokens == 200
    assert res.total_tokens == 1200
    assert res.cost_known is True
    assert res.is_cloud is True
    # gemini-2.5-flash: (1000 * 0.30 + 200 * 2.50) / 1e6 = 0.0008
    assert res.estimated_cost_usd == pytest.approx(0.0008)


def test_openai_compatible_and_ollama_local_zero_cost():
    oai_payload = {
        "choices": [{"message": {"content": "OK"}}],
        "usage": {"prompt_tokens": 50, "completion_tokens": 5, "total_tokens": 55},
    }
    cm, fake_http = _fake_http_client(200, oai_payload)

    # Ollama local requires no API key and reports $0 local cost
    with patch("kisorlib.ai_client.httpx.Client", return_value=cm):
        res_local = ping_ai_connection(provider="ollama", model="qwen2.5:7b")

    assert res_local["ok"] is True
    assert res_local["is_cloud"] is False
    assert res_local["estimated_cost_usd"] == 0.0
    assert res_local["cost_known"] is True
    assert "Authorization" not in fake_http.post.call_args[1]["headers"]

    # Unknown custom cloud model -> cost_known is False
    cost, known = estimate_cost_usd("openai_compatible", "custom-model-v9", 500, 100)
    assert cost == 0.0
    assert known is False


def test_error_translation_and_secret_redaction():
    secret = "sk-my-very-secret-token-12345"
    # Upstream echoes key back in error body -> must be redacted!
    cm401, _ = _fake_http_client(401, f"Invalid token {secret} rejected")
    with patch("kisorlib.ai_client.httpx.Client", return_value=cm401):
        with pytest.raises(AiClientError) as exc401:
            call_ai(provider="deepseek", api_key=secret, prompt="Hi")
    assert exc401.value.status_code == 401
    assert secret not in str(exc401.value)

    cm429, _ = _fake_http_client(429, "Rate limit exceeded")
    with patch("kisorlib.ai_client.httpx.Client", return_value=cm429):
        with pytest.raises(AiClientError) as exc429:
            call_ai(provider="groq", api_key=secret, prompt="Hi")
    assert exc429.value.status_code == 429

    # Ollama connection refused friendly hint
    cm_conn = MagicMock()
    fake_conn = MagicMock()
    fake_conn.post.side_effect = httpx.ConnectError("Connection refused")
    cm_conn.__enter__.return_value = fake_conn
    cm_conn.__exit__.return_value = False
    with patch("kisorlib.ai_client.httpx.Client", return_value=cm_conn):
        with pytest.raises(AiClientError) as exc_ollama:
            call_ai(provider="ollama", prompt="Hi")
    assert "Ollama" in str(exc_ollama.value)


def test_validate_ai_file_limits_size_and_pdf_pages(tmp_path):
    big_file = tmp_path / "Huge.png"
    big_file.write_bytes(b"x" * (2 * 1024 * 1024 + 10))
    with pytest.raises(ValueError, match="vượt giới hạn"):
        validate_ai_file_limits(big_file, max_file_mb=2, max_pdf_pages=10)

    # Synthetic 3-page PDF structure
    pdf_3p = (
        b"%PDF-1.4\n"
        b"1 0 obj << /Type /Pages /Count 3 >> endobj\n"
        b"2 0 obj << /Type /Page >> endobj\n"
        b"3 0 obj << /Type /Page >> endobj\n"
        b"4 0 obj << /Type /Page >> endobj\n"
    )
    pdf_file = tmp_path / "Doc3Pages.pdf"
    pdf_file.write_bytes(pdf_3p)

    with pytest.raises(ValueError, match="3 trang"):
        validate_ai_file_limits(pdf_file, max_file_mb=15, max_pdf_pages=2)

    ok_info = validate_ai_file_limits(pdf_file, max_file_mb=15, max_pdf_pages=5)
    assert ok_info["pdf_pages"] == 3


def test_api_ai_test_endpoint_and_loopback_guard():
    # Missing API key for cloud provider -> 400
    r_missing = client.post("/ai/test", json={"provider": "gemini", "model": "gemini-2.5-flash"})
    assert r_missing.status_code == 400

    # Valid mocked connection via X-AI-API-Key header
    fake_result = {
        "ok": True,
        "provider": "gemini",
        "model": "gemini-2.5-flash",
        "reply": "OK",
        "prompt_tokens": 10,
        "completion_tokens": 2,
        "total_tokens": 12,
        "estimated_cost_usd": 0.000008,
        "cost_known": True,
        "is_cloud": True,
        "latency_ms": 180,
    }
    with patch("kisorlib.ai_client.ping_ai_connection", return_value=fake_result) as mocked_fn:
        r_ok = client.post(
            "/ai/test",
            json={"provider": "gemini", "model": "gemini-2.5-flash"},
            headers={"X-AI-API-Key": "AIzaTestKey123"},
        )
        assert r_ok.status_code == 200
        assert r_ok.json()["total_tokens"] == 12
        assert mocked_fn.call_args[1]["api_key"] == "AIzaTestKey123"

    # Non-loopback client host must be rejected with 403
    fake_req = MagicMock()
    fake_req.client.host = "10.0.0.8"
    with pytest.raises(HTTPException) as exc_info:
        api._require_loopback(fake_req)
    assert exc_info.value.status_code == 403


def test_list_provider_models_and_rainyai_gemini_presets():
    # RainyAI presets: gemini-3.5-flash-lite, gemini-4-neon, gemini-4-hydrogen
    c_lite, known_lite = estimate_cost_usd("gemini", "gemini-3.5-flash-lite", 1000, 500)
    c_neon, known_neon = estimate_cost_usd("gemini", "gemini-4-neon", 1000, 500)
    c_hydro, known_hydro = estimate_cost_usd("gemini", "gemini-4-hydrogen", 1000, 500)
    assert known_lite and c_lite > 0
    assert known_neon and c_neon > c_lite
    assert known_hydro and c_hydro > c_neon

    with patch(
        "kisorlib.ai_client.list_provider_models",
        return_value={"provider": "gemini", "models": ["gemini-3.5-flash-lite", "gemini-4-neon"]},
    ):
        r_models = client.post(
            "/ai/models",
            json={"provider": "gemini"},
            headers={"X-AI-API-Key": "AIzaTestKey123"},
        )
        assert r_models.status_code == 200
        assert "gemini-3.5-flash-lite" in r_models.json()["models"]

