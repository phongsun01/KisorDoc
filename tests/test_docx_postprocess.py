import json
from unittest.mock import patch

import docx
import pytest
from docx.shared import Mm
from fastapi.testclient import TestClient

import api
from kisorlib.ai_client import AiResponse
from kisorlib.checkpoint import restore_checkpoint
from kisorlib.config import AppConfig
from kisorlib.docx_postprocess import (
    add_spell_exception,
    apply_docx_nd30,
    check_vietnamese_text,
    is_valid_vietnamese_syllable,
    preview_docx_nd30,
    spellcheck_docx,
)

client = TestClient(api.app)


def test_vietnamese_syllable_and_spellcheck_rules():
    for valid_w in ("nghiệm", "Quảng", "Ninh", "giữ", "giếng", "quốc", "quả", "bác", "thành"):
        ok, _ = is_valid_vietnamese_syllable(valid_w)
        assert ok, f"Expected valid syllable: {valid_w}"

    for bad_w in ("đinhj", "thhu", "bàc", "cáoo", "nghiêmm"):
        ok, reason = is_valid_vietnamese_syllable(bad_w)
        assert not ok and reason, f"Expected invalid syllable: {bad_w}"

    issues = check_vietnamese_text(
        "Quyết đinhj bàn dao của của 30/2020/NĐ-CP và KHLCNT, E-HSMT cho bệnh viện thhu."
    )
    kinds = {(it.kind, it.token) for it in issues}
    assert ("invalid_syllable", "đinhj") in kinds
    assert ("typo", "bàn dao") in kinds
    assert ("duplicate_word", "của của") in kinds
    assert ("invalid_syllable", "thhu") in kinds
    # Doc codes & procurement acronyms must NOT be flagged
    flagged_tokens = {it.token for it in issues}
    assert "KHLCNT" not in flagged_tokens
    assert "E-HSMT" not in flagged_tokens


def test_nd30_preview_apply_sha256_and_checkpoint_undo(tmp_path):
    cfg = AppConfig(ProjectPath=str(tmp_path), CheckpointFolder="backups")
    doc_path = tmp_path / "HoSoMau.docx"

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Mm(215.9)  # US Letter instead of A4
    sec.page_height = Mm(279.4)
    sec.left_margin = Mm(15)
    sec.top_margin = Mm(10)

    p_hdr = doc.add_paragraph("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM")
    p_date = doc.add_paragraph("Quảng Ninh, Ngày 15 Tháng 03 Năm 2026")
    p_tcvn3 = doc.add_paragraph("C«ng ty TNHH X©y dùng")
    p_body = doc.add_paragraph("Báo  cáo , kết quả.")
    p_body.runs[0].font.name = "Calibri"
    p_jinja = doc.add_paragraph("{{CDT_Ten}}   —   giữ nguyên tag")
    # Trailing blank paragraphs
    doc.add_paragraph("")
    doc.add_paragraph("   ")
    doc.save(doc_path)
    original_bytes = doc_path.read_bytes()

    prev = preview_docx_nd30(doc_path)
    assert prev["ok"] is True
    blocker_cats = {b["category"] for b in prev["blockers"]}
    assert "LAYOUT" in blocker_cats
    assert "ENCODING" in blocker_cats
    assert "ND30_HEADER" in blocker_cats  # Has Quốc hiệu without Tiêu ngữ

    adv_cats = {a["category"] for a in prev["advisories"]}
    assert "FONT" in adv_cats
    assert "PUNCTUATION" in adv_cats
    assert "ND30_DATE" in adv_cats
    assert "WHITESPACE" in adv_cats

    # Stale sha256 rejected
    with pytest.raises(ValueError, match="đã bị thay đổi"):
        apply_docx_nd30(cfg, doc_path, expected_sha256="stale_hash")

    # Apply NĐ 30 normalization
    applied = apply_docx_nd30(
        cfg,
        doc_path,
        fix_margins_a4=True,
        fix_font_tnr=True,
        clean_whitespace=True,
        expected_sha256=prev["file_sha256"],
    )
    assert applied["ok"] is True
    assert applied["removed_empty_paragraphs"] >= 2

    doc_after = docx.Document(doc_path)
    sec_after = doc_after.sections[0]
    assert round(sec_after.page_width.mm) == 210
    assert round(sec_after.page_height.mm) == 297
    assert round(sec_after.top_margin.mm) == 20
    assert round(sec_after.left_margin.mm) == 30
    assert round(sec_after.right_margin.mm) == 15
    assert doc_after.paragraphs[1].text == "Quảng Ninh, ngày 15 tháng 03 năm 2026"
    assert doc_after.paragraphs[2].text == "Công ty TNHH Xây dựng"
    assert doc_after.paragraphs[3].text == "Báo cáo, kết quả."
    assert doc_after.paragraphs[3].runs[0].font.name == "Times New Roman"
    assert doc_after.paragraphs[4].text == "{{CDT_Ten}}   —   giữ nguyên tag"
    assert doc_after.paragraphs[-1].text.strip() != ""

    # 1-click Undo -> exact original bytes
    undone = restore_checkpoint(applied["checkpoint_id"], cfg.checkpoint_path)
    assert undone["ok"] is True
    assert doc_path.read_bytes() == original_bytes


def test_spellcheck_docx_two_layers_learned_exception_and_api(tmp_path):
    cfg = AppConfig(ProjectPath=str(tmp_path), CheckpointFolder="backups")
    doc_path = tmp_path / "VanBan.docx"
    doc = docx.Document()
    doc.add_paragraph("Báo cáo bàn dao thiết bị cho trung tâm KisorXyz.")
    doc.save(doc_path)

    # Layer 1 offline
    res_off = spellcheck_docx(cfg, doc_path, include_ai=False)
    assert res_off["ok"] is True
    assert any(it["token"] == "bàn dao" for it in res_off["issues"])

    # Add learned exception via API + verify it persists
    with patch("api.load_config", return_value=cfg):
        r_prev = client.post("/docx/nd30-preview", json={"docx_path": str(doc_path)})
        assert r_prev.status_code == 200

        r_exc = client.post("/docx/spellcheck-exception", json={"term": "bàn dao"})
        assert r_exc.status_code == 200
        assert r_exc.json()["total_learned_exceptions"] == 1

        fake_ai = AiResponse(
            provider="gemini",
            model="gemini-3.5-flash-lite",
            text=json.dumps(
                {
                    "summary": "Văn bản rõ ràng, chỉ cần bổ sung tên đơn vị nhận bàn giao.",
                    "issues": [
                        {
                            "token": "trung tâm KisorXyz",
                            "suggestion": "Trung tâm KisorXyz",
                            "reason": "Viết hoa danh từ riêng theo NĐ 30",
                            "location": "Đoạn 1",
                        }
                    ],
                },
                ensure_ascii=False,
            ),
            prompt_tokens=150,
            completion_tokens=40,
            total_tokens=190,
            estimated_cost_usd=0.000031,
            cost_known=True,
            is_cloud=True,
            latency_ms=520,
        )
        with patch("kisorlib.docx_postprocess.call_ai", return_value=fake_ai):
            r_spell = client.post(
                "/docx/spellcheck",
                json={"docx_path": str(doc_path), "include_ai": True, "provider": "gemini"},
                headers={"X-AI-API-Key": "AIzaFake"},
            )
        assert r_spell.status_code == 200
        body = r_spell.json()
        assert body["usage"]["total_tokens"] == 190
        assert not any(it["token"] == "bàn dao" for it in body["issues"])
        assert any(it["source"] == "ai" for it in body["issues"])
