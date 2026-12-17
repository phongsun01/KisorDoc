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


def test_c1_c2_c3_c7_c8_c15_nd30_preserves_breaks_runs_blanks_headers_and_landscape(tmp_path):
    """Kiểm chứng C1 (giữ ngắt trang/section/bookmark), C2 (giữ format từng run & tab khi chuyển TCVN3), C3 (giữ khoảng trắng chừa điền tay & dấu —), C7 (Quốc hiệu ở Header + bảng lồng/ô gộp), C8 (cỡ chữ <13pt), C15 (section trang ngang & fixed_sections chính xác)."""
    from docx.enum.section import WD_ORIENT, WD_SECTION
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt

    cfg = AppConfig(ProjectPath=str(tmp_path), CheckpointFolder="backups")
    doc_path = tmp_path / "VanBanPhucTap.docx"

    doc = docx.Document()
    # Section 1 đã đạt chuẩn A4 dọc & lề NĐ 30 (20-20-30-15 mm) -> fixed_sections không được đếm khống section này!
    s1 = doc.sections[0]
    s1.page_width = Mm(210)
    s1.page_height = Mm(297)
    s1.top_margin = Mm(20)
    s1.bottom_margin = Mm(20)
    s1.left_margin = Mm(30)
    s1.right_margin = Mm(15)

    # C7: Đặt Quốc hiệu trong Header và Tiêu ngữ ở Body -> không được báo blocker 'thiếu Quốc hiệu'!
    s1.header.paragraphs[0].text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
    doc.add_paragraph("Độc lập - Tự do - Hạnh phúc")

    # C3: Khoảng trắng chừa điền tay ('Số:      /QĐ-BVSN', 'ngày     tháng     năm 2026') & dấu gạch dài '—' trong tên văn bản
    doc.add_paragraph("Số:      /QĐ-BVSN")
    doc.add_paragraph("Quảng Ninh, ngày     tháng     năm 2026")
    doc.add_paragraph("Căn cứ Thông tư 79/2025/TT-BTC — Hướng dẫn đấu thầu qua mạng;")

    # C2 + C8: Đoạn nhiều run có TCVN3 ở run 2 (in nghiêng, cỡ 11pt < 13pt) và ký tự Tab ở run 1 (in đậm)
    p_multi = doc.add_paragraph()
    r_bold = p_multi.add_run("Đơn vị:\t")
    r_bold.bold = True
    r_bold.font.size = Pt(11)  # < 13pt -> preview phải cảnh báo FONT_SIZE
    r_tcvn = p_multi.add_run("C«ng ty TNHH X©y dùng")
    r_tcvn.italic = True
    r_tcvn.font.size = Pt(14)

    # C1: Đoạn trống chứa ngắt trang tường minh (w:br w:type="page") và 2 đoạn trống chứa bookmark -> KHÔNG ĐƯỢC XÓA!
    p_brk = doc.add_paragraph()
    r_brk = p_brk.add_run()
    br_el = OxmlElement("w:br")
    br_el.set(qn("w:type"), "page")
    r_brk._r.append(br_el)

    p_bm = doc.add_paragraph()
    bm_el = OxmlElement("w:bookmarkStart")
    bm_el.set(qn("w:id"), "1")
    bm_el.set(qn("w:name"), "MocPhuLuc")
    p_bm._p.append(bm_el)

    # C7: Bảng có ô gộp (merged cells) chứa 1 lỗi chính tả -> chỉ được báo ĐÚNG 1 LẦN, không đếm đúp!
    tbl = doc.add_table(rows=1, cols=3)
    merged = tbl.cell(0, 0).merge(tbl.cell(0, 2))
    merged.text = "Biên bản bàn dao thiết bị"

    # C1 + C15: Thêm Section 2 trang ngang (Landscape) với lề lệch (10mm) -> đoạn chứa sectPr không bị xóa, và trang ngang được đặt lề ngang (Top 30, Bottom 15, Left 20, Right 20)
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    s2.orientation = WD_ORIENT.LANDSCAPE
    s2.page_width = Mm(297)
    s2.page_height = Mm(210)
    s2.top_margin = Mm(10)
    s2.bottom_margin = Mm(10)
    s2.left_margin = Mm(10)
    s2.right_margin = Mm(10)
    doc.add_paragraph("Phụ lục bảng ngang")
    doc.save(doc_path)

    prev = preview_docx_nd30(doc_path)
    blocker_cats = {b["category"] for b in prev["blockers"]}
    assert "ND30_HEADER" not in blocker_cats  # Quốc hiệu ở Header + Tiêu ngữ ở Body đã khớp đủ!
    adv_cats = {a["category"] for a in prev["advisories"]}
    assert "FONT_SIZE" in adv_cats  # Cỡ chữ 11pt ở thân văn bản được cảnh báo

    # Kiểm tra khử trùng ô gộp khi soát chính tả
    spell = spellcheck_docx(cfg, doc_path, include_ai=False)
    ban_dao_hits = [it for it in spell["issues"] if it["token"].lower() == "bàn dao"]
    assert len(ban_dao_hits) == 1

    applied = apply_docx_nd30(
        cfg,
        doc_path,
        fix_margins_a4=True,
        fix_font_tnr=True,
        clean_whitespace=True,
        expected_sha256=prev["file_sha256"],
    )
    assert applied["fixed_sections"] == 1  # Chỉ sửa Section 2; Section 1 đã đúng không bị đếm khống!

    doc_after = docx.Document(doc_path)
    assert len(doc_after.sections) == 2  # Không bị mất ngắt section!
    s2_after = doc_after.sections[1]
    assert round(s2_after.page_width.mm) == 297
    assert round(s2_after.top_margin.mm) == 30
    assert round(s2_after.left_margin.mm) == 20
    assert round(s2_after.right_margin.mm) == 20

    all_p_texts = [p.text for p in doc_after.paragraphs]
    assert "Số:      /QĐ-BVSN" in all_p_texts
    assert "Quảng Ninh, ngày     tháng     năm 2026" in all_p_texts
    assert "Căn cứ Thông tư 79/2025/TT-BTC — Hướng dẫn đấu thầu qua mạng;" in all_p_texts

    # Run 1 giữ nguyên bold + ký tự \t; Run 2 chuyển sang Unicode 'Công ty TNHH Xây dựng' và giữ nguyên italic!
    p_multi_after = next(p for p in doc_after.paragraphs if "Công ty TNHH Xây dựng" in p.text)
    assert p_multi_after.runs[0].bold is True
    assert "\t" in p_multi_after.runs[0].text
    assert p_multi_after.runs[1].italic is True
    assert p_multi_after.runs[1].text == "Công ty TNHH Xây dựng"

    # Ngắt trang và bookmark trong đoạn trống vẫn còn nguyên trong XML
    body_xml = doc_after._body._body.xml
    assert 'w:type="page"' in body_xml
    assert "MocPhuLuc" in body_xml


def test_c11_c12_c13_central_highlands_contextual_typos_and_office_terms():
    """Kiểm chứng C11 (địa danh Tây Nguyên), C12 (ngữ cảnh chú ý kiến nghị / tín hiệu qua / chỉ dao động), C13 (office_terms & cụm ngoại lệ nhiều từ)."""
    for place_word in ("Đắk", "Lắk", "Krông", "Grai", "Pleiku", "Plây", "Búk", "Păh", "Kạn", "Nặm"):
        ok, reason = is_valid_vietnamese_syllable(place_word)
        assert ok, f"Địa danh '{place_word}' bị báo sai âm tiết: {reason}"

    clean_sentence = (
        "Ban QLDA tỉnh Đắk Lắk, huyện Krông Ana và huyện Ia Grai báo cáo Bảo hiểm xã hội: "
        "cần chú ý kiến nghị của cử tri về tín hiệu qua vệ tinh chỉ dao động nhẹ trong thực tê liệt."
    )
    assert check_vietnamese_text(clean_sentence) == []

    # Ngược lại, khi dùng sai thật theo ngữ cảnh hành chính thì vẫn phải bắt chính xác + gợi ý từ dính liền trong office_terms
    real_typo_sentence = "Đề nghị chú ý kiến về dự thảo để đạt hiệu qua cao theo chỉ dao về góithầu."
    flagged = {it.token.lower(): it.suggestion.lower() for it in check_vietnamese_text(real_typo_sentence)}
    assert flagged.get("chú ý kiến") == "cho ý kiến"
    assert flagged.get("hiệu qua") == "hiệu quả"
    assert flagged.get("chỉ dao") == "chỉ đạo"
    assert flagged.get("góithầu") == "gói thầu"

