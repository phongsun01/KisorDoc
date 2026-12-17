import json
from unittest.mock import patch

import docx
import openpyxl
import pytest
from fastapi.testclient import TestClient

import api
from kisorlib.ai_client import AiResponse
from kisorlib.ai_template import (
    apply_template_patches,
    convert_docx_to_template_preview,
    convert_docx_to_template_save,
    diagnose_template_error,
    dry_run_verify_template,
    extract_docx_paragraphs,
)
from kisorlib.checkpoint import restore_checkpoint
from kisorlib.config import AppConfig

client = TestClient(api.app)


def _setup_workspace_with_secret_row(tmp_path):
    data_dir = tmp_path / "1. Data"
    tpl_dir = tmp_path / "2. Templates" / "Opt1"
    out_dir = tmp_path / "3. Files"
    data_dir.mkdir(parents=True)
    tpl_dir.mkdir(parents=True)
    out_dir.mkdir(parents=True)

    wb = openpyxl.Workbook()
    ws_opt = wb.active
    ws_opt.title = "Options"
    ws_opt.append(["Key", "Value", "Sheet", "KeyId", "Show", "Config"])
    ws_opt.append(["Opt1", "KH LCNT", "GoiThau", "GoiThau_ID", "{GoiThau_ID}", "2-4"])

    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Key", "Value"])
    ws_cfg.append(["CDT_Ten", "Chủ đầu tư"])
    ws_cfg.append(["CDT_TenTat", "Chủ đầu tư viết tắt"])
    ws_cfg.append(["GiaGoiThau", "Giá gói thầu"])

    ws_tbl = wb.create_sheet("Tables")
    ws_tbl.append(["TT", "GoiThau_ID", "Name"])
    ws_tbl.append([1, "MS-01", "{{DSGoiThau}}"])

    ws_gt = wb.create_sheet("GoiThau")
    ws_gt.append(["GoiThau_ID", "Chủ đầu tư", "Chủ đầu tư viết tắt", "Giá gói thầu"])
    ws_gt.append(["MS-01", "DỮ_LIỆU_MẬT_KHÔNG_GỬI_LÊN_CLOUD", "BV_MAT", 999888777])
    wb.save(data_dir / "DuLieuMuaSam.xlsx")

    return AppConfig(
        ProjectPath=str(tmp_path),
        DataFolder="1. Data",
        TemplateFolder="2. Templates",
        FileFolder="3. Files",
        CheckpointFolder="backups",
    )


def test_diagnose_schema_only_and_patch_split_runs_with_undo(tmp_path):
    cfg = _setup_workspace_with_secret_row(tmp_path)
    tpl_path = cfg.template_path / "Opt1" / "ToTrinhLoi.docx"

    doc = docx.Document()
    p1 = doc.add_paragraph()
    # Cố tình cắt vụn placeholder '{{CDT_TenTa}}' qua 3 run XML khác nhau, run đầu in đậm
    r1 = p1.add_run("Đơn vị: {{")
    r1.bold = True
    r2 = p1.add_run("CDT_TenTa")
    r2.bold = True
    r3 = p1.add_run("}}")
    r3.bold = True

    # Thêm thẻ if chưa đóng {% endif %} gây lỗi cú pháp Jinja2 thật
    doc.add_paragraph("{% if GiaGoiThau > 0 %}Có dự toán")
    doc.save(tpl_path)

    original_bytes = tpl_path.read_bytes()

    # Kiểm tra trước khi vá: docxtpl báo lỗi cú pháp thật
    pre_verify = dry_run_verify_template(tpl_path)
    assert pre_verify["syntax_ok"] is False

    fake_diag_json = {
        "diagnosis": "Thiếu thẻ {% endif %} ở đoạn 2 và biến CDT_TenTa gõ thiếu chữ 't' (đúng là CDT_TenTat).",
        "patches": [
            {
                "old_text": "{{CDT_TenTa}}",
                "new_text": "{{CDT_TenTat}}",
                "reason": "Sửa đúng tên biến trong Config",
            },
            {
                "old_text": "{% if GiaGoiThau > 0 %}Có dự toán",
                "new_text": "{% if GiaGoiThau > 0 %}Có dự toán{% endif %}",
                "reason": "Đóng thẻ {% endif %} bị thiếu",
            },
            {
                "old_text": "{{BienKhongTonTaiTrongFile}}",
                "new_text": "{{CDT_Ten}}",
                "reason": "Bản vá ảo của AI phải bị lọc bỏ",
            },
        ],
    }
    fake_ai_resp = AiResponse(
        provider="gemini",
        model="gemini-3.5-flash-lite",
        text=json.dumps(fake_diag_json, ensure_ascii=False),
        prompt_tokens=300,
        completion_tokens=90,
        total_tokens=390,
        estimated_cost_usd=0.000066,
        cost_known=True,
        is_cloud=True,
        latency_ms=800,
    )

    with patch("kisorlib.ai_template.call_ai", return_value=fake_ai_resp) as mocked_ai:
        diag = diagnose_template_error(
            cfg=cfg,
            option="Opt1",
            template_name="ToTrinhLoi",
            provider="gemini",
            api_key="AIzaFakeKey",
        )

    # Xác nhận chế độ schema_only=True: dữ liệu gói thầu thật KHÔNG BAO GIỜ nằm trong prompt gửi AI
    sent_prompt = mocked_ai.call_args[1]["prompt"]
    assert "DỮ_LIỆU_MẬT_KHÔNG_GỬI_LÊN_CLOUD" not in sent_prompt
    assert "999888777" not in sent_prompt
    assert "CDT_TenTat" in sent_prompt
    assert "DSGoiThau" in sent_prompt

    assert diag["current_syntax_ok"] is False
    assert len(diag["patches"]) == 2  # Bản vá thứ 3 không khớp nội dung file đã bị loại bỏ
    assert len(diag["unmatched_suggestions"]) == 1

    # Thử áp dụng 1 bản vá vẫn còn lỗi cú pháp -> phải từ chối và KHÔNG ghi đè file gốc
    with pytest.raises(ValueError, match="vẫn còn lỗi cú pháp Jinja2"):
        apply_template_patches(
            cfg=cfg,
            option="Opt1",
            template_name="ToTrinhLoi",
            patches=[{"old_text": "{{CDT_TenTa}}", "new_text": "{{CDT_TenTat}}"}],
            expected_sha256=diag["file_sha256"],
            require_valid_syntax=True,
        )
    assert tpl_path.read_bytes() == original_bytes

    # Lệch expected_sha256 -> từ chối
    with pytest.raises(ValueError, match="đã thay đổi"):
        apply_template_patches(
            cfg=cfg,
            option="Opt1",
            template_name="ToTrinhLoi",
            patches=diag["patches"],
            expected_sha256="wrong_sha256",
        )

    # Áp dụng cả 2 bản vá hợp lệ -> thành công, giữ nguyên in đậm và pass dry-run docxtpl!
    applied = apply_template_patches(
        cfg=cfg,
        option="Opt1",
        template_name="ToTrinhLoi",
        patches=diag["patches"],
        expected_sha256=diag["file_sha256"],
    )
    assert applied["ok"] is True
    assert applied["dry_run_syntax_ok"] is True
    assert applied["total_replacements"] == 2

    patched_doc = docx.Document(tpl_path)
    assert patched_doc.paragraphs[0].text == "Đơn vị: {{CDT_TenTat}}"
    assert any(r.bold for r in patched_doc.paragraphs[0].runs if r.text)

    # Hoàn tác 1 click qua Checkpoint -> trùng khớp 100% byte gốc!
    restored = restore_checkpoint(applied["checkpoint_id"], cfg.checkpoint_path)
    assert restored["ok"] is True
    assert tpl_path.read_bytes() == original_bytes


def test_convert_plain_docx_to_new_template_and_api_endpoints(tmp_path):
    cfg = _setup_workspace_with_secret_row(tmp_path)
    sample_docx = tmp_path / "QuyetDinhMau.docx"

    doc = docx.Document()
    doc.add_paragraph("Kính gửi: Giám đốc Bệnh viện Sản-Nhi tỉnh Quảng Ninh.")
    tbl = doc.add_table(rows=1, cols=2)
    tbl.cell(0, 0).text = "Giá gói thầu"
    tbl.cell(0, 1).text = "950.000.000 đồng"
    doc.save(sample_docx)
    sample_orig_bytes = sample_docx.read_bytes()

    fake_conv_json = {
        "summary": "Quyết định mẫu có tên chủ đầu tư và giá gói thầu trong bảng.",
        "replacements": [
            {
                "old_text": "Bệnh viện Sản-Nhi tỉnh Quảng Ninh",
                "new_text": "{{CDT_Ten}}",
                "reason": "Khớp biến Chủ đầu tư trong Config",
            },
            {
                "old_text": "950.000.000",
                "new_text": "{{GiaGoiThau|number}}",
                "reason": "Giá gói thầu định dạng phân cách nghìn",
            },
        ],
    }
    fake_resp = AiResponse(
        provider="gemini",
        model="gemini-3.5-flash-lite",
        text=json.dumps(fake_conv_json, ensure_ascii=False),
        prompt_tokens=250,
        completion_tokens=80,
        total_tokens=330,
        estimated_cost_usd=0.000057,
        cost_known=True,
        is_cloud=True,
        latency_ms=700,
    )

    with patch("api.load_config", return_value=cfg), patch(
        "kisorlib.ai_template.call_ai", return_value=fake_resp
    ):
        r_prev = client.post(
            "/ai/template/convert-preview",
            json={"source_docx_path": str(sample_docx), "option": "Opt1", "provider": "gemini"},
            headers={"X-AI-API-Key": "AIzaFake"},
        )
        assert r_prev.status_code == 200
        prev_data = r_prev.json()
        assert len(prev_data["items"]) == 2
        assert prev_data["items"][0]["in_config"] is True

        # Tuyệt đối chặn ghi đè lên chính file nguồn (HTTP 400)
        r_same = client.post(
            "/ai/template/convert-save",
            json={
                "source_docx_path": str(sample_docx),
                "output_docx_path": str(sample_docx),
                "replacements": prev_data["items"],
            },
        )
        assert r_same.status_code == 400

        # Xuất sang file Template mới
        out_tpl_path = prev_data["suggested_output_path"]
        r_save = client.post(
            "/ai/template/convert-save",
            json={
                "source_docx_path": str(sample_docx),
                "output_docx_path": out_tpl_path,
                "replacements": prev_data["items"],
                "overwrite": False,
            },
        )
        assert r_save.status_code == 200
        save_data = r_save.json()
        assert save_data["dry_run_syntax_ok"] is True
        assert save_data["total_replacements"] == 2

        # Ghi lần 2 khi overwrite=False phải bị chặn với 409
        r_exists = client.post(
            "/ai/template/convert-save",
            json={
                "source_docx_path": str(sample_docx),
                "output_docx_path": out_tpl_path,
                "replacements": prev_data["items"],
                "overwrite": False,
            },
        )
        assert r_exists.status_code == 409

    # File gốc hoàn toàn nguyên vẹn, file Template mới chứa đúng placeholder cả trong đoạn văn lẫn bảng
    assert sample_docx.read_bytes() == sample_orig_bytes
    paras_new = [p["text"] for p in extract_docx_paragraphs(docx_path=cfg.template_path / "Opt1" / "QuyetDinhMau-Template.docx")]
    assert any("{{CDT_Ten}}" in t for t in paras_new)
    assert any("{{GiaGoiThau|number}} đồng" in t for t in paras_new)


def test_c4_c5_c6_c9_c10_e5_e6_e7_template_security_and_xml_invariants(tmp_path):
    """Kiểm chứng C4 (xml:space=preserve), C5 (chặn convert lỗi cú pháp / lệch sha256 / 0 thay thế), C10 (trùng tên), E5 (AlternateContent), E6 (Word field), E7 (.docx hỏng), C9 (CSRF)."""
    import zipfile as _zf
    from lxml import etree as _et

    cfg = _setup_workspace_with_secret_row(tmp_path)

    # 1. C4 + E5 + E6: Tạo .docx chứa (a) dấu cách biên run, (b) mc:AlternateContent Choice+Fallback, (c) Word field PAGE/TOC
    rich_docx = tmp_path / "RichXmlSample.docx"
    doc = docx.Document()
    p_space = doc.add_paragraph()
    p_space.add_run("950.000.000")
    p_space.add_run(" đồng")  # bắt đầu bằng dấu cách ngay sau biến!
    doc.save(rich_docx)

    # Bơm thêm 1 đoạn có mc:AlternateContent (Choice + Fallback cùng chứa 'Bệnh viện A') và 1 đoạn có Word Field (begin..separate..end chứa 'Bệnh viện A')
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    mc_ns = "http://schemas.openxmlformats.org/markup-compatibility/2006"
    extra_xml = f"""
    <w:wrapper xmlns:w="{w_ns}" xmlns:mc="{mc_ns}">
      <w:p>
        <w:r>
          <mc:AlternateContent>
            <mc:Choice Requires="wps">
              <w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp chữ: Bệnh viện A</w:t></w:r></w:p></w:txbxContent></w:drawing>
            </mc:Choice>
            <mc:Fallback>
              <w:pict><w:txbxContent><w:p><w:r><w:t>Hộp chữ: Bệnh viện A</w:t></w:r></w:p></w:txbxContent></w:pict>
            </mc:Fallback>
          </mc:AlternateContent>
        </w:r>
      </w:p>
      <w:p>
        <w:r><w:t xml:space="preserve">Tham chiếu mục lục: </w:t></w:r>
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText xml:space="preserve"> REF _Toc123 \\h </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        <w:r><w:t>Bệnh viện A trong Field</w:t></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:r><w:t xml:space="preserve"> và ngoài Field: Bệnh viện A</w:t></w:r>
      </w:p>
    </w:wrapper>
    """
    wrapper_el = _et.fromstring(extra_xml.encode("utf-8"))
    with _zf.ZipFile(rich_docx, "r") as zin:
        items = [(info, zin.read(info.filename)) for info in zin.infolist()]
    with _zf.ZipFile(rich_docx, "w", compression=_zf.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "word/document.xml":
                root = _et.fromstring(data)
                body = root.find(f"{{{w_ns}}}body")
                sect_pr = body.find(f"{{{w_ns}}}sectPr")
                insert_idx = list(body).index(sect_pr) if sect_pr is not None else len(body)
                for child_p in list(wrapper_el):
                    body.insert(insert_idx, child_p)
                    insert_idx += 1
                data = _et.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            zout.writestr(info, data)

    # E5: extract_docx_paragraphs KHÔNG đếm trùng nhánh mc:Fallback (chỉ 1 đoạn 'Hộp chữ: Bệnh viện A')
    extracted = extract_docx_paragraphs(rich_docx)
    textbox_paras = [p["text"] for p in extracted if "Hộp chữ:" in p["text"]]
    assert len(textbox_paras) == 1
    # E6: Vùng kết quả trong Word Field ('Bệnh viện A trong Field') bị loại khỏi văn bản có thể sửa
    field_paras = [p["text"] for p in extracted if "Tham chiếu mục lục:" in p["text"]]
    assert len(field_paras) == 1
    assert "trong Field" not in field_paras[0]

    # Chạy convert_docx_to_template_save:
    out_rich_tpl = tmp_path / "RichXmlSample-Template.docx"
    rich_sha = __import__("kisorlib.checkpoint", fromlist=["_sha256_file"])._sha256_file(rich_docx)

    # C5: Chặn khi cú pháp Jinja2 bị lỗi ({% if chưa đóng)
    with pytest.raises(ValueError, match="lỗi cú pháp Jinja2"):
        convert_docx_to_template_save(
            cfg=cfg,
            source_docx_path=rich_docx,
            output_docx_path=out_rich_tpl,
            replacements=[{"old_text": "950.000.000", "new_text": "{% if GiaGoiThau > 0 %}{{GiaGoiThau}}"}],
            expected_source_sha256=rich_sha,
        )
    assert not out_rich_tpl.exists()

    # C5: Chặn khi expected_source_sha256 lệch hoặc không khớp chuỗi nào (0 thay thế)
    with pytest.raises(ValueError, match="đã bị thay đổi"):
        convert_docx_to_template_save(
            cfg=cfg,
            source_docx_path=rich_docx,
            output_docx_path=out_rich_tpl,
            replacements=[{"old_text": "950.000.000", "new_text": "{{GiaGoiThau|number}}"}],
            expected_source_sha256="stale_sha256",
        )
    with pytest.raises(ValueError, match="Không tìm thấy đoạn văn bản nào khớp"):
        convert_docx_to_template_save(
            cfg=cfg,
            source_docx_path=rich_docx,
            output_docx_path=out_rich_tpl,
            replacements=[{"old_text": "CHUỖI_KHÔNG_TỒN_TẠI", "new_text": "{{CDT_Ten}}"}],
            expected_source_sha256=rich_sha,
        )

    # Hợp lệ: thay '950.000.000 ' -> '{{GiaGoiThau|number}} ' (có dấu cách cuối -> phải gắn xml:space="preserve")
    # và thay 'Bệnh viện A' -> '{{CDT_Ten}}' (sửa cả Choice & Fallback nhưng chỉ đếm 1 cho hộp chữ + 1 ngoài Field = 2, giữ nguyên trong Field!)
    conv_ok = convert_docx_to_template_save(
        cfg=cfg,
        source_docx_path=rich_docx,
        output_docx_path=out_rich_tpl,
        replacements=[
            {"old_text": "950.000.000 ", "new_text": "{{GiaGoiThau|number}} "},
            {"old_text": "Bệnh viện A", "new_text": "{{CDT_Ten}}"},
        ],
        expected_source_sha256=rich_sha,
    )
    assert conv_ok["ok"] is True
    assert conv_ok["total_replacements"] == 3  # 1 giá + 1 hộp chữ (Choice, không đếm đúp Fallback) + 1 ngoài Field

    with _zf.ZipFile(out_rich_tpl, "r") as zchk:
        doc_xml = zchk.read("word/document.xml").decode("utf-8")
    # C4: thẻ <w:t> chứa '{{GiaGoiThau|number}} ' có xml:space="preserve"
    assert 'xml:space="preserve">{{GiaGoiThau|number}} </w:t>' in doc_xml
    # E5: Cả Choice và Fallback đều đã được cập nhật sang {{CDT_Ten}}, không còn sót 'Hộp chữ: Bệnh viện A'
    assert "Hộp chữ: Bệnh viện A" not in doc_xml
    # E6: Kết quả bên trong Word Field vẫn nguyên vẹn 'Bệnh viện A trong Field'
    assert "Bệnh viện A trong Field" in doc_xml

    # 2. C10: Hai thư mục con Opt1 và Opt2 cùng có 'TrungTen.docx' -> tìm không kèm option phải từ chối để tránh vá nhầm file
    opt2_dir = cfg.template_path / "Opt2"
    opt2_dir.mkdir(parents=True)
    docx.Document().save(cfg.template_path / "Opt1" / "TrungTen.docx")
    docx.Document().save(opt2_dir / "TrungTen.docx")
    from kisorlib.ai_template import resolve_template_docx_path

    with pytest.raises(ValueError, match="trùng tên"):
        resolve_template_docx_path(cfg, option="", template_name="TrungTen")

    # 3. E7 + C9: File .docx hỏng trả HTTP 400 thân thiện (không 500); request CSRF từ Origin lạ trả 403
    corrupt_docx = tmp_path / "HongKhongPhaiZip.docx"
    corrupt_docx.write_bytes(b"Day khong phai la file zip docx")
    with patch("api.load_config", return_value=cfg):
        r_corrupt = client.post(
            "/ai/template/convert-preview",
            headers={"X-AI-API-Key": "k"},
            json={"source_docx_path": str(corrupt_docx), "option": "Opt1"},
        )
        assert r_corrupt.status_code == 400
        assert "không phải file Word" in r_corrupt.json()["detail"]

        r_csrf = client.post(
            "/ai/template/apply-patch",
            headers={"Origin": "https://malicious.site"},
            json={"template_path": str(rich_docx), "patches": [{"old_text": "a", "new_text": "b"}]},
        )
        assert r_csrf.status_code == 403

