import json
import sys
from unittest.mock import patch

import openpyxl
import pytest
from fastapi.testclient import TestClient
from PIL import Image, ImageDraw
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

import api
from kisorlib.ai_client import AiResponse
from kisorlib.ai_extract import (
    audit_package_row,
    extract_document_to_row,
    run_deterministic_package_audit,
)
from kisorlib.config import AppConfig
from kisorlib.ocr_offline import check_winrt_ocr_vi, extract_text_offline

client = TestClient(api.app)


def _make_simple_text_pdf(pdf_path, ascii_text: str):
    writer = PdfWriter()
    page = writer.add_blank_page(width=595, height=842)
    font_dict = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    font_ref = writer._add_object(font_dict)
    page[NameObject("/Resources")] = DictionaryObject(
        {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font_ref})}
    )
    stream = DecodedStreamObject()
    stream.set_data(f"BT /F1 14 Tf 40 760 Td ({ascii_text}) Tj ET".encode("latin-1"))
    page[NameObject("/Contents")] = writer._add_object(stream)
    with pdf_path.open("wb") as f:
        writer.write(f)


def test_offline_pdf_text_and_winrt_ocr_status(tmp_path):
    pdf_file = tmp_path / "Decision.pdf"
    _make_simple_text_pdf(
        pdf_file,
        "QUYET DINH PHE DUYET KHLCNT PL2600123456 - GIA GOI THAU: 950000000 VND",
    )
    res_pdf = extract_text_offline(pdf_file)
    assert res_pdf["method"] == "pypdf_text"
    assert res_pdf["page_count"] == 1
    assert "PL2600123456" in res_pdf["text"]

    st = check_winrt_ocr_vi()
    assert "available" in st
    assert "has_vietnamese" in st
    assert isinstance(st["languages"], list)

    if sys.platform == "win32" and st["available"]:
        img_file = tmp_path / "Quote.png"
        im = Image.new("RGB", (760, 140), "white")
        draw = ImageDraw.Draw(im)
        draw.text((25, 45), "BAO GIA 250000000 VND", fill="black")
        im.save(img_file)
        res_img = extract_text_offline(img_file)
        assert res_img["method"].startswith("winrt_ocr")
        assert "250000000" in res_img["text"].replace(" ", "") or "BAO" in res_img["text"].upper()


def test_extract_document_to_row_vision_and_postprocess(tmp_path):
    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(
        [
            "TT",
            "KHLCNT_ID",
            "GoiThau_ID",
            "Tên gói thầu",
            "Giá gói thầu",
            "Giá gói thầu chữ",
            "Ngày đóng thầu",
            "Mã số thuế NT",
        ]
    )
    wb.save(data_dir / "DuLieu.xlsx")

    pdf_file = tmp_path / "QD_KHLCNT.pdf"
    _make_simple_text_pdf(pdf_file, "QD PHE DUYET KHLCNT PL2600998877 GIA 950.000.000")

    fake_ai_json = {
        "doc_type": "Quyết định phê duyệt KHLCNT",
        "summary": "Phê duyệt KHLCNT mua sắm thiết bị y tế",
        "fields": {
            "KHLCNT_ID": "PL2600998877",
            "GoiThau_ID": "  MS26-09  ",
            "Tên gói thầu": "Mua sắm   máy siêu âm",
            "Giá gói thầu": "950.000.000",
            "Ngày đóng thầu": "2026-04-20",
            "Mã số thuế NT": "101234567",
            "Cột Bịa Đặt Không Tồn Tại": "Bỏ qua",
        },
        "confidence": {"KHLCNT_ID": "high", "Giá gói thầu": "high"},
        "notes": ["Tài liệu rõ nét"],
    }
    fake_resp = AiResponse(
        provider="gemini",
        model="gemini-3.5-flash-lite",
        text="```json\n" + json.dumps(fake_ai_json, ensure_ascii=False) + "\n```",
        prompt_tokens=420,
        completion_tokens=95,
        total_tokens=515,
        estimated_cost_usd=0.00008,
        cost_known=True,
        is_cloud=True,
        latency_ms=1100,
    )

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data")
    with patch("kisorlib.ai_extract.call_ai", return_value=fake_resp) as mocked_ai:
        out = extract_document_to_row(
            cfg=cfg,
            file_path=pdf_file,
            target_filename="DuLieu.xlsx",
            target_sheet="GoiThau",
            provider="gemini",
            api_key="AIzaFakeKey",
            extract_mode="auto",
        )

    # Gemini auto mode sends PDF directly as attachment
    sent_atts = mocked_ai.call_args[1]["attachments"]
    assert len(sent_atts) == 1
    assert sent_atts[0].mime_type == "application/pdf"

    assert out["ok"] is True
    assert "Cột Bịa Đặt Không Tồn Tại" not in out["fields"]
    assert out["fields"]["GoiThau_ID"] == "MS26-09"
    assert out["fields"]["Tên gói thầu"] == "Mua sắm máy siêu âm"
    assert out["fields"]["Giá gói thầu"] == 950000000
    assert isinstance(out["fields"]["Giá gói thầu"], int)
    # Auto-filled Vietnamese money in words!
    assert out["fields"]["Giá gói thầu chữ"] == "Chín trăm năm mươi triệu đồng"
    assert out["fields"]["Ngày đóng thầu"] == "20/04/2026"
    assert out["fields"]["Mã số thuế NT"] == "0101234567"
    assert out["usage"]["total_tokens"] == 515


def test_deterministic_and_ai_package_audit(tmp_path):
    # 1. Dialectal "hai mươi lăm" vs "hai mươi năm" should NOT false-alarm
    clean_row = {
        "GoiThau_ID": "G1",
        "Giá gói thầu": 225000000,
        "Giá gói thầu chữ": "Hai trăm hai mươi lăm triệu đồng.",
        "Ngày Đăng tải TBMT": "10/03/2026",
        "Ngày đóng thầu": "20/03/2026",
    }
    assert run_deterministic_package_audit(clean_row, clean_row) == []

    # 2. String price, wrong money words, winning > package price, and inverted dates MUST all be caught
    bad_row = {
        "GoiThau_ID": "G2",
        "Giá gói thầu": 500000000,
        "Giá gói thầu chữ": "Bốn trăm triệu đồng",
        "Giá trúng thầu": 550000000,
        "Ngày Đăng tải TBMT": "25/03/2026",
        "Ngày đóng thầu": "18/03/2026",
    }
    raw_excel = dict(bad_row)
    raw_excel["Giá gói thầu"] = "500.000.000"  # stored as str in Excel!
    issues = run_deterministic_package_audit(bad_row, raw_excel)
    fields_flagged = [it["field"] for it in issues]
    assert "Giá gói thầu" in fields_flagged
    assert "Giá gói thầu chữ" in fields_flagged
    assert "Giá trúng thầu" in fields_flagged
    assert any("Ngày Đăng tải TBMT" in f for f in fields_flagged)

    # 3. Full audit_package_row + API endpoints test
    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    wb = openpyxl.Workbook()
    ws_opt = wb.active
    ws_opt.title = "Options"
    ws_opt.append(["Key", "Value", "Sheet", "KeyId", "Show"])
    ws_opt.append(["Opt1", "Quy trình 1", "GoiThau", "GoiThau_ID", "{GoiThau_ID}"])

    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Option", "Key", "Value"])

    ws_wf = wb.create_sheet("Workflow")
    ws_wf.append(["Option", "Name", "File", "Condition"])

    from datetime import datetime as _dt

    ws_gt = wb.create_sheet("GoiThau")
    ws_gt.append(["GoiThau_ID", "Tên gói thầu", "Giá gói thầu", "Giá gói thầu chữ", "Ngày đóng thầu"])
    ws_gt.append(["MS-01", "Gói xét nghiệm", "950.000.000", "Tám trăm triệu đồng", None])
    ws_gt.append(["MS-02", "Gói khác có datetime để sinh cột NaT ở dòng 1", 1000000, "Một triệu đồng", _dt(2026, 5, 1)])
    wb.save(data_dir / "DuLieuMuaSam.xlsx")

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data")
    fake_audit_ai = AiResponse(
        provider="gemini",
        model="gemini-3.5-flash-lite",
        text=json.dumps(
            {
                "summary": "Cần sửa kiểu số cột giá và khớp lại số tiền bằng chữ.",
                "issues": [
                    {
                        "severity": "warning",
                        "field": "Hình thức LCNT",
                        "message": "Chưa khai báo Hình thức LCNT cho gói thầu.",
                        "suggestion": "Bổ sung Hình thức LCNT trước khi xuất tờ trình.",
                    }
                ],
            },
            ensure_ascii=False,
        ),
        prompt_tokens=200,
        completion_tokens=60,
        total_tokens=260,
        estimated_cost_usd=0.000044,
        cost_known=True,
        is_cloud=True,
        latency_ms=650,
    )

    with patch("api.load_config", return_value=cfg), patch(
        "kisorlib.ai_extract.call_ai", return_value=fake_audit_ai
    ):
        r_ocr = client.get("/ai/ocr-status")
        assert r_ocr.status_code == 200
        assert "has_vietnamese" in r_ocr.json()

        r_audit = client.post(
            "/ai/audit-package",
            json={"option": "Opt1", "package_label": "MS-01", "provider": "gemini"},
            headers={"X-AI-API-Key": "AIzaFakeKey"},
        )
        assert r_audit.status_code == 200
        body = r_audit.json()
        assert body["ok"] is True
        sources = {it["source"] for it in body["issues"]}
        assert "rule" in sources and "ai" in sources
        assert body["usage"]["total_tokens"] == 260
