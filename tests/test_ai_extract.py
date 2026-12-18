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


def _make_pdf_with_footer_and_images(pdf_path, pages_spec):
    """
    Tạo PDF nhiều trang có cả dòng chữ điện tử ngắn (chân trang) LẪN nhiều ảnh nhúng kích thước khác nhau trên cùng trang.
    pages_spec = [(footer_text, [(w, h), ...]), ...]
    """
    import io as _io
    from pypdf.generic import NumberObject, StreamObject

    writer = PdfWriter()
    font_dict = DictionaryObject(
        {
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        }
    )
    font_ref = writer._add_object(font_dict)

    for footer_text, img_sizes in pages_spec:
        page = writer.add_blank_page(width=595, height=842)
        xobjs = DictionaryObject()
        ops = []
        if footer_text:
            ops.append(f"BT /F1 10 Tf 40 25 Td ({footer_text}) Tj ET")
        for idx, (w, h) in enumerate(img_sizes, 1):
            im = Image.new("RGB", (w, h), "white")
            draw = ImageDraw.Draw(im)
            draw.rectangle((4, 4, w - 4, h - 4), outline="black")
            raw_rgb = im.tobytes()
            img_stream = StreamObject()
            img_stream._data = raw_rgb
            img_stream.update(
                {
                    NameObject("/Type"): NameObject("/XObject"),
                    NameObject("/Subtype"): NameObject("/Image"),
                    NameObject("/Width"): NumberObject(w),
                    NameObject("/Height"): NumberObject(h),
                    NameObject("/ColorSpace"): NameObject("/DeviceRGB"),
                    NameObject("/BitsPerComponent"): NumberObject(8),
                }
            )
            im_name = f"/Im{idx}"
            xobjs[NameObject(im_name)] = writer._add_object(img_stream)
            ops.append(f"q 100 0 0 100 50 {100 + idx * 50} cm {im_name} Do Q")

        res_dict = {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font_ref})}
        if xobjs:
            res_dict[NameObject("/XObject")] = xobjs
        page[NameObject("/Resources")] = DictionaryObject(res_dict)
        content = DecodedStreamObject()
        content.set_data("\n".join(ops).encode("latin-1"))
        page[NameObject("/Contents")] = writer._add_object(content)

    with pdf_path.open("wb") as f:
        writer.write(f)


def test_b1_b2_scan_pdf_with_electronic_footer_and_largest_3_images(tmp_path):
    """B1 + B2: PDF scan có chân trang điện tử ~30 ký tự/trang vẫn phải chạy OCR và lấy đúng 3 ảnh lớn nhất (bỏ logo đứng đầu)."""
    pdf_file = tmp_path / "ScanWithFooter.pdf"
    # Mỗi trang có 3 ảnh nhỏ (150x80, 160x80, 170x80) đứng trước 1 ảnh nội dung chính (900x1200) ở vị trí thứ 4!
    spec = [
        (
            f"Trang {i}/4 - Ma VB: QD-2026-0{i}",
            [(150, 80), (160, 80), (170, 80), (900, 1200)],
        )
        for i in range(1, 5)
    ]
    _make_pdf_with_footer_and_images(pdf_file, spec)

    captured_dims = []

    def _fake_winrt(image_paths, preferred_lang="vi"):
        for p in image_paths:
            with Image.open(p) as im:
                captured_dims.append(im.size)
        return {
            "language_used": "vi-VN",
            "has_vietnamese": True,
            "pages": [f"NOI DUNG CHINH OCR {idx + 1}" for idx in range(len(image_paths))],
            "text": "NOI DUNG CHINH OCR",
            "warnings": [],
        }

    with patch("kisorlib.ocr_offline.run_winrt_ocr_on_images", side_effect=_fake_winrt):
        res = extract_text_offline(pdf_file)

    assert res["method"].startswith("pypdf_images+winrt_ocr")
    assert "NOI DUNG CHINH OCR 1" in res["text"]
    # Mỗi trang gửi tối đa 3 ảnh và ảnh đầu tiên của mỗi trang PHẢI là ảnh lớn nhất (900, 1200), không bị rớt vì đứng thứ 4!
    assert len(captured_dims) == 12
    assert captured_dims[0] == (900, 1200)
    assert captured_dims[3] == (900, 1200)
    assert any("chữ điện tử rất ít" in w for w in res["warnings"])


def test_b3_b10_large_phone_photo_downscaled_and_timeout_redacts_base64(tmp_path):
    """B3 + B10: Ảnh điện thoại >2600px tự động thu nhỏ về <=2500px; lỗi Timeout không lộ lệnh PowerShell base64."""
    from kisorlib.ocr_offline import _run_powershell_utf8, run_winrt_ocr_on_images
    import subprocess as _sp

    big_jpg = tmp_path / "PhoneQuote_3600x2700.jpg"
    Image.new("RGB", (3600, 2700), "white").save(big_jpg, format="JPEG")

    seen_prepared_sizes = []

    def _fake_ps(ps_script: str, timeout_sec: float = 45.0) -> str:
        # Tách danh sách đường dẫn file từ JSON here-string trong script
        marker_start = "@'\n"
        marker_end = "\n'@"
        s = ps_script.index(marker_start) + len(marker_start)
        e = ps_script.index(marker_end, s)
        paths = json.loads(ps_script[s:e])
        for fp in paths:
            with Image.open(fp) as im:
                seen_prepared_sizes.append(im.size)
        return json.dumps({"language_used": "vi-VN", "has_vietnamese": True, "pages": ["BAO GIA DIEN THOAI"]})

    with patch("kisorlib.ocr_offline._run_powershell_utf8", side_effect=_fake_ps):
        ocr_out = run_winrt_ocr_on_images([big_jpg])

    assert len(seen_prepared_sizes) == 1
    w, h = seen_prepared_sizes[0]
    assert max(w, h) <= 2500
    assert any("thu nhỏ" in w_msg for w_msg in ocr_out["warnings"])

    # Giả lập subprocess.TimeoutExpired chứa chuỗi base64 nhạy cảm trong cmd
    secret_b64 = "SUPER_LONG_BASE64_POWERSHELL_SCRIPT_PAYLOAD"
    timeout_exc = _sp.TimeoutExpired(cmd=["powershell.exe", "-EncodedCommand", secret_b64], timeout=45.0)
    with patch("sys.platform", "win32"), patch("subprocess.run", side_effect=timeout_exc):
        with pytest.raises(RuntimeError) as exc_info:
            _run_powershell_utf8("Write-Output 'test'", timeout_sec=45.0)
    assert "Quá thời gian xử lý Windows WinRT OCR" in str(exc_info.value)
    assert secret_b64 not in str(exc_info.value)


def test_b4_b6_b9_server_hard_caps_protected_sheets_and_type_guards(tmp_path):
    """B4, B6, B7, B9, B12, C9, E3: Kẹp trần cứng 15MB/20 trang, chặn sheet Config/Options/Workflow, từ chối vision non-Gemini, JSON hỏng, bool/float, CSRF."""
    from kisorlib.msc_client import list_excel_targets, write_msc_to_excel

    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    wb = openpyxl.Workbook()
    ws_gt = wb.active
    ws_gt.title = "GoiThau"
    ws_gt.append(["TT", "KHLCNT_ID", "Tên gói thầu", "Giá gói thầu", "Ngày đóng thầu", "Mã số thuế NT"])
    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Key", "Value"])
    ws_opt = wb.create_sheet("Options")
    ws_opt.append(["Key", "Value"])
    ws_wf = wb.create_sheet("Workflow")
    ws_wf.append(["Option", "Name", "File"])
    wb.save(data_dir / "DuLieu.xlsx")

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data")

    # 1. B6: list_excel_targets không liệt kê Config/Options/Workflow; ghi/trích vào Config bị chặn
    targets = list_excel_targets(cfg)
    assert [s["name"] for s in targets[0]["sheets"]] == ["GoiThau"]
    with pytest.raises(ValueError, match="sheet cấu hình hệ thống"):
        write_msc_to_excel(cfg, "DuLieu.xlsx", "Config", {"Key": "Hack"})

    small_pdf = tmp_path / "Small.pdf"
    _make_simple_text_pdf(small_pdf, "QD PHE DUYET KHLCNT PL2600112233")
    with pytest.raises(ValueError, match="sheet cấu hình hệ thống"):
        extract_document_to_row(cfg, small_pdf, "DuLieu.xlsx", "Options", provider="gemini", api_key="k")

    # 2. B4: Gửi request max_file_mb=9999 / max_pdf_pages=9999 vẫn bị server kẹp cứng ở 15 MB / 20 trang!
    pdf_25_pages = tmp_path / "Doc25Pages.pdf"
    writer = PdfWriter()
    for _ in range(25):
        writer.add_blank_page(width=200, height=200)
    with pdf_25_pages.open("wb") as f:
        writer.write(f)

    with patch("api.load_config", return_value=cfg):
        r_bypass_pages = client.post(
            "/ai/extract-to-excel-preview",
            headers={"X-AI-API-Key": "k"},
            json={
                "file_path": str(pdf_25_pages),
                "target_filename": "DuLieu.xlsx",
                "target_sheet": "GoiThau",
                "max_file_mb": 9999,
                "max_pdf_pages": 9999,
            },
        )
        assert r_bypass_pages.status_code == 400
        assert "20 trang" in r_bypass_pages.json()["detail"]

        # Chặn non-Gemini chọn vision cho PDF -> 400
        r_non_gemini_vision = client.post(
            "/ai/extract-to-excel-preview",
            headers={"X-AI-API-Key": "k"},
            json={
                "file_path": str(small_pdf),
                "target_filename": "DuLieu.xlsx",
                "target_sheet": "GoiThau",
                "provider": "deepseek",
                "extract_mode": "vision",
            },
        )
        assert r_non_gemini_vision.status_code == 400
        assert "Google Gemini" in r_non_gemini_vision.json()["detail"]

        # E3: Chặn đọc file hệ thống Windows hoặc .env
        r_sys = client.post(
            "/ai/extract-to-excel-preview",
            headers={"X-AI-API-Key": "k"},
            json={
                "file_path": r"C:\Windows\System32\drivers\etc\hosts",
                "target_filename": "DuLieu.xlsx",
                "target_sheet": "GoiThau",
            },
        )
        assert r_sys.status_code == 400

        # C9: Chặn CSRF từ trang web lạ gọi vào loopback (Origin lạ hoặc Sec-Fetch-Site: cross-site) -> 403
        r_csrf_origin = client.post(
            "/msc/push-to-excel",
            headers={"Origin": "https://evil.attacker.example"},
            json={"filename": "DuLieu.xlsx", "sheet_name": "GoiThau", "fields": {"KHLCNT_ID": "PL1"}},
        )
        assert r_csrf_origin.status_code == 403

        r_csrf_fetch = client.post(
            "/msc/push-to-excel",
            headers={"Sec-Fetch-Site": "cross-site"},
            json={"filename": "DuLieu.xlsx", "sheet_name": "GoiThau", "fields": {"KHLCNT_ID": "PL1"}},
        )
        assert r_csrf_fetch.status_code == 403

        # Origin tin cậy từ Tauri WebView hoặc localhost dev vẫn hoạt động bình thường
        r_tauri_ok = client.get("/ai/ocr-status", headers={"Origin": "tauri://localhost"})
        assert r_tauri_ok.status_code == 200

    # 3. JSON AI hỏng -> ValueError (400)
    broken_ai = AiResponse("gemini", "m", "Xin lỗi không có JSON", 10, 5, 15, 0.0, True, True, 50)
    with patch("kisorlib.ai_extract.call_ai", return_value=broken_ai):
        with pytest.raises(ValueError, match="JSON"):
            extract_document_to_row(cfg, small_pdf, "DuLieu.xlsx", "GoiThau", provider="gemini", api_key="k")

    # 4. B7 + B9: OCR > 45.000 ký tự có cảnh báo; bool ở cột giá/ngày bị loại + ghi note; float nguyên ép sang int
    bool_float_ai = AiResponse(
        "deepseek",
        "deepseek-chat",
        json.dumps(
            {
                "doc_type": "TBMT",
                "summary": "Test bool/float",
                "fields": {
                    "KHLCNT_ID": "PL2600555666",
                    "Giá gói thầu": 950000000.0,
                    "Ngày đóng thầu": True,
                    "Mã số thuế NT": False,
                },
            }
        ),
        100,
        40,
        140,
        0.0001,
        True,
        True,
        100,
    )
    long_ocr = {"method": "pypdf_text", "page_count": 10, "text": "A" * 46050, "has_vietnamese_ocr": True, "warnings": []}
    with patch("kisorlib.ai_extract.extract_text_offline", return_value=long_ocr), patch(
        "kisorlib.ai_extract.call_ai", return_value=bool_float_ai
    ):
        ext_res = extract_document_to_row(
            cfg, small_pdf, "DuLieu.xlsx", "GoiThau", provider="deepseek", api_key="k", extract_mode="ocr_text"
        )
    assert ext_res["fields"]["Giá gói thầu"] == 950000000
    assert isinstance(ext_res["fields"]["Giá gói thầu"], int)
    assert "Ngày đóng thầu" not in ext_res["fields"]
    assert "Mã số thuế NT" not in ext_res["fields"]
    assert any("boolean" in n.lower() for n in ext_res["notes"])
    assert any("45,000" in w or "45.000" in w for w in ext_res["warnings"])


def test_b5_b8_e2_e4_append_sparse_headers_formula_guard_and_audit_edge_cases(tmp_path):
    """B5 + B8 + E2 + E4: Append không ghi đè dòng có dữ liệu ở cột sau khoảng trống header, khóa công thức, tỉ/tỷ, Repeat, bỏ qua file backup cũ."""
    from kisorlib.msc_client import write_msc_to_excel

    # E4: Đồng nhất "tỉ" vs "tỷ" không báo lỗi oan
    row_ti = {
        "GoiThau_ID": "G-TI",
        "Giá gói thầu": 1_500_000_000,
        "Giá gói thầu chữ": "Một tỉ năm trăm triệu đồng chẵn",
    }
    assert run_deterministic_package_audit(row_ti, row_ti) == []

    # B5: Header khuyết cột B & C (chỉ có A='TT', D='KHLCNT_ID', E='Tên gói thầu' -> len(col_map)=3 nhưng dữ liệu ở cột D, E và ghi chú ở cột G!)
    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    xlsx_path = data_dir / "SparseHeader.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.cell(row=1, column=1, value="TT")
    ws.cell(row=1, column=4, value="KHLCNT_ID")
    ws.cell(row=1, column=5, value="Tên gói thầu")
    # Dòng 2: cột A..C trống, chỉ có dữ liệu ở cột D (col 4) -> nếu chỉ quét range(1, len(col_map)+1) = 1..3 sẽ tưởng dòng 2 trống và ghi đè!
    ws.cell(row=2, column=4, value="PL2600000001")
    ws.cell(row=2, column=5, value="Gói dữ liệu thật ở cột 4-5")
    # Dòng 3: chỉ có ghi chú ở cột 7 (ngoài vùng header) -> cũng không được phép ghi đè!
    ws.cell(row=3, column=7, value="Ghi chú tay ngoài vùng header")
    wb.save(xlsx_path)

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data")
    res_app = write_msc_to_excel(
        cfg,
        "SparseHeader.xlsx",
        "GoiThau",
        {"KHLCNT_ID": "PL2600000002", "Tên gói thầu": "=HYPERLINK(\"http://evil.example\")"},
    )
    assert res_app["action"] == "appended"
    assert res_app["row_index"] == 4  # Phải ghi vào dòng 4, bảo toàn nguyên vẹn dòng 2 và dòng 3!

    wb_after = openpyxl.load_workbook(xlsx_path)
    ws_after = wb_after["GoiThau"]
    assert ws_after.cell(row=2, column=4).value == "PL2600000001"
    assert ws_after.cell(row=3, column=7).value == "Ghi chú tay ngoài vùng header"
    injected_cell = ws_after.cell(row=4, column=5)
    assert injected_cell.data_type == "s"
    assert injected_cell.quotePrefix is True
    wb_after.close()

    # Cập nhật 1 trường -> cảnh báo các cột cũ giữ nguyên
    res_upd = write_msc_to_excel(
        cfg,
        "SparseHeader.xlsx",
        "GoiThau",
        {"KHLCNT_ID": "PL2600000001"},
        match_column="KHLCNT_ID",
        match_value="PL2600000001",
    )
    assert res_upd["action"] == "updated"
    assert any("giữ nguyên dữ liệu cũ" in w for w in res_upd["warnings"])


def test_b1_mixed_6_digital_and_4_scan_appendix_pages_rescues_all_pages(tmp_path):
    """B1 nâng cao: PDF hỗn hợp 6 trang điện tử đầy đủ (>=150 ký tự/trang) + 4 trang scan phụ lục không bị bỏ sót 4 trang scan."""
    mixed_pdf = tmp_path / "Mixed_6Digital_4Scan.pdf"
    long_digital = (
        "QUYET DINH PHE DUYET KE HOACH LUA CHON NHA THAU MUA SAM VAT TU Y TE NAM 2026 "
        "TAI BENH VIEN DA KHOA TINH VOI DAY DU NOI DUNG DIEN TU TREN TRANG SO "
    )
    spec = [(f"{long_digital}{i}", []) for i in range(1, 7)] + [
        ("", [(900, 1200)]) for _ in range(4)
    ]
    _make_pdf_with_footer_and_images(mixed_pdf, spec)

    ocr_calls = []

    def _fake_winrt(image_paths, preferred_lang="vi"):
        ocr_calls.append(len(image_paths))
        return {
            "language_used": "vi-VN",
            "has_vietnamese": True,
            "pages": [f"PHU LUC SCAN TRANG {7 + idx}" for idx in range(len(image_paths))],
            "text": "",
            "warnings": [],
        }

    with patch("kisorlib.ocr_offline.run_winrt_ocr_on_images", side_effect=_fake_winrt):
        res = extract_text_offline(mixed_pdf)

    assert ocr_calls == [4]  # Chỉ chạy OCR đúng 4 trang scan phụ lục, giữ nguyên 6 trang điện tử
    assert res["method"].startswith("pypdf_mixed+winrt_ocr")
    assert res["page_count"] == 10
    for pno in range(1, 7):
        assert f"--- Trang {pno} ---" in res["text"]
        assert f"TREN TRANG SO {pno}" in res["text"]
    for pno in range(7, 11):
        assert f"--- Trang {pno} ---" in res["text"]
        assert f"PHU LUC SCAN TRANG {pno}" in res["text"]
    assert any("PDF hỗn hợp" in w for w in res["warnings"])


def test_b5_ooxml_chart_drawing_warning_and_e2_repeat_members_audit(tmp_path):
    """B5 + E2 nâng cao:
    - B5: File .xlsx có `xl/charts/chartEx1.xml` hoặc `xl/drawings/drawing1.xml` (openpyxl không nạp vào `_charts`) vẫn kích hoạt cảnh báo đồ họa.
    - E2: Quy trình Repeat (`GoiThau|TCG|GoiThau_ID`) rà soát đúng thành viên được chọn (VD thành viên thứ 2) và rà soát toàn bộ thành viên khi chưa chọn riêng.
    """
    import zipfile as _zf
    from kisorlib.msc_client import write_msc_to_excel

    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    xlsx_path = data_dir / "DuLieuMuaSam.xlsx"

    wb = openpyxl.Workbook()
    ws_opt = wb.active
    ws_opt.title = "Options"
    ws_opt.append(["Key", "Value", "Sheet", "KeyId", "Show", "Type"])
    ws_opt.append([
        "OptRepeat",
        "Tổ chuyên gia",
        "GoiThau <* TCG @ GoiThau_ID",
        "GoiThau_ID|MaTV",
        "{GoiThau_ID} - {Tên gói thầu}|{HoTen} ({ChucVu})",
        "Repeat",
    ])

    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Option", "Key", "Value"])

    ws_wf = wb.create_sheet("Workflow")
    ws_wf.append(["Option", "Name", "File", "Condition"])

    ws_gt = wb.create_sheet("GoiThau")
    ws_gt.append(["TT", "GoiThau_ID", "Tên gói thầu", "Giá gói thầu", "Giá gói thầu chữ"])
    ws_gt.append([1, "MS-REP-01", "Mua sắm máy siêu âm", 500_000_000, "Năm trăm triệu đồng"])

    ws_tcg = wb.create_sheet("TCG")
    ws_tcg.append(["GoiThau_ID", "MaTV", "HoTen", "ChucVu", "Đơn giá thù lao"])
    # Thành viên 1 sạch hoàn toàn
    ws_tcg.append(["MS-REP-01", "TV01", "Nguyễn Văn A", "Tổ trưởng", 5_000_000])
    # Thành viên 2 có lỗi cột giá dạng chuỗi '3.500.000' -> trước đây chỉ rà dòng đầu tiên nên bỏ lọt lỗi của TV02!
    ws_tcg.append(["MS-REP-01", "TV02", "Trần Thị B", "Thành viên", "3.500.000"])
    wb.save(xlsx_path)
    wb.close()

    # Nhúng thêm entry `xl/charts/chartEx1.xml` (biểu đồ Excel 2016+ mà openpyxl không nạp vào ws._charts) vào file .xlsx
    with _zf.ZipFile(xlsx_path, "a") as zf:
        zf.writestr("xl/charts/chartEx1.xml", "<cx:chartSpace xmlns:cx='http://schemas.microsoft.com/office/drawing/2014/chartex'/>")

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data")

    # 1. Kiểm chứng B5: đẩy dữ liệu vào workbook có xl/charts/chartEx1.xml BẮT BUỘC phát cảnh báo biểu đồ
    push_res = write_msc_to_excel(
        cfg,
        "DuLieuMuaSam.xlsx",
        "GoiThau",
        {"GoiThau_ID": "MS-REP-02", "Tên gói thầu": "Gói kiểm tra biểu đồ", "Giá gói thầu": 100_000_000},
    )
    assert any("biểu đồ" in w for w in push_res["warnings"])

    # 2. Kiểm chứng E2 qua API `/ai/audit-package`:
    # 2a) Chọn riêng thành viên 1 ('Nguyễn Văn A (Tổ trưởng)') -> 0 lỗi
    with patch("api.load_config", return_value=cfg):
        r_tv1 = client.post(
            "/ai/audit-package",
            json={
                "option": "OptRepeat",
                "package_label": "MS-REP-01 - Mua sắm máy siêu âm",
                "include_ai": False,
                "repeat_members": ["Nguyễn Văn A (Tổ trưởng)"],
            },
        )
        assert r_tv1.status_code == 200
        b_tv1 = r_tv1.json()
        assert b_tv1["audited_members"] == ["Nguyễn Văn A (Tổ trưởng)"]
        assert b_tv1["issues"] == []

        # 2b) Chọn riêng thành viên 2 ('Trần Thị B (Thành viên)') -> bắt chính xác lỗi chuỗi giá ở TV02!
        r_tv2 = client.post(
            "/ai/audit-package",
            json={
                "option": "OptRepeat",
                "package_label": "MS-REP-01 - Mua sắm máy siêu âm",
                "include_ai": False,
                "repeat_members": ["Trần Thị B (Thành viên)"],
            },
        )
        assert r_tv2.status_code == 200
        b_tv2 = r_tv2.json()
        assert b_tv2["audited_members"] == ["Trần Thị B (Thành viên)"]
        assert any("Đơn giá thù lao" in it["field"] and "3.500.000" in it["message"] for it in b_tv2["issues"])

        # 2c) Không chọn riêng thành viên nào (`repeat_members=[]`) -> rà soát TOÀN BỘ cả 2 thành viên và gắn nhãn `[Trần Thị B (Thành viên)]`!
        r_all = client.post(
            "/ai/audit-package",
            json={
                "option": "OptRepeat",
                "package_label": "MS-REP-01 - Mua sắm máy siêu âm",
                "include_ai": False,
                "repeat_members": [],
            },
        )
        assert r_all.status_code == 200
        b_all = r_all.json()
        assert b_all["audited_rows_count"] == 2
        assert len(b_all["audited_members"]) == 2
        assert any("[Trần Thị B (Thành viên)] Đơn giá thù lao" == it["field"] for it in b_all["issues"])


