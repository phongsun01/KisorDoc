import io
import json
import sys
import unicodedata
import zipfile
from pathlib import Path
from unittest.mock import patch

import docx
import openpyxl
import pytest
from docx.oxml import OxmlElement
from fastapi.testclient import TestClient
from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfWriter
from pypdf.generic import (
    ArrayObject,
    DecodedStreamObject,
    DictionaryObject,
    NameObject,
    NumberObject,
)

import api
from bid_core.extract.co import lap_co
from bid_core.extract.goi import load_goi
from bid_core.extract.kiem import save_lo
from kisorlib.ai_client import AiClientError, AiResponse
from kisorlib.checkpoint import restore_checkpoint
from kisorlib.config import AppConfig
from kisorlib.hsmt_service import (
    extract_hsmt_batch,
    parse_hsmt_package,
    prepare_hsmt_batches,
    preview_hsmt_to_excel_fields,
)
from kisorlib.msc_client import write_msc_to_excel
from kisorlib.ocr_offline import check_winrt_ocr_vi

client = TestClient(api.app)


def _write_unicode_pdf(path: Path, pages: list[list[str]]) -> Path:
    """Tạo PDF có lớp chữ Unicode tiếng Việt thuần bằng pypdf (/Identity-H + /ToUnicode)."""
    writer = PdfWriter()
    chars = sorted({c for pg in pages for ln in pg for c in ln if ord(c) >= 32}) or [" "]
    cid_map = {c: i + 1 for i, c in enumerate(chars)}

    bf_blocks = []
    items = list(cid_map.items())
    for start in range(0, len(items), 100):
        chunk = items[start : start + 100]
        rows = "\n".join(f"<{cid:04X}> <{ord(c):04X}>" for c, cid in chunk)
        bf_blocks.append(f"{len(chunk)} beginbfchar\n{rows}\nendbfchar")

    cmap_stream = DecodedStreamObject()
    cmap_stream.set_data(
        (
            "/CIDInit /ProcSet findresource begin 12 dict begin begincmap "
            "/CMapName /KisorUnicode def /CMapType 2 def "
            "1 begincodespacerange <0001> <FFFF> endcodespacerange\n"
            + "\n".join(bf_blocks)
            + "\nendcmap CMapName currentdict /CMap defineresource pop end end"
        ).encode("ascii")
    )
    cmap_ref = writer._add_object(cmap_stream)

    cid_font = writer._add_object(
        DictionaryObject(
            {
                NameObject("/Type"): NameObject("/Font"),
                NameObject("/Subtype"): NameObject("/CIDFontType2"),
                NameObject("/BaseFont"): NameObject("/Arial"),
                NameObject("/CIDSystemInfo"): DictionaryObject(
                    {
                        NameObject("/Registry"): NameObject("/Adobe"),
                        NameObject("/Ordering"): NameObject("/Identity"),
                        NameObject("/Supplement"): NumberObject(0),
                    }
                ),
                NameObject("/DW"): NumberObject(550),
            }
        )
    )
    font_ref = writer._add_object(
        DictionaryObject(
            {
                NameObject("/Type"): NameObject("/Font"),
                NameObject("/Subtype"): NameObject("/Type0"),
                NameObject("/BaseFont"): NameObject("/Arial"),
                NameObject("/Encoding"): NameObject("/Identity-H"),
                NameObject("/DescendantFonts"): ArrayObject([cid_font]),
                NameObject("/ToUnicode"): cmap_ref,
            }
        )
    )

    for lines in pages:
        page = writer.add_blank_page(width=595, height=842)
        page[NameObject("/Resources")] = DictionaryObject(
            {NameObject("/Font"): DictionaryObject({NameObject("/F1"): font_ref})}
        )
        ops = []
        y = 800
        for ln in lines:
            if ln:
                hx = "".join(f"{cid_map[c]:04X}" for c in ln if c in cid_map)
                ops.append(f"BT /F1 10 Tf 40 {y} Td <{hx}> Tj ET")
            y -= 15
        content = DecodedStreamObject()
        content.set_data("\n".join(ops).encode("ascii"))
        page[NameObject("/Contents")] = writer._add_object(content)

    with path.open("wb") as f:
        writer.write(f)
    return path


def _make_image_pdf(path: Path, page_texts: list[str]) -> Path:
    """Tạo PDF bản scan (chỉ có ảnh bitmap, không có lớp chữ)."""
    font = ImageFont.load_default(size=30)
    imgs = []
    for txt in page_texts:
        im = Image.new("RGB", (1200, 1600), "white")
        draw = ImageDraw.Draw(im)
        y = 60
        for ln in txt.split("\n"):
            draw.text((40, y), ln, fill="black", font=font)
            y += 48
        imgs.append(im)
    imgs[0].save(path, "PDF", resolution=150.0, save_all=True, append_images=imgs[1:])
    return path


def _sample_webform_pages() -> list[list[str]]:
    return [
        # Trang 1 (index 0): Bìa
        [
            "HỒ SƠ MỜI THẦU QUA MẠNG",
            "Số hiệu gói thầu và số E-TBMT: IB2600889900-00",
            "Tên gói thầu: Mua sắm máy X-quang kỹ thuật số năm 2026",
            "Dự án/dự toán mua sắm: Đầu tư trang thiết bị chẩn đoán hình ảnh",
            "Phát hành ngày: 16/12/2026",
            "Ban hành kèm theo quyết định: 456/QĐ-BV ngày 15/12/2026",
        ],
        # Trang 2–6 (index 1..5): Mục lục & Chương I cố định (TOC_PAGES = 6)
        ["MỤC LỤC HỒ SƠ MỜI THẦU", "Chương I. CHỈ DẪN NHÀ THẦU"],
        ["Chương I. CHỈ DẪN NHÀ THẦU (tiếp)", "1. Phạm vi gói thầu mua sắm thiết bị y tế."],
        ["Chương I. CHỈ DẪN NHÀ THẦU (tiếp)", "2. Nguồn vốn ngân sách và quỹ phát triển hoạt động sự nghiệp."],
        ["Chương I. CHỈ DẪN NHÀ THẦU (tiếp)", "3. Tư cách hợp lệ của nhà thầu tham dự thầu."],
        [
            "Chương I. CHỈ DẪN NHÀ THẦU (tiếp)",
            "Hình thức lựa chọn nhà thầu: Đấu thầu rộng rãi qua mạng, phương thức một giai đoạn một túi hồ sơ.",
        ],
        # Trang 7 (index 6): Chương II. E-BDL
        [
            "Chương II. BẢNG DỮ LIỆU ĐẤU THẦU",
            "E-CDNT 1.1 Tên gói thầu: Mua sắm máy X-quang kỹ thuật số năm 2026.",
            "Phương thức lựa chọn nhà thầu: Một giai đoạn một túi hồ sơ.",
            "Phương pháp đánh giá E-HSDT là:",
            "- Đánh giá về kỹ thuật: Sử dụng tiêu chí đạt/không đạt.",
            "- Đánh giá về tài chính: Phương pháp giá thấp nhất.",
            "E-CDNT 18.2",
            "Mã phần Tên phần Giá trị bảo đảm dự thầu (VND)",
            "PP2600507468 Máy X-quang di động kỹ thuật số 65.000.000",
            "E-CDNT 18.4 Thời gian có hiệu lực của bảo đảm dự thầu: ≥ 120 ngày.",
        ],
        # Trang 8 (index 7): Chương III Mục 1 & Mục 2
        [
            "Chương III. TIÊU CHUẨN ĐÁNH GIÁ E-HSDT",
            "Mục 1. Đánh giá tính hợp lệ của E-HSDT",
            "1. Có bảo đảm dự thầu hợp lệ theo quy định tại E-BDL.",
            "2. Không có tên trong hai hoặc nhiều E-HSDT với tư cách là nhà thầu chính.",
            "Mục 2. Tiêu chuẩn đánh giá về năng lực và kinh nghiệm",
            "Doanh thu bình quân hằng năm tối thiểu 5.000.000.000 VND trong 3 năm gần đây.",
        ],
        # Trang 9 (index 8): Chương III Mục 3
        [
            "Mục 3. Tiêu chuẩn đánh giá về kỹ thuật",
            "Sử dụng tiêu chí đạt/không đạt để đánh giá E-HSDT về kỹ thuật.",
            "Mục 4. Tiêu chuẩn đánh giá về tài chính: Phương pháp giá thấp nhất.",
        ],
        # Trang 10 (index 9): Chương IV Mẫu 01
        [
            "Chương IV. BIỂU MẪU MỜI THẦU VÀ DỰ THẦU",
            "Mẫu số 01A. Phạm vi cung cấp hàng hóa: 01 Hệ thống Máy X-quang di động.",
        ],
        # Trang 11 (index 10): Mẫu 02A & Mẫu 04A
        [
            "Mẫu số 02A. Đơn dự thầu trên hệ thống mạng đấu thầu quốc gia.",
            "Mẫu số 04A",
            "BẢO LÃNH DỰ THẦU áp dụng cho nhà thầu độc lập hoặc liên danh.",
        ],
        # Trang 12 (index 11): Chương V & Chương VI
        [
            "Chương V. YÊU CẦU VỀ KỸ THUẬT",
            "Chi tiết yêu cầu kỹ thuật xem tại tệp đính kèm Chương V.",
            "Chương VI. ĐIỀU KIỆN CHUNG CỦA HỢP ĐỒNG",
            "Các điều khoản chung áp dụng theo Mẫu 4A Thông tư 79/2025/TT-BTC.",
        ],
        # Trang 13 (index 12): Chương VII E-ĐKCT
        [
            "Chương VII. ĐIỀU KIỆN CỤ THỂ CỦA HỢP ĐỒNG",
            "E-ĐKC 1.1 Thời gian thực hiện hợp đồng không quá 90 ngày kể từ ngày hợp đồng có hiệu lực.",
            "Tạm ứng hợp đồng: 30% giá trị hợp đồng sau khi có bảo lãnh tạm ứng.",
        ],
    ]


def _make_chuong_v_docx_bytes() -> bytes:
    doc = docx.Document()
    doc.add_heading("CHƯƠNG V. YÊU CẦU VỀ KỸ THUẬT", level=1)
    doc.add_paragraph("Nhà thầu bắt buộc đáp ứng đầy đủ cấu hình và thông số dưới đây.")
    doc.add_paragraph(unicodedata.normalize("NFD", "Thiết bị tương thích hệ thống Philips hoặc hãng khác."))

    rows = [
        (["STT"], ["Nội dung yêu cầu kỹ thuật"]),
        None,
        (["I"], ["YÊU CẦU CHUNG"]),
        (["1"], ["- Hàng hóa mới 100%, sản xuất năm 2026 trở về sau", "- Nguồn điện: 220V, 50/60Hz"]),
        (["II"], ["YÊU CẦU KỸ THUẬT"]),
        (["1"], ["Bộ phát tia X:", "- Công suất tối đa: ≥ 32 kW", "+ Kích thước điểm ảnh: ≤ 140µm"]),
        (["III"], ["YÊU CẦU KHÁC"]),
        (["1"], ["- Bảo hành tối thiểu: 24 tháng kể từ ngày nghiệm thu"]),
    ]
    tbl = doc.add_table(rows=len(rows), cols=2)
    trpr = tbl.rows[0]._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:tblHeader"))

    for i, spec in enumerate(rows):
        r = tbl.rows[i]
        if spec is None:
            merged = r.cells[0].merge(r.cells[1])
            merged.text = "Phần 1: Máy X-quang di động kỹ thuật số"
            continue
        r.cells[0].text = spec[0][0]
        r.cells[1].text = spec[1][0]
        for extra in spec[1][1:]:
            r.cells[1].add_paragraph(extra)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _make_muc_3_docx_bytes() -> bytes:
    doc = docx.Document()
    doc.add_heading("Mục 3. Tiêu chuẩn đánh giá về kỹ thuật", level=1)
    doc.add_paragraph("Đánh giá theo tiêu chí đạt/không đạt đối với tất cả thông số bắt buộc.")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _build_full_ehsmt_package(pkg_dir: Path) -> Path:
    pkg_dir.mkdir(parents=True, exist_ok=True)
    _write_unicode_pdf(pkg_dir / "E-HSMT hồ sơ mời thầu IB2600889900.pdf", _sample_webform_pages())
    with zipfile.ZipFile(pkg_dir / "File_IB2600889900.zip", "w") as zf:
        zf.writestr("Chuong_V_TSKT.docx", _make_chuong_v_docx_bytes())
        zf.writestr("Muc_3_Tieu_chuan_ky_thuat.docx", _make_muc_3_docx_bytes())
    return pkg_dir


def test_parse_and_prepare_full_ehsmt_offline(tmp_path):
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")

    parsed = parse_hsmt_package(pkg_dir, ocr_fallback=False)
    summary = parsed["summary"]

    assert summary["meta"]["ma_tbmt"] == "IB2600889900"
    assert "X-quang" in summary["meta"]["ten_goi_thau"]
    assert len(summary["phan_lo"]) == 1
    assert summary["phan_lo"][0]["code"] == "PP2600507468"
    assert summary["so_dong_tskt"] >= 4
    # Đủ cả 6 chunk đều có khối văn bản
    for chunk_key, block_count in summary["chunk"].items():
        assert block_count > 0, f"Chunk {chunk_key} không có khối nào"

    assert (pkg_dir / "_parsed" / "package.json").is_file()
    assert (pkg_dir / "_parsed" / "blocks.jsonl").is_file()
    assert (pkg_dir / "_parsed" / "tskt_tho.csv").is_file()

    prep = prepare_hsmt_batches(pkg_dir, ngan_sach=20_000)
    assert prep["ma_tbmt"] == "IB2600889900"
    assert prep["pham_vi_mvp"] == "trong_pham_vi"
    assert "Đạt/không đạt" in prep["phuong_phap_danh_gia"]
    assert len(prep["lo"]) >= 6
    assert all("chunk_title" in lo and lo["uoc_tinh_prompt_tokens"] > 0 for lo in prep["lo"])

    est = prep["uoc_tinh_token"]
    assert est["tong_so_lo"] == len(prep["lo"])
    assert est["so_lo_chua_chay"] == len(prep["lo"])
    assert est["so_lo_da_co_ket_qua"] == 0
    assert est["total_tokens_uoc_tinh"] > est["prompt_tokens_uoc_tinh"] > 0


def test_law_fallback_and_schema_validation_without_law_wiki(tmp_path):
    """Đảm bảo co.py và save_lo() chạy ổn định với fallback khi chưa có submodule law-wiki."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prep = prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    flags = lap_co(goi, [])
    # Trong Chương V có chữ "Philips" không kèm "hoặc tương đương" -> phát sinh cờ nhãn hiệu cụ thể
    brand_flags = [f for f in flags if f["loai_co"] == "nhan_hieu_cu_the"]
    assert len(brand_flags) >= 1
    # Không ném lỗi thiếu law-wiki, mà đánh dấu can_cu_da_kiem = False kèm cảnh báo
    assert brand_flags[0]["can_cu_da_kiem"] is False
    assert any(not cc["da_doi_chieu"] for cc in brand_flags[0]["can_cu"])

    # Kiểm tra save_lo nạp đúng bid_core/references/hsmt_extract.schema.json
    first_lo = prep["lo"][0]
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = next(x for x in manifest["lo"] if x["id"] == first_lo["id"])
    first_bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 10)
    exact_quote = goi.khoi[first_bid].van_ban

    valid_payload = {
        "khoi_da_doc": lo_entry["block_ids"],
        "yeu_cau": [
            {
                "nhom": "yeu_cau_chung",
                "noi_dung": "Yêu cầu thử nghiệm từ khối đầu tiên",
                "loai": "bat_buoc",
                "hinh_thuc_nop": "webform",
                "tang_checklist": "A_truoc_dong_thau",
                "block_id": first_bid,
                "quote": exact_quote,
                "do_tin_cay": 0.95,
            }
        ],
        "co_phap_ly": [],
    }
    saved = save_lo(pkg_dir, first_lo["id"], valid_payload)
    assert saved["ok"] is True, saved
    assert saved["quote_khong_khop"] == []

    # Gọi lại prepare_hsmt_batches: số lô đã có kết quả tăng lên 1
    prep_after = prepare_hsmt_batches(pkg_dir)
    assert prep_after["uoc_tinh_token"]["so_lo_da_co_ket_qua"] == 1
    assert prep_after["uoc_tinh_token"]["so_lo_chua_chay"] == prep_after["uoc_tinh_token"]["tong_so_lo"] - 1


def test_scan_pdf_ocr_fallback_renders_png_and_rescues_pages(tmp_path):
    """PDF scan không lớp chữ: tắt fallback -> can_ocr; bật fallback -> pypdfium2 render PNG + OCR cứu được."""
    pkg_no_ocr = tmp_path / "scan_no_ocr"
    pkg_no_ocr.mkdir()
    page_texts = ["\n".join(lines) for lines in _sample_webform_pages()]
    _make_image_pdf(pkg_no_ocr / "E-HSMT hồ sơ mời thầu scan.pdf", page_texts)

    res_off = parse_hsmt_package(pkg_no_ocr, ocr_fallback=False)
    wf_off = res_off["summary"]["tai_lieu"][0]
    assert wf_off["trang_thai"] == "can_ocr"
    assert res_off["ocr_applied"] == []

    pkg_with_ocr = tmp_path / "scan_with_ocr"
    pkg_with_ocr.mkdir()
    _make_image_pdf(pkg_with_ocr / "E-HSMT hồ sơ mời thầu scan.pdf", page_texts)

    rendered_counts = []

    def _fake_ocr_runner(image_paths: list[Path], preferred_lang: str) -> dict:
        # Xác nhận pypdfium2 thực sự đã render các file PNG hợp lệ trên đĩa
        assert preferred_lang == "vi"
        assert all(p.is_file() and p.stat().st_size > 100 for p in image_paths)
        rendered_counts.append(len(image_paths))
        out_pages = []
        for p in image_paths:
            # page_0001.png -> index 0
            pno = int(p.stem.split("_")[1])
            out_pages.append(page_texts[pno - 1])
        return {
            "language_used": "vi-VN",
            "has_vietnamese": True,
            "pages": out_pages,
            "text": "\n".join(out_pages),
            "warnings": [],
        }

    res_on = parse_hsmt_package(
        pkg_with_ocr,
        ocr_fallback=True,
        _ocr_runner=_fake_ocr_runner,
        _ocr_status_checker=lambda: {
            "available": True,
            "has_vietnamese": True,
            "languages": ["vi-VN"],
            "selected_language": "vi-VN",
            "install_hint": "",
        },
    )
    wf_on = res_on["summary"]["tai_lieu"][0]
    assert sum(rendered_counts) == len(page_texts)
    assert wf_on["trang_thai"] == "ok"
    assert wf_on["so_khoi"] > 10
    assert res_on["summary"]["meta"]["ma_tbmt"] == "IB2600889900"
    assert len(res_on["ocr_applied"]) == 1
    assert len(res_on["ocr_applied"][0]["pages_rescued"]) == len(page_texts)


def test_real_winrt_ocr_smoke_on_image_pdf(tmp_path):
    """Kiểm chứng thực tế pypdfium2 + Windows WinRT OCR trên máy hiện tại (nếu WinRT OCR khả dụng)."""
    st = check_winrt_ocr_vi()
    if sys.platform != "win32" or not st.get("available"):
        pytest.skip("Máy không hỗ trợ WinRT OCR")

    pkg_dir = tmp_path / "real_winrt_pkg"
    pkg_dir.mkdir()
    _make_image_pdf(
        pkg_dir / "E-HSMT mời thầu.pdf",
        ["HO SO MOI THAU QUA MANG\nSO E-TBMT IB2600998877\nGOI THAU MUA SAM THIET BI Y TE 2026"],
    )
    res = parse_hsmt_package(pkg_dir, ocr_fallback=True)
    wf = res["summary"]["tai_lieu"][0]
    assert len(res["ocr_applied"]) == 1
    assert res["ocr_applied"][0]["pages_rescued"] == [1]
    assert wf["trang_thai"] == "ok"
    assert wf["so_khoi"] >= 1


def test_hsmt_api_endpoints_and_loopback_guard(tmp_path):
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")

    # Gọi /hsmt/prepare trước khi parse -> 400
    r_early = client.post("/hsmt/prepare", json={"pkg_dir": str(pkg_dir)})
    assert r_early.status_code == 400
    assert "chưa được parse" in r_early.json()["detail"]

    # Gọi /hsmt/parse -> 200
    r_parse = client.post(
        "/hsmt/parse",
        json={"pkg_dir": str(pkg_dir), "ocr_fallback": False},
    )
    assert r_parse.status_code == 200
    body_parse = r_parse.json()
    assert body_parse["summary"]["meta"]["ma_tbmt"] == "IB2600889900"

    # Gọi /hsmt/prepare -> 200
    r_prep = client.post(
        "/hsmt/prepare",
        json={"pkg_dir": str(pkg_dir), "ngan_sach": 25_000},
    )
    assert r_prep.status_code == 200
    body_prep = r_prep.json()
    assert body_prep["ma_tbmt"] == "IB2600889900"
    assert body_prep["uoc_tinh_token"]["tong_so_lo"] >= 6

    # Tham số không hợp lệ -> 400
    r_bad = client.post("/hsmt/prepare", json={"pkg_dir": str(pkg_dir), "ngan_sach": 500})
    assert r_bad.status_code == 400

    # Chặn non-loopback IP -> 403
    with patch("fastapi.Request.client", new_callable=lambda: property(lambda self: type("C", (), {"host": "203.0.113.9"})())):
        r_forbidden_parse = client.post("/hsmt/parse", json={"pkg_dir": str(pkg_dir)})
        r_forbidden_prep = client.post("/hsmt/prepare", json={"pkg_dir": str(pkg_dir)})
        assert r_forbidden_parse.status_code == 403
        assert r_forbidden_prep.status_code == 403


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 2: Tests cho extract_hsmt_batch (BYOK + Self-correction + API)
# ──────────────────────────────────────────────────────────────────────────────


def _fake_ai_resp(text: str, p_tok: int = 1200, c_tok: int = 300, cost: float = 0.0005) -> AiResponse:
    return AiResponse(
        provider="gemini",
        model="gemini-2.5-flash",
        text=text,
        prompt_tokens=p_tok,
        completion_tokens=c_tok,
        total_tokens=p_tok + c_tok,
        estimated_cost_usd=cost,
        cost_known=True,
        is_cloud=True,
        latency_ms=850,
    )


def test_extract_batch_clean_fenced_json_and_cache_skip(tmp_path):
    """Lần 1 bóc sạch markdown ```json``` + đổi `co` -> `co_phap_ly`; gọi lại không force thì dùng cache (0 token)."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prep = prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = manifest["lo"][0]
    lo_id = lo_entry["id"]
    bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 10)
    quote = goi.khoi[bid].van_ban

    llm_reply = "```json\n" + json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": quote,
                    "noi_dung": "Yêu cầu trích từ lô đầu tiên",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                    "hinh_thuc_nop": "webform",
                    "do_tin_cay": 0.96,
                }
            ],
            "co": [],  # kiểm tra tự chuẩn hóa sang co_phap_ly
        },
        ensure_ascii=False,
    ) + "\n```"

    with patch("kisorlib.hsmt_service.call_ai", return_value=_fake_ai_resp(llm_reply)) as mock_ai:
        res1 = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="test-key")
        assert mock_ai.call_count == 1
        assert res1["ok"] is True
        assert res1["skipped_cached"] is False
        assert res1["attempts"] == 1
        assert res1["save_result"]["so_yeu_cau"] == 1
        assert res1["save_result"]["so_quote_khop"] if "so_quote_khop" in res1["save_result"] else True
        assert res1["save_result"]["so_quote_khong_khop"] == 0
        assert res1["usage"]["total_tokens"] == 1500

        # Gọi lần 2 (force=False): không tốn thêm lượt call_ai
        res2 = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="test-key", force=False)
        assert mock_ai.call_count == 1
        assert res2["skipped_cached"] is True
        assert res2["usage"]["total_tokens"] == 0


def test_extract_batch_self_correction_json_and_schema_errors(tmp_path):
    """Vòng 1 lỗi cú pháp JSON -> Vòng 2 sai enum JSON Schema -> Vòng 3 hợp lệ; cộng dồn đúng token/chi phí."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = manifest["lo"][0]
    lo_id = lo_entry["id"]
    bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 10)
    quote = goi.khoi[bid].van_ban

    bad_json_reply = '{"khoi_da_doc": ["WF:1.1"], "yeu_cau": [ CHƯA ĐÓNG NGOẶC'
    bad_schema_reply = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": quote,
                    "noi_dung": "Sai enum nhóm",
                    "nhom": "nhom_khong_ton_tai",
                    "loai": "bat_buoc",
                }
            ],
        },
        ensure_ascii=False,
    )
    clean_reply = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": quote,
                    "noi_dung": "Đã sửa đúng enum nhóm",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
            "co_phap_ly": [],
        },
        ensure_ascii=False,
    )

    side_effects = [
        _fake_ai_resp(bad_json_reply, p_tok=1000, c_tok=200, cost=0.0004),
        _fake_ai_resp(bad_schema_reply, p_tok=1100, c_tok=250, cost=0.0005),
        _fake_ai_resp(clean_reply, p_tok=1200, c_tok=300, cost=0.0006),
    ]

    with patch("kisorlib.hsmt_service.call_ai", side_effect=side_effects) as mock_ai:
        res = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k", max_retries=2)
        assert mock_ai.call_count == 3
        assert res["attempts"] == 3
        assert [a["status"] for a in res["attempts_log"]] == ["json_error", "schema_error", "clean"]
        assert res["usage"]["prompt_tokens"] == 3300
        assert res["usage"]["completion_tokens"] == 750
        assert res["usage"]["estimated_cost_usd"] == pytest.approx(0.0015)


def test_extract_batch_self_correction_quote_mismatch_and_unread_blocks(tmp_path):
    """Vòng 1 bị lệch quote + sót khoi_da_doc -> prompt sửa gửi kèm nguyên văn khối -> Vòng 2 khớp 100%."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = next(x for x in manifest["lo"] if len(x["block_ids"]) >= 2)
    lo_id = lo_entry["id"]
    bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 12)
    exact_quote = goi.khoi[bid].van_ban

    round1_reply = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"][:-1],  # cố tình bỏ sót 1 khối cuối
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": "Câu này do LLM tự diễn giải không có trong văn bản gốc của khối",
                    "noi_dung": "Yêu cầu bị lệch quote",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
            "co_phap_ly": [],
        },
        ensure_ascii=False,
    )
    round2_reply = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": exact_quote,
                    "noi_dung": "Yêu cầu đã sửa đúng nguyên văn quote",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
            "co_phap_ly": [],
        },
        ensure_ascii=False,
    )

    prompts_sent: list[str] = []

    def _mock_call_ai(**kwargs):
        prompts_sent.append(kwargs["prompt"])
        if len(prompts_sent) == 1:
            return _fake_ai_resp(round1_reply)
        return _fake_ai_resp(round2_reply)

    with patch("kisorlib.hsmt_service.call_ai", side_effect=_mock_call_ai):
        res = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k", max_retries=2)

    assert len(prompts_sent) == 2
    # Xác nhận prompt tự sửa ở vòng 2 gửi kèm nguyên văn thật của khối [bid] để LLM chép lại
    assert f"[{bid}] {exact_quote}" in prompts_sent[1]
    assert res["attempts"] == 2
    assert res["save_result"]["so_quote_khong_khop"] == 0
    assert res["save_result"]["so_khoi_chua_xac_nhan_doc"] == 0
    assert res["warnings"] == []


def test_extract_batch_preserves_best_saved_if_retry_breaks_json(tmp_path):
    """Nếu vòng 1 qua schema (có 1 quote lệch) nhưng vòng 2 tự sửa lại trả JSON hỏng -> giữ lại bản vòng 1 (needs_review)."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "Goi_Du_Thao_Chua_Co_Ma_IB")
    # Xóa dòng mã IB trên bìa bằng cách dùng gói không có mã IB trong meta vẫn chạy qua schema
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    # Giả lập package.json chưa có mã IB để kiểm tra luôn schema cho phép tên thư mục tự do
    pkg_json_path = pkg_dir / "_parsed" / "package.json"
    pkg_meta = json.loads(pkg_json_path.read_text(encoding="utf-8"))
    pkg_meta["meta"]["ma_tbmt"] = ""
    pkg_json_path.write_text(json.dumps(pkg_meta, ensure_ascii=False, indent=2), encoding="utf-8")
    prepare_hsmt_batches(pkg_dir)

    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = manifest["lo"][0]
    lo_id = lo_entry["id"]
    bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 10)

    round1_ok_but_bad_quote = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": "Trích dẫn bị sai một vài chữ không có trong khối gốc",
                    "noi_dung": "Yêu cầu vẫn giữ được nhờ best_saved",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
        ensure_ascii=False,
    )
    round2_broken = "Xin lỗi, tôi không thể xuất JSON..."

    with patch(
        "kisorlib.hsmt_service.call_ai",
        side_effect=[_fake_ai_resp(round1_ok_but_bad_quote), _fake_ai_resp(round2_broken)],
    ):
        res = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k", max_retries=1)

    assert res["ok"] is True
    assert res["ma_tbmt"] == "Goi_Du_Thao_Chua_Co_Ma_IB"
    assert res["save_result"]["so_yeu_cau"] == 1
    assert res["save_result"]["so_quote_khong_khop"] == 1
    assert any("giữ lại kết quả hợp lệ tốt nhất" in w for w in res["warnings"])
    assert (pkg_dir / "_parsed" / "extract" / "llm" / f"{lo_id}.json").is_file()


def test_hsmt_extract_batch_api_endpoint_and_errors(tmp_path):
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    client.post("/hsmt/parse", json={"pkg_dir": str(pkg_dir), "ocr_fallback": False})
    prep = client.post("/hsmt/prepare", json={"pkg_dir": str(pkg_dir)}).json()
    lo_id = prep["lo"][0]["id"]

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo_entry = manifest["lo"][0]
    bid = next(b for b in lo_entry["block_ids"] if len(goi.khoi[b].van_ban) >= 10)

    clean_reply = json.dumps(
        {
            "khoi_da_doc": lo_entry["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": goi.khoi[bid].van_ban,
                    "noi_dung": "Yêu cầu qua API /hsmt/extract-batch",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
        ensure_ascii=False,
    )

    with patch("kisorlib.hsmt_service.call_ai", return_value=_fake_ai_resp(clean_reply)):
        r_ok = client.post(
            "/hsmt/extract-batch",
            headers={"X-AI-API-Key": "secret-key"},
            json={"pkg_dir": str(pkg_dir), "lo": lo_id, "provider": "gemini"},
        )
        assert r_ok.status_code == 200
        assert r_ok.json()["ok"] is True
        assert r_ok.json()["save_result"]["so_yeu_cau"] == 1

    # Khi provider báo lỗi 401 -> API trả đúng 401
    with patch(
        "kisorlib.hsmt_service.call_ai",
        side_effect=AiClientError("API Key không hợp lệ", status_code=401),
    ):
        r_401 = client.post(
            "/hsmt/extract-batch",
            headers={"X-AI-API-Key": "wrong-key"},
            json={"pkg_dir": str(pkg_dir), "lo": lo_id, "provider": "gemini", "force": True},
        )
        assert r_401.status_code == 401

    # Chặn non-loopback IP -> 403
    with patch("fastapi.Request.client", new_callable=lambda: property(lambda self: type("C", (), {"host": "203.0.113.9"})())):
        r_403 = client.post("/hsmt/extract-batch", json={"pkg_dir": str(pkg_dir), "lo": lo_id})
        assert r_403.status_code == 403


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 3: Tests cho /hsmt/check, /hsmt/result & Xuất TSKT_SO_SANH.xlsx / HTML
# ──────────────────────────────────────────────────────────────────────────────


def test_hsmt_check_export_excel_html_and_get_result(tmp_path):
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")

    # 1. Trước khi parse: /hsmt/result trả exists=False, has_parsed=False
    r_init = client.get("/hsmt/result", params={"pkg_dir": str(pkg_dir)})
    assert r_init.status_code == 200
    assert r_init.json()["exists"] is False
    assert r_init.json()["has_parsed"] is False

    # Gọi /hsmt/check khi chưa prepare -> 400
    assert client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)}).status_code == 400

    # 2. Sau khi parse & prepare: /hsmt/result trả exists=False, has_parsed=True, has_prepared=True
    client.post("/hsmt/parse", json={"pkg_dir": str(pkg_dir), "ocr_fallback": False})
    prep = client.post("/hsmt/prepare", json={"pkg_dir": str(pkg_dir)}).json()

    r_mid = client.get("/hsmt/result", params={"pkg_dir": str(pkg_dir)})
    assert r_mid.status_code == 200
    assert r_mid.json()["exists"] is False
    assert r_mid.json()["has_parsed"] is True
    assert r_mid.json()["has_prepared"] is True
    assert r_mid.json()["parsed_summary"]["meta"]["ma_tbmt"] == "IB2600889900"

    # 3. Trích xuất 1 lô kỹ thuật có thông số để kiểm tra trọn luồng xuất TSKT_SO_SANH.xlsx
    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    tskt_lo = next(x for x in manifest["lo"] if x["chunk"] == "05_chuong_v_tskt")
    bid = next(b for b in tskt_lo["block_ids"] if "32 kW" in goi.khoi[b].van_ban)
    quote = goi.khoi[bid].van_ban

    tskt_reply = json.dumps(
        {
            "khoi_da_doc": tskt_lo["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": quote,
                    "noi_dung": "Công suất tối đa bộ phát tia X tối thiểu 32 kW",
                    "nhom": "ky_thuat",
                    "loai": "ky_thuat_cot_loi",
                    "phan_lo": "PP2600507468",
                    "hang_muc": "Máy X-quang di động kỹ thuật số",
                    "hinh_thuc_nop": "khong_nop",
                    "tang_checklist": "A_truoc_dong_thau",
                    "do_tin_cay": 0.95,
                    "thong_so": [
                        {
                            "tham_so": "Công suất tối đa",
                            "toan_tu": ">=",
                            "gia_tri": "32",
                            "don_vi": "kW",
                            "quote": quote,
                            "nhom_yc": "ky_thuat",
                            "bo_phan": "Bộ phát tia X",
                        }
                    ],
                }
            ],
            "co_phap_ly": [],
        },
        ensure_ascii=False,
    )

    with patch("kisorlib.hsmt_service.call_ai", return_value=_fake_ai_resp(tskt_reply)):
        client.post(
            "/hsmt/extract-batch",
            headers={"X-AI-API-Key": "k"},
            json={"pkg_dir": str(pkg_dir), "lo": tskt_lo["id"], "provider": "gemini"},
        )

    # 4. Gọi POST /hsmt/check -> xuất ket_qua.json, TSKT_SO_SANH.xlsx, TOM_TAT.html
    r_chk = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r_chk.status_code == 200
    chk = r_chk.json()
    assert chk["ok"] is True
    assert chk["exists"] is True
    assert chk["thong_ke"]["so_yeu_cau"] == 1
    assert chk["thong_ke"]["so_thong_so"] == 1
    assert chk["thong_ke"]["so_can_xem"] >= 1  # có cờ nhãn hiệu Philips
    assert any(c["loai_co"] == "nhan_hieu_cu_the" and "Nhãn hiệu" in c["loai_co_ten"] for c in chk["co"])
    # Checklist có cả mục tầng C từ Mục 1 Chương III webform và tầng A từ yêu cầu vừa trích
    tangs = {item["tang"] for item in chk["checklist"]}
    assert "C_loai_thang" in tangs
    assert "A_truoc_dong_thau" in tangs

    xlsx_path = Path(chk["files"]["tskt_xlsx"])
    html_path = Path(chk["files"]["tom_tat_html"])
    assert xlsx_path.is_file()
    assert html_path.is_file() and html_path.stat().st_size > 200

    wb = openpyxl.load_workbook(xlsx_path)
    for expected_sheet in ("Can_xem", "Checklist_NopThau", "Audit_LamRo_HSMT", "TSKT_SoSanh", "Yeu_cau"):
        assert expected_sheet in wb.sheetnames
    wb.close()

    # 5. Gọi lại GET /hsmt/result -> đọc đúng ket_qua.json đã lưu
    r_after = client.get("/hsmt/result", params={"pkg_dir": str(pkg_dir)})
    assert r_after.status_code == 200
    assert r_after.json()["exists"] is True
    assert r_after.json()["thong_ke"]["so_yeu_cau"] == 1

    # 6. Chặn non-loopback IP -> 403
    with patch("fastapi.Request.client", new_callable=lambda: property(lambda self: type("C", (), {"host": "203.0.113.9"})())):
        assert client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)}).status_code == 403
        assert client.get("/hsmt/result", params={"pkg_dir": str(pkg_dir)}).status_code == 403


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 4: Tests cho Liên thông Excel KisorDoc + Checkpoint Undo byte-exact
# ──────────────────────────────────────────────────────────────────────────────


def test_hsmt_excel_preview_push_and_checkpoint_undo(tmp_path):
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    # Thêm dòng Giá gói thầu, KHLCNT_ID, Chủ đầu tư vào E-BDL để kiểm tra ép số + đọc chữ
    pages = _sample_webform_pages()
    pages[6].extend(
        [
            "Chủ đầu tư: Bệnh viện Đa khoa Tỉnh Quảng Ninh.",
            "Mã kế hoạch LCNT: PL2600778899.",
            "Giá gói thầu: 1.850.000.000 VND.",
            "Loại hợp đồng: Hợp đồng trọn gói.",
        ]
    )
    _write_unicode_pdf(pkg_dir / "E-HSMT hồ sơ mời thầu IB2600889900.pdf", pages)

    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    # Dựng thư mục dự án KisorDoc tạm với sheet GoiThau thực tế
    proj_dir = tmp_path / "KisorProject"
    data_dir = proj_dir / "1. Data"
    data_dir.mkdir(parents=True)
    xlsx_file = data_dir / "DuLieuMuaSam.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(
        [
            "TT",
            "KHLCNT_ID",
            "GoiThau_HTDT",
            "Tên gói thầu",
            "Chủ đầu tư",
            "Phần gói thầu",
            "Giá gói thầu",
            "Giá gói thầu chữ",
            "Hình thức LCNT",
            "Phương thức đấu thầu",
            "Hình thức hợp đồng",
            "Thời gian thực hiện HĐ",
            "QĐ phê duyệt HSMT",
            "Ngày QĐ phê duyệt HSMT",
            "Đăng tải TBMT",
            "Ngày Đăng tải TBMT",
            "Tạm ứng",
        ]
    )
    wb.save(xlsx_file)
    wb.close()
    original_bytes = xlsx_file.read_bytes()

    cfg = AppConfig(ProjectPath=str(proj_dir))
    preview = preview_hsmt_to_excel_fields(
        cfg=cfg,
        pkg_dir=pkg_dir,
        target_filename="DuLieuMuaSam.xlsx",
        target_sheet="GoiThau",
    )

    assert preview["ok"] is True
    f = preview["fields"]
    assert f["Đăng tải TBMT"] == "IB2600889900"
    assert f["KHLCNT_ID"] == "PL2600778899"
    assert "X-quang" in f["Tên gói thầu"]
    assert "Bệnh viện Đa khoa" in f["Chủ đầu tư"]
    assert f["Giá gói thầu"] == 1850000000
    assert "tỷ tám trăm năm mươi triệu" in f["Giá gói thầu chữ"].lower()
    assert f["Hình thức LCNT"] == "Đấu thầu rộng rãi"
    assert f["GoiThau_HTDT"] == "DTRR"
    assert f["Phương thức đấu thầu"] == "Một giai đoạn một túi hồ sơ"
    assert f["Hình thức hợp đồng"] == "Trọn gói"
    assert f["QĐ phê duyệt HSMT"] == "456/QĐ-BV"
    assert f["Ngày QĐ phê duyệt HSMT"] == "15/12/2026"
    assert f["Ngày Đăng tải TBMT"] == "16/12/2026"
    assert "PP2600507468" in f["Phần gói thầu"]
    assert preview["suggested_match_column"] == "Đăng tải TBMT"
    assert preview["suggested_match_value"] == "IB2600889900"

    # Kiểm tra qua endpoint POST /hsmt/excel-preview + chặn non-loopback
    with patch("api.load_config", return_value=cfg):
        r_prev = client.post(
            "/hsmt/excel-preview",
            json={
                "pkg_dir": str(pkg_dir),
                "target_filename": "DuLieuMuaSam.xlsx",
                "target_sheet": "GoiThau",
            },
        )
        assert r_prev.status_code == 200
        assert r_prev.json()["fields"]["Giá gói thầu"] == 1850000000

    with patch("fastapi.Request.client", new_callable=lambda: property(lambda self: type("C", (), {"host": "203.0.113.9"})())):
        r_403 = client.post(
            "/hsmt/excel-preview",
            json={
                "pkg_dir": str(pkg_dir),
                "target_filename": "DuLieuMuaSam.xlsx",
                "target_sheet": "GoiThau",
            },
        )
        assert r_403.status_code == 403

    # Đẩy vào Excel qua write_msc_to_excel (chụp Checkpoint) rồi Hoàn tác byte-exact
    push_res = write_msc_to_excel(
        cfg=cfg,
        filename="DuLieuMuaSam.xlsx",
        sheet_name="GoiThau",
        fields=f,
    )
    assert push_res["ok"] is True
    assert push_res["action"] == "appended"
    assert push_res["row_index"] == 2
    assert push_res["checkpoint_id"]

    wb_after = openpyxl.load_workbook(xlsx_file)
    ws_after = wb_after["GoiThau"]
    assert ws_after.cell(row=2, column=1).value == 1  # TT tự tăng
    assert ws_after.cell(row=2, column=2).value == "PL2600778899"
    assert ws_after.cell(row=2, column=7).value == 1850000000
    wb_after.close()

    undo_res = restore_checkpoint(push_res["checkpoint_id"], cfg.checkpoint_path)
    assert undo_res["ok"] is True
    assert xlsx_file.read_bytes() == original_bytes
