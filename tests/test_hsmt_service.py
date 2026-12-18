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


# ──────────────────────────────────────────────────────────────────────────────
# Giai đoạn 5: Regression & Unit Tests cho toàn bộ lỗi A1-A3, D1-D15
# ──────────────────────────────────────────────────────────────────────────────


def test_a1_a3_rerun_check_preserves_user_filled_columns_and_blocks_formula_injection(tmp_path):
    """A1 + A3: Chạy lại Tổng hợp (/hsmt/check) giữ nguyên toàn bộ cột người dùng đã điền ở cả 4 sheet + tạo .prev.xlsx + chặn Formula Injection."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    tskt_lo = next(x for x in manifest["lo"] if x["chunk"] == "05_chuong_v_tskt")
    bid = next(b for b in tskt_lo["block_ids"] if "32 kW" in goi.khoi[b].van_ban)
    quote = goi.khoi[bid].van_ban

    # Cố tình đưa chuỗi bắt đầu bằng '=HYPERLINK(...)' và '@SUM(...)' vào noi_dung/gia_tri để kiểm tra chống Formula Injection (A3)
    payload_lo = {
        "khoi_da_doc": tskt_lo["block_ids"],
        "yeu_cau": [
            {
                "block_id": bid,
                "quote": quote,
                "noi_dung": '=HYPERLINK("http://evil.example","Click")',
                "nhom": "ky_thuat",
                "loai": "ky_thuat_cot_loi",
                "phan_lo": "PP2600507468",
                "hinh_thuc_nop": "khong_nop",
                "tang_checklist": "A_truoc_dong_thau",
                "do_tin_cay": 0.65,  # < 0.8 -> vào cả Can_xem và Can_xem_lai để kiểm tra giữ quyết định!
                "thong_so": [
                    {
                        "tham_so": "@SUM(1,2) Công suất tối đa",
                        "toan_tu": ">=",
                        "gia_tri": "=cmd|' /C calc'!A0",
                        "don_vi": "kW",
                        "quote": quote,
                        "nhom_yc": "ky_thuat",
                    }
                ],
            }
        ],
        "co_phap_ly": [],
    }
    assert save_lo(pkg_dir, tskt_lo["id"], payload_lo)["ok"] is True

    r1 = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r1.status_code == 200
    xlsx_p = Path(r1.json()["files"]["tskt_xlsx"])

    # A3: Tuyệt đối KHÔNG có bất kỳ thẻ công thức <f> nào trong toàn bộ các worksheet XML của TSKT_SO_SANH.xlsx!
    with zipfile.ZipFile(xlsx_p, "r") as zf:
        for member in zf.namelist():
            if member.startswith("xl/worksheets/sheet") and member.endswith(".xml"):
                xml_txt = zf.read(member).decode("utf-8")
                assert "<f>" not in xml_txt and "<f " not in xml_txt

    # Giả lập người dùng mở Excel điền:
    # - Quyết định ở Can_xem (cột I = col 9, dòng 4)
    # - Phụ trách, Trạng thái, Hạn ở Checklist_NopThau (cột G, H, I = col 7, 8, 9, dòng 2)
    # - Đề xuất chào thầu & Đánh giá ở TSKT_SoSanh (cột L, M = col 12, 13, dòng 2)
    # - Quyết định ở Can_xem_lai (cột H = col 8, dòng 2)
    wb_edit = openpyxl.load_workbook(xlsx_p)
    wb_edit["Can_xem"].cell(row=4, column=9, value="Đúng: đã đối chiếu")
    wb_edit["Checklist_NopThau"].cell(row=2, column=7, value="Nguyễn Văn A")
    wb_edit["Checklist_NopThau"].cell(row=2, column=8, value="[x] Đã chuẩn bị")
    wb_edit["Checklist_NopThau"].cell(row=2, column=9, value="20/12/2026")
    wb_edit["TSKT_SoSanh"].cell(row=2, column=12, value="Siemens Mobilett Elara Max - 35 kW (Trang 12 Catalô)")
    wb_edit["TSKT_SoSanh"].cell(row=2, column=13, value="Đạt")
    wb_edit["Can_xem_lai"].cell(row=2, column=8, value="Hỏi CĐT: Xác nhận thông số")
    wb_edit.save(xlsx_p)
    wb_edit.close()

    # Trích thêm 1 lô khác đứng TRƯỚC lô kỹ thuật (làm đổi số thứ tự Mã YC YC-0001 -> YC-0002!) rồi chạy lại Tổng hợp (/hsmt/check)
    ebdl_lo = next(x for x in manifest["lo"] if x["chunk"] == "01_e_bdl")
    ebdl_bid = next(b for b in ebdl_lo["block_ids"] if len(goi.khoi[b].van_ban) >= 12)
    save_lo(
        pkg_dir,
        ebdl_lo["id"],
        {
            "khoi_da_doc": ebdl_lo["block_ids"],
            "yeu_cau": [
                {
                    "block_id": ebdl_bid,
                    "quote": goi.khoi[ebdl_bid].van_ban,
                    "noi_dung": "Yêu cầu bổ sung từ E-BDL làm dịch số thứ tự YC",
                    "nhom": "bao_dam_du_thau",
                    "loai": "bat_buoc",
                }
            ],
        },
    )

    r2 = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r2.status_code == 200
    assert xlsx_p.with_name("TSKT_SO_SANH.prev.xlsx").is_file()

    wb_re = openpyxl.load_workbook(xlsx_p, data_only=True)
    # Kiểm tra cả 4 sheet đều giữ nguyên phần người dùng đã điền dù đã thêm lô mới!
    cx_decisions = [
        wb_re["Can_xem"].cell(row=r, column=9).value
        for r in range(4, wb_re["Can_xem"].max_row + 1)
    ]
    assert "Đúng: đã đối chiếu" in cx_decisions

    cl_rows = list(wb_re["Checklist_NopThau"].iter_rows(min_row=2, values_only=True))
    assert any(r[6] == "Nguyễn Văn A" and r[7] == "[x] Đã chuẩn bị" and r[8] == "20/12/2026" for r in cl_rows)

    ts_rows = list(wb_re["TSKT_SoSanh"].iter_rows(min_row=2, values_only=True))
    assert any("Siemens Mobilett" in str(r[11]) and r[12] == "Đạt" for r in ts_rows)

    cxl_rows = list(wb_re["Can_xem_lai"].iter_rows(min_row=2, values_only=True))
    assert any(r[7] == "Hỏi CĐT: Xác nhận thông số" for r in cxl_rows)
    wb_re.close()


def test_a2_d6_reparse_invalidates_stale_batch_cache_and_corrupt_cache_handled(tmp_path):
    """A2 + D6: Chia lô lại / parse lại làm đổi nội dung lô -> cache cũ không được dùng lại lặng lẽ; file JSON hỏng trả lỗi 400 rõ ràng."""
    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir, ngan_sach=25_000)

    goi = load_goi(pkg_dir)
    manifest = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo0 = manifest["lo"][0]
    lo_id = lo0["id"]
    bid = next(b for b in lo0["block_ids"] if len(goi.khoi[b].van_ban) >= 10)

    reply1 = json.dumps(
        {
            "khoi_da_doc": lo0["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid,
                    "quote": goi.khoi[bid].van_ban,
                    "noi_dung": "Yêu cầu bản 1",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
        ensure_ascii=False,
    )

    with patch("kisorlib.hsmt_service.call_ai", return_value=_fake_ai_resp(reply1)) as mock_ai:
        res1 = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k")
        assert res1["skipped_cached"] is False
        assert mock_ai.call_count == 1

        # Cùng nội dung -> dùng cache
        res_cached = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k")
        assert res_cached["skipped_cached"] is True
        assert mock_ai.call_count == 1

    # Bây giờ thay đổi nội dung PDF webform và parse + prepare lại (mã lô vẫn là '01_e_bdl__1' nhưng nội dung khối đã đổi!)
    modified_pages = _sample_webform_pages()
    modified_pages[6].append("E-CDNT 19.1 Yêu cầu bổ sung mới sau khi sửa HSMT: hiệu lực E-HSDT ≥ 150 ngày.")
    _write_unicode_pdf(pkg_dir / "E-HSMT hồ sơ mời thầu IB2600889900.pdf", modified_pages)
    parse_hsmt_package(pkg_dir, ocr_fallback=False)

    # D6: Nếu chưa chạy prepare lại mà bấm /hsmt/check khi file llm/<lo>.json lệch nội dung hoặc hỏng -> trả 400 thân thiện (không 500 KeyError)
    llm_file = pkg_dir / "_parsed" / "extract" / "llm" / f"{lo_id}.json"
    llm_file.write_text("{ JSON_BI_HONG ", encoding="utf-8")
    r_corrupt_chk = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r_corrupt_chk.status_code == 400
    assert "bị hỏng JSON" in r_corrupt_chk.json()["detail"]

    # Chạy prepare_hsmt_batches lại: file cache cũ/hỏng phải được dọn sang _stale, da_co_ket_qua = False!
    prep_new = prepare_hsmt_batches(pkg_dir, ngan_sach=25_000)
    assert prep_new["uoc_tinh_token"]["so_lo_da_co_ket_qua"] == 0
    goi_new = load_goi(pkg_dir)
    man_new = json.loads((pkg_dir / "_parsed" / "extract" / "manifest.json").read_text(encoding="utf-8"))
    lo0_new = next(x for x in man_new["lo"] if x["id"] == lo_id)
    bid_new = next(b for b in lo0_new["block_ids"] if len(goi_new.khoi[b].van_ban) >= 10)
    reply2 = json.dumps(
        {
            "khoi_da_doc": lo0_new["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid_new,
                    "quote": goi_new.khoi[bid_new].van_ban,
                    "noi_dung": "Yêu cầu bản 2 mới",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
        ensure_ascii=False,
    )
    with patch("kisorlib.hsmt_service.call_ai", return_value=_fake_ai_resp(reply2)) as mock_ai2:
        res_re = extract_hsmt_batch(pkg_dir, lo_id, provider="gemini", api_key="k", force=False)
        assert res_re["skipped_cached"] is False
        assert mock_ai2.call_count == 1


def test_d1_d4_d7_zip_security_corrupt_webform_and_inverted_markers(tmp_path):
    """D1 + D4 + D7: Zip-slip, zip bomb, zip mật khẩu và PDF webform hỏng không làm sập /hsmt/parse; cảnh báo đoán file PDF & mốc chương ngược."""
    from bid_core.parser import attachments as att_mod
    from bid_core.parser.egp import detect_sections_with_warnings

    pkg_dir = tmp_path / "Pkg_EdgeCases"
    pkg_dir.mkdir()

    # D4: Tên PDF không có chữ 'mời thầu' và nội dung PDF bị hỏng hoàn toàn
    (pkg_dir / "Tai_lieu_khac.pdf").write_bytes(b"%PDF-1.4 CORRUPTED STREAM DATA")

    # D1: Zip thứ 1 có đường dẫn zip-slip '../../EvilSlip.docx' -> chỉ giải nén lấy basename an toàn bên trong attachments_extracted
    with zipfile.ZipFile(pkg_dir / "File_1_Slip.zip", "w") as zf:
        zf.writestr("../../EvilSlip_Chuong_V.docx", _make_chuong_v_docx_bytes())

    # D1: Zip thứ 2 đặt mật khẩu thật ở header nhị phân PKZIP (bit 0 của general purpose flag ở cả local & central header)
    enc_buf = io.BytesIO()
    with zipfile.ZipFile(enc_buf, "w") as zf:
        zf.writestr("Secret.docx", b"encrypted-bytes")
    raw_zip = bytearray(enc_buf.getvalue())
    lh_pos = raw_zip.find(b"PK\x03\x04")
    cd_pos = raw_zip.find(b"PK\x01\x02")
    raw_zip[lh_pos + 6] |= 0x01
    raw_zip[cd_pos + 8] |= 0x01
    (pkg_dir / "File_2_Encrypted.zip").write_bytes(bytes(raw_zip))

    # D1: Zip thứ 3 vượt ngưỡng dung lượng giải nén (hạ ngưỡng tạm qua patch để test nhanh 1ms)
    with zipfile.ZipFile(pkg_dir / "File_3_Bomb.zip", "w") as zf:
        zf.writestr("BigPayload.docx", b"X" * 120_000)

    with patch.object(att_mod, "MAX_SINGLE_FILE_BYTES", 80_000):
        r_parse = client.post("/hsmt/parse", json={"pkg_dir": str(pkg_dir), "ocr_fallback": False})

    assert r_parse.status_code == 200
    summary = r_parse.json()["summary"]
    warns = "\n".join(summary["canh_bao"])
    assert "tạm chọn 'Tai_lieu_khac.pdf'" in warns
    assert "Không đọc được PDF webform" in warns
    assert "đặt mật khẩu" in warns
    assert "Dừng giải nén" in warns
    # File đính kèm hợp lệ vẫn được parse bình thường dù PDF webform hỏng, và không thoát ra ngoài thư mục!
    assert not (tmp_path / "EvilSlip_Chuong_V.docx").exists()
    assert any(d["ten_file"] == "EvilSlip_Chuong_V.docx" and d["trang_thai"] == "ok" for d in summary["tai_lieu"])

    # D7: Mốc Chương III xuất hiện ở trang 7 trước Chương II ở trang 9 -> khoảng ngược (9 > 6) phải bị loại bỏ và sinh cảnh báo!
    pages_inv = ["Bìa"] * 6 + [
        "Chương III. TIÊU CHUẨN ĐÁNH GIÁ E-HSDT",
        "Trang đệm",
        "Chương II. BẢNG DỮ LIỆU ĐẤU THẦU",
    ]
    secs, sec_warns = detect_sections_with_warnings(pages_inv)
    assert "chuong_2_ebdl" not in secs
    assert any("ngược thứ tự" in w for w in sec_warns)


def test_d2_d3_d5_d8_d11_d13_d14_quote_digits_flags_checklist_mau_and_law(tmp_path):
    """Kiểm chứng D2 (quote sai chữ số / khớp mờ gắn needs_review), D3 (cờ Mẫu 04A chỉ quét WF), D5 (checklist Mục 1 chỉ quét WF), D8 (xuat_mau_hsmt không rớt yêu cầu chung), D11 (_put 1 cột), D13 (law-wiki thật nếu có), D14 (xlsx_reader số nguyên/công thức) & chuan_hoa."""
    import datetime as _dt
    from bid_core.extract import checklist as cl_mod
    from bid_core.extract.chuan_hoa import chuan_hoa
    from bid_core.extract.kiem import kiem_yeu_cau
    from bid_core.extract.quote import KHONG_KHOP, KHOP_MO, match_text
    from bid_core.extract.xuat import xuat_mau_hsmt
    from bid_core.parser.xlsx_reader import read_xlsx

    # 1. D2: Quote dài ~200 ký tự nhưng chép sai '≥ 100 kW' thành '≥ 10 kW' (điểm mờ ~0.99) -> PHẢI bị đánh KHONG_KHOP!
    orig_long = (
        "Hệ thống máy chụp cắt lớp vi tính đa dãy đầu thu phải đáp ứng đầy đủ tiêu chuẩn chất lượng quốc tế "
        "với công suất phát tia tối đa của bóng phát tia X đạt mức ≥ 100 kW liên tục trong suốt ca chụp lâm sàng."
    )
    wrong_digit_quote = orig_long.replace("≥ 100 kW", "≥ 10 kW")
    st_digit, score_digit, _, _ = match_text(wrong_digit_quote, orig_long)
    assert score_digit >= 0.95
    assert st_digit == KHONG_KHOP  # Sai chữ số tuyệt đối không được lọt qua khop_mo!

    # Khớp mờ không sai chữ số (khác 1 chữ cái nhỏ) -> KHOP_MO nhưng kiem_yeu_cau vẫn BẮT BUỘC gắn needs_review = True!
    minor_typo_quote = orig_long.replace("lâm sàng", "lam sàng")
    st_fuzzy, _, _, _ = match_text(minor_typo_quote, orig_long)
    assert st_fuzzy == KHOP_MO

    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    # Bổ sung 1 file PDF đính kèm có trang 11 chứa cụm "thương thảo hợp đồng" & "chứng nhận bảo hiểm bảo lãnh" + "Mục 1. Đánh giá tính hợp lệ của E-HSDT"
    # để kiểm chứng D3 (không làm tắt oan cờ Mẫu 04A của WF) và D5 (checklist không quét nhầm file đính kèm)!
    att_pdf = tmp_path / "Chuong_V_DinhKem.pdf"
    att_pages = [["Trang đính kèm TSKT"] for _ in range(10)] + [
        [
            "Tài liệu đính kèm trùng trang 11 với Mẫu 04A:",
            "chứng nhận bảo hiểm bảo lãnh và thương thảo hợp đồng đầy đủ.",
            "Mục 1. Đánh giá tính hợp lệ của E-HSDT",
            "1. Khoản giả mạo nằm trong PDF đính kèm không được phép lọt vào Checklist tầng C.",
        ]
    ]
    _write_unicode_pdf(att_pdf, att_pages)
    with zipfile.ZipFile(pkg_dir / "File_IB2600889900.zip", "a") as zf:
        zf.write(att_pdf, arcname="Chuong_V_PhuLuc.pdf")

    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)
    goi = load_goi(pkg_dir)

    # Kiểm chứng kiem_yeu_cau với quote khớp mờ -> needs_review == True
    wf_bid = next(iter(goi.khoi))
    goi.khoi[wf_bid].van_ban = orig_long
    checked_fuzzy = kiem_yeu_cau(
        goi,
        {
            "block_id": wf_bid,
            "quote": minor_typo_quote,
            "noi_dung": "Kiểm tra khớp mờ",
            "nhom": "ky_thuat",
            "loai": "bat_buoc",
        },
    )
    assert checked_fuzzy["trang_thai_quote"] == KHOP_MO
    assert checked_fuzzy["needs_review"] is True

    # 2. D3: Cờ mau_04_thieu_tt134 VẪN PHẢI BẬT vì Mẫu 04A trong WF thiếu điều khoản TT 134, bất chấp PDF đính kèm trang 11 có chữ đó!
    flags = lap_co(goi, [])
    assert any(f["loai_co"] == "mau_04_thieu_tt134" for f in flags)

    # 3. D5: muc1_hop_le chỉ lấy các khoản từ WF, tuyệt đối không lấy "Khoản giả mạo nằm trong PDF đính kèm"!
    muc1_items = cl_mod.muc1_hop_le(goi)
    assert len(muc1_items) == 2
    assert all(it["block_id"].startswith("WF:") for it in muc1_items)
    assert not any("giả mạo" in it["noi_dung"] for it in muc1_items)

    # 4. D8: xuat_mau_hsmt giữ cả yêu cầu kỹ thuật chung chưa gắn `phan_lo` vào file mẫu đáp ứng từng phần/lô
    cv_bid = next(b for b in goi.khoi if not b.startswith("WF:"))
    kq_sample = {
        "yeu_cau": [
            {
                "id": "YC-0001",
                "block_id": cv_bid,
                "chunk": "04_chuong_v_yeu_cau_chung",
                "nhom": "yeu_cau_chung",
                "phan_lo": None,  # LLM để trống phần/lô cho yêu cầu chung
                "quote": goi.khoi[cv_bid].van_ban,
                "nguon": "Chương V",
                "needs_review": False,
            }
        ]
    }
    mau_meta = {
        "ten_mau": "Mẫu số 21C",
        "tieu_de": "Bảng đáp ứng kỹ thuật",
        "cot": ["STT", "Yêu cầu E-HSMT", "Đề xuất E-HSDT", "Ghi chú"],
        "thong_tin_chung": [],
    }
    mau_files = xuat_mau_hsmt(goi, kq_sample, mau_meta, tmp_path / "out_mau")
    assert len(mau_files) == 1
    wb_mau = openpyxl.load_workbook(mau_files[0], data_only=True)
    mau_texts = [str(r[1] or "") for r in wb_mau.active.iter_rows(values_only=True) if len(r) > 1]
    assert any(goi.khoi[cv_bid].van_ban in t for t in mau_texts)
    wb_mau.close()

    # 5. D11: Sheet có cả 2 cột ứng viên ("Tên gói thầu" VÀ "Tên Kế hoạch") -> preview_hsmt_to_excel_fields chỉ ghi vào cột đầu tiên!
    proj_dir = tmp_path / "Proj_D11"
    (proj_dir / "1. Data").mkdir(parents=True)
    wb_d11 = openpyxl.Workbook()
    ws_d11 = wb_d11.active
    ws_d11.title = "GoiThau"
    ws_d11.append(["TT", "Tên gói thầu", "Tên Kế hoạch", "Đăng tải TBMT"])
    wb_d11.save(proj_dir / "1. Data" / "D11.xlsx")
    wb_d11.close()
    prev_d11 = preview_hsmt_to_excel_fields(AppConfig(ProjectPath=str(proj_dir)), pkg_dir, "D11.xlsx", "GoiThau")
    assert "Tên gói thầu" in prev_d11["fields"]
    assert "Tên Kế hoạch" not in prev_d11["fields"]

    # 6. D14: read_xlsx định dạng số nguyên không đuôi '.0', ngày dd/MM/yyyy và không bỏ sót công thức chưa có cache
    sample_xlsx = tmp_path / "SpecTable.xlsx"
    wb_x = openpyxl.Workbook()
    ws_x = wb_x.active
    ws_x["A1"] = 2521105560.0
    ws_x["B1"] = _dt.datetime(2026, 12, 16, 0, 0)
    ws_x["C1"] = "=SUM(A1:A5)"
    wb_x.save(sample_xlsx)
    wb_x.close()
    xlsx_blocks = {b.block_id: b.van_ban for b in read_xlsx(sample_xlsx, "X1")}
    assert xlsx_blocks["X1:1!A1"] == "2521105560"
    assert xlsx_blocks["X1:1!B1"] == "16/12/2026"
    assert "=SUM(A1:A5)" in xlsx_blocks["X1:1!C1"]

    # 7. Unit test trực tiếp cho chuan_hoa.py (32,5 kW chuẩn hóa về đơn vị gốc SI 32500 W)
    ch_ge = chuan_hoa(">=", "32,5", "kW", "Công suất phát tia")
    assert ch_ge["trang_thai"] == "so"
    assert ch_ge["don_vi"] == "W"
    assert ch_ge["min"] == pytest.approx(32500.0)
    ch_range = chuan_hoa("trong_khoang", "10 - 40", "°C", "Nhiệt độ làm việc")
    assert ch_range["min"] == pytest.approx(10.0) and ch_range["max"] == pytest.approx(40.0)

    # 8. D13 + D15: Kiểm thử tra cứu kho law-wiki-bidding-v2 thật (nếu có trên máy phát triển) + tự nạp lại khi đổi fingerprint
    sibling_wiki = Path(__file__).resolve().parents[2] / "law-wiki-bidding-v2"
    if (sibling_wiki / "wiki").is_dir():
        from bid_core.extract.co import CAN_CU, tra_can_cu
        from bid_core.law.corpus import load_kho

        with patch.dict("os.environ", {"BID_LAW_WIKI_DIR": str(sibling_wiki)}):
            load_kho.cache_clear()
            for nhom_cc in CAN_CU:
                res_cc = tra_can_cu(nhom_cc)
                assert res_cc and all(x["da_doi_chieu"] for x in res_cc), f"Lỗi đối chiếu căn cứ nhóm {nhom_cc}"
            load_kho.cache_clear()


def test_a1_quote_drift_matching_orphan_sheet_and_rolling_backups(tmp_path):
    """A1 nâng cao:
    - AI trích lại lệch chữ trong quote (cùng block_id) vẫn giữ nguyên dữ liệu đã điền ở cả 4 sheet + file mẫu 21C.
    - Dòng thực sự bị xóa khỏi HSMT được cất vào sheet `Du_lieu_cu_chua_khop` (không mất trắng).
    - Sao lưu xoay vòng nhiều đời trong `_backups/` cho cả `TSKT_SO_SANH.xlsx` và `Mau21C_*.xlsx`.
    """
    from bid_core.extract.xuat import xuat_mau_hsmt, xuat_tskt_so_sanh

    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)
    goi = load_goi(pkg_dir)

    cv_bids = [b for b in goi.chunks["05_chuong_v_tskt"] if len(goi.khoi[b].van_ban) >= 12]
    assert len(cv_bids) >= 2
    bid1, bid2 = cv_bids[0], cv_bids[1]
    q1_orig = goi.khoi[bid1].van_ban
    q2_orig = goi.khoi[bid2].van_ban

    kq_v1 = {
        "yeu_cau": [
            {
                "id": "YC-0001",
                "block_id": bid1,
                "chunk": "05_chuong_v_tskt",
                "nhom": "ky_thuat",
                "loai": "ky_thuat_cot_loi",
                "loai_tieu_chi": "co_ban",
                "tang_checklist": "A_truoc_dong_thau",
                "hinh_thuc_nop": "scan",
                "phan_lo": "PP2600507468",
                "noi_dung": "Công suất phát tia tối đa tối thiểu 32 kW",
                "quote": q1_orig,
                "trang_thai_quote": "khop_mo",
                "diem_khop": 0.96,
                "nguon": goi.khoi[bid1].nguon,
                "do_tin_cay": 0.72,
                "needs_review": True,
                "ly_do_xem_lai": ["độ tin cậy LLM 0.72 < 0.8"],
                "tai_lieu_yeu_cau": ["Catalogue"],
                "thong_so": [
                    {
                        "tham_so": "Công suất phát tia tối đa",
                        "toan_tu": ">=",
                        "gia_tri": "32",
                        "don_vi": "kW",
                        "quote": q1_orig,
                        "block_id": bid1,
                        "trang_thai_quote": "khop_mo",
                        "chuan_hoa": None,
                    }
                ],
            },
            {
                "id": "YC-0002",
                "block_id": bid2,
                "chunk": "05_chuong_v_tskt",
                "nhom": "ky_thuat",
                "loai": "bat_buoc",
                "loai_tieu_chi": "co_ban",
                "tang_checklist": None,
                "hinh_thuc_nop": "khong_nop",
                "phan_lo": "PP2600507468",
                "noi_dung": "Yêu cầu sẽ bị xóa ở lần 3 để kiểm tra sheet mồ côi",
                "quote": q2_orig,
                "trang_thai_quote": "khop",
                "diem_khop": 1.0,
                "nguon": goi.khoi[bid2].nguon,
                "do_tin_cay": 0.95,
                "needs_review": False,
                "ly_do_xem_lai": [],
                "tai_lieu_yeu_cau": [],
                "thong_so": [],
            },
        ],
        "hang_doi_duyet": [],
    }
    tskt_xlsx = tmp_path / "out_a1" / "TSKT_SO_SANH.xlsx"
    mau_meta = {
        "ten_mau": "Mẫu số 21C",
        "tieu_de": "Bảng đáp ứng kỹ thuật",
        "cot": ["STT", "Yêu cầu E-HSMT", "Đề xuất E-HSDT", "Ghi chú"],
        "thong_tin_chung": [],
    }

    # Lần 1: Xuất bảng và giả lập người dùng điền vào cả 4 sheet + file mẫu 21C
    xuat_tskt_so_sanh(goi, kq_v1, [], tskt_xlsx)
    mau_paths_1 = xuat_mau_hsmt(goi, kq_v1, mau_meta, tmp_path / "out_a1")
    mau_xlsx = mau_paths_1[0]

    wb = openpyxl.load_workbook(tskt_xlsx)
    wb["Can_xem"].cell(row=4, column=9, value="Đúng: giữ yêu cầu 32kW")
    # Tìm dòng bid1 trong Checklist_NopThau
    for r_idx in range(2, wb["Checklist_NopThau"].max_row + 1):
        if f"[{bid1}]" in str(wb["Checklist_NopThau"].cell(row=r_idx, column=4).value or ""):
            wb["Checklist_NopThau"].cell(row=r_idx, column=7, value="KS. Minh")
            wb["Checklist_NopThau"].cell(row=r_idx, column=8, value="[x]")
            wb["Checklist_NopThau"].cell(row=r_idx, column=9, value="20/12/2026")
    # Điền cả dòng bid1 và bid2 ở TSKT_SoSanh
    for r_idx in range(2, wb["TSKT_SoSanh"].max_row + 1):
        b_val = wb["TSKT_SoSanh"].cell(row=r_idx, column=14).value
        if b_val == bid1:
            wb["TSKT_SoSanh"].cell(row=r_idx, column=12, value="DRX-Revolution 32kW (Tr.14)")
            wb["TSKT_SoSanh"].cell(row=r_idx, column=13, value="Đạt")
        elif b_val == bid2:
            wb["TSKT_SoSanh"].cell(row=r_idx, column=12, value="Đề xuất ở khối sắp bị xóa")
            wb["TSKT_SoSanh"].cell(row=r_idx, column=13, value="Đạt")
    wb["Can_xem_lai"].cell(row=2, column=8, value="Đã đối chiếu bản cứng")
    wb.save(tskt_xlsx)
    wb.close()

    wb_m = openpyxl.load_workbook(mau_xlsx)
    ws_m = wb_m.active
    for r_idx in range(1, ws_m.max_row + 1):
        if isinstance(ws_m.cell(row=r_idx, column=1).value, int):
            cmt = ws_m.cell(row=r_idx, column=2).comment
            if cmt and f"| {bid1} |" in cmt.text:
                ws_m.cell(row=r_idx, column=3, value="Chào 32 kW chuẩn hãng")
                ws_m.cell(row=r_idx, column=4, value="Trang 14")
    wb_m.save(mau_xlsx)
    wb_m.close()

    # Lần 2: AI trích lại cùng `bid1` nhưng chép lệch quote VÀ đổi nhẹ tên thông số
    q1_drifted = q1_orig[: max(8, len(q1_orig) // 2)] + " (AI trích lệch một vài chữ)"
    kq_v2 = json.loads(json.dumps(kq_v1))
    kq_v2["yeu_cau"][0]["quote"] = q1_drifted
    kq_v2["yeu_cau"][0]["thong_so"][0]["quote"] = q1_drifted
    kq_v2["yeu_cau"][0]["thong_so"][0]["tham_so"] = "Công suất máy phát tia X tối đa"
    # Giả lập văn bản khối trên mẫu 21C cũng thay đổi nhẹ khi re-parse cùng block_id
    orig_vb_bid1 = goi.khoi[bid1].van_ban
    goi.khoi[bid1].van_ban = orig_vb_bid1 + " (bổ sung dấu chấm)"
    try:
        xuat_tskt_so_sanh(goi, kq_v2, [], tskt_xlsx)
        xuat_mau_hsmt(goi, kq_v2, mau_meta, tmp_path / "out_a1")
    finally:
        goi.khoi[bid1].van_ban = orig_vb_bid1

    wb2 = openpyxl.load_workbook(tskt_xlsx, data_only=True)
    assert wb2["Can_xem"].cell(row=4, column=9).value == "Đúng: giữ yêu cầu 32kW"
    cl_matched = [
        (
            wb2["Checklist_NopThau"].cell(row=r, column=7).value,
            wb2["Checklist_NopThau"].cell(row=r, column=8).value,
            wb2["Checklist_NopThau"].cell(row=r, column=9).value,
        )
        for r in range(2, wb2["Checklist_NopThau"].max_row + 1)
        if f"[{bid1}]" in str(wb2["Checklist_NopThau"].cell(row=r, column=4).value or "")
    ]
    assert cl_matched == [("KS. Minh", "[x]", "20/12/2026")]
    tskt_bid1 = [
        (
            wb2["TSKT_SoSanh"].cell(row=r, column=12).value,
            wb2["TSKT_SoSanh"].cell(row=r, column=13).value,
        )
        for r in range(2, wb2["TSKT_SoSanh"].max_row + 1)
        if wb2["TSKT_SoSanh"].cell(row=r, column=14).value == bid1
    ]
    assert tskt_bid1 == [("DRX-Revolution 32kW (Tr.14)", "Đạt")]
    assert wb2["Can_xem_lai"].cell(row=2, column=8).value == "Đã đối chiếu bản cứng"
    assert "Du_lieu_cu_chua_khop" not in wb2.sheetnames  # Khớp hết, không sinh dòng mồ côi
    wb2.close()

    wb_m2 = openpyxl.load_workbook(mau_xlsx, data_only=True)
    mau_vals = [
        (r[2], r[3])
        for r in wb_m2.active.iter_rows(values_only=True)
        if r and len(r) >= 4 and isinstance(r[0], int) and r[2]
    ]
    assert ("Chào 32 kW chuẩn hãng", "Trang 14") in mau_vals
    wb_m2.close()

    # Lần 3: Xóa hẳn yêu cầu `bid2` -> dữ liệu người dùng ở `bid2` phải vào `Du_lieu_cu_chua_khop` và `_backups/` có >= 2 đời cho TSKT_SO_SANH + >= 2 đời cho Mau21C!
    kq_v3 = {"yeu_cau": [kq_v2["yeu_cau"][0]], "hang_doi_duyet": []}
    xuat_tskt_so_sanh(goi, kq_v3, [], tskt_xlsx)
    xuat_mau_hsmt(goi, kq_v3, mau_meta, tmp_path / "out_a1")

    wb3 = openpyxl.load_workbook(tskt_xlsx, data_only=True)
    assert "Du_lieu_cu_chua_khop" in wb3.sheetnames
    orphan_rows = list(wb3["Du_lieu_cu_chua_khop"].iter_rows(min_row=2, values_only=True))
    assert any("Đề xuất ở khối sắp bị xóa" in str(r[3] or "") for r in orphan_rows)
    wb3.close()

    backup_dir = tmp_path / "out_a1" / "_backups"
    assert len(list(backup_dir.glob("TSKT_SO_SANH_*.xlsx"))) == 2
    assert len(list(backup_dir.glob(f"{mau_xlsx.stem}_*.xlsx"))) == 2


def test_a2_e8_legacy_unhashed_cache_reparse_without_prepare_and_schema_flags(tmp_path):
    """A2 + E8 nâng cao:
    - Gói từ bản cũ chưa có `content_sha256`/`lo_sha256` hoặc vừa re-parse nhưng chưa chạy lại Chia lô mà bấm `/hsmt/check` thẳng -> PHẢI chặn 400 (không dùng cache cũ).
    - Mọi `loai_co` trong JSON Schema đều có ánh xạ trong `CAN_CU_THEO_LOAI_CO` (kể cả `khac`, `tuong_duong_thieu_noi_ham`, `mua_them_thieu_so_luong`, `vuot_30_chap_nhan_duoc`...).
    """
    from bid_core.extract.co import CAN_CU_THEO_LOAI_CO

    schema_path = Path(__file__).resolve().parents[1] / "bid_core" / "references" / "hsmt_extract.schema.json"
    schema_obj = json.loads(schema_path.read_text(encoding="utf-8"))
    co_enums = set(schema_obj["$defs"]["co"]["properties"]["loai_co"]["enum"])
    assert co_enums <= set(CAN_CU_THEO_LOAI_CO.keys())

    pkg_dir = _build_full_ehsmt_package(tmp_path / "IB2600889900")
    parse_hsmt_package(pkg_dir, ocr_fallback=False)
    prepare_hsmt_batches(pkg_dir)

    goi = load_goi(pkg_dir)
    man_path = pkg_dir / "_parsed" / "extract" / "manifest.json"
    man = json.loads(man_path.read_text(encoding="utf-8"))
    lo0 = man["lo"][0]
    lo_id = lo0["id"]
    bid0 = next(b for b in lo0["block_ids"] if len(goi.khoi[b].van_ban) >= 10)
    save_lo(
        pkg_dir,
        lo_id,
        {
            "khoi_da_doc": lo0["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid0,
                    "quote": goi.khoi[bid0].van_ban,
                    "noi_dung": "Yêu cầu hợp lệ ban đầu",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
    )
    # Khi đồng bộ đầy đủ -> /hsmt/check thành công 200
    assert client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)}).status_code == 200

    # Kịch bản 1 (A2): Parse lại với nội dung thay đổi NHƯNG KHÔNG chạy Chia lô (/hsmt/prepare) mà bấm thẳng Tổng hợp (/hsmt/check)
    # (lúc này trong manifest cũ và llm/<lo>.json cũ vẫn khớp nhau old_sha == old_sha, chỉ khác live_sha của bản parse mới!)
    mod_pages = _sample_webform_pages()
    mod_pages[6][1] = "E-CDNT 1.1 Tên gói thầu đã sửa đổi trực tiếp trên bản parse mới năm 2027."
    _write_unicode_pdf(pkg_dir / "E-HSMT hồ sơ mời thầu IB2600889900.pdf", mod_pages)
    parse_hsmt_package(pkg_dir, ocr_fallback=False)

    r_skip_prep = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r_skip_prep.status_code == 400
    assert "Chia lô" in r_skip_prep.json()["detail"]

    # Kịch bản 2 (A2): Giả lập cache từ phiên bản cũ (manifest không có `content_sha256`, file llm/*.json không có `lo_sha256`)
    prepare_hsmt_batches(pkg_dir)
    goi2 = load_goi(pkg_dir)
    man2 = json.loads(man_path.read_text(encoding="utf-8"))
    lo2 = man2["lo"][0]
    bid2 = next(b for b in lo2["block_ids"] if len(goi2.khoi[b].van_ban) >= 10)
    save_lo(
        pkg_dir,
        lo2["id"],
        {
            "khoi_da_doc": lo2["block_ids"],
            "yeu_cau": [
                {
                    "block_id": bid2,
                    "quote": goi2.khoi[bid2].van_ban,
                    "noi_dung": "Yêu cầu giả lập bản cũ",
                    "nhom": "yeu_cau_chung",
                    "loai": "bat_buoc",
                }
            ],
        },
    )
    for item in man2["lo"]:
        item.pop("content_sha256", None)
    man_path.write_text(json.dumps(man2, ensure_ascii=False, indent=1), encoding="utf-8")
    llm_json_path = pkg_dir / "_parsed" / "extract" / "llm" / f"{lo2['id']}.json"
    legacy_llm = json.loads(llm_json_path.read_text(encoding="utf-8"))
    legacy_llm.pop("lo_sha256", None)
    llm_json_path.write_text(json.dumps(legacy_llm, ensure_ascii=False, indent=1), encoding="utf-8")

    r_legacy = client.post("/hsmt/check", json={"pkg_dir": str(pkg_dir)})
    assert r_legacy.status_code == 400
    assert "Chia lô" in r_legacy.json()["detail"]


