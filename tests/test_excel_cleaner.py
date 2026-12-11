from unittest.mock import patch

import openpyxl
import pytest
from fastapi.testclient import TestClient

import api
from kisorlib.checkpoint import restore_checkpoint
from kisorlib.config import AppConfig
from kisorlib.excel_cleaner import (
    apply_clean_excel,
    convert_legacy_vn_to_unicode,
    preview_clean_excel,
)

client = TestClient(api.app)


def test_legacy_vn_encoding_conversion():
    # TCVN3
    u1, enc1 = convert_legacy_vn_to_unicode("C«ng ty TNHH X©y dùng")
    assert enc1 == "TCVN3"
    assert u1 == "Công ty TNHH Xây dựng"

    # VNI (single-pass without double-replacing 'ô' -> 'ơ')
    u2, enc2 = convert_legacy_vn_to_unicode("Coâng ty TNHH Xaây döïng")
    assert enc2 == "VNI"
    assert u2 == "Công ty TNHH Xây dựng"

    # Standard Unicode untouched (including Latin-1-only Vietnamese with 'ô', 'oà', or ALL-CAPS 'Ô/Á')
    for sample in (
        "Công ty TNHH Xây dựng",
        "Công ty TNHH Hoàng Linh",
        "Công ty Cổ phần Toàn Thắng",
        "CÔNG TY TNHH AN PHÁT SOLUTIONS",
    ):
        u3, enc3 = convert_legacy_vn_to_unicode(sample)
        assert enc3 is None
        assert u3 == sample


def test_preview_and_apply_clean_excel_with_ambiguous_skip_and_undo(tmp_path):
    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    xlsx_path = data_dir / "DuLieu.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(
        [
            "GoiThau_ID",
            "Tên gói thầu",
            "Giá gói thầu",
            "Giá gói thầu chữ",
            "Ngày đóng thầu",
            "Số điện thoại NT",
            "CCCD đại diện",
            "Mã số thuế NT",
            "Đơn giá",
            "Tổng giá",
        ]
    )
    # Row 2: clear fixable issues + exact 2-digit dd/MM/yyyy ("05/03/2026") would be valid, here ISO "2026-04-15"
    ws.append(
        [
            "MS-01",
            "  Mua sắm 01   xe ô tô  ",
            "2.521.105.560",
            "Hai tỷ năm trăm hai mươi mốt triệu...",
            "2026-04-15",
            912345678,
            12345678901,
            101234567,
            "15.500.000",
            "31.000.000",
        ]
    )
    # Row 3: completely empty middle row
    ws.append([None, None, None, None, None, None, None, None, None, None])
    # Row 4: ambiguous date ("3/4/2026" single-digit!), ambiguous price ("1,5"), duplicate key ("MS-01"), TCVN3 name, formula
    ws.append(
        [
            "MS-01",
            "C«ng ty TNHH X©y dùng",
            "1,5",
            "=B2",
            "3/4/2026",
            "0912.345.678",
            "0010 9001 2345",
            "0101234567001",
            None,
            None,
        ]
    )
    # Row 5: unambiguous date with day > 12 ("31/3/2026") and partial KisorDoc date ("/05/2026") + already standard "05/03/2026"
    ws.append(["MS-02", "Gói 2", "500.000 đ", "Năm trăm nghìn đồng", "31/3/2026", None, None, None, None, None])
    ws.append(["MS-03", "Gói 3", 1000000, "Một triệu đồng", "/05/2026", None, None, None, None, None])
    ws.append(["MS-04", "Gói 4", 2000000, "Hai triệu đồng", "05/03/2026", None, None, None, None, None])

    # Protected system sheet
    ws_cfg = wb.create_sheet("Config")
    ws_cfg.append(["Key", "Val"])
    wb.save(xlsx_path)

    original_bytes = xlsx_path.read_bytes()
    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data", CheckpointFolder="backups")

    # Protected sheet must raise ValueError
    with pytest.raises(ValueError):
        preview_clean_excel(cfg, "DuLieu.xlsx", "Config")

    preview = preview_clean_excel(cfg, "DuLieu.xlsx", "GoiThau")
    assert preview["empty_rows"] == [3]
    assert len(preview["duplicate_groups"]) == 1
    assert preview["duplicate_groups"][0]["key_value"] == "MS-01"
    assert preview["duplicate_groups"][0]["rows"] == [2, 4]

    # Ambiguous cells ("1,5" in C4 and "3/4/2026" in E4) must be skipped, while exact "05/03/2026" in E7 is NOT flagged!
    amb_coords = {a["cell"]: a for a in preview["ambiguous_cells"]}
    assert "C4" in amb_coords
    assert "E4" in amb_coords
    assert "E7" not in amb_coords
    change_map = {c["cell"]: c for c in preview["changes"]}
    assert "C4" not in change_map
    assert "E4" not in change_map
    assert "E7" not in change_map
    assert "D4" not in change_map  # Formula "=B2" untouched
    assert "E6" not in change_map  # Partial date "/05/2026" untouched

    # Verify expected cleanups (including "Đơn giá" I2 and "Tổng giá" J2!)
    assert change_map["I2"]["new_value"] == 15500000
    assert change_map["J2"]["new_value"] == 31000000
    assert change_map["B2"]["new_value"] == "Mua sắm 01 xe ô tô"
    assert change_map["C2"]["new_value"] == 2521105560
    assert isinstance(change_map["C2"]["new_value"], int)
    assert change_map["E2"]["new_value"] == "15/04/2026"
    assert change_map["F2"]["new_value"] == "0912345678"
    assert change_map["G2"]["new_value"] == "012345678901"
    assert change_map["H2"]["new_value"] == "0101234567"
    assert change_map["B4"]["new_value"] == "Công ty TNHH Xây dựng"
    assert change_map["H4"]["new_value"] == "0101234567-001"
    assert change_map["C5"]["new_value"] == 500000
    assert change_map["E5"]["new_value"] == "31/03/2026"

    # Stale expected_sha256 must be rejected before touching file
    with pytest.raises(ValueError):
        apply_clean_excel(cfg, "DuLieu.xlsx", "GoiThau", expected_sha256="stale_hash_123")

    # Apply changes with matching expected_sha256 + verify file on disk
    applied = apply_clean_excel(
        cfg,
        "DuLieu.xlsx",
        "GoiThau",
        expected_sha256=preview["file_sha256"],
    )
    assert applied["ok"] is True
    assert applied["applied_count"] == len(preview["changes"])
    assert applied["checkpoint_id"] is not None

    wb_after = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws_after = wb_after["GoiThau"]
    assert ws_after["C2"].value == 2521105560
    assert ws_after["I2"].value == 15500000
    assert ws_after["J2"].value == 31000000
    assert ws_after["C4"].value == "1,5"  # Ambiguous preserved
    assert ws_after["E4"].value == "3/4/2026"  # Ambiguous preserved
    assert ws_after["E7"].value == "05/03/2026"  # Valid dd/MM/yyyy preserved without noise
    assert ws_after["D4"].value == "=B2"  # Formula preserved
    assert ws_after["F2"].value == "0912345678"
    assert ws_after["F2"].number_format == "@"
    wb_after.close()

    # Undo via checkpoint -> byte-for-byte identical to original_bytes!
    restored = restore_checkpoint(applied["checkpoint_id"], cfg.checkpoint_path)
    assert restored["ok"] is True
    assert xlsx_path.read_bytes() == original_bytes


def test_excel_clean_api_endpoints_and_permission_error(tmp_path):
    data_dir = tmp_path / "1. Data"
    data_dir.mkdir()
    xlsx_path = data_dir / "ApiTest.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(["GoiThau_ID", "Giá gói thầu"])
    ws.append(["G1", "1.500.000.000"])
    wb.save(xlsx_path)

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="1. Data", CheckpointFolder="backups")
    with patch("api.load_config", return_value=cfg):
        r_prev = client.post(
            "/excel/clean-preview",
            json={"filename": "ApiTest.xlsx", "sheet_name": "GoiThau"},
        )
        assert r_prev.status_code == 200
        assert len(r_prev.json()["changes"]) == 1

        # PermissionError -> 409
        with patch("openpyxl.Workbook.save", side_effect=PermissionError("locked")):
            r_locked = client.post(
                "/excel/clean-apply",
                json={"filename": "ApiTest.xlsx", "sheet_name": "GoiThau"},
            )
            assert r_locked.status_code == 409

        r_app = client.post(
            "/excel/clean-apply",
            json={"filename": "ApiTest.xlsx", "sheet_name": "GoiThau"},
        )
        assert r_app.status_code == 200
        assert r_app.json()["applied_count"] == 1
