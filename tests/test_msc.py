import json
from unittest.mock import MagicMock, patch

import openpyxl
import pytest
from fastapi.testclient import TestClient

import api
from kisorlib.config import AppConfig
from kisorlib.msc_client import (
    MSC_HOME,
    MSC_KHLCNT_DETAIL_URL,
    MSC_KQLCNT_BY_BID_URL,
    MSC_SEARCH_URL,
    MSC_TBMT_DETAIL_URL,
    list_excel_targets,
    lookup_msc,
    write_msc_to_excel,
)


client = TestClient(api.app)


def _mock_response(payload, status_code: int = 200):
    resp = MagicMock()
    resp.status_code = status_code
    resp.text = json.dumps(payload) if payload is not None else ""
    resp.json.return_value = payload
    resp.raise_for_status = MagicMock()
    return resp


def test_lookup_msc_rejects_invalid_code():
    with pytest.raises(ValueError):
        lookup_msc("")
    with pytest.raises(ValueError):
        lookup_msc("XYZ123456")


def test_lookup_msc_pl_mocked():
    search_payload = {
        "page": {
            "content": [
                {
                    "id": "plan-uuid-1",
                    "planNo": "PL2600012345",
                    "planName": "KH LCNT dự án A",
                    "investorName": "Ban QLDA Test",
                    "decisionNo": "123/QĐ-UBND",
                    "decisionDate": "2026-03-01T00:00:00",
                    "publicDate": "2026-03-02T09:15:00",
                }
            ]
        }
    }
    detail_payload = {
        "bidPoBidpPlanProjectDetailView": {
            "planNo": "PL2600012345",
            "name": "KH LCNT dự án A",
            "investorName": "Ban QLDA Test",
            "decisionNo": "123/QĐ-UBND",
            "decisionDate": "2026-03-01T00:00:00",
            "publicDate": "2026-03-02T09:15:00",
        },
        "bidpPlanDetailToProjectList": [
            {
                "bidName": "Gói thầu số 01: Tư vấn",
                "bidPrice": 500000000,
                "capitalDetail": "Ngân sách tỉnh",
                "bidForm": "CHCTRG",
                "bidMode": "1_MTHS",
                "bidTime": "Quý I/2026",
                "ctype": "TG",
                "cperiod": "60",
                "cperiodUnit": "D",
            }
        ],
    }

    fake_client = MagicMock()
    fake_client.get.return_value = _mock_response(None, 200)

    def fake_post(url, json=None):
        if url == MSC_SEARCH_URL:
            return _mock_response(search_payload)
        if url == MSC_KHLCNT_DETAIL_URL:
            return _mock_response(detail_payload)
        raise AssertionError(f"Unexpected URL: {url}")

    fake_client.post.side_effect = fake_post
    fake_cm = MagicMock()
    fake_cm.__enter__.return_value = fake_client
    fake_cm.__exit__.return_value = False

    with patch("kisorlib.msc_client._create_msc_client", return_value=fake_cm):
        res = lookup_msc("pl2600012345")

    assert res["kind"] == "PL"
    assert res["code"] == "PL2600012345"
    assert res["investor"] == "Ban QLDA Test"
    assert len(res["items"]) == 1
    f = res["items"][0]["fields"]
    assert f["KHLCNT_ID"] == "PL2600012345"
    assert f["Tên gói thầu"] == "Gói thầu số 01: Tư vấn"
    assert f["Giá gói thầu"] == 500000000
    assert f["GoiThau_HTDT"] == "CHCTRG"
    assert f["Hình thức LCNT"] == "Chỉ định thầu rút gọn"
    assert f["Hình thức hợp đồng"] == "Trọn gói"
    assert f["Thời gian thực hiện gói thầu"] == "60 ngày"


def test_lookup_msc_ib_mocked():
    search_payload = {
        "page": {
            "content": [
                {
                    "id": "notify-uuid-1",
                    "notifyNo": "IB2600099999",
                    "bidId": "bid-uuid-1",
                    "bidName": "Gói thầu thi công",
                    "planNo": "PL2600012345",
                }
            ]
        }
    }
    detail_payload = {
        "bidoNotifyContractorM": {
            "planNo": "PL2600012345",
            "bidId": "bid-uuid-1",
            "bidName": "Gói thầu thi công",
            "bidPrice": 1200000000,
            "bidForm": "DTRR",
            "bidMode": "1_MTHS",
            "contractType": "TG",
            "publicDate": "2026-03-10T08:30:00",
            "bidCloseDate": "2026-03-20T09:00:00",
            "bidOpenDate": "2026-03-20T09:30:00",
            "investorName": "Sở Xây dựng",
        }
    }
    kq_payload = {
        "bideContractorInputResultDTO": {
            "decisionNo": "456/QĐ-SXD",
            "decisionDate": "2026-04-01T00:00:00",
            "lotResultDTO": [
                {
                    "contractorList": [
                        {
                            "orgFullname": "Công ty TNHH ABC",
                            "taxCode": "0101234567",
                            "bidWiningPrice": 1150000000,
                        }
                    ]
                }
            ],
        }
    }

    fake_client = MagicMock()
    fake_client.get.return_value = _mock_response(None, 200)

    def fake_post(url, json=None):
        if url == MSC_SEARCH_URL:
            return _mock_response(search_payload)
        if url == MSC_TBMT_DETAIL_URL:
            return _mock_response(detail_payload)
        if url == MSC_KQLCNT_BY_BID_URL:
            return _mock_response(kq_payload)
        raise AssertionError(f"Unexpected URL: {url}")

    fake_client.post.side_effect = fake_post
    fake_cm = MagicMock()
    fake_cm.__enter__.return_value = fake_client
    fake_cm.__exit__.return_value = False

    with patch("kisorlib.msc_client._create_msc_client", return_value=fake_cm):
        res = lookup_msc("IB2600099999")

    assert res["kind"] == "IB"
    assert res["code"] == "IB2600099999"
    f = res["items"][0]["fields"]
    assert f["Đăng tải TBMT"] == "IB2600099999"
    assert f["Ngày Đăng tải TBMT"] == "10/03/2026"
    assert f["Giờ Đăng tải TBMT"] == "08:30"
    assert f["Ngày đóng thầu"] == "20/03/2026"
    assert f["Giờ đóng thầu"] == "09:00"
    assert f["Tên nhà thầu"] == "Công ty TNHH ABC"
    assert f["Mã số thuế NT"] == "0101234567"
    assert f["Giá trúng thầu"] == 1150000000
    assert f["QĐ phê duyệt KQ LCNT MSC"] == "456/QĐ-SXD"


def test_list_targets_and_write_msc_to_excel(tmp_path):
    data_dir = tmp_path / "Data"
    data_dir.mkdir()

    # Ignored files
    wb_skip = openpyxl.Workbook()
    wb_skip.save(data_dir / "~$temp.xlsx")
    wb_skip.save(data_dir / "S.Ignored.xlsx")

    # Valid workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(["TT", "KHLCNT_ID", "Tên gói thầu", "Giá gói thầu", "Đăng tải TBMT"])
    ws.append([1, "PL2600000001", "Gói cũ", 1000000, "IB2600000001"])

    ws_skip = wb.create_sheet("S.Config")
    ws_skip.append(["Key", "Value"])
    wb.save(data_dir / "DuLieu.xlsx")

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="Data", ExceptionSheet="S.")

    targets = list_excel_targets(cfg)
    assert len(targets) == 1
    assert targets[0]["file"] == "DuLieu.xlsx"
    assert [s["name"] for s in targets[0]["sheets"]] == ["GoiThau"]
    assert targets[0]["sheets"][0]["columns"] == ["TT", "KHLCNT_ID", "Tên gói thầu", "Giá gói thầu", "Đăng tải TBMT"]

    # Append new row (TT should auto-increment to 2, unknown column ignored)
    r_append = write_msc_to_excel(
        cfg=cfg,
        filename="DuLieu.xlsx",
        sheet_name="GoiThau",
        fields={
            "KHLCNT_ID": "PL2600000002",
            "Tên gói thầu": "Gói mới",
            "Giá gói thầu": 2500000,
            "Cột không tồn tại": "ignored",
        },
    )
    assert r_append["action"] == "appended"
    assert r_append["row_index"] == 3
    assert "Cột không tồn tại" not in r_append["written_columns"]

    # Update row 2 by matching Đăng tải TBMT
    r_update = write_msc_to_excel(
        cfg=cfg,
        filename="DuLieu.xlsx",
        sheet_name="GoiThau",
        fields={"Tên gói thầu": "Gói cũ (đã cập nhật)", "Giá gói thầu": 1500000},
        match_column="Đăng tải TBMT",
        match_value="IB2600000001",
    )
    assert r_update["action"] == "updated"
    assert r_update["row_index"] == 2

    wb_check = openpyxl.load_workbook(data_dir / "DuLieu.xlsx")
    ws_check = wb_check["GoiThau"]
    assert ws_check.cell(row=2, column=3).value == "Gói cũ (đã cập nhật)"
    assert ws_check.cell(row=2, column=4).value == 1500000
    assert ws_check.cell(row=3, column=1).value == 2
    assert ws_check.cell(row=3, column=2).value == "PL2600000002"
    wb_check.close()

    # Validation & PermissionError checks
    with pytest.raises(ValueError):
        write_msc_to_excel(cfg, "../DuLieu.xlsx", "GoiThau", {"KHLCNT_ID": "PL1"})
    with pytest.raises(FileNotFoundError):
        write_msc_to_excel(cfg, "Missing.xlsx", "GoiThau", {"KHLCNT_ID": "PL1"})
    with pytest.raises(ValueError):
        write_msc_to_excel(cfg, "DuLieu.xlsx", "NoSuchSheet", {"KHLCNT_ID": "PL1"})

    with patch("openpyxl.Workbook.save", side_effect=PermissionError("locked")):
        with pytest.raises(PermissionError):
            write_msc_to_excel(cfg, "DuLieu.xlsx", "GoiThau", {"KHLCNT_ID": "PL3"})


def test_api_msc_endpoints(tmp_path):
    r_bad = client.get("/msc/lookup", params={"code": "INVALID"})
    assert r_bad.status_code == 400

    with patch("kisorlib.msc_client.lookup_msc", return_value={"kind": "PL", "code": "PL2600000001", "items": []}):
        r_ok = client.get("/msc/lookup", params={"code": "PL2600000001"})
        assert r_ok.status_code == 200
        assert r_ok.json()["code"] == "PL2600000001"

    data_dir = tmp_path / "Data"
    data_dir.mkdir()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GoiThau"
    ws.append(["TT", "KHLCNT_ID", "Tên gói thầu"])
    wb.save(data_dir / "Test.xlsx")

    cfg = AppConfig(ProjectPath=str(tmp_path), DataFolder="Data")
    with patch("api.load_config", return_value=cfg):
        r_targets = client.get("/msc/excel-targets")
        assert r_targets.status_code == 200
        assert r_targets.json()[0]["file"] == "Test.xlsx"

        r_push = client.post(
            "/msc/push-to-excel",
            json={
                "filename": "Test.xlsx",
                "sheet_name": "GoiThau",
                "fields": {"KHLCNT_ID": "PL2600000009", "Tên gói thầu": "Gói API"},
            },
        )
        assert r_push.status_code == 200
        assert r_push.json()["action"] == "appended"
        assert r_push.json()["row_index"] == 2
