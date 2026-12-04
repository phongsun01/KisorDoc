import threading
from pathlib import Path
from unittest.mock import patch

from fastapi.testclient import TestClient

import api
from kisorlib.config import AppConfig
from kisorlib.engine import GenerateRequest
from kisorlib.generator import FileResult, generate_many


client = TestClient(api.app)


def test_cancel_job_404_and_409_and_idempotent():
    # 404 when job does not exist
    r404 = client.post("/jobs/nonexistent-id/cancel")
    assert r404.status_code == 404

    # 200 on pending job & idempotent on second cancel
    req = GenerateRequest(option="Opt1", package_id="MS26-01", templates=["A", "B"])
    job = api._new_job(req)
    r200_1 = client.post(f"/jobs/{job.job_id}/cancel")
    assert r200_1.status_code == 200
    assert r200_1.json()["cancelling"] is True

    r200_2 = client.post(f"/jobs/{job.job_id}/cancel")
    assert r200_2.status_code == 200

    # 409 when job is already done
    api._update_job(job.job_id, status=api.JobStatus.DONE)
    r409 = client.post(f"/jobs/{job.job_id}/cancel")
    assert r409.status_code == 409

    # Cleanup
    client.delete(f"/jobs/{job.job_id}")


def test_generate_many_stops_between_templates_on_cancel(tmp_path):
    cancel_ev = threading.Event()
    calls = []
    progress_events = []

    def fake_generate_one(**kwargs):
        calls.append(kwargs["template_name"])
        # Trigger cancel right after first template completes
        cancel_ev.set()
        return FileResult(
            template_name=kwargs["template_name"],
            success=True,
            output_path=str(tmp_path / f"{kwargs['template_name']}.docx"),
        )

    cfg = AppConfig(ProjectPath=str(tmp_path))
    tpls = [(tmp_path / "T1.docx", "T1"), (tmp_path / "T2.docx", "T2")]

    with patch("kisorlib.generator.generate_one", side_effect=fake_generate_one):
        results = generate_many(
            template_paths=tpls,
            nested_context={},
            cfg=cfg,
            goi_thau_id="MS26-01",
            tables_rows=[],
            danh_muc_file=None,
            key_id="ID",
            on_progress=progress_events.append,
            cancel_event=cancel_ev,
        )

    assert calls == ["T1"]
    assert len(results) == 1
    assert any(ev.get("cancelled") for ev in progress_events)


def test_download_zip_allowed_for_cancelled_job_with_files(tmp_path):
    out_file = tmp_path / "T1-MS26-01.docx"
    out_file.write_bytes(b"fake-docx-content")

    req = GenerateRequest(option="Opt1", package_id="MS26-01", templates=["T1", "T2"])
    job = api._new_job(req)
    api._update_job(
        job.job_id,
        status=api.JobStatus.CANCELLED,
        result={"output_paths": [str(out_file)]},
    )

    resp = client.get(f"/jobs/{job.job_id}/files")
    assert resp.status_code == 200
    assert resp.headers["content-type"] == "application/zip"

    client.delete(f"/jobs/{job.job_id}")


def test_put_config_validation_and_rollback(tmp_path, monkeypatch):
    proj_dir = tmp_path / "Du An #1 (2026)"
    (proj_dir / "1. Data").mkdir(parents=True)
    (proj_dir / "2. Templates").mkdir(parents=True)
    (proj_dir / "3. Files").mkdir(parents=True)

    env_file = tmp_path / ".env"
    original_env = "PROJECT_PATH=C:\\original\nDATA_FOLDER=1. Data\n"
    env_file.write_text(original_env, encoding="utf-8")
    monkeypatch.setattr(api, "_ENV_PATH", env_file)

    # 1. Invalid PROJECT_PATH (does not exist) -> 400
    r_bad_path = client.put(
        "/config",
        json={
            "project_path": str(tmp_path / "missing_dir"),
            "data_folder": "1. Data",
            "template_folder": "2. Templates",
            "file_folder": "3. Files",
        },
    )
    assert r_bad_path.status_code == 400
    assert env_file.read_text(encoding="utf-8") == original_env

    # 2. Traversal in subfolder name -> 400
    r_traversal = client.put(
        "/config",
        json={
            "project_path": str(proj_dir),
            "data_folder": "../evil",
            "template_folder": "2. Templates",
            "file_folder": "3. Files",
        },
    )
    assert r_traversal.status_code == 400
    assert env_file.read_text(encoding="utf-8") == original_env

    # 3. Missing subfolder -> 400
    r_missing_sub = client.put(
        "/config",
        json={
            "project_path": str(proj_dir),
            "data_folder": "KhongTonTai",
            "template_folder": "2. Templates",
            "file_folder": "3. Files",
        },
    )
    assert r_missing_sub.status_code == 400
    assert env_file.read_text(encoding="utf-8") == original_env

    # 4. Rollback if load_config() fails after writing .env
    with patch("api.load_config", side_effect=RuntimeError("broken config")):
        r_rollback = client.put(
            "/config",
            json={
                "project_path": str(proj_dir),
                "data_folder": "1. Data",
                "template_folder": "2. Templates",
                "file_folder": "3. Files",
            },
        )
    assert r_rollback.status_code == 500
    assert env_file.read_text(encoding="utf-8") == original_env

    # 5. Path with spaces and '#' round-trips safely via quote_mode="auto"
    r_ok = client.put(
        "/config",
        json={
            "project_path": str(proj_dir),
            "data_folder": "1. Data",
            "template_folder": "2. Templates",
            "file_folder": "3. Files",
        },
    )
    assert r_ok.status_code == 200
    assert r_ok.json()["project_path"] == str(proj_dir)


def test_validate_placeholders_endpoint(tmp_path, monkeypatch):
    from docx import Document

    opt_dir = tmp_path / "2. Templates" / "Opt1"
    opt_dir.mkdir(parents=True)
    doc = Document()
    doc.add_paragraph("Gói thầu: {{TenGoi}} | Trống: {{SoTien}} | Thiếu: {{BienThieu}}")
    doc.save(str(opt_dir / "T1.docx"))

    cfg = AppConfig(ProjectPath=str(tmp_path))
    monkeypatch.setattr("kisorlib.config.load_config", lambda: cfg)
    monkeypatch.setattr("api.load_config", lambda: cfg)
    monkeypatch.setattr("api._resolve_package_id", lambda opt, lbl: "MS26-01")
    monkeypatch.setattr(
        "kisorlib.engine._build_context_for_request",
        lambda ds, req, c, cb: (
            {"TenGoi": "Gói A", "SoTien": "", "CotThua": "Giá trị chưa dùng"},
            {},
            "ID",
            "ID",
        ),
    )

    class _FakeDS:
        def __init__(self, _cfg):
            pass

        def query(self, _sql):
            return []

    monkeypatch.setattr("kisorlib.dataset.DataSet", _FakeDS)

    resp = client.post(
        "/validate-placeholders",
        json={
            "option": "Opt1",
            "package_label": "MS26-01",
            "templates": ["T1"],
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["checked_templates"] == 1
    assert data["has_issues"] is True
    assert data["missing_by_template"] == [{"template": "T1", "vars": ["BienThieu"]}]
    assert data["empty_by_template"] == [{"template": "T1", "vars": ["SoTien"]}]
    assert "CotThua" in data["unused_columns"]


def test_generate_documents_preserve_output_keeps_existing_files(tmp_path, monkeypatch):
    from kisorlib.engine import generate_documents

    out_dir = tmp_path / "3. Files"
    opt_dir = tmp_path / "2. Templates" / "Opt1"
    (tmp_path / "1. Data").mkdir(parents=True)
    opt_dir.mkdir(parents=True)
    out_dir.mkdir(parents=True)

    existing_ok = out_dir / "DaXong-MS26-01.docx"
    existing_ok.write_text("keep-me", encoding="utf-8")

    (opt_dir / "T_retry.docx").write_text("dummy", encoding="utf-8")

    cfg = AppConfig(ProjectPath=str(tmp_path))
    monkeypatch.setattr("kisorlib.config.load_config", lambda: cfg)

    class _FakeDS:
        def __init__(self, _cfg):
            pass

        def query(self, _sql):
            return []

    monkeypatch.setattr("kisorlib.dataset.DataSet", _FakeDS)
    monkeypatch.setattr(
        "kisorlib.engine._build_context_for_request",
        lambda ds, req, c, cb: ({"ID": "MS26-01"}, {}, "ID", "ID"),
    )
    monkeypatch.setattr(
        "kisorlib.generator.generate_many",
        lambda **kwargs: [FileResult(template_name="T_retry", success=True, output_path=str(out_dir / "T_retry-MS26-01.docx"))],
    )

    req = GenerateRequest(
        option="Opt1",
        package_id="MS26-01",
        templates=["T_retry"],
        preserve_output=True,
    )
    res = generate_documents(req)
    assert res.success is True
    assert existing_ok.exists()
    assert existing_ok.read_text(encoding="utf-8") == "keep-me"


def test_repeat_mode_errors_when_package_id_not_matched(tmp_path, monkeypatch):
    from kisorlib.engine import generate_documents

    (tmp_path / "1. Data").mkdir(parents=True)
    opt_dir = tmp_path / "2. Templates" / "Opt7"
    opt_dir.mkdir(parents=True)
    (opt_dir / "CamKet.docx").write_text("dummy", encoding="utf-8")

    cfg = AppConfig(ProjectPath=str(tmp_path))
    monkeypatch.setattr("kisorlib.config.load_config", lambda: cfg)

    class _FakeConn:
        def execute(self, *_args, **_kwargs):
            return None

    class _FakeDS:
        table_names = []
        conn = _FakeConn()

        def __init__(self, _cfg):
            pass

        def query(self, sql, *_args):
            if "Workflow" in sql:
                return [{"Option": "Opt7", "Name": "Nhom 1", "File": "CamKet"}]
            # Trả về dòng của gói KHÁC ('OTHER-ID'), không khớp 'MISSING-ID'
            return [{"GoiThau_ID": "OTHER-ID", "HoTen": "Nguyen Van A"}]

    class _FakeSvc:
        def __init__(self, _cfg, _ds):
            pass

        def get_option_config(self, _opt):
            return {"type": "Repeat", "key_id": "GoiThau_ID | CCCD", "sheet": "GoiThau * TCGTTD @ GoiThau_ID"}

        def get_config_for_option(self, _opt):
            return []

        def register_temporary_tcgttd(self, *_args):
            return True

    monkeypatch.setattr("kisorlib.dataset.DataSet", _FakeDS)
    monkeypatch.setattr("kisorlib.service.KisorService", _FakeSvc)

    req = GenerateRequest(
        option="Opt7",
        package_id="MISSING-ID",
        templates=["Nguyen Van A"],
        group_name="Nhom 1",
        dry_run=True,
    )
    res = generate_documents(req)
    assert res.success is False
    assert res.failed == 1
    assert res.files[0].error == "Không tìm thấy dữ liệu cho gói này"


def test_get_config_blocks_non_loopback():
    from types import SimpleNamespace
    from fastapi import HTTPException
    import pytest

    fake_req = SimpleNamespace(client=SimpleNamespace(host="192.168.1.50"))
    with pytest.raises(HTTPException) as exc:
        api.get_project_config(fake_req)
    assert exc.value.status_code == 403


def test_list_jobs_has_files_flag(tmp_path):
    f1 = tmp_path / "out.docx"
    f1.write_bytes(b"docx")

    req = GenerateRequest(option="Opt1", package_id="MS26-01", templates=["T1"])
    job_empty = api._new_job(req)
    job_with_file = api._new_job(req)
    api._update_job(job_with_file.job_id, status=api.JobStatus.DONE, result={"output_paths": [str(f1)]})

    listed = {j["job_id"]: j for j in client.get("/jobs?limit=20").json()}
    assert listed[job_empty.job_id]["has_files"] is False
    assert listed[job_with_file.job_id]["has_files"] is True

    client.delete(f"/jobs/{job_empty.job_id}")
    client.delete(f"/jobs/{job_with_file.job_id}")


def test_validate_placeholders_dotted_and_rejects_repeat(tmp_path, monkeypatch):
    from docx import Document

    opt_dir = tmp_path / "2. Templates" / "Opt1"
    opt_dir.mkdir(parents=True)
    doc = Document()
    doc.add_paragraph("Đơn vị: {{KHLCNT_TTr.Dvi}} | Thiếu con: {{KHLCNT_TTr.Missing}}")
    doc.save(str(opt_dir / "T1.docx"))

    cfg = AppConfig(ProjectPath=str(tmp_path))
    monkeypatch.setattr("kisorlib.config.load_config", lambda: cfg)
    monkeypatch.setattr("api.load_config", lambda: cfg)
    monkeypatch.setattr("api._resolve_package_id", lambda opt, lbl: "MS26-01")
    monkeypatch.setattr(
        "kisorlib.engine._build_context_for_request",
        lambda ds, req, c, cb: ({"KHLCNT_TTr.Dvi": "", "KHLCNT_TTr.Ok": "ABC"}, {}, "ID", "ID"),
    )

    class _FakeDS:
        def __init__(self, _cfg):
            pass

        def query(self, _sql):
            return []

    class _NormalSvc:
        def __init__(self, _cfg, _ds):
            pass

        def get_option_config(self, _opt):
            return {"type": ""}

    monkeypatch.setattr("kisorlib.dataset.DataSet", _FakeDS)
    monkeypatch.setattr("kisorlib.service.KisorService", _NormalSvc)

    r1 = client.post("/validate-placeholders", json={"option": "Opt1", "package_label": "MS26-01", "templates": ["T1"]})
    assert r1.status_code == 200
    d1 = r1.json()
    assert d1["empty_by_template"] == [{"template": "T1", "vars": ["KHLCNT_TTr.Dvi"]}]
    assert d1["missing_by_template"] == [{"template": "T1", "vars": ["KHLCNT_TTr.Missing"]}]

    class _RepeatSvc(_NormalSvc):
        def get_option_config(self, _opt):
            return {"type": "Repeat"}

    monkeypatch.setattr("kisorlib.service.KisorService", _RepeatSvc)
    r2 = client.post("/validate-placeholders", json={"option": "Opt7", "package_label": "MS26-01", "templates": ["T1"]})
    assert r2.status_code == 400


def test_download_zip_missing_files_returns_404_and_retry_includes_existing(tmp_path):
    import io
    import zipfile

    out_dir = tmp_path / "3. Files"
    out_dir.mkdir(parents=True)
    prev_ok = out_dir / "PrevOK.docx"
    retried_ok = out_dir / "RetriedOK.docx"
    prev_ok.write_bytes(b"prev")
    retried_ok.write_bytes(b"retried")

    # 1. File đã bị xóa khỏi đĩa -> 404 (không trả ZIP rỗng)
    deleted_path = out_dir / "Deleted.docx"
    req_del = GenerateRequest(option="Opt1", package_id="MS26-01", templates=["Deleted"])
    j_del = api._new_job(req_del)
    api._update_job(j_del.job_id, status=api.JobStatus.DONE, result={"output_paths": [str(deleted_path)]})
    assert client.get(f"/jobs/{j_del.job_id}/files").status_code == 404
    client.delete(f"/jobs/{j_del.job_id}")

    # 2. Job chạy lại (preserve_output=True) gộp cả file đã xong trước đó trong output_dir
    req_retry = GenerateRequest(
        option="Opt1",
        package_id="MS26-01",
        templates=["RetriedOK"],
        output_dir=str(out_dir),
        preserve_output=True,
    )
    j_retry = api._new_job(req_retry)
    api._update_job(j_retry.job_id, status=api.JobStatus.DONE, result={"output_paths": [str(retried_ok)]})
    resp = client.get(f"/jobs/{j_retry.job_id}/files")
    assert resp.status_code == 200
    with zipfile.ZipFile(io.BytesIO(resp.content), "r") as zf:
        assert set(zf.namelist()) == {"PrevOK.docx", "RetriedOK.docx"}
    client.delete(f"/jobs/{j_retry.job_id}")
