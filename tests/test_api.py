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
