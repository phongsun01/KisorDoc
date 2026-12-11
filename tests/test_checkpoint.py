from unittest.mock import MagicMock, patch

import pytest
from fastapi.testclient import TestClient

import api
from kisorlib.checkpoint import (
    clear_all_checkpoints,
    create_checkpoint,
    delete_checkpoint,
    list_checkpoints,
    record_post_write,
    restore_checkpoint,
)
from kisorlib.config import AppConfig

client = TestClient(api.app)


def test_checkpoint_create_restore_and_manual_edit_warning(tmp_path):
    backup_dir = tmp_path / "backups"
    target = tmp_path / "DuLieu.xlsx"
    original_bytes = b"ORIGINAL-CONTENT-V1"
    target.write_bytes(original_bytes)

    cp = create_checkpoint([target], label="Test backup", backup_dir=backup_dir)
    cid = cp["checkpoint_id"]

    # Simulate tool write + record_post_write
    tool_bytes = b"TOOL-WRITTEN-V2"
    target.write_bytes(tool_bytes)
    record_post_write(cid, backup_dir)

    # Normal restore (no manual edit since tool write) -> restores immediately without confirmation
    res_ok = restore_checkpoint(cid, backup_dir, force=False)
    assert res_ok["ok"] is True
    assert res_ok["needs_confirm"] is False
    assert target.read_bytes() == original_bytes

    # Now simulate tool write again, followed by manual user edit!
    target.write_bytes(tool_bytes)
    record_post_write(cid, backup_dir)
    target.write_bytes(b"USER-MANUAL-EDIT-V3")

    res_warn = restore_checkpoint(cid, backup_dir, force=False)
    assert res_warn["ok"] is False
    assert res_warn["needs_confirm"] is True
    assert "DuLieu.xlsx" in res_warn["modified_files"]
    # File must NOT be overwritten yet
    assert target.read_bytes() == b"USER-MANUAL-EDIT-V3"

    # Force restore after user confirms
    res_forced = restore_checkpoint(cid, backup_dir, force=True)
    assert res_forced["ok"] is True
    assert target.read_bytes() == original_bytes


def test_checkpoint_prune_and_permission_error(tmp_path):
    backup_dir = tmp_path / "backups"
    target = tmp_path / "Sample.xlsx"
    target.write_bytes(b"1234567890")

    # Create 4 checkpoints with max_keep=2
    ids = []
    for i in range(4):
        cp = create_checkpoint([target], label=f"CP-{i}", backup_dir=backup_dir, max_keep=2)
        ids.append(cp["checkpoint_id"])

    listed = list_checkpoints(backup_dir)
    assert listed["count"] == 2
    assert ids[-1] in [item["checkpoint_id"] for item in listed["items"]]

    # Invalid ID traversal rejected
    with pytest.raises(ValueError):
        restore_checkpoint("../evil", backup_dir)

    # PermissionError when target is locked in Excel
    latest_id = ids[-1]
    with patch("kisorlib.checkpoint._check_writable", side_effect=PermissionError("locked")):
        with pytest.raises(PermissionError):
            restore_checkpoint(latest_id, backup_dir, force=True)

    # Delete one & clear all
    delete_checkpoint(latest_id, backup_dir)
    assert list_checkpoints(backup_dir)["count"] == 1
    clear_all_checkpoints(backup_dir)
    assert list_checkpoints(backup_dir)["count"] == 0


def test_checkpoint_api_endpoints_and_loopback_guard(tmp_path):
    cfg = AppConfig(ProjectPath=str(tmp_path), CheckpointFolder="backups")
    target = tmp_path / "Data.xlsx"
    target.write_bytes(b"BEFORE")

    cp = create_checkpoint([target], label="API CP", backup_dir=cfg.checkpoint_path)
    cid = cp["checkpoint_id"]
    target.write_bytes(b"AFTER_TOOL")
    record_post_write(cid, cfg.checkpoint_path)

    with patch("api.load_config", return_value=cfg):
        r_list = client.get("/checkpoints")
        assert r_list.status_code == 200
        assert r_list.json()["count"] == 1

        # Simulate manual edit -> needs_confirm
        target.write_bytes(b"MANUAL_EDIT")
        r_undo_warn = client.post(f"/checkpoints/{cid}/undo", json={"force": False})
        assert r_undo_warn.status_code == 200
        assert r_undo_warn.json()["needs_confirm"] is True
        assert target.read_bytes() == b"MANUAL_EDIT"

        # Confirmed force undo
        r_undo_ok = client.post(f"/checkpoints/{cid}/undo", json={"force": True})
        assert r_undo_ok.status_code == 200
        assert r_undo_ok.json()["ok"] is True
        assert target.read_bytes() == b"BEFORE"

        # Clear all
        r_clear = client.delete("/checkpoints")
        assert r_clear.status_code == 200
        assert r_clear.json()["deleted_count"] == 1

    # Non-loopback must be blocked (403)
    fake_req = MagicMock()
    fake_req.client.host = "192.168.1.50"
    from fastapi import HTTPException

    with pytest.raises(HTTPException) as exc_info:
        api._require_loopback(fake_req)
    assert exc_info.value.status_code == 403


def test_checkpoint_multifile_transactional_rollback_and_orphan_prune(tmp_path):
    import os
    import time

    backup_dir = tmp_path / "backups"
    f1 = tmp_path / "File1.xlsx"
    f2 = tmp_path / "File2.xlsx"
    f1.write_bytes(b"F1-V1")
    f2.write_bytes(b"F2-V1")

    # Create an orphan incomplete folder (>60s old) without meta.json
    orphan = backup_dir / "20260101-000000-orphan"
    orphan.mkdir(parents=True)
    old_ts = time.time() - 120
    os.utime(orphan, (old_ts, old_ts))

    cp = create_checkpoint([f1, f2], label="Multi-file CP", backup_dir=backup_dir)
    cid = cp["checkpoint_id"]
    # Orphan folder must have been pruned automatically, and no .tmp files left
    assert not orphan.exists()
    assert not list((backup_dir / cid).glob("*.tmp"))

    # Modify both files
    f1.write_bytes(b"F1-V2")
    f2.write_bytes(b"F2-V2")
    record_post_write(cid, backup_dir)

    # Simulate failure on second os.replace during restore -> File1 MUST roll back to F1-V2!
    real_replace = os.replace
    call_count = {"n": 0}

    def flaky_replace(src, dst):
        call_count["n"] += 1
        if call_count["n"] == 2:
            raise OSError("Simulated mid-restore disk failure on File2")
        return real_replace(src, dst)

    with patch("kisorlib.checkpoint.os.replace", side_effect=flaky_replace):
        with pytest.raises(OSError):
            restore_checkpoint(cid, backup_dir, force=True)

    assert f1.read_bytes() == b"F1-V2"
    assert f2.read_bytes() == b"F2-V2"

