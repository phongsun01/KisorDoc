import pytest
from pydantic import ValidationError
from kisorlib.engine import GenerateRequest


def test_generate_request_validation():
    # Test validation thành công
    req = GenerateRequest(
        option="Opt1",
        package_id="MS26-01",
        templates=["BaoCao", "TuTrinh"]
    )
    assert req.option == "Opt1"
    assert req.package_id == "MS26-01"
    assert req.templates == ["BaoCao", "TuTrinh"]
    assert req.dry_run is False

    # Test validation lỗi: thiếu option
    with pytest.raises(ValidationError):
        GenerateRequest(
            option="",
            package_id="MS26-01",
            templates=["BaoCao"]
        )

    # Test validation lỗi: template trống
    with pytest.raises(ValidationError):
        GenerateRequest(
            option="Opt1",
            package_id="MS26-01",
            templates=[]
        )


def test_list_templates_excludes_bak_and_temp_files(tmp_path, monkeypatch):
    from kisorlib.config import AppConfig
    from kisorlib.engine import list_templates

    opt_dir = tmp_path / "2. Templates" / "Opt1"
    bak_dir = opt_dir / "bak"
    opt_dir.mkdir(parents=True)
    bak_dir.mkdir(parents=True)

    (opt_dir / "1. Hop dong.docx").write_text("ok", encoding="utf-8")
    (opt_dir / "1. Hop dong.bak.docx").write_text("bak", encoding="utf-8")
    (opt_dir / "2. Quyet dinh.bak_20260810.docx").write_text("bak", encoding="utf-8")
    (opt_dir / "~$1. Hop dong.docx").write_text("lock", encoding="utf-8")
    (opt_dir / "3. Tam.tmp.docx").write_text("tmp", encoding="utf-8")
    (bak_dir / "4. Old.docx").write_text("bakdir", encoding="utf-8")

    cfg = AppConfig(ProjectPath=str(tmp_path))
    monkeypatch.setattr("kisorlib.config.load_config", lambda: cfg)

    assert list_templates("Opt1") == ["1. Hop dong"]
