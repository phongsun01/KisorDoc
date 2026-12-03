from unittest.mock import patch

from kisorlib.config import AppConfig
from kisorlib.file_utils import clear_output_folder


def test_clear_output_folder_does_not_kill_word_by_default(tmp_path):
    cfg = AppConfig(ProjectPath=str(tmp_path), CloseWord="false")
    cfg.output_path.mkdir(parents=True, exist_ok=True)
    (cfg.output_path / "old.docx").write_text("x", encoding="utf-8")

    with patch("kisorlib.file_utils.subprocess.run") as mock_run:
        clear_output_folder(cfg)
        mock_run.assert_not_called()

    assert cfg.output_path.exists()
    assert list(cfg.output_path.iterdir()) == []


def test_clear_output_folder_kills_word_only_when_enabled(tmp_path):
    cfg = AppConfig(
        ProjectPath=str(tmp_path),
        CloseWord="true",
        TaskManagerProcess="WINWORD.exe",
    )
    cfg.output_path.mkdir(parents=True, exist_ok=True)

    with patch("kisorlib.file_utils.subprocess.run") as mock_run, patch(
        "kisorlib.file_utils.time.sleep"
    ):
        clear_output_folder(cfg)
        mock_run.assert_called_once_with(
            ["taskkill", "/F", "/IM", "WINWORD.exe"],
            capture_output=True,
            timeout=5,
        )
