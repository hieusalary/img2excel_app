"""Unit tests for config module (TC-U06)."""

from pathlib import Path

from src.config import get_api_key, load_config, save_config, set_api_key


def test_load_missing_config_returns_defaults(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    cfg_path = tmp_path / "missing.json"
    cfg = load_config(cfg_path)
    assert cfg["api_key"] == ""
    assert cfg["model"] == "gemini-3.5-flash-lite"
    assert get_api_key(cfg_path) == ""


def test_save_and_load_api_key(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("GEMINI_API_KEY", raising=False)
    cfg_path = tmp_path / "nested" / "config.json"
    set_api_key("  test-key-123  ", cfg_path)
    assert get_api_key(cfg_path) == "test-key-123"

    cfg = load_config(cfg_path)
    cfg["output_dir"] = str(tmp_path)
    save_config(cfg, cfg_path)
    assert load_config(cfg_path)["output_dir"] == str(tmp_path)
