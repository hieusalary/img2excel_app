"""Configuration management for Img2Excel."""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any

DEFAULT_MODEL = "gemini-3.5-flash-lite"


def get_app_base_dir() -> Path:
    """Return the directory of the .exe (when frozen) or project root."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_default_config_path() -> Path:
    """Return config.json next to the app, falling back to %APPDATA% if needed."""
    local_cfg = get_app_base_dir() / "config.json"
    if local_cfg.exists():
        return local_cfg
    try:
        local_cfg.parent.mkdir(parents=True, exist_ok=True)
        # Test writeability in app dir so portable .exe + config.json works out of the box
        test_file = local_cfg.parent / ".write_test"
        test_file.touch()
        test_file.unlink()
        return local_cfg
    except OSError:
        appdata = os.environ.get("APPDATA")
        if appdata:
            return Path(appdata) / "Img2Excel" / "config.json"
        return Path.home() / ".img2excel" / "config.json"


def get_default_output_dir() -> Path:
    """Return a user-friendly default folder for exported Excel files."""
    desktop = Path.home() / "Desktop"
    if desktop.exists():
        return desktop
    documents = Path.home() / "Documents"
    if documents.exists():
        return documents
    return Path.home()


def load_config(config_path: Path | None = None) -> dict[str, Any]:
    """Load configuration from disk, returning defaults if missing or invalid."""
    path = config_path or get_default_config_path()
    defaults: dict[str, Any] = {
        "api_key": "",
        "model": DEFAULT_MODEL,
        "output_dir": str(get_default_output_dir()),
        "bug_report_url": "https://bug-server.onrender.com",
    }
    if not path.exists():
        return defaults
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            defaults.update(data)
    except (OSError, json.JSONDecodeError):
        pass
    return defaults


def save_config(config: dict[str, Any], config_path: Path | None = None) -> Path:
    """Persist configuration to disk."""
    path = config_path or get_default_config_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def get_api_key(config_path: Path | None = None) -> str:
    """Get the stored Gemini API key (or empty string if not set)."""
    env_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if env_key:
        return env_key
    return str(load_config(config_path).get("api_key", "")).strip()


def set_api_key(api_key: str, config_path: Path | None = None) -> Path:
    """Save the Gemini API key into config."""
    cfg = load_config(config_path)
    cfg["api_key"] = api_key.strip()
    return save_config(cfg, config_path)
