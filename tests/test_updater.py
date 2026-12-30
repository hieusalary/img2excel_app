"""Unit tests for GitHub auto-updater module."""

import io
import json
import zipfile
from pathlib import Path
from unittest.mock import patch

from src.updater import apply_update, check_for_update, get_local_version


def test_check_for_update_detects_newer_version(tmp_path: Path) -> None:
    (tmp_path / "version.json").write_text('{"version": "1.0.0"}', encoding="utf-8")
    remote_payload = json.dumps({"version": "1.0.1", "notes": "Fix bug"}).encode("utf-8")

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    with patch("src.updater.urllib.request.urlopen", return_value=_FakeResp(remote_payload)):
        info = check_for_update(base_dir=tmp_path)

    assert info is not None
    assert info["version"] == "1.0.1"


def test_apply_update_preserves_config_json(tmp_path: Path) -> None:
    (tmp_path / "version.json").write_text('{"version": "1.0.0"}', encoding="utf-8")
    (tmp_path / "config.json").write_text('{"api_key": "KEEP_ME"}', encoding="utf-8")
    (tmp_path / "src").mkdir()
    (tmp_path / "src" / "old.py").write_text("# old", encoding="utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("img2excel_app-main/version.json", '{"version": "1.0.2"}')
        zf.writestr("img2excel_app-main/src/old.py", "# new")
        zf.writestr("img2excel_app-main/main.py", "# new main")
        zf.writestr("img2excel_app-main/config.json", '{"api_key": "OVERWRITE_BAD"}')
    zip_bytes = buf.getvalue()

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    with patch("src.updater.urllib.request.urlopen", return_value=_FakeResp(zip_bytes)):
        new_ver = apply_update(base_dir=tmp_path)

    assert new_ver == "1.0.2"
    assert get_local_version(tmp_path) == "1.0.2"
    assert (tmp_path / "src" / "old.py").read_text(encoding="utf-8") == "# new"
    assert json.loads((tmp_path / "config.json").read_text(encoding="utf-8"))["api_key"] == "KEEP_ME"


def test_check_for_update_falls_back_when_api_fails(tmp_path: Path) -> None:
    (tmp_path / "version.json").write_text('{"version": "1.0.2"}', encoding="utf-8")
    remote_payload = json.dumps({"version": "1.0.5", "notes": "Fallback OK"}).encode("utf-8")

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    calls: list[str] = []

    def _fake_urlopen(req, timeout=5):
        calls.append(req.full_url)
        if "api.github.com" in req.full_url:
            raise RuntimeError("API rate limited")
        return _FakeResp(remote_payload)

    with patch("src.updater.urllib.request.urlopen", side_effect=_fake_urlopen):
        info = check_for_update(base_dir=tmp_path)

    assert len(calls) == 2
    assert info is not None
    assert info["version"] == "1.0.5"
