"""Automated regression tests for bug_server patch matching and endpoints."""

import json
import sys
from pathlib import Path
from unittest.mock import patch

import pytest

# Import bug_server/main.py cleanly without colliding with root main.py
_BUG_SERVER_DIR = Path(__file__).resolve().parent.parent / "bug_server"
if str(_BUG_SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(_BUG_SERVER_DIR))

import importlib.util

_spec = importlib.util.spec_from_file_location("bug_server_main", _BUG_SERVER_DIR / "main.py")
assert _spec and _spec.loader
bug_server_main = importlib.util.module_from_spec(_spec)
sys.modules["bug_server_main"] = bug_server_main
_spec.loader.exec_module(bug_server_main)


def test_apply_patch_text_handles_crlf_and_trailing_spaces() -> None:
    current = "def foo():\r\n    x = 1   \r\n    return x\r\n"
    target_lf = "def foo():\n    x = 1\n    return x"
    replacement = "def foo():\n    x = 2\n    return x"

    updated = bug_server_main._apply_patch_text(current, target_lf, replacement)
    assert updated is not None
    assert "x = 2" in updated


def test_apply_patch_text_returns_none_when_missing() -> None:
    current = "def bar():\n    pass\n"
    assert bug_server_main._apply_patch_text(current, "def nonexistent():", "pass") is None


def test_approve_fix_returns_clear_500_html_on_github_error(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr(bug_server_main, "REPORTS_DIR", tmp_path)
    report_dir = tmp_path / "deadbeef"
    report_dir.mkdir(parents=True)
    (report_dir / "report.json").write_text(
        json.dumps(
            {
                "report_id": "deadbeef",
                "token": "secret123",
                "description": "Test bug",
                "app_version": "1.0.5",
                "status": "pending_approval",
                "analysis": {
                    "is_valid_bug": True,
                    "verification_summary": "Verified",
                    "root_cause": "Bug",
                    "fix_explanation": "Fix it",
                    "patches": [{"path": "src/ai_extractor.py", "target": "old", "replacement": "new"}],
                },
                "images": [],
            }
        ),
        encoding="utf-8",
    )

    with patch.object(bug_server_main, "_push_patches_to_github", side_effect=RuntimeError("GitHub 403")):
        resp = bug_server_main.approve_fix("deadbeef", token="secret123")

    assert resp.status_code == 500
    assert "GitHub 403" in resp.body.decode("utf-8")
