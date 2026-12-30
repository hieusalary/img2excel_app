"""Unit tests for client-side bug_reporter module."""

import io
from pathlib import Path
from unittest.mock import patch

import pytest

from src.bug_reporter import BugReportError, submit_bug_report


def test_submit_bug_report_rejects_over_5_images(tmp_path: Path) -> None:
    imgs = []
    for i in range(6):
        p = tmp_path / f"img_{i}.png"
        p.write_bytes(b"fake")
        imgs.append(p)

    with pytest.raises(BugReportError, match="tối đa 5"):
        submit_bug_report("https://example.com", "Lỗi test", imgs)


def test_submit_bug_report_requires_url_and_description(tmp_path: Path) -> None:
    with pytest.raises(BugReportError, match="Server"):
        submit_bug_report("", "Lỗi test", [])
    with pytest.raises(BugReportError, match="mô tả"):
        submit_bug_report("https://example.com", "   ", [])


def test_submit_bug_report_sends_multipart_with_images(tmp_path: Path) -> None:
    img1 = tmp_path / "err1.png"
    img1.write_bytes(b"\x89PNG\r\n\x1a\n")

    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    captured = {}

    def _fake_urlopen(req, timeout=30):
        captured["url"] = req.full_url
        captured["data"] = req.data
        return _FakeResp(b'{"status": "accepted", "report_id": "abcd1234"}')

    with patch("src.bug_reporter.urllib.request.urlopen", side_effect=_fake_urlopen):
        res = submit_bug_report("https://bug.example.com/", "Không tính tổng", [img1], app_version="1.0.0")

    assert res["status"] == "accepted"
    assert captured["url"] == "https://bug.example.com/report"
    assert b"err1.png" in captured["data"]
    assert b"1.0.0" in captured["data"]


def test_submit_bug_report_allows_zero_images() -> None:
    class _FakeResp(io.BytesIO):
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

    captured = {}

    def _fake_urlopen(req, timeout=90):
        captured["data"] = req.data
        return _FakeResp(b'{"status": "accepted", "report_id": "noimg123"}')

    with patch("src.bug_reporter.urllib.request.urlopen", side_effect=_fake_urlopen):
        res = submit_bug_report("https://bug.example.com", "Lỗi không có ảnh", [], app_version="1.0.5")

    assert res["status"] == "accepted"
    assert b"noimg123" not in captured["data"]
    assert "Lỗi không có ảnh".encode("utf-8") in captured["data"]
