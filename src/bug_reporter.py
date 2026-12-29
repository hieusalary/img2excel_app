"""Client-side bug report sender (supports description + up to 5 images)."""

from __future__ import annotations

import json
import mimetypes
import uuid
import urllib.error
import urllib.request
from pathlib import Path
from typing import Sequence

MAX_REPORT_IMAGES = 5


class BugReportError(Exception):
    """Raised when sending a bug report fails."""


def submit_bug_report(
    server_url: str,
    description: str,
    image_paths: Sequence[str | Path],
    app_version: str = "1.0.0",
    timeout: int = 30,
) -> dict:
    """Send a bug report with description and up to 5 images to the bugfix server."""
    url = server_url.strip().rstrip("/")
    if not url:
        raise BugReportError("Chưa cấu hình địa chỉ Server báo lỗi trong phần Cài đặt.")

    desc = description.strip()
    if not desc:
        raise BugReportError("Vui lòng nhập mô tả ngắn gọn về lỗi.")

    paths = [Path(p) for p in image_paths]
    if len(paths) > MAX_REPORT_IMAGES:
        raise BugReportError(f"Chỉ được đính kèm tối đa {MAX_REPORT_IMAGES} ảnh.")

    boundary = f"----Img2ExcelBoundary{uuid.uuid4().hex}"
    body_parts: list[bytes] = []

    def _add_field(name: str, value: str) -> None:
        body_parts.append(f"--{boundary}\r\n".encode("utf-8"))
        body_parts.append(f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode("utf-8"))
        body_parts.append(value.encode("utf-8"))
        body_parts.append(b"\r\n")

    _add_field("description", desc)
    _add_field("app_version", app_version)

    for idx, p in enumerate(paths):
        if not p.exists() or not p.is_file():
            raise BugReportError(f"Không tìm thấy ảnh: {p.name}")
        mime, _ = mimetypes.guess_type(str(p))
        mime = mime or "application/octet-stream"
        body_parts.append(f"--{boundary}\r\n".encode("utf-8"))
        body_parts.append(
            f'Content-Disposition: form-data; name="images"; filename="{p.name}"\r\n'.encode("utf-8")
        )
        body_parts.append(f"Content-Type: {mime}\r\n\r\n".encode("utf-8"))
        body_parts.append(p.read_bytes())
        body_parts.append(b"\r\n")

    body_parts.append(f"--{boundary}--\r\n".encode("utf-8"))
    payload = b"".join(body_parts)

    req = urllib.request.Request(
        f"{url}/report",
        data=payload,
        method="POST",
        headers={
            "Content-Type": f"multipart/form-data; boundary={boundary}",
            "User-Agent": f"Img2Excel/{app_version}",
        },
    )

    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8")
            return json.loads(raw) if raw else {"status": "ok"}
    except urllib.error.HTTPError as exc:
        raise BugReportError(f"Server báo lỗi (HTTP {exc.code}). Vui lòng thử lại sau.") from exc
    except Exception as exc:
        raise BugReportError(f"Không thể kết nối tới Server báo lỗi: {exc}") from exc
