"""Auto-updater using GitHub repository zip archive (no git CLI required on user PC)."""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path
from typing import Callable, Optional

from src.config import get_app_base_dir

GITHUB_REPO = "hieusalary/img2excel_app"
API_VERSION_URL = f"https://api.github.com/repos/{GITHUB_REPO}/contents/version.json"
VERSION_URL = f"https://raw.githubusercontent.com/{GITHUB_REPO}/main/version.json"
ZIP_URL = f"https://github.com/{GITHUB_REPO}/archive/refs/heads/main.zip"

_UPDATABLE_FILES = (
    "main.py",
    "requirements.txt",
    "version.json",
    "Cai_dat_1_lan.bat",
    "Mo_App_Img2Excel.vbs",
    "HUONG_DAN_SU_DUNG.txt",
)


class UpdateError(Exception):
    """Raised when checking or applying an update fails."""


def _parse_version(version_str: str) -> tuple[int, ...]:
    parts: list[int] = []
    for token in version_str.strip().lstrip("vV").split("."):
        digits = "".join(ch for ch in token if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts) or (0,)


def get_local_version(base_dir: Path | None = None) -> str:
    root = base_dir or get_app_base_dir()
    ver_file = root / "version.json"
    if not ver_file.exists():
        return "1.0.0"
    try:
        data = json.loads(ver_file.read_text(encoding="utf-8"))
        return str(data.get("version", "1.0.0")).strip()
    except (OSError, json.JSONDecodeError):
        return "1.0.0"


def check_for_update(
    base_dir: Path | None = None,
    timeout: int = 5,
) -> dict[str, str] | None:
    """Return {'version': ..., 'notes': ...} if a newer version exists on GitHub, else None."""
    data = None
    for url, extra_headers in (
        (API_VERSION_URL, {"Accept": "application/vnd.github.raw+json"}),
        (VERSION_URL, {}),
    ):
        try:
            headers = {"User-Agent": "Img2Excel-Updater", "Cache-Control": "no-cache", **extra_headers}
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                break
        except Exception:
            continue

    if not isinstance(data, dict):
        return None

    remote_ver = str(data.get("version", "")).strip()
    if not remote_ver:
        return None

    local_ver = get_local_version(base_dir)
    if _parse_version(remote_ver) > _parse_version(local_ver):
        return {
            "version": remote_ver,
            "notes": str(data.get("notes", "")).strip(),
        }
    return None


def apply_update(
    base_dir: Path | None = None,
    progress_callback: Optional[Callable[[str], None]] = None,
) -> str:
    """Download latest main.zip from GitHub and update code files while preserving config.json."""
    root = base_dir or get_app_base_dir()
    old_req_path = root / "requirements.txt"
    old_req = old_req_path.read_text(encoding="utf-8") if old_req_path.exists() else ""

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        zip_path = tmp_path / "update.zip"

        if progress_callback:
            progress_callback("Đang tải bản cập nhật từ GitHub...")

        try:
            req = urllib.request.Request(ZIP_URL, headers={"User-Agent": "Img2Excel-Updater"})
            with urllib.request.urlopen(req, timeout=30) as resp:
                zip_path.write_bytes(resp.read())
        except Exception as exc:
            raise UpdateError(f"Không thể tải bản cập nhật: {exc}") from exc

        if progress_callback:
            progress_callback("Đang giải nén và cài đặt bản mới...")

        extract_dir = tmp_path / "extracted"
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(extract_dir)

        # GitHub archives contain a single top-level folder like img2excel_app-main/
        subdirs = [p for p in extract_dir.iterdir() if p.is_dir()]
        if not subdirs:
            raise UpdateError("File cập nhật tải về không hợp lệ.")
        src_root = subdirs[0]

        src_pkg = src_root / "src"
        if src_pkg.is_dir():
            dest_pkg = root / "src"
            dest_pkg.mkdir(parents=True, exist_ok=True)
            for py_file in src_pkg.rglob("*.py"):
                rel = py_file.relative_to(src_pkg)
                target = dest_pkg / rel
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(py_file, target)

        for fname in _UPDATABLE_FILES:
            candidate = src_root / fname
            if candidate.exists():
                shutil.copy2(candidate, root / fname)

    new_req_path = root / "requirements.txt"
    new_req = new_req_path.read_text(encoding="utf-8") if new_req_path.exists() else ""
    if new_req != old_req and new_req_path.exists():
        if progress_callback:
            progress_callback("Đang cập nhật thư viện mới...")
        subprocess.run(
            [sys.executable, "-m", "pip", "install", "-r", str(new_req_path)],
            check=False,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )

    return get_local_version(root)
