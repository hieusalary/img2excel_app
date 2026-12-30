"""24/7 Bugfix Server: receives bug reports + up to 5 images, verifies & drafts fix via Gemini, emails developer with Approve / Request Change buttons."""

from __future__ import annotations

import base64
import html
import io
import json
import os
import secrets
import smtplib
import time
import urllib.request
import zipfile
from email.message import EmailMessage
from pathlib import Path
from typing import Optional

import httpx
from dotenv import load_dotenv
from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import HTMLResponse
from google import genai
from google.genai import types
from pydantic import BaseModel, Field

load_dotenv()

app = FastAPI(title="Img2Excel 24/7 Bugfix Server", version="1.0.0")

REPORTS_DIR = Path(__file__).resolve().parent / "reports"
REPORTS_DIR.mkdir(parents=True, exist_ok=True)

_LAST_STATUS: dict[str, str] = {"state": "idle", "detail": ""}


class FilePatch(BaseModel):
    path: str = Field(description="Relative file path in repo, e.g. src/excel_builder.py")
    target: str = Field(description="Exact existing code snippet to replace (empty string only if creating a new file)")
    replacement: str = Field(description="New code snippet to replace target with")


class BugAnalysis(BaseModel):
    is_valid_bug: bool = Field(description="True if this appears to be a real bug or actionable issue")
    verification_summary: str = Field(description="Vietnamese explanation of whether the bug is verified and why")
    root_cause: str = Field(description="Vietnamese explanation of the root cause in code")
    fix_explanation: str = Field(description="Vietnamese explanation of how to fix the issue")
    patches: list[FilePatch] = Field(default_factory=list, description="Proposed file updates if applicable")


def _get_env(name: str, default: str = "") -> str:
    return os.environ.get(name, default).strip()


def _fetch_repo_code(repo: str) -> dict[str, str]:
    """Download current main.zip from GitHub and read .py files and version.json."""
    zip_url = f"https://github.com/{repo}/archive/refs/heads/main.zip"
    files: dict[str, str] = {}
    try:
        req = urllib.request.Request(zip_url, headers={"User-Agent": "Img2Excel-BugServer"})
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = resp.read()
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            for name in zf.namelist():
                if "/" not in name or name.endswith("/"):
                    continue
                rel = name.split("/", 1)[1]
                if rel.endswith(".py") or rel == "version.json":
                    if rel.startswith("tests/"):
                        continue
                    files[rel] = zf.read(name).decode("utf-8", errors="replace")
    except Exception:
        pass
    return files


def _analyze_with_gemini(
    description: str,
    app_version: str,
    images: list[tuple[str, str, bytes]],
    repo_files: dict[str, str],
    developer_feedback: str = "",
) -> BugAnalysis:
    api_key = _get_env("GEMINI_API_KEY")
    if not api_key:
        return BugAnalysis(
            is_valid_bug=True,
            verification_summary="Chưa cấu hình GEMINI_API_KEY trên server nên không thể tự phân tích.",
            root_cause="Thiếu GEMINI_API_KEY.",
            fix_explanation="Vui lòng cấu hình GEMINI_API_KEY trên server.",
            patches=[],
        )

    model = _get_env("GEMINI_MODEL", "gemini-3.5-flash-lite")
    client = genai.Client(api_key=api_key)

    code_context = "\n\n".join(
        f"--- FILE: {path} ---\n{content[:12000]}" for path, content in sorted(repo_files.items())
    )
    feedback_section = (
        f"\n\nGÓP Ý SỬA LẠI TỪ DEVELOPER (REQUEST CHANGE):\n{developer_feedback}\n"
        if developer_feedback
        else ""
    )

    prompt = f"""Bạn là kỹ sư phần mềm phụ trách kiểm tra (verify) và sửa lỗi cho ứng dụng Img2Excel (v{app_version}).
Hãy đọc mô tả lỗi của người dùng, xem kỹ các ảnh chụp màn hình đính kèm, và đối chiếu với mã nguồn hiện tại của repo.

MÔ TẢ LỖI TỪ NGƯỜI DÙNG:
{description}
{feedback_section}

MÃ NGUỒN HIỆN TẠI:
{code_context}

YÊU CẦU:
1. Xác minh xem lỗi này có thật không (`is_valid_bug`), giải thích ngắn gọn bằng tiếng Việt (`verification_summary`, `root_cause`, `fix_explanation`).
2. Nếu `is_valid_bug` là `true` (và lỗi nằm trong mã nguồn), BẮT BUỘC phải tạo ít nhất 1 phần tử trong `patches` để sửa lỗi.
   Mỗi phần tử trong `patches` gồm:
   - `path`: đường dẫn file cần sửa (ví dụ `src/app_ui.py` hoặc `src/excel_builder.py`)
   - `target`: đoạn code CŨ chính xác từng ký tự đang có trong file cần thay thế
   - `replacement`: đoạn code MỚI thay thế cho `target`
   (Không cần viết lại toàn bộ file, chỉ cần trích đoạn `target` đủ rõ để thay thế chính xác).
3. Trả về đúng JSON theo schema.
"""
    contents: list = [prompt]
    for _filename, mime, raw in images:
        contents.append(types.Part.from_bytes(data=raw, mime_type=mime))

    last_exc: Exception | None = None
    for attempt in range(3):
        try:
            resp = client.models.generate_content(
                model=model,
                contents=contents,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=BugAnalysis,
                    temperature=0.1,
                ),
            )
            if resp.parsed is not None and isinstance(resp.parsed, BugAnalysis):
                return resp.parsed
            if resp.text:
                return BugAnalysis.model_validate_json(resp.text)
        except Exception as exc:
            last_exc = exc
            if attempt < 2 and any(k in str(exc) for k in ("503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED")):
                time.sleep(2 ** attempt)
                continue
            break

    return BugAnalysis(
        is_valid_bug=True,
        verification_summary=f"AI tạm thời quá tải nên chưa phân tích tự động được ({last_exc}).",
        root_cause="Chưa phân tích tự động do Gemini API tạm bận (503).",
        fix_explanation="Bạn có thể bấm 'Request Change' sau ít phút để AI phân tích lại báo cáo này.",
        patches=[],
    )


def _send_gmail_notification(
    report_id: str,
    token: str,
    description: str,
    app_version: str,
    analysis: BugAnalysis,
    images: list[tuple[str, str, bytes]],
) -> None:
    webhook_url = _get_env("GMAIL_WEBHOOK_URL")
    gmail_user = _get_env("GMAIL_USER")
    gmail_pass = _get_env("GMAIL_APP_PASSWORD").replace(" ", "")
    notify_to = _get_env("NOTIFY_EMAIL") or gmail_user
    if not webhook_url and (not gmail_user or not gmail_pass or not notify_to):
        msg = "Thiếu GMAIL_WEBHOOK_URL (hoặc GMAIL_USER / GMAIL_APP_PASSWORD) trong Environment Variables."
        print(f"[ERROR] {msg}", flush=True)
        raise RuntimeError(msg)

    base_url = _get_env("PUBLIC_BASE_URL", "http://127.0.0.1:8000").rstrip("/")
    approve_url = f"{base_url}/action/{report_id}/approve?token={token}"
    change_url = f"{base_url}/action/{report_id}/request-change?token={token}"

    status_badge = "ĐÃ XÁC MINH LỖI CÓ THẬT" if analysis.is_valid_bug else "CHƯA XÁC MINH ĐƯỢC / CẦN XEM THÊM"
    status_color = "#C62828" if analysis.is_valid_bug else "#EF6C00"
    patched_files = ", ".join(p.path for p in analysis.patches) or "Chưa có patch tự động"

    html_body = f"""
    <html>
      <body style="font-family: Arial, sans-serif; color: #222; line-height: 1.5;">
        <h2 style="margin-bottom: 6px;">[Img2Excel v{html.escape(app_version)}] Báo cáo lỗi mới #{html.escape(report_id)}</h2>
        <p style="display:inline-block; padding:4px 10px; background:{status_color}; color:#fff; border-radius:4px; font-weight:bold;">
          {status_badge}
        </p>

        <h3>1. Mô tả từ người dùng</h3>
        <p style="background:#f5f6f8; padding:12px; border-radius:6px;">{html.escape(description)}</p>

        <h3>2. Kết quả AI Verify</h3>
        <p><b>Xác minh:</b> {html.escape(analysis.verification_summary)}</p>
        <p><b>Nguyên nhân:</b> {html.escape(analysis.root_cause)}</p>
        <p><b>Cách sửa đề xuất:</b> {html.escape(analysis.fix_explanation)}</p>
        <p><b>File dự kiến sửa:</b> <code>{html.escape(patched_files)}</code></p>

        <div style="margin-top: 24px;">
          <a href="{approve_url}" style="display:inline-block; padding:12px 22px; background:#2E7D32; color:#fff; text-decoration:none; border-radius:6px; font-weight:bold; margin-right:12px;">
            ✅ Approve &amp; Cập nhật
          </a>
          <a href="{change_url}" style="display:inline-block; padding:12px 22px; background:#1565C0; color:#fff; text-decoration:none; border-radius:6px; font-weight:bold;">
            ✎ Request Change
          </a>
        </div>
      </body>
    </html>
    """

    subject = f"[Img2Excel] Bug #{report_id} - {status_badge}"

    if webhook_url:
        payload = {
            "to": notify_to,
            "subject": subject,
            "html_body": html_body,
            "attachments": [
                {
                    "filename": filename,
                    "mime": mime,
                    "base64": base64.b64encode(raw).decode("ascii"),
                }
                for filename, mime, raw in images
            ],
        }
        with httpx.Client(timeout=30, follow_redirects=True) as client:
            resp = client.post(webhook_url, json=payload)
            if resp.status_code not in (200, 201):
                raise RuntimeError(f"Google Apps Script webhook error ({resp.status_code}): {resp.text[:300]}")
        return

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = gmail_user
    msg["To"] = notify_to
    msg.set_content(
        f"Báo cáo lỗi #{report_id}\nMô tả: {description}\nVerify: {analysis.verification_summary}\n"
        f"Approve: {approve_url}\nRequest Change: {change_url}"
    )
    msg.add_alternative(html_body, subtype="html")

    for filename, mime, raw in images:
        maintype, _, subtype = mime.partition("/")
        msg.add_attachment(raw, maintype=maintype or "image", subtype=subtype or "png", filename=filename)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=20) as smtp:
        smtp.login(gmail_user, gmail_pass)
        smtp.send_message(msg)


def _bump_patch_version(ver: str) -> str:
    parts = [int(x) if x.isdigit() else 0 for x in ver.strip().split(".")]
    while len(parts) < 3:
        parts.append(0)
    parts[2] += 1
    return ".".join(str(x) for x in parts[:3])


def _apply_patch_text(current_text: str, target: str, replacement: str) -> str | None:
    """Apply a target->replacement edit tolerating CRLF/LF and trailing-space differences."""
    if not target:
        return replacement
    if target in current_text:
        return current_text.replace(target, replacement, 1)

    norm_current = current_text.replace("\r\n", "\n")
    norm_target = target.replace("\r\n", "\n")
    norm_repl = replacement.replace("\r\n", "\n")
    if norm_target in norm_current:
        return norm_current.replace(norm_target, norm_repl, 1)

    # Fallback: match line-by-line ignoring trailing spaces
    cur_lines = norm_current.splitlines(keepends=True)
    tgt_lines = [ln.rstrip() for ln in norm_target.splitlines()]
    if tgt_lines:
        n = len(tgt_lines)
        for i in range(len(cur_lines) - n + 1):
            window = [cur_lines[i + j].rstrip("\r\n").rstrip() for j in range(n)]
            if window == tgt_lines:
                before = "".join(cur_lines[:i])
                after = "".join(cur_lines[i + n :])
                repl_block = norm_repl if norm_repl.endswith("\n") or not after else norm_repl + "\n"
                return before + repl_block + after
    return None


def _push_patches_to_github(patches: list[FilePatch], summary: str) -> str:
    token = _get_env("GITHUB_TOKEN")
    repo = _get_env("GITHUB_REPO", "hieusalary/img2excel_app")
    if not token:
        return "Đã ghi nhận Approve (chưa cấu hình GITHUB_TOKEN trên server nên chưa tự push lên GitHub)."

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

    with httpx.Client(timeout=20) as client:
        # Group patches by file path and apply search-and-replace onto current GitHub file content
        patches_by_file: dict[str, list[FilePatch]] = {}
        for patch in patches:
            clean_path = patch.path.strip().lstrip("./\\").replace("\\", "/")
            if clean_path:
                patches_by_file.setdefault(clean_path, []).append(patch)

        applied_count = 0
        for clean_path, file_patches in patches_by_file.items():
            api_url = f"https://api.github.com/repos/{repo}/contents/{clean_path}"
            sha: Optional[str] = None
            current_text = ""
            get_resp = client.get(api_url, headers=headers)
            if get_resp.status_code == 200:
                file_json = get_resp.json()
                sha = file_json.get("sha")
                current_text = base64.b64decode(file_json["content"]).decode("utf-8")

            updated_text = current_text
            for p in file_patches:
                res = _apply_patch_text(updated_text, p.target, p.replacement)
                if res is None:
                    raise RuntimeError(f"Không tìm thấy đoạn code cần thay trong {clean_path}.")
                updated_text = res

            if updated_text == current_text:
                continue

            payload: dict = {
                "message": f"fix: {summary[:60]}",
                "content": base64.b64encode(updated_text.encode("utf-8")).decode("ascii"),
                "branch": "main",
            }
            if sha:
                payload["sha"] = sha
            put_resp = client.put(api_url, headers=headers, json=payload)
            if put_resp.status_code not in (200, 201):
                raise RuntimeError(f"GitHub API error ({put_resp.status_code}): {put_resp.text}")
            applied_count += 1

        if applied_count == 0:
            raise RuntimeError("Không có thay đổi nào được áp dụng lên GitHub.")

        # Bump version.json so user apps auto-update
        ver_url = f"https://api.github.com/repos/{repo}/contents/version.json"
        ver_resp = client.get(ver_url, headers=headers)
        if ver_resp.status_code == 200:
            ver_json = ver_resp.json()
            ver_sha = ver_json.get("sha")
            cur_data = json.loads(base64.b64decode(ver_json["content"]).decode("utf-8"))
            new_ver = _bump_patch_version(str(cur_data.get("version", "1.0.0")))
            new_ver_content = json.dumps({"version": new_ver, "notes": summary[:120]}, ensure_ascii=False, indent=2)
            client.put(
                ver_url,
                headers=headers,
                json={
                    "message": f"chore: bump version to {new_ver}",
                    "content": base64.b64encode(new_ver_content.encode("utf-8")).decode("ascii"),
                    "sha": ver_sha,
                    "branch": "main",
                },
            )
            return f"Đã tự động push bản sửa lỗi lên GitHub và nâng phiên bản lên v{new_ver}!"

    return "Đã push bản sửa lỗi lên GitHub!"


def _process_report_background(
    report_id: str,
    token: str,
    description: str,
    app_version: str,
    images: list[tuple[str, str, bytes]],
    feedback: str = "",
) -> None:
    try:
        print(f"[REPORT {report_id}] Processing started (images={len(images)})", flush=True)
        _LAST_STATUS.update({"state": "processing", "detail": f"Report {report_id}"})
        repo = _get_env("GITHUB_REPO", "hieusalary/img2excel_app")
        repo_files = _fetch_repo_code(repo)
        analysis = _analyze_with_gemini(description, app_version, images, repo_files, developer_feedback=feedback)

        report_dir = REPORTS_DIR / report_id
        report_dir.mkdir(parents=True, exist_ok=True)
        saved_images: list[dict[str, str]] = []
        for idx, (fname, mime, raw) in enumerate(images):
            safe_name = f"img_{idx}_{Path(fname).name}"
            (report_dir / safe_name).write_bytes(raw)
            saved_images.append({"filename": safe_name, "mime": mime})

        meta = {
            "report_id": report_id,
            "token": token,
            "description": description,
            "app_version": app_version,
            "status": "pending_approval",
            "analysis": analysis.model_dump(),
            "images": saved_images,
        }
        (report_dir / "report.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

        _send_gmail_notification(report_id, token, description, app_version, analysis, images)
        print(f"[REPORT {report_id}] Email sent successfully!", flush=True)
        _LAST_STATUS.update({"state": "sent", "detail": f"Report {report_id} emailed successfully"})
    except Exception as exc:
        print(f"[REPORT {report_id}] FAILED: {exc}", flush=True)
        _LAST_STATUS.update({"state": "error", "detail": f"Report {report_id}: {exc}"})


def _load_report(report_id: str, token: str) -> dict:
    meta_path = REPORTS_DIR / report_id / "report.json"
    if not meta_path.exists():
        raise HTTPException(status_code=404, detail="Không tìm thấy báo cáo lỗi này.")
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    if meta.get("token") != token:
        raise HTTPException(status_code=403, detail="Token xác thực không hợp lệ.")
    return meta


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/status")
def status() -> dict:
    return {
        "gemini_configured": bool(_get_env("GEMINI_API_KEY")),
        "gmail_webhook_configured": bool(_get_env("GMAIL_WEBHOOK_URL")),
        "gmail_user_configured": bool(_get_env("GMAIL_USER")),
        "gmail_pass_configured": bool(_get_env("GMAIL_APP_PASSWORD")),
        "notify_email_configured": bool(_get_env("NOTIFY_EMAIL") or _get_env("GMAIL_USER")),
        "github_token_configured": bool(_get_env("GITHUB_TOKEN")),
        "last_status": _LAST_STATUS,
    }


@app.post("/report")
async def receive_report(
    background_tasks: BackgroundTasks,
    description: str = Form(...),
    app_version: str = Form("1.0.0"),
    images: list[UploadFile] = File(default=[]),
) -> dict[str, str]:
    if len(images) > 5:
        raise HTTPException(status_code=400, detail="Chỉ được đính kèm tối đa 5 ảnh.")

    loaded_images: list[tuple[str, str, bytes]] = []
    for img in images:
        raw = await img.read()
        if raw:
            loaded_images.append((img.filename or "screenshot.png", img.content_type or "image/png", raw))

    report_id = secrets.token_hex(4)
    token = secrets.token_urlsafe(16)

    background_tasks.add_task(
        _process_report_background,
        report_id,
        token,
        description.strip(),
        app_version.strip(),
        loaded_images,
    )
    return {"status": "accepted", "report_id": report_id}


@app.get("/action/{report_id}/approve", response_class=HTMLResponse)
def approve_fix(report_id: str, token: str = Query(...)) -> HTMLResponse:
    meta = _load_report(report_id, token)
    analysis = BugAnalysis.model_validate(meta["analysis"])
    if not analysis.patches:
        msg = "Đã xác nhận Approve, nhưng AI chưa tạo patch code tự động cho báo cáo này."
    else:
        try:
            msg = _push_patches_to_github(analysis.patches, analysis.fix_explanation)
        except Exception as exc:
            print(f"[APPROVE {report_id}] FAILED: {exc}", flush=True)
            return HTMLResponse(
                f"<html><body style='font-family:Arial;padding:32px;'>"
                f"<h2 style='color:#C62828;'>❌ Không thể tự động push lên GitHub cho báo cáo #{html.escape(report_id)}</h2>"
                f"<p><b>Chi tiết lỗi:</b> <code>{html.escape(str(exc))}</code></p>"
                f"<p>Gợi ý: Kiểm tra lại <code>GITHUB_TOKEN</code> trên Render đã cấp quyền <b>Contents: Read and write</b> cho repo <code>hieusalary/img2excel_app</code> chưa.</p>"
                f"</body></html>",
                status_code=500,
            )

    meta["status"] = "approved"
    (REPORTS_DIR / report_id / "report.json").write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return HTMLResponse(
        f"<html><body style='font-family:Arial;padding:32px;'>"
        f"<h2 style='color:#2E7D32;'>✅ Đã Approve báo cáo #{html.escape(report_id)}</h2>"
        f"<p>{html.escape(msg)}</p></body></html>"
    )


@app.get("/action/{report_id}/request-change", response_class=HTMLResponse)
def request_change_form(report_id: str, token: str = Query(...)) -> HTMLResponse:
    _load_report(report_id, token)
    return HTMLResponse(
        f"""
        <html>
          <body style="font-family:Arial; max-width:600px; margin:40px auto;">
            <h2>🔄 Yêu cầu AI sửa lại (Báo cáo #{html.escape(report_id)})</h2>
            <form method="post" action="/action/{html.escape(report_id)}/request-change?token={html.escape(token)}">
              <textarea name="feedback" rows="5" style="width:100%; padding:10px;" placeholder="Nhập yêu cầu chỉnh sửa cho AI..." required></textarea>
              <br><br>
              <button type="submit" style="padding:10px 20px; background:#1565C0; color:#fff; border:none; border-radius:6px; font-weight:bold; cursor:pointer;">
                Gửi yêu cầu sửa lại
              </button>
            </form>
          </body>
        </html>
        """
    )


@app.post("/action/{report_id}/request-change", response_class=HTMLResponse)
def submit_request_change(
    background_tasks: BackgroundTasks,
    report_id: str,
    token: str = Query(...),
    feedback: str = Form(...),
) -> HTMLResponse:
    meta = _load_report(report_id, token)
    report_dir = REPORTS_DIR / report_id
    images: list[tuple[str, str, bytes]] = []
    for item in meta.get("images", []):
        img_file = report_dir / item["filename"]
        if img_file.exists():
            images.append((item["filename"], item.get("mime", "image/png"), img_file.read_bytes()))

    background_tasks.add_task(
        _process_report_background,
        report_id,
        token,
        meta["description"],
        meta["app_version"],
        images,
        feedback.strip(),
    )
    return HTMLResponse(
        f"<html><body style='font-family:Arial;padding:32px;'>"
        f"<h2>🔄 Đã gửi yêu cầu sửa lại cho báo cáo #{html.escape(report_id)}</h2>"
        f"<p>AI đang phân tích lại theo góp ý của bạn và sẽ gửi Email mới cho bạn sau ít giây.</p></body></html>"
    )
