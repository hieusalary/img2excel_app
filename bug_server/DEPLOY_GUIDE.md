# Hướng dẫn đưa Server báo lỗi 24/7 lên Render (Miễn phí)

1. Đăng nhập **https://render.com** bằng tài khoản GitHub (`hieusalary`).
2. Chọn **New +** → **Web Service** → chọn repo `hieusalary/img2excel_app`.
3. Điền cấu hình:
   - **Root Directory:** `bug_server`
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `uvicorn main:app --host 0.0.0.0 --port $PORT`
4. Trong mục **Environment Variables**, thêm các biến sau:
   - `GEMINI_API_KEY`: API key dành cho bugfix của bạn.
   - `GMAIL_USER`: Gmail dùng để gửi thông báo.
   - `GMAIL_APP_PASSWORD`: Mật khẩu ứng dụng 16 ký tự của Gmail đó (tạo tại Google Account → Security → 2-Step Verification → App passwords).
   - `NOTIFY_EMAIL`: Gmail nhận thông báo lỗi của bạn.
   - `PUBLIC_BASE_URL`: Link Render cấp cho service (ví dụ `https://img2excel-bugfix-server.onrender.com`).
   - `GITHUB_REPO`: `hieusalary/img2excel_app`
   - `GITHUB_TOKEN` *(tùy chọn)*: Personal Access Token (quyền Contents: Read & Write) để khi bấm **✅ Approve** trong mail, server tự động đẩy bản sửa lỗi lên GitHub luôn.
5. Sau khi Render chạy xong, copy URL của server (ví dụ `https://img2excel-bugfix-server.onrender.com`) dán vào ô **Địa chỉ Server báo lỗi** trong **⚙ Cài đặt** của app (hoặc `config.json` trước khi gửi zip cho người dùng).
