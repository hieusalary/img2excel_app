"""Minimalist desktop UI for non-technical users."""

from __future__ import annotations

import os
import subprocess
import threading
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from src.ai_extractor import ExtractionError, extract_workbook
from src.bug_reporter import MAX_REPORT_IMAGES, BugReportError, submit_bug_report
from src.config import DEFAULT_MODEL, get_api_key, load_config, save_config
from src.excel_builder import build_excel
from src.input_loader import InputLoadError, PageImage, load_file
from src.updater import UpdateError, apply_update, check_for_update, get_local_version

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class SettingsDialog(ctk.CTkToplevel):
    """Simple popup to configure Gemini API Key and output folder."""

    def __init__(self, master: ctk.CTk) -> None:
        super().__init__(master)
        self.title("Cài đặt")
        self.geometry("480x330")
        self.resizable(False, False)
        self.transient(master)
        self.grab_set()

        cfg = load_config()

        ctk.CTkLabel(
            self,
            text="Gemini API Key:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(anchor="w", padx=20, pady=(16, 4))

        self.api_entry = ctk.CTkEntry(self, width=440, show="*")
        self.api_entry.pack(padx=20)
        if cfg.get("api_key"):
            self.api_entry.insert(0, cfg["api_key"])

        ctk.CTkLabel(
            self,
            text="Thư mục lưu file Excel:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(anchor="w", padx=20, pady=(12, 4))

        folder_frame = ctk.CTkFrame(self, fg_color="transparent")
        folder_frame.pack(fill="x", padx=20)

        self.folder_entry = ctk.CTkEntry(folder_frame, width=340)
        self.folder_entry.pack(side="left", padx=(0, 8))
        self.folder_entry.insert(0, cfg.get("output_dir", ""))

        ctk.CTkButton(
            folder_frame,
            text="Chọn...",
            width=90,
            command=self._choose_folder,
        ).pack(side="left")

        ctk.CTkLabel(
            self,
            text="Địa chỉ Server báo lỗi (tùy chọn):",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(anchor="w", padx=20, pady=(12, 4))

        self.bug_url_entry = ctk.CTkEntry(self, width=440, placeholder_text="https://...")
        self.bug_url_entry.pack(padx=20)
        if cfg.get("bug_report_url"):
            self.bug_url_entry.insert(0, cfg["bug_report_url"])

        btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        btn_frame.pack(fill="x", padx=20, pady=(20, 12))

        ctk.CTkButton(
            btn_frame,
            text="Lưu cài đặt",
            width=140,
            command=self._save,
        ).pack(side="right")

        ctk.CTkButton(
            btn_frame,
            text="Đóng",
            width=100,
            fg_color="gray50",
            hover_color="gray40",
            command=self.destroy,
        ).pack(side="right", padx=(0, 10))

    def _choose_folder(self) -> None:
        selected = filedialog.askdirectory(title="Chọn thư mục lưu file Excel")
        if selected:
            self.folder_entry.delete(0, "end")
            self.folder_entry.insert(0, selected)

    def _save(self) -> None:
        cfg = load_config()
        cfg["api_key"] = self.api_entry.get().strip()
        out_dir = self.folder_entry.get().strip()
        if out_dir:
            cfg["output_dir"] = out_dir
        cfg["bug_report_url"] = self.bug_url_entry.get().strip()
        save_config(cfg)
        messagebox.showinfo("Thành công", "Đã lưu cài đặt!", parent=self)
        self.destroy()


class BugReportDialog(ctk.CTkToplevel):
    """Dialog allowing end users to describe a bug and attach up to 5 screenshots."""

    def __init__(self, master: ctk.CTk) -> None:
        super().__init__(master)
        self.title("Báo cáo lỗi")
        self.geometry("520x520")
        self.minsize(480, 460)
        self.transient(master)
        self.grab_set()

        self.attached_images: list[Path] = []
        self._is_sending = False

        # Pack bottom buttons first so Submit is always visible regardless of DPI/scaling
        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(side="bottom", fill="x", padx=20, pady=(6, 16))

        self.send_btn = ctk.CTkButton(
            btn_row,
            text="Submit (Gửi báo cáo)",
            width=180,
            height=36,
            fg_color="#D97706",
            hover_color="#B45309",
            text_color="white",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._send,
        )
        self.send_btn.pack(side="right")

        ctk.CTkButton(
            btn_row,
            text="Đóng",
            width=90,
            height=36,
            fg_color="gray50",
            hover_color="gray40",
            command=self.destroy,
        ).pack(side="right", padx=(0, 10))

        self.status_label = ctk.CTkLabel(self, text="", text_color="gray60")
        self.status_label.pack(side="bottom", anchor="w", padx=20, pady=(0, 4))

        ctk.CTkLabel(
            self,
            text="Mô tả ngắn gọn lỗi bạn gặp phải:",
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(anchor="w", padx=20, pady=(16, 4))

        self.desc_box = ctk.CTkTextbox(self, height=100)
        self.desc_box.pack(fill="x", padx=20)

        attach_row = ctk.CTkFrame(self, fg_color="transparent")
        attach_row.pack(fill="x", padx=20, pady=(12, 6))

        self.add_img_btn = ctk.CTkButton(
            attach_row,
            text=f"📎 Đính kèm ảnh / Screenshot (tùy chọn, tối đa {MAX_REPORT_IMAGES})",
            command=self._choose_images,
        )
        self.add_img_btn.pack(side="left")

        self.count_label = ctk.CTkLabel(
            attach_row,
            text=f"0 / {MAX_REPORT_IMAGES} ảnh",
            text_color="gray60",
        )
        self.count_label.pack(side="right")

        self.img_list_frame = ctk.CTkScrollableFrame(self, height=90)
        self.img_list_frame.pack(fill="both", expand=True, padx=20, pady=(0, 8))

    def _choose_images(self) -> None:
        if self._is_sending:
            return
        remaining = MAX_REPORT_IMAGES - len(self.attached_images)
        if remaining <= 0:
            messagebox.showwarning("Đã đủ ảnh", f"Chỉ được đính kèm tối đa {MAX_REPORT_IMAGES} ảnh.", parent=self)
            return
        paths = filedialog.askopenfilenames(
            title="Chọn ảnh chụp màn hình hoặc ảnh liên quan đến lỗi",
            filetypes=[("Hình ảnh", "*.png *.jpg *.jpeg *.webp *.bmp")],
            parent=self,
        )
        if not paths:
            return
        for p in paths:
            if len(self.attached_images) >= MAX_REPORT_IMAGES:
                messagebox.showwarning(
                    "Giới hạn ảnh",
                    f"Chỉ lấy tối đa {MAX_REPORT_IMAGES} ảnh đầu tiên.",
                    parent=self,
                )
                break
            path_obj = Path(p)
            if path_obj not in self.attached_images:
                self.attached_images.append(path_obj)
        self._refresh_image_list()

    def _remove_image(self, idx: int) -> None:
        if 0 <= idx < len(self.attached_images):
            self.attached_images.pop(idx)
            self._refresh_image_list()

    def _refresh_image_list(self) -> None:
        for child in self.img_list_frame.winfo_children():
            child.destroy()
        self.count_label.configure(text=f"{len(self.attached_images)} / {MAX_REPORT_IMAGES} ảnh")
        for idx, img_path in enumerate(self.attached_images):
            row = ctk.CTkFrame(self.img_list_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=f"{idx + 1}. {img_path.name}", anchor="w").pack(
                side="left", fill="x", expand=True
            )
            ctk.CTkButton(
                row,
                text="Xóa",
                width=55,
                height=24,
                fg_color="gray45",
                hover_color="gray35",
                command=lambda i=idx: self._remove_image(i),
            ).pack(side="right")

    def _send(self) -> None:
        if self._is_sending:
            return
        cfg = load_config()
        server_url = str(cfg.get("bug_report_url", "")).strip()
        if not server_url:
            messagebox.showwarning(
                "Chưa cấu hình Server",
                "Chưa có địa chỉ Server báo lỗi. Vui lòng nhập URL Server trong phần '⚙ Cài đặt'.",
                parent=self,
            )
            return

        description = self.desc_box.get("1.0", "end").strip()
        if not description:
            messagebox.showwarning("Thiếu mô tả", "Vui lòng nhập mô tả ngắn gọn về lỗi.", parent=self)
            return

        self._is_sending = True
        self.send_btn.configure(state="disabled")
        self.add_img_btn.configure(state="disabled")
        self.status_label.configure(text="Đang gửi báo cáo lỗi...", text_color=("gray10", "gray90"))

        images = list(self.attached_images)
        version = get_local_version()

        def _worker() -> None:
            try:
                submit_bug_report(
                    server_url=server_url,
                    description=description,
                    image_paths=images,
                    app_version=version,
                )

                def _ok() -> None:
                    self._is_sending = False
                    messagebox.showinfo(
                        "Đã gửi báo cáo",
                        "Cảm ơn bạn! Báo cáo lỗi đã được gửi đi để kiểm tra và khắc phục.",
                        parent=self,
                    )
                    self.destroy()

                self.after(0, _ok)
            except BugReportError as exc:
                msg = str(exc)

                def _err() -> None:
                    self._is_sending = False
                    self.send_btn.configure(state="normal")
                    self.add_img_btn.configure(state="normal")
                    self.status_label.configure(text=msg, text_color="#C62828")
                    messagebox.showerror("Không thể gửi báo cáo", msg, parent=self)

                self.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()


class Img2ExcelApp(ctk.CTk):
    """Main application window with a simple 3-step workflow."""

    def __init__(self) -> None:
        super().__init__()
        self.title("Chuyển Ảnh & PDF sang Excel")
        self.geometry("620x520")
        self.minsize(560, 490)

        self.selected_files: list[Path] = []
        self.last_output_path: Path | None = None
        self._is_running = False

        self._build_ui()
        self.after(1200, lambda: self._check_update_async(silent=True))

    def _build_ui(self) -> None:
        # Header
        header_frame = ctk.CTkFrame(self, fg_color="transparent")
        header_frame.pack(fill="x", padx=24, pady=(18, 10))

        ctk.CTkLabel(
            header_frame,
            text=f"Chuyển Ảnh & PDF sang Excel (v{get_local_version()})",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).pack(side="left")

        ctk.CTkButton(
            header_frame,
            text="⚙ Cài đặt",
            width=95,
            fg_color="gray45",
            hover_color="gray35",
            command=self._open_settings,
        ).pack(side="right")

        self.update_btn = ctk.CTkButton(
            header_frame,
            text="🔄 Cập nhật",
            width=95,
            fg_color="gray45",
            hover_color="gray35",
            command=lambda: self._check_update_async(silent=False),
        )
        self.update_btn.pack(side="right", padx=(0, 8))

        # Step 1: Choose files
        step1 = ctk.CTkFrame(self)
        step1.pack(fill="x", padx=24, pady=8)

        ctk.CTkLabel(
            step1,
            text="Bước 1: Chọn ảnh hoặc file PDF cần chuyển",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(12, 8))

        file_row = ctk.CTkFrame(step1, fg_color="transparent")
        file_row.pack(fill="x", padx=16, pady=(0, 8))

        self.choose_btn = ctk.CTkButton(
            file_row,
            text="Chọn Ảnh / PDF...",
            width=160,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._choose_files,
        )
        self.choose_btn.pack(side="left")

        self.file_label = ctk.CTkLabel(
            file_row,
            text="Chưa chọn file nào",
            text_color="gray60",
            anchor="w",
        )
        self.file_label.pack(side="left", padx=(14, 0), fill="x", expand=True)

        self.merge_var = ctk.BooleanVar(value=False)
        self.merge_checkbox = ctk.CTkCheckBox(
            step1,
            text="Gộp nhiều trang PDF vào cùng 1 bảng (nếu bảng kéo dài qua nhiều trang)",
            variable=self.merge_var,
            font=ctk.CTkFont(size=12),
        )
        self.merge_checkbox.pack(anchor="w", padx=16, pady=(2, 12))

        # Step 2: Convert
        step2 = ctk.CTkFrame(self)
        step2.pack(fill="x", padx=24, pady=8)

        ctk.CTkLabel(
            step2,
            text="Bước 2: Tạo file Excel có sẵn công thức",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(12, 8))

        self.convert_btn = ctk.CTkButton(
            step2,
            text="Chuyển sang Excel",
            height=44,
            font=ctk.CTkFont(size=15, weight="bold"),
            fg_color="#1F6AA5",
            hover_color="#144870",
            command=self._start_conversion,
        )
        self.convert_btn.pack(fill="x", padx=16, pady=(0, 10))

        self.progress_bar = ctk.CTkProgressBar(step2)
        self.progress_bar.pack(fill="x", padx=16, pady=(0, 6))
        self.progress_bar.set(0)

        self.status_label = ctk.CTkLabel(
            step2,
            text="Sẵn sàng",
            font=ctk.CTkFont(size=12),
            text_color="gray60",
            anchor="w",
        )
        self.status_label.pack(fill="x", padx=16, pady=(0, 12))

        # Step 3: Result actions
        step3 = ctk.CTkFrame(self)
        step3.pack(fill="x", padx=24, pady=8)

        ctk.CTkLabel(
            step3,
            text="Bước 3: Mở kết quả",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(12, 8))

        btn_row = ctk.CTkFrame(step3, fg_color="transparent")
        btn_row.pack(fill="x", padx=16, pady=(0, 14))

        self.open_file_btn = ctk.CTkButton(
            btn_row,
            text="Mở file Excel ngay",
            height=38,
            fg_color="#2E7D32",
            hover_color="#1B5E20",
            state="disabled",
            command=self._open_excel,
        )
        self.open_file_btn.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.open_folder_btn = ctk.CTkButton(
            btn_row,
            text="Mở thư mục chứa file",
            height=38,
            fg_color="gray45",
            hover_color="gray35",
            state="disabled",
            command=self._open_folder,
        )
        self.open_folder_btn.pack(side="left", fill="x", expand=True)

        # Footer: Sticky bottom bar with distinct background for Bug Report
        footer_frame = ctk.CTkFrame(self, fg_color=("#E6EAF0", "#26292E"), corner_radius=0, height=48)
        footer_frame.pack(side="bottom", fill="x")
        footer_frame.pack_propagate(False)

        ctk.CTkLabel(
            footer_frame,
            text="Gặp sự cố khi sử dụng?",
            font=ctk.CTkFont(size=12),
            text_color=("gray35", "gray70"),
        ).pack(side="left", padx=(24, 0))

        ctk.CTkButton(
            footer_frame,
            text="🐞 Báo cáo lỗi",
            width=130,
            height=30,
            fg_color="#D97706",
            hover_color="#B45309",
            text_color="white",
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._open_bug_report,
        ).pack(side="right", padx=24, pady=9)

    def _open_settings(self) -> None:
        SettingsDialog(self)

    def _open_bug_report(self) -> None:
        BugReportDialog(self)

    def _check_update_async(self, silent: bool = False) -> None:
        if self._is_running:
            return

        def _worker() -> None:
            info = check_for_update()

            def _on_checked() -> None:
                if info:
                    notes = f"\n\nNội dung mới: {info['notes']}" if info.get("notes") else ""
                    ask = messagebox.askyesno(
                        "Có bản cập nhật mới",
                        f"Đã có phiên bản mới (v{info['version']}).{notes}\n\nBạn có muốn cập nhật ngay không?",
                    )
                    if ask:
                        self._perform_update_async()
                elif not silent:
                    messagebox.showinfo("Đã là bản mới nhất", f"Bạn đang dùng phiên bản mới nhất (v{get_local_version()}).")

            self.after(0, _on_checked)

        threading.Thread(target=_worker, daemon=True).start()

    def _perform_update_async(self) -> None:
        self._set_running_state(True)
        self.progress_bar.set(0.2)
        self.status_label.configure(text="Đang tải bản cập nhật...", text_color=("gray10", "gray90"))

        def _worker() -> None:
            try:
                new_ver = apply_update(
                    progress_callback=lambda msg: self.after(0, lambda: self.status_label.configure(text=msg))
                )

                def _done() -> None:
                    self._set_running_state(False)
                    self.progress_bar.set(1.0)
                    self.status_label.configure(text=f"Đã cập nhật lên v{new_ver}!", text_color="#2E7D32")
                    messagebox.showinfo(
                        "Cập nhật thành công",
                        f"Đã cập nhật lên phiên bản v{new_ver}.\nỨng dụng sẽ đóng lại — bạn hãy mở lại Mo_App_Img2Excel.vbs để dùng bản mới nhé!",
                    )
                    self.destroy()

                self.after(0, _done)
            except UpdateError as exc:
                msg = str(exc)

                def _err() -> None:
                    self._set_running_state(False)
                    self.progress_bar.set(0)
                    self.status_label.configure(text=msg, text_color="#C62828")
                    messagebox.showerror("Lỗi cập nhật", msg)

                self.after(0, _err)

        threading.Thread(target=_worker, daemon=True).start()

    def _choose_files(self) -> None:
        if self._is_running:
            return
        paths = filedialog.askopenfilenames(
            title="Chọn ảnh hoặc file PDF",
            filetypes=[
                ("Ảnh & PDF", "*.png *.jpg *.jpeg *.webp *.bmp *.pdf"),
                ("File PDF", "*.pdf"),
                ("Hình ảnh", "*.png *.jpg *.jpeg *.webp *.bmp"),
            ],
        )
        if not paths:
            return
        self.selected_files = [Path(p) for p in paths]
        if len(self.selected_files) == 1:
            self.file_label.configure(text=self.selected_files[0].name, text_color=("gray10", "gray90"))
        else:
            self.file_label.configure(
                text=f"Đã chọn {len(self.selected_files)} file ({self.selected_files[0].name}, ...)",
                text_color=("gray10", "gray90"),
            )
        self.status_label.configure(text="Đã chọn file. Bấm 'Chuyển sang Excel' để bắt đầu.", text_color="gray60")

    def _set_running_state(self, running: bool) -> None:
        self._is_running = running
        state = "disabled" if running else "normal"
        self.choose_btn.configure(state=state)
        self.convert_btn.configure(state=state)
        self.merge_checkbox.configure(state=state)
        if running:
            self.open_file_btn.configure(state="disabled")
            self.open_folder_btn.configure(state="disabled")

    def _update_progress(self, current: int, total: int, message: str) -> None:
        def _apply() -> None:
            ratio = (current / total) if total > 0 else 0.0
            self.progress_bar.set(min(1.0, max(0.0, ratio)))
            self.status_label.configure(text=message, text_color=("gray10", "gray90"))

        self.after(0, _apply)

    def _start_conversion(self) -> None:
        if self._is_running:
            return
        if not self.selected_files:
            messagebox.showwarning("Chưa chọn file", "Vui lòng chọn ít nhất 1 ảnh hoặc file PDF trước.")
            return

        api_key = get_api_key()
        if not api_key:
            messagebox.showwarning(
                "Chưa có API Key",
                "Vui lòng bấm nút '⚙ Cài đặt' ở góc trên để nhập Gemini API Key trước khi sử dụng.",
            )
            return

        cfg = load_config()
        model = str(cfg.get("model") or DEFAULT_MODEL)
        output_dir = Path(str(cfg.get("output_dir") or self.selected_files[0].parent))
        output_dir.mkdir(parents=True, exist_ok=True)

        base_name = self.selected_files[0].stem
        default_out = output_dir / f"{base_name}_excel.xlsx"
        save_path = filedialog.asksaveasfilename(
            title="Lưu file Excel",
            initialdir=str(output_dir),
            initialfile=default_out.name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not save_path:
            return

        self._set_running_state(True)
        self.progress_bar.set(0.05)
        self.status_label.configure(text="Đang đọc file đầu vào...", text_color=("gray10", "gray90"))

        worker = threading.Thread(
            target=self._run_worker,
            args=(list(self.selected_files), Path(save_path), api_key, model, self.merge_var.get()),
            daemon=True,
        )
        worker.start()

    def _run_worker(
        self,
        files: list[Path],
        save_path: Path,
        api_key: str,
        model: str,
        merge_pages: bool,
    ) -> None:
        try:
            all_pages: list[PageImage] = []
            for f in files:
                all_pages.extend(load_file(f))

            wb_data = extract_workbook(
                pages=all_pages,
                api_key=api_key,
                model=model,
                merge_pages=merge_pages,
                progress_callback=self._update_progress,
            )

            self._update_progress(len(all_pages), len(all_pages), "Đang tạo file Excel và định dạng công thức...")
            out_file = build_excel(wb_data, save_path)
            self.last_output_path = out_file

            def _on_success() -> None:
                self._set_running_state(False)
                self.progress_bar.set(1.0)
                self.status_label.configure(
                    text=f"Hoàn thành! Đã lưu: {out_file.name}",
                    text_color="#2E7D32",
                )
                self.open_file_btn.configure(state="normal")
                self.open_folder_btn.configure(state="normal")

            self.after(0, _on_success)

        except (InputLoadError, ExtractionError, OSError) as exc:
            msg = str(exc)

            def _on_error() -> None:
                self._set_running_state(False)
                self.progress_bar.set(0)
                self.status_label.configure(text=f"Lỗi: {msg}", text_color="#C62828")
                messagebox.showerror("Không thể chuyển đổi", msg)

            self.after(0, _on_error)
        except Exception as exc:
            msg = f"Đã xảy ra lỗi không mong muốn: {exc}"

            def _on_unexpected() -> None:
                self._set_running_state(False)
                self.progress_bar.set(0)
                self.status_label.configure(text=msg, text_color="#C62828")
                messagebox.showerror("Lỗi", msg)

            self.after(0, _on_unexpected)

    def _open_excel(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            os.startfile(str(self.last_output_path))

    def _open_folder(self) -> None:
        if self.last_output_path and self.last_output_path.exists():
            subprocess.Popen(["explorer", "/select,", str(self.last_output_path)])


def run_app() -> None:
    app = Img2ExcelApp()
    app.mainloop()
