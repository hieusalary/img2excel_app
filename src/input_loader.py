"""Load and normalize images and PDF pages for AI extraction."""

from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

import pymupdf
from PIL import Image, ImageOps, UnidentifiedImageError

SUPPORTED_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
SUPPORTED_PDF_EXTS = {".pdf"}
SUPPORTED_EXTS = SUPPORTED_IMAGE_EXTS | SUPPORTED_PDF_EXTS


class InputLoadError(Exception):
    """Raised when an input image or PDF cannot be loaded."""


@dataclass
class PageImage:
    """Represents a single rendered page or image ready for Vision API."""

    page_number: int
    source_name: str
    image_bytes: bytes
    mime_type: str = "image/png"


def _normalize_pil_image(img: Image.Image, max_dim: int = 2400) -> bytes:
    """Fix EXIF orientation, resize if oversized, and encode as PNG bytes."""
    img = ImageOps.exif_transpose(img)
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGB")
    elif img.mode == "RGBA":
        # Composite transparent images onto white background for better OCR/Vision
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[3])
        img = bg

    width, height = img.size
    if max(width, height) > max_dim:
        scale = max_dim / float(max(width, height))
        new_size = (max(1, int(width * scale)), max(1, int(height * scale)))
        img = img.resize(new_size, Image.Resampling.LANCZOS)

    buf = BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def load_file(
    file_path: str | Path,
    dpi: int = 200,
    max_dim: int = 2400,
) -> list[PageImage]:
    """Load an image or PDF file into a list of PageImage objects."""
    path = Path(file_path)
    if not path.exists() or not path.is_file():
        raise InputLoadError(f"Không tìm thấy file: {path.name}")

    ext = path.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise InputLoadError(
            f"Định dạng '{ext}' chưa được hỗ trợ. Vui lòng chọn ảnh (PNG, JPG, WEBP) hoặc PDF."
        )

    if ext in SUPPORTED_PDF_EXTS:
        return _load_pdf(path, dpi=dpi, max_dim=max_dim)
    return [_load_image(path, max_dim=max_dim)]


def _load_image(path: Path, max_dim: int) -> PageImage:
    try:
        with Image.open(path) as img:
            img_bytes = _normalize_pil_image(img, max_dim=max_dim)
    except (UnidentifiedImageError, OSError) as exc:
        raise InputLoadError(f"Không thể đọc file ảnh '{path.name}': file bị hỏng hoặc sai định dạng.") from exc

    return PageImage(
        page_number=1,
        source_name=path.name,
        image_bytes=img_bytes,
        mime_type="image/png",
    )


def _load_pdf(path: Path, dpi: int, max_dim: int) -> list[PageImage]:
    pages: list[PageImage] = []
    try:
        doc = pymupdf.open(path)
    except Exception as exc:
        raise InputLoadError(f"Không thể mở file PDF '{path.name}': {exc}") from exc

    try:
        if doc.page_count == 0:
            raise InputLoadError(f"File PDF '{path.name}' không có trang nào.")

        zoom = dpi / 72.0
        matrix = pymupdf.Matrix(zoom, zoom)

        for idx in range(doc.page_count):
            page = doc.load_page(idx)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            with Image.open(BytesIO(pix.tobytes("png"))) as img:
                img_bytes = _normalize_pil_image(img, max_dim=max_dim)
            pages.append(
                PageImage(
                    page_number=idx + 1,
                    source_name=path.name,
                    image_bytes=img_bytes,
                    mime_type="image/png",
                )
            )
    finally:
        doc.close()

    return pages
