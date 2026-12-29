"""Unit tests for input_loader module (TC-U01, TC-U02)."""

from pathlib import Path

import pymupdf
import pytest
from PIL import Image

from src.input_loader import InputLoadError, load_file


def test_load_valid_png_and_jpg(tmp_path: Path) -> None:
    png_path = tmp_path / "sample.png"
    jpg_path = tmp_path / "sample.jpg"
    Image.new("RGBA", (400, 200), (255, 255, 255, 255)).save(png_path)
    Image.new("RGB", (300, 150), (240, 240, 240)).save(jpg_path)

    png_pages = load_file(png_path)
    jpg_pages = load_file(jpg_path)

    assert len(png_pages) == 1
    assert png_pages[0].page_number == 1
    assert len(png_pages[0].image_bytes) > 0
    assert len(jpg_pages) == 1
    assert jpg_pages[0].mime_type == "image/png"


def test_load_corrupt_or_unsupported_file_raises(tmp_path: Path) -> None:
    fake_jpg = tmp_path / "corrupt.jpg"
    fake_jpg.write_text("not an image", encoding="utf-8")
    with pytest.raises(InputLoadError):
        load_file(fake_jpg)

    txt_file = tmp_path / "notes.txt"
    txt_file.write_text("hello", encoding="utf-8")
    with pytest.raises(InputLoadError):
        load_file(txt_file)

    with pytest.raises(InputLoadError):
        load_file(tmp_path / "nonexistent.png")


def test_load_multipage_pdf(tmp_path: Path) -> None:
    pdf_path = tmp_path / "multi.pdf"
    doc = pymupdf.open()
    for i in range(5):
        page = doc.new_page(width=400, height=300)
        page.insert_text((50, 50), f"Page {i + 1}")
    doc.save(pdf_path)
    doc.close()

    pages = load_file(pdf_path, dpi=150)
    assert len(pages) == 5
    assert [p.page_number for p in pages] == [1, 2, 3, 4, 5]
