"""Unit tests for ai_extractor module with mocked Gemini client (TC-U05)."""

from types import SimpleNamespace
from unittest.mock import MagicMock, patch

import pytest

from src.ai_extractor import ExtractionError, extract_workbook
from src.excel_builder import CellData, RowData, SheetData, WorkbookData
from src.input_loader import PageImage


def _dummy_page(num: int = 1) -> PageImage:
    return PageImage(page_number=num, source_name="test.png", image_bytes=b"fake-png-bytes")


def test_extract_requires_api_key() -> None:
    with pytest.raises(ExtractionError, match="API Key"):
        extract_workbook([_dummy_page()], api_key="")


def test_extract_parses_valid_mock_response() -> None:
    expected = WorkbookData(
        sheets=[
            SheetData(
                name="TestSheet",
                rows=[RowData(cells=[CellData(type="formula", value="=SUM(A1:A2)")])],
            )
        ]
    )
    mock_resp = SimpleNamespace(parsed=expected, text=None)
    mock_client = MagicMock()
    mock_client.models.generate_content.return_value = mock_resp

    with patch("src.ai_extractor.genai.Client", return_value=mock_client):
        result = extract_workbook([_dummy_page()], api_key="fake-key")

    assert len(result.sheets) == 1
    assert result.sheets[0].rows[0].cells[0].value == "=SUM(A1:A2)"


def test_extract_translates_network_error_to_vietnamese() -> None:
    mock_client = MagicMock()
    mock_client.models.generate_content.side_effect = RuntimeError("Connection timeout")

    with patch("src.ai_extractor.genai.Client", return_value=mock_client):
        with patch("src.ai_extractor.time.sleep"):
            with pytest.raises(ExtractionError, match="kết nối"):
                extract_workbook([_dummy_page()], api_key="fake-key")
