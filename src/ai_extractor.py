"""Extract structured tables and Excel formulas from images using Gemini Vision."""

from __future__ import annotations

import time
from typing import Callable, Optional

from google import genai
from google.genai import errors as genai_errors
from google.genai import types

from src.excel_builder import SheetData, WorkbookData
from src.input_loader import PageImage


class ExtractionError(Exception):
    """Raised when AI extraction fails with a user-friendly Vietnamese message."""


_EXTRACTION_PROMPT = """Bạn là chuyên gia số hóa tài liệu kế toán/bảng biểu sang Excel.
Hãy đọc kỹ hình ảnh bảng dữ liệu được cung cấp và chuyển thành cấu trúc bảng Excel chuẩn xác.

QUY TẮC BẮT BUỘC:
1. Giữ nguyên toàn bộ nội dung chữ tiếng Việt có dấu và các con số gốc (không tự bịa số).
2. Với các ô là GIÁ TRỊ SỐ (số lượng, đơn giá, phần trăm, tiền... không phải công thức): đặt `type = "number"` và `value` là chuỗi số thuần (không chứa ký tự tiền tệ như `đ` hay `VND`). QUAN TRỌNG: Nếu ảnh dùng dấu chấm `.` hoặc dấu phẩy `,` để ngăn cách hàng nghìn kiểu Việt Nam (ví dụ `100.000.000`, `-10.000.000`, `-800.000`), PHẢI bỏ toàn bộ dấu ngăn cách hàng nghìn để trả về số nguyên thuần (ví dụ `"100000000"`, `"-10000000"`, `"-800000"`). Chỉ giữ dấu `.` khi đó thực sự là số thập phân (ví dụ `"12.5"`).
3. Với các ô là KẾT QUẢ TÍNH TOÁN (ví dụ: Tiền chưa thuế = Số lượng * Đơn giá; Tiền thuế = Tiền chưa thuế * Thuế suất; Thành tiền = Tiền chưa thuế + Tiền thuế; Tổng cộng = SUM(...)):
   - BẮT BUỘC đặt `type = "formula"` và `value` là công thức Excel bắt đầu bằng dấu `=`, dùng tên hàm tiếng Anh chuẩn (`SUM`, `AVERAGE`, `ROUND`, `IF`...). Đảm bảo tọa độ ô tham chiếu trong công thức chính xác tuyệt đối theo từng cột.
   - QUY TẮC ĐẶC BIỆT CHO CỘT THUẾ/CHIẾT KHẤU:
     + Nếu cột thuế suất hoặc chiết khấu là phần trăm (`%`, ví dụ `8%`, `10%`) hoặc hệ số thập phân (`0.x`, ví dụ `0.08`, `0.1`): cột tiền thuế/chiết khấu PHẢI dùng PHÉP NHÂN (ví dụ `Tiền thuế = Tiền chưa thuế * Thuế suất`, `=G2*H2`).
     + Nếu cột thuế hoặc chiết khấu là số tiền tuyệt đối (không phải `%` hay `0.x`): các cột liên quan dùng PHÉP CỘNG hoặc PHÉP TRỪ đúng theo ngữ cảnh kế toán (ví dụ `Tiền trước thuế = Tổng thanh toán - Tiền thuế`, hoặc `Thành tiền = Tiền hàng - Chiết khấu`, `=G2-H2`), KHÔNG nhân nhầm hai cột tiền với nhau.
   - Tọa độ ô trong công thức PHẢI khớp chính xác với vị trí hàng (1-indexed: hàng đầu tiên trong `rows` là dòng 1, hàng thứ 2 là dòng 2...) và cột (`A` là cột đầu tiên `cells[0]`, `B` là `cells[1]`, `C` là `cells[2]`...).
4. Hàng tiêu đề bảng đặt `type = "header"`. Nhãn của dòng tổng cộng (ví dụ "Tổng cộng", "Cộng tiền hàng", "Thuế VAT", "Tổng thanh toán") đặt `type = "total_label"`.
5. Nếu bảng có các hàng có số lượng cột khác nhau, hãy đệm thêm ô `type = "text", value = ""` sao cho các hàng thẳng cột với nhau để tọa độ công thức luôn chính xác.
6. Chỉ trả về JSON đúng theo schema được yêu cầu.
"""


def _translate_api_error(exc: Exception) -> str:
    msg = str(exc).lower()
    if "api_key" in msg or "api key" in msg or "401" in msg or "403" in msg or "permission" in msg:
        return "API Key không hợp lệ hoặc chưa được kích hoạt. Vui lòng kiểm tra lại trong phần Cài đặt."
    if "429" in msg or "quota" in msg or "resource_exhausted" in msg:
        return "API Key đã tạm hết hạn mức miễn phí hoặc gửi quá nhanh. Vui lòng đợi một lát rồi thử lại."
    if "timeout" in msg or "connect" in msg or "network" in msg or "dns" in msg or "socket" in msg:
        return "Không có kết nối mạng hoặc không thể kết nối tới máy chủ AI. Vui lòng kiểm tra Internet."
    return f"Lỗi khi xử lý với AI: {exc}"


def _call_gemini_with_retry(
    client: genai.Client,
    model: str,
    contents: list,
    max_retries: int = 3,
) -> WorkbookData:
    last_exc: Exception | None = None
    for attempt in range(max_retries):
        try:
            response = client.models.generate_content(
                model=model,
                contents=contents,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    response_schema=WorkbookData,
                    temperature=0.1,
                ),
            )
            if response.parsed is not None and isinstance(response.parsed, WorkbookData):
                return response.parsed
            if response.text:
                return WorkbookData.model_validate_json(response.text)
            raise ExtractionError("AI không trả về dữ liệu bảng nào từ file này.")
        except ExtractionError:
            raise
        except genai_errors.APIError as exc:
            last_exc = exc
            if exc.code in (429, 500, 502, 503, 504) and attempt < max_retries - 1:
                time.sleep(2 ** attempt)
                continue
            raise ExtractionError(_translate_api_error(exc)) from exc
        except Exception as exc:
            last_exc = exc
            if attempt < max_retries - 1 and any(k in str(exc).lower() for k in ("timeout", "temporarily", "503")):
                time.sleep(2 ** attempt)
                continue
            raise ExtractionError(_translate_api_error(exc)) from exc

    raise ExtractionError(_translate_api_error(last_exc or RuntimeError("Unknown error")))


def extract_workbook(
    pages: list[PageImage],
    api_key: str,
    model: str = "gemini-3.5-flash-lite",
    merge_pages: bool = False,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> WorkbookData:
    """Extract tables & Excel formulas from a list of PageImage objects."""
    if not api_key or not api_key.strip():
        raise ExtractionError("Chưa có API Key. Vui lòng bấm nút 'Cài đặt' để nhập API Key.")
    if not pages:
        raise ExtractionError("Không có trang ảnh nào để xử lý.")

    client = genai.Client(api_key=api_key.strip())

    if merge_pages or len(pages) == 1:
        if progress_callback:
            progress_callback(0, 1, "Đang gửi tài liệu lên AI phân tích...")
        contents: list = [_EXTRACTION_PROMPT]
        for page in pages:
            contents.append(
                types.Part.from_bytes(data=page.image_bytes, mime_type=page.mime_type)
            )
        wb_data = _call_gemini_with_retry(client, model=model, contents=contents)
        if progress_callback:
            progress_callback(1, 1, "Đã phân tích xong!")
        return wb_data

    # Separate sheet per page so formulas on each page have clean 1-based row coordinates
    all_sheets: list[SheetData] = []
    total = len(pages)
    for idx, page in enumerate(pages, start=1):
        if progress_callback:
            progress_callback(idx - 1, total, f"Đang phân tích trang {idx}/{total}...")
        contents = [
            _EXTRACTION_PROMPT,
            types.Part.from_bytes(data=page.image_bytes, mime_type=page.mime_type),
        ]
        page_wb = _call_gemini_with_retry(client, model=model, contents=contents)
        for s_idx, sheet in enumerate(page_wb.sheets):
            if not sheet.name or sheet.name == "Sheet1":
                sheet.name = f"Trang_{page.page_number}" if s_idx == 0 else f"Trang_{page.page_number}_{s_idx + 1}"
            all_sheets.append(sheet)

    if progress_callback:
        progress_callback(total, total, "Đã phân tích xong tất cả các trang!")

    return WorkbookData(sheets=all_sheets)
