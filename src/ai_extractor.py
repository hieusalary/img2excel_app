"""Extract structured tables and Excel formulas from images using Gemini Vision."""

from __future__ import annotations

import time
from typing import Callable, Optional

from google import genai
from google.genai import errors as genai_errors
from google.genai import types

from src.excel_builder import SheetData, WorkbookData
from src.formula_validator import normalize_and_validate_workbook
from src.input_loader import PageImage


class ExtractionError(Exception):
    """Raised when AI extraction fails with a user-friendly Vietnamese message."""


_EXTRACTION_PROMPT = """Bạn là chuyên gia số hóa tài liệu kế toán/bảng biểu sang Excel.
Hãy đọc kỹ hình ảnh bảng dữ liệu được cung cấp và chuyển thành cấu trúc bảng Excel chuẩn xác, TỔNG QUÁT và DỄ MỞ RỘNG (thêm biến, thêm hàng, thêm cột, thêm ô).

QUY TẮC BẮT BUỘC:
1. Đọc ĐẦY ĐỦ tất cả các cột từ trái sang phải, KHÔNG bỏ sót tiêu đề cột đầu tiên (như `STT`, `Mã hàng`, `Tên hàng hóa / Diễn giải`...). Nếu tiêu đề trong ảnh gộp 2 dòng, hãy gộp lại thành 1 hàng `type = "header"` đầy đủ tên cho mọi cột. Giữ nguyên tiếng Việt có dấu và các con số gốc (không tự bịa số).
2. Với các ô là GIÁ TRỊ SỐ (số lượng, đơn giá, phần trăm `%`, thuế suất, chiết khấu, tiền... không phải công thức):
   - BẮT BUỘC đặt `type = "number"` (TUYỆT ĐỐI KHÔNG đặt `type = "text"` cho các ô phần trăm như `8%`, `10%`, `5%`).
   - `value` là chuỗi số thuần, không chứa đơn vị tiền tệ (`đ`, `VND`). Với số dùng dấu chấm `.` hoặc phẩy `,` ngăn cách hàng nghìn kiểu Việt Nam (VD `100.000.000`, `-800.000`), PHẢI bỏ toàn bộ dấu ngăn cách hàng nghìn để trả về số nguyên thuần (`"100000000"`, `"-800000"`). Chỉ giữ dấu `.` cho phần thập phân (`"12.5"`) hoặc giữ nguyên `%` (`"8%"`).
3. CÔNG THỨC TỔNG QUÁT & CÓ THỂ MỞ RỘNG (`type = "formula"`):
   - TUYỆT ĐỐI KHÔNG viết cứng tỷ lệ/hằng số vào trong công thức (ví dụ CẤM viết `=G2*0.08` hay `=G2*8%`) khi trong hàng hoặc trong bảng đã có ô chứa tỷ lệ đó — BẮT BUỘC tham chiếu tới tọa độ ô (ví dụ `=G2*H2`).
   - Mọi hàng dữ liệu trong cùng một bảng PHẢI dùng chung 1 mẫu công thức tổng quát nhất quán theo tọa độ hàng, bao gồm cả các cột biến số/nhập liệu ĐANG ĐỂ TRỐNG trong cùng hàng để người dùng điền thêm giá trị sau này công thức tự động tính lại:
     + Nếu có cột `Số lượng (D)`, `Đơn giá (E)`, `Chiết khấu (%) (F)`, `Tiền chưa thuế (G)`, `Thuế suất (H)`, `Tiền thuế (I)`, `Thành tiền (J)`:
       * `Tiền chưa thuế (G2)` = `=D2*E2*(1-F2)` (kể cả khi `F2` đang để trống; trong Excel ô trống = 0 nên `1-F2 = 1`, và khi người dùng nhập `10%` vào `F2` thì `G2` tự cập nhật!).
       * Nếu `Chiết khấu` là cột tiền tuyệt đối (không phải `%`): `=D2*E2-F2`.
       * `Tiền thuế (I2)` = `=G2*H2` (luôn tham chiếu ô `H2`, không bao giờ viết `*0.08`).
       * `Thành tiền (J2)` = `=G2+I2` (cộng thêm cột phụ phí nếu có).
     + Nếu cột thuế/chiết khấu là số tiền tuyệt đối (không phải `%`/`0.x`): các cột liên quan dùng phép `+` hoặc `-` đúng ngữ cảnh kế toán (VD: `Tiền chưa thuế = Thành tiền - Tiền thuế`), KHÔNG nhân hai cột tiền với nhau.
   - Công thức theo cột: Dòng tổng cộng dùng `=SUM(...)` bao trọn vùng dữ liệu phía trên (VD `=SUM(G2:G14)`). Nếu bảng có ô biến số dùng chung (VD tỷ giá, thuế suất chung ở một ô riêng), đặt biến số đó vào ô `type = "number"` riêng và tham chiếu tuyệt đối `$` (VD `$C$2`) để dễ kéo công thức khi thêm hàng.
   - Tọa độ ô trong công thức PHẢI khớp chính xác với vị trí hàng (1-indexed: hàng đầu tiên trong `rows` là dòng 1, hàng thứ 2 là dòng 2...) và cột (`A` là `cells[0]`, `B` là `cells[1]`...).
4. Hàng tiêu đề bảng đặt `type = "header"`. Nhãn của dòng tổng cộng (ví dụ "Tổng cộng", "Cộng tiền hàng", "Tổng thanh toán") đặt `type = "total_label"`.
5. Mọi hàng trong cùng một sheet phải có số cột thẳng hàng với nhau (đệm thêm ô `type = "text", value = ""` nếu cần).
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
        return normalize_and_validate_workbook(wb_data)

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

    return normalize_and_validate_workbook(WorkbookData(sheets=all_sheets))
