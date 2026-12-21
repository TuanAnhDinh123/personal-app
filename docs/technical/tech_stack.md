# Công nghệ & thư viện

## Tóm tắt

Python + PySide6, dữ liệu SQLite, AI qua REST API của Google Gemini. Chạy trên Windows; các tính năng Outlook/Excel cần Office cài sẵn. Không cần quyền admin, không cài thêm chương trình native nào ngoài Python.

## Nền tảng

| Thành phần | Phiên bản đang dùng | Ghi chú |
|---|---|---|
| Python | 3.14 | Môi trường ảo `.venv` do `Personal_Tool.bat` tự tạo |
| Hệ điều hành | Windows 10/11 | Tính năng không cần Office vẫn chạy được trên Linux/macOS lúc dev |
| Microsoft Outlook | bản desktop | Lịch, gửi mail, thư mời họp |
| Microsoft Excel | bản desktop | Chỉ cho *Split Payroll* và *Quarterly Bonus* |
| Microsoft Word | bản desktop | Chỉ cho *Mail Merge* |

## Thư viện (`requirements.txt`)

| Gói | Đang dùng | Dùng cho |
|---|---|---|
| `PySide6` | 6.11 | Toàn bộ giao diện (Qt), style bằng QSS |
| `openpyxl` | 3.1 | Đọc/ghi `.xlsx`: import nhân viên, xuất ứng viên, roster khóa học |
| `pymupdf` | 1.28 | Đọc PDF: PDF → Text, trích text CV, chuyển trang PDF thành ảnh cho AI |
| `pywin32` | 312 | Điều khiển Outlook, Excel và Word qua COM |

## Thư viện chuẩn đáng chú ý

| Module | Dùng cho |
|---|---|
| `sqlite3` | CSDL |
| `urllib` | Gọi Gemini API — không dùng SDK, để không phải cài thêm gói |
| `zipfile` + `xml.etree` | Điền file Word `.docx` (không cần Word) |

## Dịch vụ ngoài

| Dịch vụ | Dùng cho | Cấu hình |
|---|---|---|
| Google Gemini API | Quét CV, đọc đơn dự tuyển, đọc chữ ký, OCR PDF scan, sửa ảnh | API key + model ở ⚙️ *Settings*; lấy key tại <https://aistudio.google.com/apikey> |

## Lựa chọn có chủ ý

| Quyết định | Lý do |
|---|---|
| Gọi Gemini bằng `urllib`, không dùng SDK | Ít phụ thuộc; đổi model chỉ cần đổi tên |
| OCR bằng Gemini, không dùng Tesseract | Tesseract là chương trình native cần cài riêng kèm gói ngôn ngữ, máy không có quyền admin sẽ tắc |
| Excel COM cho *Split Payroll* / *Quarterly Bonus* | Giữ nguyên 100% công thức, định dạng, biểu đồ của file lương như macro VBA gốc |
| Word COM cho *Mail Merge* | Word tự xuất mẫu sang HTML, Outlook hiển thị bằng cùng bộ máy nên mail giống file gốc |
| openpyxl cho mọi việc Excel còn lại | Không cần Excel, chạy nền được |
| SQLite file local + đồng bộ file | Không cần server; xem [shared_database.md](shared_database.md) |

## Liên quan

[architecture.md](architecture.md) · [implementation_notes.md](implementation_notes.md)
