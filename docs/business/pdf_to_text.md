# PDF → Text

Đọc file PDF thành văn bản, giữ gần đúng bố cục gốc, để chép sang chỗ khác.

**Vào từ:** *Files & Documents → PDF → Text* · **Cần:** API key Gemini cho trang scan

## 1. Nghiệp vụ & mục đích

Hay phải lấy nội dung từ PDF (hợp đồng, công văn, bản scan) để đưa vào Word hoặc mail. Copy thẳng từ PDF thường vỡ dòng, mất bảng; PDF scan thì không copy được. Tool dựng lại văn bản có tiêu đề, danh sách và bảng.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| File PDF | File cần đọc |
| *Mode* | `Auto`: chỉ dùng AI cho trang scan · `Text layer only`: không gọi AI · `Force OCR`: dùng AI cho mọi trang (khi lớp chữ bị lỗi font) |
| Độ nét ảnh gửi AI | `Fast (150 DPI)` · `Balanced (200 DPI)` (mặc định) · `Sharp (300 DPI)` |

## 3. Output

- Khung đọc hiển thị văn bản đã định dạng, xem theo *Whole document* hoặc *Page by page*; *Show original* hiện ảnh trang gốc.
- *Copy*: chép cả bản định dạng lẫn chữ trần → dán vào Word giữ bố cục, dán vào ô text thường vẫn sạch.
- Xuất ra `.md` hoặc `.txt`.

## 4. Các bước

1. Chọn file PDF, *Mode* và độ nét → *Extract text*.
2. Xem lại trong khung.
3. *Copy*, *Save as .md* hoặc *Save as .txt*.

## 5. Quy tắc nghiệp vụ

| Loại trang | Cách đọc |
|---|---|
| Có lớp chữ (PDF xuất từ Word) | Đọc trực tiếp, chạy offline: tiêu đề theo cỡ chữ, nhận diện bảng, tách 2 cột, bỏ header/footer lặp lại |
| Ảnh scan | Gửi ảnh trang cho Gemini đọc |

- Khung đọc **chỉ để xem**, không sửa được (không có chỗ lưu bản sửa).

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Trang scan nhưng chưa có API key / mất mạng | Trang đó không đọc được; trang có lớp chữ vẫn đọc bình thường |

## 7. Liên quan

- Code: [pdf_to_text.py](../../app_qt/tools/pdf_to_text.py) · [pdf_text.py](../../app/core/pdf_text.py)
- Lý do không dùng Tesseract: [implementation_notes.md](../technical/implementation_notes.md#đọc-pdf-scan-bằng-gemini)
