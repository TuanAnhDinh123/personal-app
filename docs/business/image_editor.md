# AI Image Editor

Sửa ảnh bằng cách mô tả thay đổi bằng lời; AI trả về ảnh đã sửa.

**Vào từ:** thẻ *AI Image Editor* ở Trang chủ (không có trên sidebar) · **Cần:** API key Gemini **đã bật thanh toán**

## 1. Nghiệp vụ & mục đích

Các chỉnh ảnh nhỏ cho truyền thông nội bộ (xóa vật thể, đổi nền, chỉnh tông màu) không cần phần mềm đồ họa hay người biết dùng nó.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Ảnh gốc | Bấm khung *Original*, kéo-thả file, hoặc **Ctrl+V** ảnh trong clipboard |
| Yêu cầu | Câu mô tả thay đổi, vd "xóa người bên trái", "đổi nền thành bãi biển" |
| Chip *Quick start* | Câu mẫu điền sẵn, phần `[trong ngoặc]` được bôi đen để gõ đè |
| ⚙️ *Settings → AI image editing* | *Image model* · *Result resolution* (1K/2K/4K) |

## 3. Output

- Ảnh kết quả đặt cạnh ảnh gốc để so.
- *Download*: lưu nguyên ảnh AI trả về (không nén lại) · nút copy: chép ảnh vào clipboard.
- *Keep editing*: lấy kết quả làm ảnh gốc để sửa tiếp.

## 4. Các bước

1. Đưa ảnh vào, gõ yêu cầu (hoặc chọn chip mẫu rồi sửa).
2. Gửi, chờ kết quả (có đồng hồ đếm giây; *Cancel* để bỏ).
3. Tải về, copy, hoặc *Keep editing*.

## 5. Quy tắc nghiệp vụ

- Mỗi lượt là một yêu cầu độc lập (ảnh + câu lệnh), không nhớ các lượt trước.
- App bọc yêu cầu bằng chỉ dẫn "chỉ sửa đúng phần được yêu cầu, giữ nguyên phần còn lại".
- Ảnh JPG/PNG/WEBP dưới 10 MB gửi nguyên bản; ảnh khác được chuyển sang PNG/JPEG đúng chiều xoay, cạnh dài ≤ 4096 px.
- Tính tiền theo ảnh; độ phân giải càng cao càng đắt. Bản *Lite* và dòng 2.5 luôn ra 1K.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Còn sót `[…]` trong câu lệnh | App nhắc trước khi gửi |
| Bấm *Cancel* khi đang chờ | Bỏ kết quả lượt đó; yêu cầu đã gửi vẫn có thể bị tính tiền |
| Key chưa bật thanh toán | Gemini từ chối, app báo lỗi |

## 7. Liên quan

- Code: [image_editor.py](../../app_qt/tools/image_editor.py) · [image_edit.py](../../app/core/image_edit.py)
- Chọn model ảnh: [README](../../README.md#cài-đặt-lần-đầu)
