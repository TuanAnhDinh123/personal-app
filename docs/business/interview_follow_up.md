# Interview Follow-up

Nhắc những buổi phỏng vấn trong tháng qua mà chưa gửi kết quả cho ứng viên.

**Vào từ:** *Office → Interview Follow-up* · **Cần:** Windows + Outlook

## 1. Nghiệp vụ & mục đích

Sau phỏng vấn, ứng viên cần được báo kết quả; việc này dễ bị quên khi lịch dày. Tool liệt kê các lịch phỏng vấn gần đây để HR đánh dấu đã phản hồi, gửi mail kết quả ngay, hoặc đặt lịch nhắc.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *Title keywords* | Từ khóa nhận diện lịch phỏng vấn |
| *Skip emails on this domain* | Domain nội bộ, loại khỏi danh sách người nhận (vd `datalogic.com`) |
| *Subject* / *Body* | Mẫu mail kết quả; dùng được `{name}` `{position}` `{subject}` `{date}` `{time}` |

Nguồn dữ liệu: lịch Outlook từ **1 tháng trước đến hôm nay**.

## 3. Output

- Bảng *Interviews found*: tiêu đề và giờ của từng lịch, kèm câu hỏi *Replied to candidate?* (nút *Yes* / *No*).
- Mail kết quả gửi qua Outlook, hoặc một lịch nhắc trong Outlook.

## 4. Các bước

1. Bấm *Scan calendar (last month)*.
2. Với từng dòng:
   - *Yes* → đã phản hồi, ẩn dòng.
   - *No* → chọn *Compose mail* (soạn và gửi kết quả ngay) hoặc *Schedule a reminder* (đặt lịch nhắc).

## 5. Quy tắc nghiệp vụ

- Dòng đã bấm *Yes* hoặc đã gửi mail được ghi nhớ theo ID của lịch, các lần quét sau **không hiện lại**.
- Người nhận mail = người tham dự lịch, trừ địa chỉ thuộc domain nội bộ.
- Lịch nhắc dài 30 phút, báo trước 15 phút, mặc định 9:00 sáng hôm sau.
- Không tự quét khi mở app; chỉ quét khi bấm nút.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Lịch không có email ứng viên (ngoài domain nội bộ) | Hộp soạn mail nhắc nhập tay ô *To* |
| Gửi mail lỗi | Báo lỗi, dòng vẫn còn trong bảng |
| Máy không có Outlook | Báo lỗi khi quét |

## 7. Liên quan

- Code: [reminder.py](../../app_qt/tools/reminder.py) · [reminder_logic.py](../../app/core/reminder_logic.py) · [outlook.py](../../app/core/outlook.py)
- Cấu hình: section `reminder` trong `config.json` (khóa `dismissed` = các lịch đã xử lý)
