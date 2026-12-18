# Gate-Open Mail

Mỗi sáng soạn sẵn mail nhờ team Security mở cổng cho ứng viên đến phỏng vấn.

**Vào từ:** *Office → Gate-Open Mail* · tự chạy khi mở app · **Cần:** Windows + Outlook

## 1. Nghiệp vụ & mục đích

Hôm nào có lịch phỏng vấn, HR phải báo Security danh sách ứng viên và giờ đến. Tool đọc lịch Outlook hôm nay và soạn sẵn mail đó, người dùng chỉ việc xem lại rồi gửi.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *Title keywords* | Sự kiện có tiêu đề chứa một trong các từ này được coi là lịch phỏng vấn (mặc định `phỏng vấn, pv, interview`) |
| *To* / *CC* | Người nhận (team Security) |
| *Subject* / *Body* | Mẫu mail (rich text) |
| *Auto-scan on app launch* | Bật quét tự động mỗi sáng |

Nguồn dữ liệu: lịch Outlook **hôm nay** của tài khoản đang đăng nhập.

## 3. Output

Hộp *Review & send email* điền sẵn người nhận, tiêu đề và nội dung. Danh sách lịch được chèn vào trước dòng "Cảm ơn" của mẫu, mỗi lịch một dòng: `- 09:30 — <tên ứng viên> (<địa điểm>)`.

## 4. Các bước

1. Lần đầu: điền từ khóa, người nhận và mẫu mail, bấm *Save config*.
2. Mỗi sáng mở app → hộp mail tự hiện nếu hôm nay có lịch phỏng vấn. Quét tay bằng nút *Scan today's calendar*.
3. Sửa nếu cần, bấm *Send*.

## 5. Quy tắc nghiệp vụ

- Quét tự động **tối đa 1 lần/ngày**. Không có lịch phỏng vấn thì không hiện gì.
- Tên ứng viên lấy từ tiêu đề lịch, phần sau `Mr.` / `Ms.`; không có thì dùng cả tiêu đề.
- Không bao giờ gửi khi người dùng chưa bấm *Send*.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Máy không có Outlook / `pywin32` | Quét tự động bỏ qua; quét tay thì báo lỗi |
| Lỗi đọc lịch lúc quét tự động | Bỏ qua và **mất lượt của ngày đó**, vì dấu "đã quét hôm nay" được ghi trước khi quét — bấm quét tay |
| *To* trống khi gửi | Báo thiếu người nhận |

## 7. Liên quan

- Code: [interview_gate.py](../../app_qt/tools/interview_gate.py) · [outlook.py](../../app/core/outlook.py)
- Cấu hình: section `interview_gate` trong `config.json`
- Tính năng gần: [interview_follow_up.md](interview_follow_up.md)
