# Birthday emails

Gửi thiệp sinh nhật (ảnh làm bằng Canva) cho nhân viên đúng ngày sinh nhật, qua Outlook.

**Vào từ:** *Office → Birthday emails* · tự chạy khi mở app · **Cần:** Windows + Outlook

## 1. Nghiệp vụ & mục đích

Mỗi tháng HR gửi thiệp cho những người có sinh nhật trong tháng, thường từ một hộp thư dùng chung. App giữ hàng chờ và tự nhắc gửi đúng ngày, người dùng duyệt trước mỗi lần gửi.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Bảng `employees` | Ngày sinh, email công ty, tình trạng làm việc |
| Thư mục thiệp | Ảnh tên theo **mã NV** (`20170456.png` hoặc `1-20170456.png` của Canva) |
| ⚙️ *Settings → Birthday email* | Thư mục thiệp · tài khoản gửi · tiêu đề (`{name}` = tên) · số ngày gửi bù (mặc định 3) |

## 3. Output

- Mail chỉ có tiêu đề và **thiệp nhúng trong nội dung** (không phải file đính kèm), gửi từ tài khoản đã chọn.
- Bảng *Queue*: *Employee · Email · Birthday · Status · Sent at · Error*.
- *Export CSV (missing cards)*: danh sách **mọi** nhân viên chưa có thiệp, để làm thiệp cả năm một lượt trên Canva.

## 4. Các bước

1. **Đầu tháng:** bấm *Review birthdays* → modal liệt kê người có sinh nhật trong tháng → bấm *Enqueue* để đưa vào hàng chờ (chưa gửi).
2. **Mỗi ngày mở app:** nếu có mail tới hạn, modal *Birthday emails to send* hiện ra → tick/bỏ tick từng người → *Send now*.
3. Gửi tay khi cần:
   - Nút *Send due emails*: chạy lại đúng bước 2, bất cứ lúc nào.
   - Chuột phải dòng → *Send now*: gửi ngay dòng đó, bất kể ngày (dùng cho dòng `Missed`). *Remove from queue* để bỏ.

## 5. Quy tắc nghiệp vụ

- **App không bao giờ gửi mà không hỏi.** Modal xác nhận hiện tối đa **1 lần/ngày**, tính từ lúc nó thực sự hiện ra.
- App giữ lịch gửi, không dùng giờ hẹn của Outlook (gửi từ hộp thư dùng chung thì Outlook bỏ qua giờ hẹn và gửi ngay).
- Gửi ở lần mở app đầu tiên của ngày sinh nhật. Không mở app thì vẫn gửi bù trong số ngày đã đặt; quá hạn thì thành `Missed`, không tự gửi nữa.
- Hàng chờ chỉ lưu nhân viên + ngày; email, tên, thiệp được tra lại **lúc gửi**.
- Trạng thái: `Pending` → `Sending` → `Sent`; ngoài ra `Failed` (thiếu thiệp/email, thử lại được), `Missed`, `Cancelled` (người đã nghỉ việc).
- Không gửi trùng: mỗi người chỉ một dòng cho mỗi ngày sinh nhật; hai cửa sổ app mở cùng lúc thì chỉ một bên gửi được.
- Tháng chưa *Enqueue* thì trang hiện dòng nhắc.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Thư mục thiệp chưa truy cập được (ổ mạng/OneDrive chưa sẵn sàng) | Bỏ cả lượt, mọi dòng giữ `Pending`, không bị trừ vào hạn gửi bù |
| Bấm *Cancel* ở modal xác nhận | Không mất gì, các dòng vẫn trong hàng chờ |
| Nhân viên nghỉ việc sau khi xếp hàng | Thành `Cancelled` |
| Tài khoản gửi là hộp thư dùng chung | Phải được IT cấp quyền *Send As* / *Send on Behalf*; gõ thẳng địa chỉ ở Settings |

## 7. Liên quan

- Code: [birthday_email.py](../../app_qt/tools/birthday_email.py) · [birthday_mail.py](../../app/core/birthday_mail.py)
- Bảng: [`birthday_emails`](../technical/db_design.md#birthday_emails--hàng-chờ-mail-chúc-mừng-sinh-nhật)
