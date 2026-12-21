# Mail Merge

Gửi mail hàng loạt qua Outlook: mỗi dòng Excel một mail, kèm một file PDF riêng.

**Vào từ:** *Office → Mail Merge* · **Cần:** Windows + Outlook + Word

## 1. Nghiệp vụ & mục đích

HR cần gửi cho từng người một thông báo có nội dung và file PDF riêng (vd thông báo vi phạm quy định nghỉ phép). Tool điền dữ liệu từ Excel vào mẫu mail soạn bằng Word rồi gửi lần lượt, thay cho việc soạn và đính kèm tay.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *Excel file* | Sheet đầu tiên, dòng 1 là tiêu đề. Bắt buộc có cột `Email` (người nhận) và `Path` (đường dẫn đầy đủ tới file PDF); các cột khác tùy ý |
| *Word template* | File `.docx`: một dòng bắt đầu bằng `Subject:` hoặc `Tiêu đề:` là tiêu đề mail, phần còn lại là nội dung |
| *CC* | Áp cho mọi mail, nhiều địa chỉ ngăn bằng `;` |
| *From* | Tài khoản hoặc hộp thư dùng chung để gửi; trống = tài khoản mặc định của Outlook |
| *Test: send only the first row* | Chỉ xét dòng dữ liệu đầu tiên |

## 3. Output

- Mỗi dòng hợp lệ một mail HTML kèm file ở cột `Path`; bản đã gửi nằm trong Outlook.
- Cửa sổ tiến trình ghi ✓/✗ từng dòng và tổng kết các dòng lỗi.

## 4. Các bước

1. Chọn file Excel → danh sách key (`{MSNV}  {Họ tên}  …`) hiện ngay bên dưới, bôi đen để copy.
2. Gõ các key vào file Word ở chỗ cần điền, lưu lại, rồi chọn file đó.
3. Điền *CC*, *From* nếu cần.
4. Bật *Test*, để email của mình ở dòng đầu, bấm *Send* và kiểm tra mail nhận được.
5. Tắt *Test*, bấm *Send*, đọc hộp xác nhận rồi bấm *Send*.

## 5. Quy tắc nghiệp vụ

- Key khớp với tên cột, không phân biệt hoa/thường và khoảng trắng thừa. Dùng được cả trong tiêu đề mail.
- Ngày điền dạng `dd/MM/yyyy`, số nguyên không có `.0`. Các định dạng số khác của Excel (số 0 đứng đầu, `%`…) không được giữ; ô lỗi như `#N/A` điền nguyên văn.
- Mail giữ định dạng của file Word: font, căn lề, giãn dòng, bullet, bảng, ảnh, link. Header/footer, khổ giấy và lề trang không có trong mail.
- Mẫu được đọc từ một bản sao, file Word gốc không bị sửa. Track Changes được coi như đã chấp nhận, comment bị bỏ.
- Mọi ô được lưu mỗi lần bấm *Send*.
- App không nhớ ai đã được gửi: bấm *Send* lần nữa là gửi lại từ đầu. Muốn gửi tiếp phần còn lại thì xóa các dòng đã gửi khỏi Excel.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Dòng thiếu email, hoặc file ở `Path` không tồn tại | Bỏ qua dòng đó, liệt kê ở hộp xác nhận |
| Dòng trống | Bỏ qua, không báo |
| Key trong Word không khớp cột nào, hoặc thiếu một bên ngoặc nhọn | Báo lỗi liệt kê key sai, không gửi mail nào |
| Thiếu cột `Email`/`Path`, trùng tên cột, Word không có dòng `Subject:` | Báo lỗi, không gửi |
| Máy không có Word, hoặc file mẫu có mật khẩu | Báo lỗi, không gửi |
| Outlook đang đóng lúc gửi | Tool vẫn ghi ✓ nhưng mail nằm ở Outbox; mở Outlook và để tới khi Outbox trống |
| Một mail gửi lỗi | Ghi ✗ kèm lý do, gửi tiếp dòng sau |
| Bấm *Cancel* giữa chừng | Dừng trước mail kế tiếp, báo còn bao nhiêu và từ dòng nào |
| *From* là hộp thư dùng chung | Phải được IT cấp quyền *Send As* / *Send on Behalf* |

## 7. Liên quan

- Code: [mail_merge.py (giao diện)](../../app_qt/tools/mail_merge.py) · [mail_merge.py (logic)](../../app/core/mail_merge.py) · [outlook.py](../../app/core/outlook.py)
- Cấu hình: section `mail_merge` trong `config.json`
