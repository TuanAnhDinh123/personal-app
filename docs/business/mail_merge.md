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
| *CC* | Áp cho mọi mail, nhiều địa chỉ ngăn bằng `;` hoặc `,` |
| *From* | Chọn tài khoản Outlook, hoặc gõ tay địa chỉ hộp thư dùng chung; trống = tài khoản mặc định |

## 3. Output

- Mỗi dòng được gửi là một mail HTML kèm file ở cột `Path`; bản đã gửi nằm trong Outlook.
- Cửa sổ tiến trình ghi ✓/✗ từng dòng và tổng kết các dòng lỗi; cột *Status* của bảng đổi theo.
- Lịch sử gửi: `mail_merge_sent.json` (mục 5).

## 4. Các bước

1. Chọn file Excel và file Word → bảng người nhận tự nạp.
2. Bấm một key (`{MSNV}`, `{Họ tên}`…) để copy, dán vào file Word ở chỗ cần điền, lưu lại rồi bấm *Reload*.
3. Xem cột *Status*, sửa các dòng *Need fixing* trong Excel, tự tick dòng *Check* nếu vẫn muốn gửi.
4. *Preview* để xem mail trong Outlook, *Send test to me* để nhận thử một mail. Cả hai dùng dòng đang chọn; chưa chọn thì dùng dòng tick đầu tiên.
5. Bấm *Send N emails*, đọc hộp xác nhận rồi bấm *Send*.

Chuột phải trên bảng: *Preview*, *Send test to me*, *Open PDF* (luôn chạy trên đúng dòng đang trỏ, kể cả khi dòng đó đang tick), *Mark as not sent* (theo nhóm tick).

## 5. Quy tắc nghiệp vụ

**Trạng thái từng dòng** — nhiều trạng thái cùng đúng thì lấy dòng trên cùng của bảng này:

| *Status* | Khi nào | Tick sẵn | Gửi được |
|---|---|---|---|
| *Need fixing* | Thiếu email, thiếu đường dẫn, không thấy file PDF | Không | Không, kể cả khi bị tick |
| *Failed* | Lần gửi vừa rồi bị lỗi | Có | Có |
| *Sent* | Đã gửi trước đó | Không | Có, nếu tự tick |
| *Check* | Ô của một key có dùng trong Word bị trống, hoặc PDF trùng dòng khác | Không | Có, nếu tự tick |
| *Ready* | Đủ email và PDF | Có | Có |

- Mọi dòng dùng chung một PDF thì không cảnh báo trùng PDF.
- Cột *Name* lấy từ cột đầu tiên có tiêu đề `Họ tên`, `Họ và tên`, `Full name` hoặc `Name`; không có thì ẩn.
- Mỗi lần nạp lại bảng, dấu tick trở về mặc định.

**Nhớ ai đã được gửi**

- Một lần gửi được nhận diện bằng: đường dẫn file Word + email + đường dẫn PDF + thời gian sửa và dung lượng PDF. Đổi một trong các thứ đó (vd PDF mới của tháng sau) thì dòng thành *Ready*. Sửa nội dung file Word thì không.
- Hai dòng cùng email và cùng PDF có chung một dấu: gửi một dòng thì lần nạp sau cả hai hiện *Sent*.
- Ghi ngay sau từng mail, giữ 12 tháng, chỉ lưu mã băm và thời điểm gửi. Lịch sử nằm trên từng máy, không dùng chung.
- *Mark as not sent* xóa dấu đã gửi.

**Preview và gửi thử**

- *Preview* mở mail trong Outlook với *To* và *CC* để trống, không gửi.
- *Send test to me* gửi một mail tới địa chỉ nhập trong hộp thoại, tiêu đề thêm `[TEST]`, không CC, không tính là đã gửi.

**Nội dung mail**

- Key khớp với tên cột, không phân biệt hoa/thường và khoảng trắng thừa. Dùng được cả trong tiêu đề mail.
- Ngày điền dạng `dd/MM/yyyy`, số nguyên không có `.0`. Các định dạng số khác của Excel (số 0 đứng đầu, `%`…) không được giữ; ô lỗi như `#N/A` điền nguyên văn.
- Mail giữ định dạng của file Word: font, căn lề, giãn dòng, bullet, bảng, ảnh, link. Header/footer, khổ giấy và lề trang không có trong mail.
- Mẫu được đọc từ một bản sao, file Word gốc không bị sửa. Track Changes được coi như đã chấp nhận, comment bị bỏ. Word chỉ được mở lại khi file mẫu thay đổi.
- Các ô nhập và địa chỉ nhận thử được lưu mỗi lần bấm *Send*, *Preview* hoặc *Send test to me*.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Dòng trống | Bỏ qua, không hiện trong bảng |
| Key trong Word không khớp cột nào, hoặc thiếu một bên ngoặc nhọn | Báo ngay trên màn hình; bấm *Send*, *Preview* hay *Send test to me* thì báo lỗi, không gửi |
| Thiếu cột `Email`/`Path`, trùng tên cột | Báo lỗi trên màn hình, bảng để trống |
| Word không có dòng `Subject:`, máy không có Word, file mẫu có mật khẩu | Báo lỗi, không gửi |
| Excel hoặc Word đã đổi từ lúc nạp bảng | Bấm *Send* thì nạp lại bảng để xem lại, không gửi lần đó. *Preview* và *Send test to me* chỉ xét Excel, còn Word luôn đọc bản mới nhất |
| CC có mục không chứa `@` | Báo lỗi, nêu mục sai |
| Outlook đang đóng lúc gửi | Tool vẫn ghi ✓ nhưng mail nằm ở Outbox; mở Outlook và để tới khi Outbox trống |
| Một mail gửi lỗi | Ghi ✗ kèm lý do, gửi tiếp dòng sau; dòng lỗi còn tick |
| Bấm *Cancel* giữa chừng | Dừng trước mail kế tiếp; dòng chưa gửi còn tick, bấm *Send* là gửi tiếp |
| Mail đã gửi nhưng không ghi được lịch sử | Vẫn tính là đã gửi, cảnh báo trong nhật ký; mở lại app thì dòng đó có thể hiện là chưa gửi |
| File lịch sử hỏng | Đổi tên giữ lại (`.broken-…`), báo người dùng, bắt đầu lịch sử mới |
| *From* là hộp thư dùng chung | Phải được IT cấp quyền *Send As* / *Send on Behalf* |

## 7. Liên quan

- Code: [mail_merge.py (giao diện)](../../app_qt/tools/mail_merge.py) · [mail_merge.py (logic)](../../app/core/mail_merge.py) · [mail_merge_history.py](../../app/core/mail_merge_history.py) · [outlook.py](../../app/core/outlook.py)
- Cấu hình: section `mail_merge` trong `config.json`
