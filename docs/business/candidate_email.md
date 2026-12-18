# Candidate email (Send email)

Mời phỏng vấn hoặc gửi thư cảm ơn đã ứng tuyển cho nhiều ứng viên một lượt, qua Outlook.

**Vào từ:** *Candidate Manager* → chuột phải → *Send email* · **Cần:** Windows + Outlook

## 1. Nghiệp vụ & mục đích

Mỗi vòng phỏng vấn phải gửi thư mời, đặt lịch, đặt phòng và đính kèm CV cho từng ứng viên. Tool soạn sẵn tất cả từ mẫu mail của vị trí, nên câu chữ thống nhất dù ai gửi.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Ứng viên được chọn | Phải **đang cùng một trạng thái** |
| Loại mail | Vòng phỏng vấn 1/2/3, hoặc *Application Thank You* |
| Mẫu mail | Vòng phỏng vấn: mẫu gắn cho vị trí ở [Master Data → Positions](master_data.md). Thư cảm ơn: chọn trong hộp thoại từ các mẫu loại `Application Thank You` |
| Ngày giờ | Chỉ với thư mời: đặt cho từng người |

## 3. Output

- **Thư mời:** mỗi ứng viên một cửa sổ *Meeting* của Outlook, điền sẵn người nhận, CC, giờ, nội dung và **đính kèm CV**.
- **Thư cảm ơn:** mỗi ứng viên một cửa sổ mail thường, không đính kèm.
- Thư mời: trạng thái ứng viên được cập nhật sau khi người dùng xác nhận.

## 4. Các bước

1. Chọn ứng viên → chuột phải → *Send email*.
2. Chọn loại mail. Vòng mời được chọn sẵn theo trạng thái hiện tại, đổi được.
3. Thư mời: đặt giờ cho từng người (người sau mặc định nối tiếp người trước; *Skip* để bỏ một người).
4. Duyệt từng cửa sổ Outlook, thêm phòng họp nếu cần, bấm **Send** trong Outlook.
5. Thư mời: modal cập nhật trạng thái hiện ra, điền sẵn trạng thái của vòng vừa mời → *Update*.

## 5. Quy tắc nghiệp vụ

- App **không tự gửi**: chỉ mở cửa sổ Outlook, người dùng bấm Send.
- Vòng mời gợi ý theo trạng thái: *Short List*, *Technical Test* → vòng 1 · *First Interview* → vòng 2 · *Second Interview* → vòng 3 · khác → vòng 1.
- Trạng thái sau khi mời: vòng 1 → *First Interview* · vòng 2 → *Second Interview* · vòng 3 → *Third Interview* (sửa được từng người).
- Thư cảm ơn **không đổi trạng thái**.
- Biến trong mẫu: `{name}` `{possion}` `{date}` `{time_start}` `{time_end}`; giữ được định dạng (đậm, màu) của biến. Thư cảm ơn chỉ thay `{name}` `{possion}` `{position}`, các biến ngày giờ để nguyên cho người dùng tự sửa.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ứng viên đang khác trạng thái nhau | Báo từng nhóm, không làm gì |
| Vị trí chưa gắn mẫu cho vòng đang mời | Bỏ qua ứng viên đó, liệt kê cuối lượt |
| Ứng viên chưa có CV / đường dẫn CV sai | Vẫn mở thư mời, không đính kèm |
| Chưa có mẫu *Application Thank You* | Báo và hướng dẫn tạo ở *Mail templates* |

## 7. Liên quan

- Code: [candidate_db.py](../../app_qt/tools/candidate_db.py) · [outlook.py](../../app/core/outlook.py)
- Mẫu mail: [master_data.md](master_data.md)
