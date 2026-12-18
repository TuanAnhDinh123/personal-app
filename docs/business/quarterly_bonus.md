# Quarterly Bonus

Tổng hợp lỗi chấm công của một quý vào sheet quý, làm căn cứ xét thưởng quý.

**Vào từ:** *Files & Documents → Quarterly Bonus* · **Cần:** Windows + Excel

## 1. Nghiệp vụ & mục đích

Mỗi quý HR xét thưởng dựa trên lỗi chấm công của từng nhân viên trong 3 tháng. Tool đọc từng ngày công, phân loại lỗi và điền danh sách ngày lỗi vào sheet quý, thay cho việc dò tay (trước đây làm bằng macro `thuong_quy`).

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *Attendance data file* | File *Dữ liệu chấm công*, chứa 3 sheet tháng và 1 sheet quý |
| *Quarter* | `Q1`…`Q4`, cũng là tên sheet quý |
| *Monthly sheets* | Tự điền theo quý, sửa được |
| *Year* | Dùng để biết ngày nào là T7/CN (account 40) |
| 4 tên cột đích | Tên cột ở dòng 3 của sheet quý cho 4 loại lỗi |

Quý theo lịch tài chính, lệch một tháng: `Q1` = T12, T1, T2 · `Q2` = T3–T5 · `Q3` = T6–T8 · `Q4` = T9–T11.

**Bố cục sheet tháng:** MSNV ở cột B, loại account ở cột G, số ngày ở dòng 1, ngày đầu tiên ở cột I, dữ liệu từ dòng 2. Cột ngày cuối là cột ngay trước ô `X` ở dòng 1 (không có `X` thì tới cột AM).

## 3. Output

- Sheet quý của **chính file nguồn** được điền và lưu lại. Mỗi ô là danh sách ngày lỗi, vd `5/9, 12/9`.
- Mỗi loại lỗi có 3 cột liền nhau, lần lượt cho tháng 1, 2, 3 của quý.
- Hộp tổng kết: số ô đã điền, số nhân viên có lỗi, MSNV có trong sheet tháng mà thiếu ở sheet quý.

## 4. Các bước

1. **Đóng file chấm công** trong Excel.
2. Chọn file và quý, kiểm tra năm và 4 tên cột.
3. Bấm *Aggregate*, xem hộp tổng kết.

## 5. Quy tắc nghiệp vụ

| Ô chấm công | Loại lỗi |
|---|---|
| Mã bắt đầu bằng `F` | Quên quét thẻ |
| Mã bắt đầu bằng `E` | Thiếu dữ liệu chấm công |
| Số giờ lẻ: account `48-12` thì `0 < giờ < 12` và khác 8; account khác thì `0 < giờ < 8` | Đến trễ / về sớm |
| Ô trống, hoặc `0-12` (account `48-12`) / `0-8` (account khác) | Nghỉ không lý do |

- Account `40` (mặc định): ô *nghỉ không lý do* chỉ tính ngày thường, bỏ T7 và CN.
- Nhân viên được khớp theo MSNV giữa sheet tháng và sheet quý, không phụ thuộc ô lưu dạng số hay chữ.
- Tên cột đích khớp theo kiểu "chứa chuỗi", không phân biệt hoa/thường.
- Tool chỉ ghi các ô có lỗi; không xóa hay sửa dữ liệu khác.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Sheet quý thiếu một trong 4 cột đích | Dừng, báo tên cột thiếu |
| Không có sheet tháng | Bỏ qua tháng đó, ghi cảnh báo |
| MSNV không có ở sheet quý | Không ghi, liệt kê kèm vị trí `sheet!dòng` |
| Chạy lại trên file đã điền | Ô có lỗi được ghi đè; ô từng có lỗi nay hết lỗi thì **vẫn giữ giá trị cũ** |
| `Q1` gồm T12 của năm trước | Ô *Year* dùng chung cho cả 3 tháng, nên T12 bị tính T7/CN theo năm đang nhập — kiểm tra lại cột *nghỉ không lý do* của T12 |

## 7. Liên quan

- Code: [thuong_quy.py](../../app_qt/tools/thuong_quy.py) · [quarter_bonus.py](../../app/core/quarter_bonus.py)
- Cấu hình: section `thuong_quy` trong `config.json`
