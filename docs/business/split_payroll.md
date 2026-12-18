# Split Payroll

Tách file lương tổng thành từng file riêng cho mỗi nhà cung cấp lao động.

**Vào từ:** *Files & Documents → Split Payroll* · **Cần:** Windows + Excel

## 1. Nghiệp vụ & mục đích

File lương tổng hằng tháng gồm cả nhân sự thuê qua nhiều nhà cung cấp (NCC). Mỗi NCC chỉ được nhận phần lương của người mình cung cấp. Tool tạo một file cho mỗi NCC, thay cho việc lọc và xóa tay (trước đây làm bằng macro `file_split` trong *Tach bang luong.xlsm*).

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *Master payroll file* | File lương tổng (`.xlsx` `.xlsm` `.xlsb` `.xls`) |
| *Output folder* | Để trống = cùng thư mục với file nguồn |
| *Vendors* | Mỗi dòng một NCC, mỗi NCC ra một file |
| *Vendor-column header names* | Các tên có thể có của cột NCC, khớp tên nào trước dùng tên đó |
| *Index-column header names* | Tên cột STT, có thì đánh lại số |
| *Sheets to delete entirely* | Sheet bị xóa hẳn khỏi file kết quả |
| *Sheets to filter rows* | Sheet chỉ giữ lại dòng của NCC đang xử lý |
| *Monthly sheets* | Hai sheet theo tháng, tự điền từ tên file: `…June2026…` → `06-2026` và `Nghi T6` |

## 3. Output

- Mỗi NCC một file `<tên gốc>-<NCC>.<đuôi file nguồn>`. *Tên gốc* là tên file nguồn cắt tới hết cụm số đầu tiên.
  Ví dụ: `Seasonal_PaymentMonthly_Apr2026(All).xlsx` → `Seasonal_PaymentMonthly_Apr2026-Power Connect.xlsx`.
- Hộp tổng kết gồm danh sách file đã tạo và các cảnh báo.

## 4. Các bước

1. Chọn file lương tổng; kiểm tra danh sách NCC và các danh sách sheet.
2. Bấm *Split files*.
3. Xem hộp tổng kết, mở thư mục kết quả.

## 5. Quy tắc nghiệp vụ

- File nguồn mở ở chế độ chỉ đọc nên **không bị sửa** và không cần đóng trước khi chạy.
- Liên kết tới file ngoài bị ngắt: công thức liên kết thành giá trị.
- Ở sheet lọc dòng: xóa mọi dòng mà ô NCC **có giá trị khác** NCC đang xử lý. Dòng có ô NCC trống (dòng tổng, dòng phân cách) được giữ.
- Bộ lọc AutoFilter được tắt trước, nên cả dòng đang ẩn cũng được xét.
- Dòng dữ liệu được sắp theo cột NCC, nên **thứ tự dòng trong file kết quả có thể khác file gốc**. Riêng sheet có ô gộp thì không sắp.
- Cột STT đánh lại từ 1, chỉ ở các ô vốn có giá trị.
- Cột NCC và cột STT được tìm trong vùng `A1:DA20`, không phân biệt hoa/thường.
- Cấu hình được lưu mỗi lần bấm *Split files*.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Sheet trong danh sách không có trong file | Bỏ qua sheet đó, ghi cảnh báo |
| Sheet lọc dòng không có cột NCC | Dừng cả lượt và báo lỗi; các file đã tạo trước đó vẫn giữ |
| Thư mục xuất không tồn tại | Báo lỗi, không chạy |
| Máy không có Excel hoặc `pywin32` | Báo lỗi, không chạy |
| Thư mục đích trên ổ mạng hoặc Google Drive | Excel lưu ra thư mục tạm ở ổ C rồi app mới chép sang, tránh lỗi lưu của Excel |

## 7. Liên quan

- Code: [tach_luong.py](../../app_qt/tools/tach_luong.py) · [payroll_split.py](../../app/core/payroll_split.py)
- Cấu hình: section `tach_luong` trong `config.json`
