# Sync with Excel

Đối chiếu bảng nhân viên trong app với file *Personnel Data* của HR, duyệt từng thay đổi rồi mới ghi.

**Vào từ:** *Employee → Employees* → nút *Sync with Excel* · **Cần:** đường dẫn file ở ⚙️ *Settings → Employee data*

## 1. Nghiệp vụ & mục đích

HR cập nhật file HC hằng ngày, còn app nhận thêm dữ liệu từ đơn dự tuyển, nên hai bên dần lệch nhau. Tool đưa app về khớp với file, cấp mã cho người lưu từ đơn dự tuyển, thêm người mới và phát hiện người đã nghỉ việc. App **không bao giờ ghi vào file Excel**.

## 2. Input

- File *Personnel Data*: sheet, dòng tiêu đề và phạm vi cột tự dò như *Bulk Import* ([quy tắc](employee_data.md#5-quy-tắc-nghiệp-vụ)).
- Bảng `employees` của app, gồm **cả người đã nghỉ**.
- Khóa khớp hai bên: **mã nhân viên**. Mã chưa có trong app thì tìm theo số CCCD, rồi họ tên + ngày sinh (mục 5).

## 3. Output

| Bước | Modal | Ghi gì |
|---|---|---|
| 1 | *Link employees* — mã mới trong file khớp với một người **chưa có mã** trong app | Mã NV vào dòng có sẵn của người được tick |
| 2 | *New employees in the Excel file* — mã chưa có trong app, không ghép được với ai | Một dòng mới cho mỗi người được tick |
| 3 | *Sync from Excel · N changes* — mỗi dòng là **một ô lệch**: mã NV · tên · cột · giá trị trong app · giá trị trong file | Các ô được tick, lấy theo giá trị trong file |
| 4 | *Employees missing from the Excel file* — người đang làm trong app mà file không còn | *Termination date* + lý do nghỉ của người được điền ngày |

Modal không có dòng nào thì bỏ qua. Cuối lượt có hộp tổng kết: sheet đã đọc, những gì đã ghi, những gì cần kiểm tra bằng tay.

## 4. Các bước

1. Bấm *Sync with Excel*, chờ app đọc file.
2. *Link employees*: kiểm tra từng cặp → *Link ticked employees*.
3. *New employees*: bỏ tick người không muốn thêm → *Add ticked employees*.
4. *Sync from Excel*: bỏ tick ô muốn giữ giá trị trong app → *Apply ticked changes*.
5. *Employees missing*: điền ngày nghỉ (và lý do) cho người đã nghỉ thật → *Save resignations*. Để trống = chưa kết luận.
6. Xem hộp tổng kết.

## 5. Quy tắc nghiệp vụ

- **Không ghi gì trước khi người dùng xác nhận.** Hủy một modal không bỏ các modal sau — mỗi modal là một quyết định độc lập.
- **Ô trống trong file cũng là một thay đổi**, nếu file có cột đó: dòng hiện `(blank)` và đề nghị xóa giá trị bên app. Cột file không có thì app giữ nguyên dữ liệu.
- **So sánh khoan dung:** bỏ qua khác biệt khoảng trắng, hoa/thường, cách viết ngày (`10/09/1993` = `1993-09-10`), cách viết số (`0` = `0.0`) và dạng Unicode của chữ tiếng Việt.
- **Khớp mã chưa có trong app** (*Bulk Import* dùng chung quy tắc). Số CCCD so sau khi bỏ khoảng trắng, ký tự phân cách và số 0 ở đầu; hai số giống nhau theo cách này cũng không bị coi là ô lệch.

  | Dòng trong file | Xử lý |
  |---|---|
  | Cùng CCCD với đúng một người chưa có mã | *Link employees*, tick sẵn |
  | Một bên thiếu CCCD, cùng họ tên + ngày sinh với đúng một người chưa có mã | *Link employees*, **không** tick sẵn |
  | Cùng họ tên + ngày sinh nhưng CCCD khác nhau, hoặc người đó đã có mã khác | *New employees*, **không** tick sẵn, kèm cảnh báo |
  | Cùng CCCD với người đã có mã khác (đổi mã, vào làm lại) | Không ghép, không thêm; báo ở hộp tổng kết |
  | Khớp nhiều người, hoặc nhiều dòng trong file cùng CCCD / cùng khớp một người | Không ghép, không thêm; báo ở hộp tổng kết |
  | Không giống ai | *New employees*, tick sẵn |

- **Người vừa ghép** có ô lệch thì vào modal ô lệch như mọi người, riêng ô xóa giá trị **không** tick sẵn để giữ dữ liệu từ đơn dự tuyển. Người không được ghép thì không ghi gì và cũng không thêm mới.
- **Kiểm tra lại ngay trước khi ghi:** người mà máy khác vừa thêm hoặc vừa cấp mã trong lúc HR duyệt thì bỏ qua và báo lại.
- Người đang làm chưa có mã và chưa có trong file được nêu tên ở hộp tổng kết (tối đa 10 tên), không vào modal người vắng mặt.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ô có giá trị ngoài danh mục / danh sách cố định ([các cột](employee_data.md#5-quy-tắc-nghiệp-vụ)) | Bỏ riêng ô đó và báo lại; các ô khác vẫn ghi. Người mới vẫn được thêm, ô đó để trống |
| Hơn 150 người mới | Hỏi lại trước khi mở *New employees* — có thể chọn nhầm file |
| Hơn 150 người "vắng mặt trong file" | Hỏi lại trước khi mở modal — thường là chọn nhầm file |
| Mã trùng, dòng thiếu mã, cột lạ hoặc nằm ngoài bảng chính | Liệt kê ở modal ô lệch (hoặc hộp tổng kết nếu không có modal đó) |
| Người vào làm lại với mã mới | Thêm tay bằng *Employees → ⋮ → Add* |
| Máy khác đang ghi DB | Dừng lượt đồng bộ, báo phần đã ghi; chạy lại sau |
| File bị chương trình khác khóa | Báo lỗi, không ghi gì |
| Chưa đặt đường dẫn file, hoặc file không còn ở đó | Báo lỗi, hướng dẫn vào Settings |

## 7. Liên quan

- Code: [employee_sync.py](../../app/core/employee_sync.py) · [employee_db.py](../../app_qt/tools/employee_db.py) · [employee_excel.py](../../app/core/employee_excel.py)
- Cách đọc file dùng chung với *Bulk Import*: [employee_data.md](employee_data.md)
