# Sync with Excel

Đối chiếu bảng nhân viên trong app với file *Personnel Data* của HR, duyệt từng thay đổi rồi mới ghi.

**Vào từ:** *Employee → Employees* → nút *Sync with Excel* · **Cần:** đường dẫn file ở ⚙️ *Settings → Employee data*

## 1. Nghiệp vụ & mục đích

HR cập nhật file HC hằng ngày, còn app nhận thêm dữ liệu từ đơn dự tuyển, nên hai bên dần lệch nhau. Tool đưa app về khớp với file và phát hiện người đã nghỉ việc.

## 2. Input

- File *Personnel Data*: sheet, dòng tiêu đề và phạm vi cột tự dò như *Bulk Import* ([quy tắc](employee_data.md#5-quy-tắc-nghiệp-vụ)).
- Bảng `employees` của app, gồm **cả người đã nghỉ**.
- Khóa khớp hai bên: **mã nhân viên**.

## 3. Output

| Bước | Modal | Ghi gì |
|---|---|---|
| 1 | *Sync from Excel · N changes* — mỗi dòng là **một ô lệch**: mã NV · tên · cột · giá trị trong app · giá trị trong file | Các ô được tick, lấy theo giá trị trong file |
| 2 | *Employees missing from the Excel file* — người đang làm trong app mà file không còn | *Termination date* + lý do nghỉ của người được điền ngày |

## 4. Các bước

1. Bấm *Sync with Excel*, chờ app đọc file.
2. Modal 1: mọi dòng đã tick sẵn; bỏ tick ô muốn giữ giá trị trong app → *Apply ticked changes*.
3. Modal 2: điền ngày nghỉ (và lý do) cho người đã nghỉ thật → *Save resignations*. Để trống = chưa kết luận.
4. Xem hộp tổng kết.

## 5. Quy tắc nghiệp vụ

- **Không ghi gì trước khi người dùng xác nhận.** Hủy modal 1 không bỏ modal 2 — hai quyết định độc lập.
- **Ô trống trong file cũng là một thay đổi**, nếu file có cột đó: dòng hiện `(blank)` và đề nghị xóa giá trị bên app. Cột file không có thì app giữ nguyên dữ liệu.
- **So sánh khoan dung:** bỏ qua khác biệt khoảng trắng, hoa/thường, cách viết ngày (`10/09/1993` = `1993-09-10`), cách viết số (`0` = `0.0`) và dạng Unicode của chữ tiếng Việt.
- **Không tự thêm người mới:** mã có trong file mà app chưa có thì được liệt kê, kèm lời nhắc dùng *Bulk Import* (nhập lại cả file chỉ thêm người còn thiếu).
- Người chưa có mã NV không khớp được nên không vào modal 2, chỉ được đếm.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ô cột danh mục (bộ phận, cost center, loại NV, cấp bậc) không tra được | Bỏ riêng ô đó và báo lại; các ô khác vẫn ghi |
| Hơn 150 người "vắng mặt trong file" | Hỏi lại trước khi mở modal 2 — thường là chọn nhầm file |
| Mã trùng, dòng thiếu mã, cột lạ hoặc nằm ngoài bảng chính | Liệt kê ở modal 1 (hoặc hộp tổng kết nếu không có modal 1) |
| Chưa đặt đường dẫn file, hoặc file không còn ở đó | Báo lỗi, hướng dẫn vào Settings |

## 7. Liên quan

- Code: [employee_sync.py](../../app/core/employee_sync.py) · [employee_db.py](../../app_qt/tools/employee_db.py) · [employee_excel.py](../../app/core/employee_excel.py)
- Cách đọc file dùng chung với *Bulk Import*: [employee_data.md](employee_data.md)
