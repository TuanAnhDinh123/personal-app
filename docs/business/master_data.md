# Master Data

Các danh mục dùng chung cho mọi màn hình: phòng ban, vị trí, mẫu mail, cấp bậc, khóa học…

**Vào từ:** nhóm *Master Data* trên sidebar (không có thẻ ở Trang chủ)

## 1. Nghiệp vụ & mục đích

Mọi người chọn từ cùng một danh sách thay vì gõ tự do, để dữ liệu viết thống nhất và lọc, báo cáo được. Danh mục nhân sự được nạp sẵn từ sheet *Code* của file HC.

## 2. Input

Mỗi trang là một bảng với *Add / Edit / Delete / Reload*.

| Trang | Nội dung chính | Dùng ở |
|---|---|---|
| *Departments* | Tên · tên tiếng Việt · mã viết tắt · **Functions** (nhóm chức năng, mỗi dòng một tên) | Nhân viên, vị trí, quyết định thôi việc |
| *Employee types* | `WC` `WCA` `IBC` `IBCA` `DBC` `DBCA` + nhóm Blue/White Collar | Nhân viên |
| *Levels* | Director, Manager, Officer… + thứ tự | Nhân viên |
| *Cost centers* | Mã (`VN1001`…) + Group function (`VNPlant` / `Corporate` / `R&D`) | Nhân viên, gom chi phí theo nhóm |
| *Code lists* | Nhiều danh mục một cột: *Qualification · Qualification (VN) · ID issued place · Religion · Relationship · City · Education level · Job title · Production line · By group · Working hour/week · Type of contract · Type of labor · Smart working*; ô chọn phía trên quyết định đang sửa danh mục nào | Nhân viên |
| *Positions* | Vị trí tuyển dụng · **status** · **file JD** · **3 mẫu mail** cho 3 vòng phỏng vấn | [AI CV Scan](cv_scan.md), [Candidate Manager](candidate_management.md), [Send email](candidate_email.md) |
| *Mail templates* | Tên · loại · CC · tiêu đề · nội dung rich text; nút *Duplicate* | [Send email](candidate_email.md) |
| *Skills* | Kỹ năng chuẩn + các cách viết khác (`JS; ECMAScript`) | Đối chiếu kỹ năng CV ↔ JD |
| *Courses* | Tên · loại · ngày · địa điểm · nội dung | [Training courses](training_course.md) |

## 3. Output

Các danh sách lựa chọn và quy tắc kiểm tra ở các màn hình khác.

## 4. Các bước

Mở trang → *Add* / chọn dòng → *Edit* hoặc *Delete*. *Duplicate* (chỉ ở *Mail templates*) tạo bản sao tên `<tên>_copy` rồi mở form sửa luôn.

## 5. Quy tắc nghiệp vụ

- **Functions** sửa trong form của phòng ban: thêm tên là tạo, bỏ tên là xóa, tên giữ nguyên thì giữ nguyên bản ghi.
- Giá trị trong *Code lists* và *Functions* phải viết **đúng như trong file Excel nhân sự**. *Bulk Import* từ chối ô không khớp ở *Functions, Qualification, Qualification (VN), ID issued place*; các danh mục còn lại chỉ dùng cho ô chọn trên form nhân viên và lượt AI đọc đơn.
- Giá trị vừa thêm có ngay ở lần mở form nhân viên kế tiếp.
- Mỗi vị trí có **đúng một JD**, tiêu đề JD là tên vị trí.
- **Status** của vị trí: *Open* · *Paused* · *Closed* (để trống được). *Closed* = ngừng tuyển: vị trí bị ẩn khỏi các ô chọn vị trí của *Candidate Manager* (ô lọc, form, *Screen for another position*) và *AI CV Scan*; ô lọc có *Show closed* để xem lại. *Open*, *Paused* và trống vẫn hiện. Trang *Positions* và *Export to Excel* vẫn thấy mọi vị trí; mở lại = đổi status khỏi *Closed*. Ứng viên và đơn của vị trí đã đóng giữ nguyên.
- Loại mẫu mail chỉ để phân nhóm, trừ `Application Thank You`: loại này được lọc riêng cho thư cảm ơn.
- Biến dùng trong mẫu mail: `{name}` `{possion}` `{date}` `{time_start}` `{time_end}`.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| File JD bị chuyển/đổi tên | *AI CV Scan* báo lỗi; vào *Positions* chọn lại file |
| Xóa một mục đang được dùng | App **không chặn**; dữ liệu đang trỏ tới mục đó mất liên kết — kiểm tra trước khi xóa. Xóa phòng ban thì xóa luôn các Functions của nó |

## 7. Liên quan

- Code: [candidate_db.py](../../app_qt/tools/candidate_db.py) (cột và ô nhập: `_master_specs()`) · [crud_panel.py](../../app_qt/components/crud_panel.py)
- Dữ liệu nạp sẵn: `SEED_DATA` trong [cv_schema.py](../../app/core/cv_schema.py) — [db_design.md](../technical/db_design.md#b--danh-mục-dùng-chung)
