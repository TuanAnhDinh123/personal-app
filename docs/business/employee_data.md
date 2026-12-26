# Employees

Danh sách nhân viên, bám sát file *Personnel Data* (file HC) của HR: tra cứu, nhập hàng loạt, chép dòng sang file Excel.

**Vào từ:** *Employee → Employees*

## 1. Nghiệp vụ & mục đích

File *Personnel Data* là nguồn sự thật về nhân sự. App giữ một bản dữ liệu khớp với file đó để các tính năng khác dùng chung: người phỏng vấn, ghi danh khóa học, mail sinh nhật, quyết định thôi việc.

## 2. Input

| Đường vào | Dùng khi |
|---|---|
| ⋮ → *Bulk Import* | Nhập cả file *Personnel Data* lần đầu |
| [*Sync with Excel*](employee_excel_sync.md) | Đối chiếu, cập nhật và thêm người mới theo file HC |
| [*Import application form*](application_form.md) | Thêm nhân viên mới từ đơn dự tuyển |
| ⋮ → *Add* | Thêm tay một người |

## 3. Output

- Bảng nhân viên (~90 cột), mặc định chỉ hiện người **đang làm việc**; tick *Only resigned employees* để xem người đã nghỉ.
- Chuột phải → *Copy row*: một dòng 81 ô (cột A → CC) để dán thẳng vào file Excel khi thêm nhân viên mới.
- Chuột phải → [*Enroll to course*](training_course.md) · [*Export resignation decision*](resignation_decision.md).

## 4. Các bước

**Bulk Import:**
1. ⋮ → *Bulk Import* → chọn file.
2. App kiểm tra toàn bộ giá trị; có ô sai thì liệt kê và dừng.
3. Xác nhận tên sheet và số người sẽ nhập. Có người trùng thì xem lý do rồi chọn *Import the rest, skip duplicates* hoặc hủy.

**Chọn cột hiển thị:** modal *Columns*, cột chia theo nhóm (*Identity, Personal info, Organization…*); lựa chọn được ghi nhớ.

## 5. Quy tắc nghiệp vụ

- **Bảng chỉ đọc:** không có form sửa, double-click không mở gì. Muốn sửa thì sửa file Excel rồi *Sync with Excel*; sửa trong app thì lượt đồng bộ sau sẽ đòi ghi đè lại.
- **Trạng thái làm việc** suy ra từ *Termination date*: có ngày = đã nghỉ.
- **Nhập theo tên cột, không theo thứ tự cột:** đổi chỗ cột hay thêm cột lạ không làm hỏng việc nhập. Tên cột được so sau khi bỏ khác biệt hoa/thường và khoảng trắng.
- **Chọn sheet:** chỉ xét sheet đang hiện, ưu tiên tên chứa *Personnel Data* (tên không có chữ *backup* trước), không có thì lấy sheet nhiều cột nhận diện được nhất. Không sheet hiện nào phù hợp mới xét sheet ẩn. Tên sheet đã đọc hiện ở hộp xác nhận.
- **Chỉ đọc bảng chính:** khối tiêu đề liền nhau, dừng ở ô tiêu đề trống đầu tiên. Cột phụ rời bên phải (vd *ID no.* giữ số CCCD cũ) bị bỏ qua, app báo tên kèm chữ cái cột.
- **Giá trị phải khớp danh mục** (so không phân biệt hoa/thường, lưu theo cách viết của danh mục):

  | Cột Excel | Danh mục |
  |---|---|
  | Department (short) · New Cost center · IBC/DBC/WC · Job level | Departments · Cost centers · Employee types · Levels |
  | Function (Common) · Qualification · Qualification (Việt Nam) · Issued Place | Functions · Code lists |
  | Gender, Marital status… | Danh sách cố định trong app |

  Danh mục *Code lists* đang rỗng thì bỏ qua kiểm tra cột tương ứng.
- **Emergency Contact Name:** file gộp tên và SĐT trong một ô; lúc nhập app tách thành hai cột, *Copy row* thì ghép lại.
- **Cột tự tính** (*Age, Age range, Year of service, Length of service*) không lưu, tính lại mỗi lần xem theo đúng công thức của file.
- **Form nhập nhân viên** (*Add*, duyệt đơn dự tuyển) có thứ tự và nhóm giống bảng và modal *Columns*.
- **Ô có danh mục trên form** chỉ nhận giá trị trong danh mục: chọn từ danh sách hoặc gõ vài chữ để tìm (không cần dấu). Xóa trắng = để trống; gõ dở rồi *Save* thì app chốt về mục khớp duy nhất, không khớp thì giữ lựa chọn trước đó.

  | Danh mục | Ô trên form |
  |---|---|
  | *Code lists* | Religion · Relationship · City · Education level · Qualification · Qualification (VN) · ID issued place · Job title · Production line · By group · Working hour/week · Type of contract · Type of labor · Smart working |
  | Trang riêng ở *Master Data* | Department · Function (Common) · Cost center · Employee type · Job level |
  | Cố định trong app | Gender (Male/Female) · Marital status · Permanent/Temporary contract (Permanent, Fixed Term, Expat) · Direct/Indirect |

  *BC/WC* không có ô nhập, suy từ *Employee type*.
- **Copy row** dán **giá trị** (kể cả cột mà file vốn dùng công thức); chỉ dán **công thức** cho cột phụ thuộc ngày hôm nay (*Figures*) hoặc app không có dữ liệu (*Count, Birthday*). Công thức chạy được ở mọi dòng, không cần Excel Table. *Department (short)* dán mã viết tắt, *Gender* dán `M`/`F`.
- Mỗi lần đọc file, app so dòng tiêu đề với bố cục chuẩn và cảnh báo kèm chữ cái cột nếu lệch, vì *Copy row* dán theo vị trí cột.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ô không khớp danh mục / danh sách cố định | Chặn cả lượt nhập, liệt kê từng ô kèm số dòng Excel |
| Người trùng: mã NV đã có, khớp CCCD hoặc họ tên + ngày sinh với người trong app ([quy tắc](employee_excel_sync.md#5-quy-tắc-nghiệp-vụ)), hoặc lặp lại trong file | Nêu lý do từng người và hỏi: bỏ qua họ và nhập phần còn lại, hoặc hủy. Chạy *Sync with Excel* để ghép họ |
| Form mở với giá trị nằm ngoài danh mục | Giữ nguyên giá trị, cảnh báo dưới ô cho tới khi chọn mục khác |
| Cột lạ, hoặc cột nằm ngoài bảng chính | Bỏ qua, báo tên cột |
| File cũ còn cột *Country (address)* | Vẫn nhập vào DB, nhưng app không hiện cột này |
| Dòng không có họ tên, mã NV, mã global hay email | Bỏ qua |

## 7. Liên quan

- Code: [employee_db.py](../../app_qt/tools/employee_db.py) · [employee_excel.py](../../app/core/employee_excel.py) (bố cục file, khai **một chỗ duy nhất**)
- Bảng: [`employees`](../technical/db_design.md#employees--nhân-viên)
