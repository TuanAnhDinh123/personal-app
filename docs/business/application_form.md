# Import application form

Dùng AI đọc *DLVN Application Form* của nhân viên mới rồi đổ vào form để HR duyệt trước khi lưu.

**Vào từ:** *Employee → Employees* → nút *Import application form* · **Cần:** API key Gemini

## 1. Nghiệp vụ & mục đích

Nhân viên mới nộp đơn dự tuyển, HR phải gõ lại thông tin vào hồ sơ nhân sự. Tool đọc đơn, kể cả đơn viết tay đã scan, và điền sẵn form.

## 2. Input

| Dạng đơn | App đọc thế nào |
|---|---|
| Điền thẳng vào file mẫu (`.xlsx` / `.xlsm`), phần điền là **chữ màu** | Đọc nội dung các ô, đánh dấu phần chữ màu là phần nhân viên điền |
| Viết tay, scan thành **PDF** nhiều trang | Chuyển từng trang thành ảnh rồi gửi AI đọc |

Chọn được nhiều đơn một lượt.

## 3. Output

- Mỗi đơn một form *Review employee n/N · tên file*, điền sẵn.
- Bấm *Save* → một dòng mới trong bảng nhân viên. Hộp *Done* nhắc dùng chuột phải → *Copy row* để dán người mới vào file *Personnel Data*; khi file có mã NV, [*Sync with Excel*](employee_excel_sync.md) ghép mã vào dòng này.

## 4. Các bước

1. Bấm *Import application form*, chọn một hay nhiều file.
2. Với từng đơn: kiểm tra và sửa form → *Save*, hoặc *Cancel* để bỏ đơn đó.
3. Nếu có cảnh báo trùng người, xác nhận lưu hay không.

## 5. Quy tắc nghiệp vụ

- **Luôn có người duyệt** trước khi lưu — AI có thể đọc sai chữ viết tay.
- Chỉ lấy các thông tin có cột trong bảng nhân viên; phần còn lại của đơn (kinh nghiệm, sức khỏe, lương mong muốn, người tham khảo…) bỏ qua.
- Họ tên tách thành họ / tên đệm / tên theo thứ tự tiếng Việt; nhiều SĐT nối bằng `; `; ngày chuẩn về `dd/mm/yyyy`; tình trạng hôn nhân suy ra cờ Y/N.
- **Trường có danh mục** (Gender, Marital status, Religion, Relationship, Qualification, ID issued place, Job title, City) chỉ được điền giá trị trong danh mục. AI trả mục nó chọn kèm nguyên văn trong đơn, app kiểm lại cả hai; không khớp thì để trống và hiện dưới ô *Form says: "…"* (chỉ hiển thị, không lưu).
- **Religion:** có ghi nhưng ngoài danh mục → *Others*; ghi không có tôn giáo → *None*; không trả lời → để trống.
- **City** suy từ địa chỉ thường trú, dùng tên tỉnh **trước sáp nhập 7/2025**, không dấu. Địa chỉ ghi tỉnh mới mà không chắc tỉnh cũ thì để trống.
- **Qualification** suy ra hai ô còn lại:

  | Qualification | Qualification (VN) | Education level |
  |---|---|---|
  | PhD | Tiến sĩ | PhD |
  | Master | Thạc sĩ | Master's Degree |
  | University | Đại Học | Bachelor's Degree |
  | College | Cao đẳng | College |
  | Vocational Training | Trung cấp | Diploma |
  | High School | THPT | High School |
  | Secondary school | THCS | Secondary School |

- Thông tin đơn không có (production line, loại hợp đồng, giờ làm…) để trống cho HR chọn, không đoán.
- Kiểm tra trùng theo **mã NV · số CMND/CCCD · họ tên**.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Trùng người đã có | Hiện danh sách người trùng; HR vẫn lưu được nếu xác nhận |
| AI đọc lỗi một đơn | Bỏ qua đơn đó, đọc tiếp đơn khác; cuối lượt liệt kê các đơn không đọc được |
| File không phải `.xlsx` `.xlsm` `.pdf` | Báo lỗi trước khi đọc |

## 7. Liên quan

- Code: [application_form.py](../../app/core/application_form.py) (thêm/bớt trường đọc: sửa `_FIELDS`, trường có danh mục: `_CATALOG_FIELDS`) · [employee_db.py](../../app_qt/tools/employee_db.py) (danh mục gửi cho AI: `_application_form_catalogs`)
