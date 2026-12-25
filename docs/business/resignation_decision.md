# Export resignation decision

Xuất quyết định thôi việc song ngữ (`.docx`) từ file Word mẫu của HR, dữ liệu lấy từ bảng nhân viên.

**Vào từ:** *Employee → Resignation* hoặc *Employee → Employees* → chuột phải → *Export resignation decision*

## 1. Nghiệp vụ & mục đích

Mỗi người nghỉ việc cần một quyết định thôi việc có số quyết định, ngày làm việc cuối và tháng còn đóng BHXH. Tool thay cho file Excel trung gian + Mail Merge của Word: không phải gõ tay ô nào và không còn chỗ để hai nguồn ghi lệch nhau.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Nhân viên được chọn | Phải **có sẵn** *Termination date* trong DB |
| ⚙️ *Settings → Resignation decision* | File Word mẫu · thư mục xuất · số quyết định kế tiếp |

## 3. Output

- Mỗi người một file `<MSNV>_<Họ và tên>.docx` trong thư mục xuất, là văn bản tĩnh (không còn trường merge, không liên kết tới file dữ liệu).
- Xuất đúng một file thì app mở luôn file đó.
- Hộp tổng kết: file đã tạo, người bị bỏ qua, trường trong mẫu mà app không biết điền.

## 4. Các bước

1. Tick người cần xuất ở *Resignation* (chỉ gồm người đã nghỉ, mới nghỉ nhất lên đầu), hoặc ở *Employees* sau khi tick *Only resigned employees* → chuột phải → *Export resignation decision*.
2. Đọc hộp xác nhận: số người, thư mục, dải số quyết định, ai thiếu dữ liệu, ai bị bỏ qua → *OK*.
3. Nếu có file trùng tên: chọn một lần cho cả lượt *Skip those* hoặc *Overwrite*.

## 5. Quy tắc nghiệp vụ

| Trường | Cách tính |
|---|---|
| Số quyết định | `<năm>-<số>`, vd `2026-20`. Năm theo đồng hồ máy; **1/1 đánh lại từ 1** |
| Ngày làm việc cuối | *Termination date* − 1 ngày; rơi vào T7/CN thì lùi tiếp tới thứ 6. Không xét ngày lễ |
| Tháng còn đóng BHXH | Ngày làm việc cuối từ **ngày 15** trở đi → chính tháng đó; **ngày 14 trở về trước** → tháng trước |
| Anh/Chị · Mr/Ms | Theo giới tính (nhận cả `Male`/`Female` và `M`/`F`) |
| Bộ phận | Tên tiếng Việt / tên tiếng Anh của bộ phận |

- Hai đường vào dùng chung một dãy số quyết định và cho kết quả như nhau.
- Số quyết định **chỉ tăng khi file đã ghi xong**; người bị bỏ qua không làm thủng số. Bấm *Cancel* thì số không đổi.
- Lời văn, con dấu, bố cục do file mẫu quyết định; muốn đổi thì sửa file Word, không sửa code. File mẫu không bị chỉnh sửa.
- Định dạng ngày theo khóa định dạng đặt trong chính file mẫu.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Người chưa có *Termination date* | Bỏ qua người đó, báo tên; app không hỏi ngày lúc xuất. Ghi ngày qua [*Sync with Excel*](employee_excel_sync.md) → *Save resignations* |
| Thiếu dữ liệu khác (giới tính, bộ phận…) | Vẫn xuất, ô đó để trắng; liệt kê trong hộp xác nhận |
| Ngày làm việc cuối trúng ngày lễ | Sửa tay trong file xuất ra |

## 7. Liên quan

- Code: [resignation_decision.py](../../app/core/resignation_decision.py) · [docx_merge.py](../../app/core/docx_merge.py) · [resignation_export.py](../../app_qt/components/resignation_export.py) (giao diện xuất) · [employee_resignation.py](../../app_qt/tools/employee_resignation.py) · [employee_db.py](../../app_qt/tools/employee_db.py)
- Cách điền trường Word: [implementation_notes.md](../technical/implementation_notes.md#điền-trường-merge-của-file-word)
