# Training courses

Ghi danh nhân viên vào khóa học, xuất danh sách điểm danh, dùng AI đọc chữ ký để đánh dấu hoàn thành.

**Vào từ:** *Human Resources → Course Manager* · ghi danh từ *Employee → Employees* · khóa học tạo ở *Master Data → Courses*

## 1. Nghiệp vụ & mục đích

Mỗi khóa đào tạo: lập danh sách học viên, in bảng điểm danh cho ký tay, sau buổi học cập nhật ai đã học. Tool bỏ việc dò từng chữ ký và tick tay trạng thái.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Khóa học | Tạo ở [Master Data → Courses](master_data.md): tên, loại (*inhouse / external / funded*), ngày, địa điểm, nội dung |
| Nhân viên | Chọn trên màn hình *Employees* |
| File Excel mẫu roster | ⚙️ *Settings → Course roster export* |
| File scan bảng điểm danh đã ký | Ảnh hoặc PDF nhiều trang |

## 3. Output

- Bảng ghi danh của khóa đang chọn: *Emp code · Full name · Department · Status · Note*.
- File roster Excel theo mẫu.
- Trạng thái học `Not started` → `Completed` cho người đã ký.

## 4. Các bước

1. **Ghi danh:** *Employees* → tick người → chuột phải → *Enroll to course* → chọn khóa → *OK*.
2. **Xuất roster:** *Course Manager* → chọn khóa → *Export to Excel* → chọn nơi lưu → in cho học viên ký.
3. **Đọc chữ ký:** scan bảng đã ký → *Scan signatures (AI)* → chọn file.
4. Modal *Confirm attendance* liệt kê người **chưa có chữ ký**: tick người thực ra đã ký mà AI bỏ sót → *Confirm*.
5. Sửa tay một người: double-click dòng → đổi *Learning status*.

## 5. Quy tắc nghiệp vụ

- Ghi danh mới có trạng thái `Not started`; người đã ghi danh khóa đó thì bỏ qua.
- Ô *Course* mặc định là khóa mới nhất.
- Roster và quét chữ ký **chỉ tính người `Not started`** của khóa đang chọn, bất kể bộ lọc trạng thái.
- Chữ ký được khớp với danh sách theo **mã nhân viên**. *Confirm* đưa người AI thấy đã ký và người được tick thêm sang `Completed`; còn lại giữ nguyên.
- **Mẫu roster** do HR tự thiết kế trong Excel, đặt chỗ trống bằng `{{…}}`:
  - Một lần: `{{course.title}}` `{{course.date}}` `{{course.location}}` `{{course.content}}` `{{course.type}}` `{{count}}`, ô đánh dấu `{{t_inhouse}}` `{{t_external}}` `{{t_funded}}` (in `X`).
  - Mỗi dòng học viên: `{{stt}}` `{{code}}` `{{full_name}}` `{{department_short}}` `{{note}}` — dòng mẫu được nhân lên theo số người, giữ định dạng.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Một số trang scan lỗi | Các trang khác vẫn xử lý. Người ở trang lỗi nằm trong danh sách "chưa ký" — **đừng tick**. Lần quét sau app đề nghị *Scan N more pages*, chỉ quét lại các trang lỗi |
| Bấm *Cancel* ở *Confirm attendance* | Không cập nhật gì, không ghi nhớ trang lỗi |
| Chữ ký của mã không thuộc khóa | Bỏ qua, liệt kê để biết |
| Chưa đặt file mẫu / file mẫu mất | Báo lỗi, hướng dẫn vào Settings |
| File roster đang mở trong Excel | Báo lỗi, đóng file rồi xuất lại |

## 7. Liên quan

- Code: [course_db.py](../../app_qt/tools/course_db.py) · [signature_scan.py](../../app/core/signature_scan.py) · [excel_template.py](../../app/core/excel_template.py)
- Bảng: `courses` · `course_employees` — [db_design.md](../technical/db_design.md#c--nhân-sự--đào-tạo)
