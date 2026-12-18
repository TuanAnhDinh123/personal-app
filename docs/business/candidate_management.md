# Candidate Manager

Danh sách ứng viên dùng chung: tìm kiếm, lọc, cập nhật trạng thái, nhập nhận xét phỏng vấn.

**Vào từ:** *Recruitment → Candidate Manager*

## 1. Nghiệp vụ & mục đích

Theo dõi ứng viên qua từng bước tuyển dụng ở **một danh sách duy nhất**, thay cho file Excel nhân bản theo từng đợt, từng người. Nhận xét phỏng vấn lưu theo từng người phỏng vấn nên không thất lạc sau khi đóng tuyển.

## 2. Input

- Hồ sơ vào từ [AI CV Scan](cv_scan.md) (chủ yếu) hoặc nhập tay (nút **⋮** → *Add*).
- Bộ lọc: ô tìm toàn văn · *Position · Department · Status · Pool · Batch*.

## 3. Output

- Bảng ứng viên; cột *CV file* là link mở thẳng file CV.
- Dữ liệu đã cập nhật: trạng thái, nguồn CV, nhận xét từng vòng phỏng vấn.

## 4. Các bước

| Việc | Cách làm |
|---|---|
| Tìm / lọc | Gõ ô tìm kiếm (Enter) và chọn bộ lọc; *Reset* để xóa lọc |
| Sửa / xóa hồ sơ | Double-click dòng → form đầy đủ; *Delete* nằm trong form |
| Nhập nhận xét phỏng vấn | Chuột phải → *Update feedback* (1 dòng) |
| Đổi trạng thái hàng loạt | Chuột phải → *Update status* |
| Gán sàn cung cấp CV | Chuột phải → *Update source* |
| Gửi mail mời / cảm ơn | Chuột phải → *Send email* — xem [candidate_email.md](candidate_email.md) |
| Xuất Excel | Chuột phải → *Export to Excel* — xem [candidate_export.md](candidate_export.md) |
| Xem chi tiết | Chuột phải → *View details* |

**Phạm vi chuột phải:** dòng chưa tick → chỉ dòng đó; dòng đang tick → cả nhóm đang tick. Nhãn menu ghi số dòng, vd *Update status (3 rows)*.

## 5. Quy tắc nghiệp vụ

**Update feedback** — form ngắn, chỉ gồm các ô có trong file Excel xuất ra:
- *Application*: *Applying for* (chỉ xem) · Status · Result · ngày và ghi chú phone screen.
- Mỗi vòng 1/2/3: ngày · kết luận chung · danh sách người phỏng vấn, mỗi người một dòng *tên · kết luận · nhận xét*.
- Người phỏng vấn chọn từ danh sách nhân viên; chức danh và phòng ban tự lấy theo nhân viên.
- Vòng bỏ trống hoàn toàn thì không lưu gì; bỏ một người khỏi form là xóa nhận xét của người đó.
- Ngày để trống được (vòng chưa diễn ra).

**Update status** — mọi hồ sơ được chọn phải **đang cùng một trạng thái**. Ô *Move to* điền sẵn bước kế tiếp, sửa được. Lệch trạng thái thì app báo từng nhóm và không đổi gì.

**Update source** — ghi một sàn cho mọi hồ sơ được chọn, gõ được sàn mới. Ô *Source* trống trên bảng = hồ sơ do *AI CV Scan* nạp, chưa gán sàn.

**Dữ liệu chung:**
- Trạng thái nằm trên **đơn ứng tuyển** (ứng viên × vị trí); bảng hiển thị đơn mới nhất.
- Không sửa tay các cột do máy sinh: *Batch · ID · Score · AI Evaluation*.
- Thêm/sửa mà **trùng email hoặc SĐT** với người đã có → app cảnh báo, người dùng quyết định có lưu không.
- *Last edited by* trong *View details* cho biết ai sửa gần nhất.
- Danh sách trạng thái, pool, nguồn: [db_design.md — Giá trị cố định](../technical/db_design.md#giá-trị-cố-định).

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ứng viên chưa gắn CV, hoặc file CV đã bị chuyển/đổi tên | Bấm link → app mời chọn lại file và lưu đường dẫn mới |
| Người phỏng vấn đã lưu không còn trong danh sách nhân viên (khách mời, đã nghỉ) | Vẫn hiện đúng tên, chỉ không liên kết với nhân viên |

## 7. Liên quan

- Code: [candidate_db.py](../../app_qt/tools/candidate_db.py) · [cv_repository.py](../../app/core/cv_repository.py)
- Bảng: `candidates` · `applications` · `interviews` · `interview_feedbacks` — [db_design.md](../technical/db_design.md#a--tuyển-dụng)
