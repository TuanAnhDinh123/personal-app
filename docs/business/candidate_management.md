# Candidate Manager

Danh sách ứng viên dùng chung: tìm kiếm, lọc, cập nhật trạng thái, nhập nhận xét phỏng vấn.

**Vào từ:** *Recruitment → Candidate Manager*

## 1. Nghiệp vụ & mục đích

Theo dõi ứng viên qua từng bước tuyển dụng ở **một danh sách duy nhất**, thay cho file Excel nhân bản theo từng đợt, từng người. Nhận xét phỏng vấn lưu theo từng người phỏng vấn nên không thất lạc sau khi đóng tuyển.

## 2. Input

- Hồ sơ vào từ [AI CV Scan](cv_scan.md) (chủ yếu) hoặc nhập tay (nút **⋮** → *Add*).
- Bộ lọc: ô tìm toàn văn · *Position · Department · Status · Pool · Batch*.

## 3. Output

- Bảng ứng viên, mỗi người một dòng; cột *CV file* là link mở thẳng file CV; cột *Applications* = tổng số đơn của người đó.
- Dữ liệu đã cập nhật: trạng thái, nguồn CV, nhận xét từng vòng phỏng vấn; đơn và điểm AI mới khi chấm cho vị trí khác.

## 4. Các bước

| Việc | Cách làm |
|---|---|
| Tìm / lọc | Gõ ô tìm kiếm (Enter) và chọn bộ lọc; *Reset* để xóa lọc |
| Sửa / xóa hồ sơ | Double-click dòng → form đầy đủ; *Delete* nằm trong form |
| Nhập nhận xét phỏng vấn | Chuột phải → *Update feedback* (1 dòng) |
| Đổi trạng thái hàng loạt | Chuột phải → *Update status* |
| Gán sàn cung cấp CV | Chuột phải → *Update source* |
| Chấm người trong pool cho vị trí khác | Chuột phải → *Screen for another position* |
| Gửi mail mời / cảm ơn | Chuột phải → *Send email* — xem [candidate_email.md](candidate_email.md) |
| Xuất Excel | Chuột phải → *Export to Excel* — xem [candidate_export.md](candidate_export.md) |
| Xem chi tiết | Chuột phải → *View details* |

**Phạm vi chuột phải:** dòng chưa tick → chỉ dòng đó; dòng đang tick → cả nhóm đang tick. Nhãn menu ghi số dòng, vd *Update status (3 rows)*.

## 5. Quy tắc nghiệp vụ

**Dòng hiện đơn nào** — một người có thể có nhiều đơn (nhiều vị trí, hoặc apply lại). Lọc *Position / Department / Status*: dòng hiện đơn **mới nhất khớp tất cả** các bộ lọc đó; người không có đơn nào khớp thì không hiện. Không lọc theo đơn thì hiện đơn mới nhất. *Score* là điểm AI của đơn đang hiện (chưa có thì lượt mới nhất cùng vị trí).

**Mọi thao tác trên dòng áp lên đơn đang hiện**: *Update status / source / feedback*, *Send email* (tên vị trí, mẫu mail, lịch sử liên hệ), *Export to Excel*, form sửa khi double-click. Đổi trạng thái lúc đang lọc vị trí A không đụng tới đơn ở vị trí B.

**Update feedback** — form ngắn, chỉ gồm các ô có trong file Excel xuất ra, chỉ hiện phỏng vấn của đơn đang hiện:
- *Application*: *Applying for* (chỉ xem) · Status · Result · ngày và ghi chú phone screen.
- Mỗi vòng 1/2/3: ngày · kết luận chung · danh sách người phỏng vấn, mỗi người một dòng *tên · kết luận · nhận xét*.
- Người phỏng vấn chọn từ danh sách nhân viên; chức danh và phòng ban tự lấy theo nhân viên.
- Vòng bỏ trống hoàn toàn thì không lưu gì; bỏ một người khỏi form là xóa nhận xét của người đó.
- Ngày để trống được (vòng chưa diễn ra).

**Update status** — mọi hồ sơ được chọn phải **đang cùng một trạng thái**. Ô *Move to* điền sẵn bước kế tiếp, sửa được. Lệch trạng thái thì app báo từng nhóm và không đổi gì.

**Update source** — ghi một sàn cho mọi hồ sơ được chọn, gõ được sàn mới. Ô *Source* trống trên bảng = hồ sơ do *AI CV Scan* nạp, chưa gán sàn.

**Screen for another position** — chấm lại người đã có trong pool theo JD của một vị trí khác, không cần tìm lại file CV. Chạy cho 1 hoặc nhiều dòng:
1. Chọn vị trí (phải có JD đọc được).
2. Bảng lịch sử ứng tuyển giống bảng *Already in the pool* của [AI CV Scan](cv_scan.md): mỗi người chọn *Screen for <vị trí>* hoặc *Skip*. Mặc định *Skip* với người đã có đơn mở ở vị trí đó (dải vàng) và người *Do Not Contact* / *Hired* (dải đỏ).
3. App gọi AI chấm file PDF của **bản CV mới nhất** ở luồng nền, hủy được, giữ khóa DB dùng chung suốt lượt.
- AI chấm thành công mới tạo đơn: origin `Pool search`, status mặc định, lượt chấm có source `Pool search`; ghi một dòng lịch sử loại *Note*. Hồ sơ ứng viên không bị ghi đè. Người đã có đơn mở ở vị trí đó mà vẫn chọn screen thì chỉ thêm điểm AI vào đơn đó.
- Lỗi AI (hết hạn mức…) thì dừng tại người đó.

**View details** — mỗi người có khối *Applications* liệt kê lịch sử từng đơn (vị trí, ngày apply, status, result, điểm AI, vòng phỏng vấn gần nhất).

**Dữ liệu chung:**
- Trạng thái nằm trên **đơn ứng tuyển** (ứng viên × vị trí).
- Không sửa tay các cột do máy sinh: *Batch · ID · Score · AI Evaluation*.
- Thêm/sửa mà **trùng email hoặc SĐT** với người đã có → app cảnh báo, người dùng quyết định có lưu không. SĐT so theo dạng chuẩn hóa (`+84`/`84` đầu số coi như `0`).
- *Last edited by* trong *View details* cho biết ai sửa gần nhất.
- Danh sách trạng thái, pool, nguồn: [db_design.md — Giá trị cố định](../technical/db_design.md#giá-trị-cố-định).

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ứng viên chưa gắn CV, hoặc file CV đã bị chuyển/đổi tên | Bấm link → app mời chọn lại file và lưu đường dẫn mới |
| Người phỏng vấn đã lưu không còn trong danh sách nhân viên (khách mời, đã nghỉ) | Vẫn hiện đúng tên, chỉ không liên kết với nhân viên |
| *Screen for another position*: mất file CV, chưa có CV, hoặc file không phải PDF | Bỏ qua người đó, vẫn chạy những người còn lại; cuối lượt báo tên từng người |
| *Screen for another position*: chưa có API key / vị trí không có JD | Báo lỗi, không chạy |

## 7. Liên quan

- Code: [candidate_db.py](../../app_qt/tools/candidate_db.py) · [cv_repository.py](../../app/core/cv_repository.py) · [cv_screening.py](../../app/core/cv_screening.py) · [pool_dialog.py](../../app_qt/components/pool_dialog.py)
- Bảng: `candidates` · `applications` · `candidate_evaluations` · `candidate_activities` · `interviews` · `interview_feedbacks` — [db_design.md](../technical/db_design.md#a--tuyển-dụng)
