# Candidate Manager

Danh sách ứng viên dùng chung: tìm kiếm, lọc, cập nhật trạng thái, nhập nhận xét phỏng vấn.

**Vào từ:** *Recruitment → Candidate Manager*

## 1. Nghiệp vụ & mục đích

Theo dõi ứng viên qua từng bước tuyển dụng ở **một danh sách duy nhất**, thay cho file Excel nhân bản theo từng đợt, từng người. Nhận xét phỏng vấn lưu theo từng người phỏng vấn nên không thất lạc sau khi đóng tuyển.

## 2. Input

- Hồ sơ vào từ [AI CV Scan](cv_scan.md) (chủ yếu) hoặc nhập tay (nút **⋮** → *Add*).
- Bộ lọc: ô tìm toàn văn · *Position · Department · Status · Pool* (chọn một; *Position* gõ được để lọc) · *Year · Batch* (chọn nhiều) · ô tick *Show closed*.

## 3. Output

- Bảng ứng viên, mỗi người một dòng; cột *CV file* là link mở thẳng file CV (bản CV mới nhất); cột *Applications* = tổng số đơn của người đó; cột *Year* và *Batch* của đơn đang hiện (chỉ xem).
- Dữ liệu đã cập nhật: trạng thái, nguồn CV, nhận xét từng vòng phỏng vấn; đơn và điểm AI mới khi chấm cho vị trí khác.

## 4. Các bước

| Việc | Cách làm |
|---|---|
| Tìm / lọc | Gõ ô tìm kiếm (Enter) và chọn bộ lọc; *Position*: gõ vài chữ để rút gọn danh sách rồi chọn; *Year* / *Batch*: tick nhiều dòng, bảng tải lại khi đóng danh sách; *Reset* để xóa lọc |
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

**Dòng hiện đơn nào** — một người có thể có nhiều đơn (nhiều vị trí, hoặc apply lại). Lọc *Position / Department / Status / Year / Batch*: dòng hiện đơn **mới nhất khớp tất cả** các bộ lọc đó; người không có đơn nào khớp thì không hiện. Không lọc theo đơn thì hiện đơn mới nhất. *Score* là điểm AI của đơn đang hiện (chưa có thì lượt mới nhất cùng vị trí).

**Year** — HR đánh số batch lại từ 1 mỗi năm, nên batch luôn đi kèm năm. Year của đơn = năm *Applied date*; trống hoặc sai dạng thì năm nhận CV của đơn (đơn không gắn CV thì CV mới nhất), rồi năm vào pool. Người chưa có đơn: năm nhận CV mới nhất, rồi năm vào pool. Không xác định được thì để trống, chỉ hiện khi Year là *All*. Quét CV trễ (CV nhận cuối năm, quét đầu năm sau) thì sửa *Applied date* trong form sửa hồ sơ, Year đổi theo.

**Batch** — số batch của CV gắn với đơn đang hiện (đơn không gắn CV thì CV mới nhất). Đơn dùng lại CV của năm trước (Year của đơn lớn hơn năm nhận CV) → *Batch* để trống. *Export to Excel* ghi cùng giá trị.

**Ô Position** — chỉ liệt kê vị trí chưa đóng (status *Open*, *Paused* hoặc trống; xem [master_data.md](master_data.md)).
- *Show closed* (cạnh *Reset*): thêm các vị trí *Closed* vào cuối danh sách, nhãn có đuôi *(Closed)*. Mỗi lần mở app đều tắt; *Reset* cũng tắt. Bỏ tick khi đang chọn một vị trí *Closed* → ô về *All* và bảng tải lại. Ô tick chỉ đổi danh sách lựa chọn: không lọc *Position* thì bảng vẫn hiện mọi ứng viên, kể cả ứng viên của vị trí đã đóng.
- Gõ để lọc: khớp chữ ở bất kỳ đâu trong tên, không phân biệt hoa thường, không cần dấu. Bảng chỉ tải lại khi đã chọn một vị trí: click, Enter, hoặc rời ô khi chữ gõ chỉ khớp một vị trí. Rời ô khi chữ gõ không khớp hoặc khớp nhiều vị trí → về lựa chọn trước đó; xóa hết chữ rồi rời ô → *All*.
- Hai vị trí trùng tên: nhãn thêm mã JRF (*[JRF 2026-01]*), không có JRF thì thêm ID (*[ID 12]*).
- Danh sách đọc lại từ DB mỗi lần bung ra và khi bắt đầu gõ, nên vị trí vừa đóng/mở ở Master Data hay ở máy khác thấy ngay. Vị trí đang chọn mà bị đóng ở nơi khác vẫn được giữ (kèm *(Closed)*) cho tới khi đổi lựa chọn.

**Bộ lọc Year / Batch**
- Chọn nhiều giá trị; không tick gì = tất cả; dòng *— All —* bỏ hết tick. Trong một ô chỉ cần khớp một giá trị đã tick; giữa các ô phải khớp tất cả.
- *Year* liệt kê các năm có dữ liệu, mới nhất trước. *Batch* chỉ liệt kê batch có trong các *Year* và *Position* đang chọn, nhãn kèm năm (*2027 · Batch 1*), năm mới trước, trong năm batch lớn trước. Một lựa chọn batch là cặp năm–số: tick *2026 · Batch 5* và *2027 · Batch 1* không kéo theo *2026 · Batch 1*.
- Đổi *Year* hoặc *Position*: batch không còn trong danh sách tự bỏ tick, batch còn lại giữ nguyên.
- Mở màn hình lần đầu trong phiên: *Year* tick sẵn năm mới nhất. *Reset* về năm đó và bỏ hết tick *Batch*. Sau đó giữ lựa chọn của người dùng (kể cả *All*) khi bảng tải lại.
- Dòng đếm ghi rõ năm (*Showing 12 candidates · Year 2027, 2026 · Total in DB: 340*); đang lọc năm mà không có kết quả thì gợi ý *Try Year = All*.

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
1. Chọn vị trí (phải có JD đọc được). Ô chọn giống ô *Position* của [AI CV Scan](cv_scan.md): gõ được để lọc, không có vị trí *Closed*, ban đầu để trống.
2. Bảng lịch sử ứng tuyển giống bảng *Already in the pool* của [AI CV Scan](cv_scan.md): mỗi người chọn *Screen for <vị trí>* hoặc *Skip*. Mặc định *Skip* với người đã có đơn mở ở vị trí đó (dải vàng) và người *Do Not Contact* / *Hired* (dải đỏ).
3. App gọi AI chấm file PDF của **bản CV mới nhất** ở luồng nền, hủy được, giữ khóa DB dùng chung suốt lượt.
- AI chấm thành công mới tạo đơn: origin `Pool search`, status mặc định, lượt chấm có source `Pool search`; ghi một dòng lịch sử loại *Note*. Hồ sơ ứng viên không bị ghi đè. Người đã có đơn mở ở vị trí đó mà vẫn chọn screen thì chỉ thêm điểm AI vào đơn đó.
- Lỗi AI (hết hạn mức…) thì dừng tại người đó.

**View details** — mỗi người có khối *Applications* liệt kê lịch sử từng đơn (vị trí, ngày apply, status, result, điểm AI, vòng phỏng vấn gần nhất).

**Dữ liệu chung:**
- Trạng thái nằm trên **đơn ứng tuyển** (ứng viên × vị trí).
- Không sửa tay các cột do máy sinh: *Year · Batch · ID · Score · AI Evaluation* (Year sửa gián tiếp qua *Applied date*).
- Form thêm/sửa: ô *Position applied for* gõ được để lọc và ẩn vị trí *Closed*; riêng vị trí hiện tại của đơn vẫn có (kèm *(Closed)*) và được chọn sẵn, nên Save không xóa mất vị trí của đơn. Bấm Save khi đang gõ dở thì chữ được chốt theo quy tắc của ô *Position*; chọn *— None —* hoặc xóa hết chữ = bỏ vị trí.
- Thêm/sửa mà **trùng email hoặc SĐT** với người đã có → app cảnh báo, người dùng quyết định có lưu không. SĐT so theo dạng chuẩn hóa (`+84`/`84` đầu số coi như `0`).
- *Last edited by* trong *View details* cho biết ai sửa gần nhất.
- Danh sách trạng thái, pool, nguồn: [db_design.md — Giá trị cố định](../technical/db_design.md#giá-trị-cố-định).

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Ứng viên chưa gắn CV, hoặc file CV đã bị chuyển/đổi tên | Bấm link → app mời chọn lại file và lưu đường dẫn mới |
| Form thêm/sửa: *Applied date* có giá trị nhưng không phải ngày `yyyy-mm-dd` (kèm giờ được) | Báo lỗi, giữ form mở, không lưu. Để trống vẫn lưu được |
| Người phỏng vấn đã lưu không còn trong danh sách nhân viên (khách mời, đã nghỉ) | Vẫn hiện đúng tên, chỉ không liên kết với nhân viên |
| *Screen for another position*: mất file CV, chưa có CV, hoặc file không phải PDF | Bỏ qua người đó, vẫn chạy những người còn lại; cuối lượt báo tên từng người |
| *Screen for another position*: chưa có API key / vị trí không có JD | Báo lỗi, không chạy |

## 7. Liên quan

- Code: [candidate_db.py](../../app_qt/tools/candidate_db.py) · [cv_repository.py](../../app/core/cv_repository.py) (quy tắc Year/Batch: `_sql_period_year` / `_sql_period_batch`) · [cv_screening.py](../../app/core/cv_screening.py) (danh sách vị trí cho ô chọn: `position_choices`) · [pool_dialog.py](../../app_qt/components/pool_dialog.py) (`PositionCombo`) · [widgets.py](../../app_qt/widgets.py) (`MultiFilterSelect`, `FilterSelect(searchable=True)`, `SearchableComboBox`)
- Bảng: `candidates` · `applications` · `candidate_evaluations` · `candidate_activities` · `interviews` · `interview_feedbacks` — [db_design.md](../technical/db_design.md#a--tuyển-dụng)
