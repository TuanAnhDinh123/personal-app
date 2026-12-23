# AI CV Scan

Dùng AI đọc cả thư mục CV, chấm điểm phù hợp với JD của vị trí và đưa ứng viên vào danh sách *Candidates*.

**Vào từ:** *Recruitment → AI CV Scan* · **Cần:** API key Gemini, vị trí đã gắn file JD

## 1. Nghiệp vụ & mục đích

Mỗi đợt tuyển nhận hàng chục CV, đọc và tóm tắt từng cái mất nhiều giờ. Tool để AI đọc CV, trích thông tin liên hệ, chấm điểm theo JD và lưu thành dữ liệu tìm kiếm được về sau. Kèm công cụ **chuẩn hóa tên file CV** để mỗi CV có một mã theo dõi xuyên suốt.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *CV folder* | Thư mục chứa CV dạng **PDF** |
| *Position* | Vị trí tuyển dụng; JD lấy từ file đã gắn cho vị trí ở [Master Data → Positions](master_data.md). Gõ được để lọc (khớp chữ ở bất kỳ đâu, không cần dấu); chỉ liệt kê vị trí chưa *Closed*; nhãn kèm phòng ban và cảnh báo *no JD file* |
| *Extra instructions for the AI* | Yêu cầu thêm, vd "ưu tiên nói tiếng Anh, tối thiểu 2 năm kinh nghiệm" |

**Chuẩn hóa tên file** (nút *Normalize file names*): thư mục · *prefix* · *start code* · danh sách từ nhiễu cần bỏ khỏi tên (`cv`, `resume`, `hồ sơ`…).

## 3. Output

- Mỗi CV quét xong: một hồ sơ trong *Candidates* gồm họ tên, ngày sinh, email, SĐT, **điểm phù hợp 0–100** kèm nhận xét, **điểm mạnh / điểm yếu**, toàn văn CV và đường dẫn file; cùng một đơn ứng tuyển cho vị trí đã chọn.
- File CV đã lưu (hoặc đã xuất Excel) được chuyển sang thư mục `<tên thư mục>_scanned` nằm cạnh thư mục gốc. File bị *Skip* ở lại thư mục gốc.
- Chuẩn hóa tên: file đổi thành `<prefix><mã>_<Tên ứng viên>.<đuôi>`, mã tăng dần và giữ số chữ số (`01`, `02`…).

## 4. Các bước

1. (Tuỳ chọn) *Normalize file names* → xem bảng trước/sau, sửa tay tên nếu cần → đổi tên.
2. Chọn thư mục và vị trí, bấm *Scan CVs with AI*.
3. App kiểm tra từng CV với pool (chưa gọi AI). Có người đã có trong pool → bảng *Already in the pool*: chọn cách xử lý từng người (mục 5), bấm *Continue*.
4. Theo dõi tiến trình quét.
5. Nếu AI đọc ra thêm người đã có trong pool → cuối lượt hiện lại bảng *Already in the pool* cho các CV đó.

## 5. Quy tắc nghiệp vụ

**Kiểm tra trùng trước khi gọi AI** — chạy nền, hủy được, không giữ khóa DB dùng chung. Mỗi PDF: băm nội dung, đọc text tại máy, tìm email/SĐT, so với pool. SĐT so theo dạng chuẩn hóa: chỉ giữ chữ số, `+84`/`84` đầu số coi như `0` (SĐT đang lưu không bị sửa).

| Trường hợp | Xử lý |
|---|---|
| Không trùng ai | Quét như bình thường |
| Cùng file đã quét, người đó **đã được chấm cho vị trí này** | Bỏ qua, không gọi AI, chuyển sang `_scanned` |
| Cùng file nhưng **chưa chấm cho vị trí này**, hoặc file khác nhưng trùng email/SĐT | Đưa vào bảng *Already in the pool* |

**Bảng *Already in the pool*** — mỗi CV một thẻ: tên file, người trùng (ID, tên), lý do trùng (*Same file* / *Email* / *Phone*), pool status, số lần apply, và lịch sử từng đơn (mới nhất trước: vị trí, ngày apply, status, result, điểm AI gần nhất cho đơn đó, vòng phỏng vấn gần nhất + kết luận). Trùng nhiều người thì chọn đúng người trong ô *pick the right one*.

| Lựa chọn | Kết quả |
|---|---|
| *Screen & add to <vị trí>* (mặc định) | Gọi AI chấm theo JD, thêm vào người đã có (xem dưới) |
| *Skip* | Không gọi AI, không ghi DB, file ở lại thư mục gốc |
| *Create separate candidate* | Tạo ứng viên riêng. Chỉ có khi file **khác nội dung** |
| *Export to Excel only* | Chỉ có ở bảng cuối lượt (trùng phát hiện sau AI): xuất kết quả AI ra Excel, không lưu DB |
| *Cancel* | Dừng cả lượt, chưa gọi AI, không đổi gì |

- Pool status *Do Not Contact* hoặc *Hired*: dải cảnh báo đỏ, mặc định *Skip*.
- Người đã có đơn mở ở vị trí đang quét: dải vàng báo trước đơn sẽ ra sao — chỉ thêm điểm AI vào đơn đó, hoặc (file CV mới, đơn mở thuộc năm khác) tạo đơn mới cho năm nay.
- *Set every row to* + *Apply to all* đặt cùng một lựa chọn cho mọi thẻ (thẻ nào không cho phép lựa chọn đó thì giữ nguyên).

**Lưu khi *Screen & add***
- Cùng file: dùng lại bản CV đã lưu — không thêm bản CV, không ghi đè hồ sơ; chỉ thêm đơn cho vị trí và một lượt chấm.
- File khác: thêm **bản CV mới**, hồ sơ cập nhật theo bản mới (ô AI đọc trống thì giữ giá trị cũ); bản CV cũ giữ nguyên.
- Đơn ở vị trí khác, trạng thái, phỏng vấn và điểm cũ giữ nguyên.
- Cùng vị trí: đơn cũ **còn mở** → dùng lại đơn đó, chỉ thêm lượt chấm; riêng **file CV mới** mà đơn mở có *Year* ([candidate_management.md](candidate_management.md)) khác năm hiện tại → tạo đơn mới, đơn cũ giữ nguyên. Đơn cũ **đã đóng** → tạo đơn mới (tính là apply thêm một lần). Đơn đã đóng khi có `closed_at`, hoặc status không còn bước kế tiếp (*Not Proceed*, *Ready To Hire*…), hoặc result là *Fail* / *Withdraw* / *Not proceed*.

**Trùng chỉ phát hiện được sau khi AI đọc** (CV ảnh scan, hoặc email/SĐT AI đọc khác bước kiểm tra): không tự ghi vào ai. Cuối lượt hỏi bằng cùng bảng, dùng lại kết quả AI đã có (không gọi AI lại). File chỉ chuyển sang `_scanned` sau khi đã lưu hoặc xuất Excel; *Skip*/*Cancel* thì file ở lại thư mục gốc, quét lại sẽ được hỏi lại.

**Chung**
- CV không trùng ai được lưu thẳng vào DB, không qua bước duyệt.
- Hai file giống hệt nhau trong cùng thư mục: file sau bị bỏ qua.
- Mỗi lượt chấm được **lưu thêm, không ghi đè**, kèm ngày, model và bản JD đã dùng.
- *Batch* = số đứng sau chữ "batch" trong tên thư mục CV (`Batch 2`, `2027 Batch 2` → 2); không có chữ đó thì lấy cụm số đầu tiên. Batch đã lưu không bị sửa. Năm của batch lấy theo *Year* của đơn.
- *Source* của hồ sơ được đánh dấu `AI CV Scan`; sàn cung cấp CV điền sau bằng *Update source* ([candidate_management.md](candidate_management.md)).
- Quét lần lượt từng CV; CV nào xong là lưu và chuyển thư mục ngay, nên dừng giữa chừng không mất tiến độ.
- Chấm lại người đã có trong pool mà không cần file trong thư mục: *Screen for another position* ở [candidate_management.md](candidate_management.md).

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Hết hạn mức API (429) / lỗi AI | Dừng tại CV đó; bấm quét lại sẽ tiếp tục phần còn lại. Tự thử lại tối đa 4 lần trước khi dừng |
| Vị trí chưa gắn JD, file JD mất, JD là ảnh scan | Báo lỗi, không quét |
| Chưa chọn vị trí, hoặc vị trí dùng lần trước nay đã *Closed* | Ô *Position* để trống (không tự chọn vị trí đầu danh sách); bấm quét → báo chọn vị trí, kèm tên vị trí đã đóng nếu có |
| Máy khác đang ghi DB dùng chung | Báo khi bắt đầu quét (sau bảng *Already in the pool*), trước khi gọi AI. Trong lúc bảng đang mở, máy khác vẫn ghi được |
| Không còn PDF nào trong thư mục | Báo "No CVs left to scan" |
| Mọi CV đều bị *Skip* | Báo "Nothing to scan", không đổi gì |

## 7. Liên quan

- Code: [ai_scan_cv.py](../../app_qt/tools/ai_scan_cv.py) · [cv_screening.py](../../app/core/cv_screening.py) (đọc JD, kiểm tra trùng, lưu — dùng chung với Candidate Manager) · [pool_dialog.py](../../app_qt/components/pool_dialog.py) (bảng *Already in the pool*) · [ai_cv_scan.py](../../app/core/ai_cv_scan.py) · [cv_rename.py](../../app_qt/components/cv_rename.py) · [cv_scan.py](../../app/core/cv_scan.py)
- Bảng: `candidates` · `candidate_cvs` · `applications` · `candidate_evaluations` — [db_design.md](../technical/db_design.md#a--tuyển-dụng)
