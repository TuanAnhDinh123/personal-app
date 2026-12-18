# AI CV Scan

Dùng AI đọc cả thư mục CV, chấm điểm phù hợp với JD của vị trí và đưa ứng viên vào danh sách *Candidates*.

**Vào từ:** *Recruitment → AI CV Scan* · **Cần:** API key Gemini, vị trí đã gắn file JD

## 1. Nghiệp vụ & mục đích

Mỗi đợt tuyển nhận hàng chục CV, đọc và tóm tắt từng cái mất nhiều giờ. Tool để AI đọc CV, trích thông tin liên hệ, chấm điểm theo JD và lưu thành dữ liệu tìm kiếm được về sau. Kèm công cụ **chuẩn hóa tên file CV** để mỗi CV có một mã theo dõi xuyên suốt.

## 2. Input

| Ô | Ý nghĩa |
|---|---|
| *CV folder* | Thư mục chứa CV dạng **PDF** |
| *Position* | Vị trí tuyển dụng; JD lấy từ file đã gắn cho vị trí ở [Master Data → Positions](master_data.md) |
| *Extra instructions for the AI* | Yêu cầu thêm, vd "ưu tiên nói tiếng Anh, tối thiểu 2 năm kinh nghiệm" |

**Chuẩn hóa tên file** (nút *Normalize file names*): thư mục · *prefix* · *start code* · danh sách từ nhiễu cần bỏ khỏi tên (`cv`, `resume`, `hồ sơ`…).

## 3. Output

- Mỗi CV quét xong: một hồ sơ trong *Candidates* gồm họ tên, ngày sinh, email, SĐT, **điểm phù hợp 0–100** kèm nhận xét, **điểm mạnh / điểm yếu**, toàn văn CV và đường dẫn file.
- File CV được chuyển sang thư mục `<tên thư mục>_scanned` nằm cạnh thư mục gốc.
- Chuẩn hóa tên: file đổi thành `<prefix><mã>_<Tên ứng viên>.<đuôi>`, mã tăng dần và giữ số chữ số (`01`, `02`…).

## 4. Các bước

1. (Tuỳ chọn) *Normalize file names* → xem bảng trước/sau, sửa tay tên nếu cần → đổi tên.
2. Chọn thư mục và vị trí, bấm *Scan CVs with AI*.
3. Theo dõi tiến trình. Kết thúc, nếu có CV trùng người đã có thì chọn cách xử lý (xem mục 5).

## 5. Quy tắc nghiệp vụ

- **CV không trùng được lưu thẳng vào DB**, không qua bước duyệt.
- Trùng = cùng email hoặc SĐT với ứng viên đã có. CV trùng **chưa được lưu**; cuối lượt người dùng chọn:
  - *gắn vào ứng viên cũ* — thêm một bản CV mới, CV và đánh giá cũ giữ nguyên;
  - *tạo hồ sơ riêng*;
  - *xuất ra Excel* — không lưu vào DB.
- Cùng một file CV (so theo nội dung, kể cả đã đổi tên) đã quét rồi thì bỏ qua, không tốn lượt gọi AI.
- Mỗi lượt chấm được **lưu thêm, không ghi đè**, kèm ngày, model và bản JD đã dùng.
- *Batch* = số trong tên thư mục CV (`batch 2` → 2).
- *Source* của hồ sơ được đánh dấu `AI CV Scan`; sàn cung cấp CV điền sau bằng *Update source* ([candidate_management.md](candidate_management.md)).
- Quét lần lượt từng CV; CV nào xong là lưu và chuyển thư mục ngay, nên dừng giữa chừng không mất tiến độ.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Hết hạn mức API (429) / lỗi AI | Dừng tại CV đó; bấm quét lại sẽ tiếp tục phần còn lại. Tự thử lại tối đa 4 lần trước khi dừng |
| Vị trí chưa gắn JD, file JD mất, JD là ảnh scan | Báo lỗi, không quét |
| Máy khác đang ghi DB dùng chung | Báo ngay trước khi gọi AI |
| Không còn PDF nào trong thư mục | Báo "No CVs left to scan" |

## 7. Liên quan

- Code: [ai_scan_cv.py](../../app_qt/tools/ai_scan_cv.py) · [ai_cv_scan.py](../../app/core/ai_cv_scan.py) · [cv_rename.py](../../app_qt/components/cv_rename.py) · [cv_scan.py](../../app/core/cv_scan.py)
- Bảng: `candidates` · `candidate_cvs` · `candidate_evaluations` — [db_design.md](../technical/db_design.md#a--tuyển-dụng)
