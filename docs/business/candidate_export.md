# Candidate export (Export to Excel)

Xuất danh sách ứng viên ra file Excel *Candidates* theo đúng mẫu báo cáo tuyển dụng.

**Vào từ:** *Candidate Manager* → chuột phải → *Export to Excel*

## 1. Nghiệp vụ & mục đích

Báo cáo tuyển dụng vẫn dùng file Excel quen thuộc. App sinh file đó từ dữ liệu, nên không còn phải duy trì file bằng tay.

## 2. Input

- Các ứng viên trong phạm vi chuột phải (dòng đang trỏ hoặc nhóm đang tick).
- Dữ liệu lấy từ **đơn đang hiện trên bảng** của mỗi người (đơn mới nhất khớp bộ lọc — xem [candidate_management.md](candidate_management.md)). Phỏng vấn chỉ lấy của đúng đơn đó, không lẫn vòng phỏng vấn của vị trí khác.

## 3. Output

Sheet *Candidates*, 25 cột `A`→`Y`:

| Cột | Nội dung |
|---|---|
| `A` Batch · `B` ID · `C` NAME | Batch · mã bóc từ tên file CV (không có thì ID ứng viên) · họ tên |
| `D` APPLYING FOR · `E` SOURCE | Vị trí (chưa có thì tên bộ phận) · sàn cung cấp CV |
| `F` EMAIL · `G` PHONE | SĐT dạng text, giữ số 0 đầu |
| `H` Score · `I` AI Evaluation | Điểm và tóm tắt của lượt AI chấm cho đơn đó (chưa có thì lượt mới nhất cùng vị trí) |
| `J` STATUS · `K` Results | Trạng thái · kết cục của đơn |
| `L` `M` PHONE SCREEN | Ngày · ghi chú |
| `N`…`Y` | 3 vòng phỏng vấn × 4 cột: ngày · người phỏng vấn · nhận xét · kết luận |

- Ô chọn (dropdown) cho *APPLYING FOR, SOURCE, STATUS, Results*, người phỏng vấn và kết luận; vẫn gõ được giá trị ngoài danh sách.
- Tô màu trạng thái/kết luận; email trùng tô đỏ.
- Toàn bộ là giá trị thuần: không công thức, không liên kết ngoài.

## 4. Các bước

1. Lọc/tick ứng viên → chuột phải → *Export to Excel*.
2. Chọn nơi lưu.
3. Nếu file đã tồn tại: chọn *Append* · *Overwrite* · *Cancel*.

## 5. Quy tắc nghiệp vụ

- Nhiều người phỏng vấn trong một vòng được gộp vào một ô: tên nối bằng dấu phẩy; nhận xét mỗi người một đoạn `Tên (vai trò · kết luận): nhận xét`.
- Ô *SOURCE* để trống với hồ sơ chưa gán sàn (dấu `AI CV Scan`), để HR chọn lại.
- *Append* ghi tiếp bên dưới, vùng dropdown/tô màu tự nới theo. *Overwrite* thay toàn bộ file bằng các hồ sơ vừa chọn.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| File đích đang mở trong Excel | Báo lỗi, đóng file rồi xuất lại |
| Đóng hộp *Append/Overwrite* bằng ✕ hoặc Esc | Coi như *Cancel*, không đụng tới file |

## 7. Liên quan

- Code: [candidate_export.py](../../app/core/candidate_export.py) · [candidate_db.py](../../app_qt/tools/candidate_db.py)
- Thêm sàn mới: `cv_schema.CANDIDATE_SOURCE_CHOICES`
