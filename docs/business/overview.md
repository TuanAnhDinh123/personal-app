# Tổng quan nghiệp vụ

**Personal Toolbox** là app desktop (Windows) gom các việc HR làm lặp lại hằng tuần vào một chỗ: tuyển dụng, dữ liệu nhân sự, đào tạo và các việc văn phòng nhỏ. Người dùng là nhân viên HR, giao diện tiếng Anh.

## Tính năng

| Nhóm | Tính năng | Tóm tắt |
|---|---|---|
| **Recruitment** | [AI CV Scan](cv_scan.md) | AI đọc thư mục CV, chấm điểm theo JD, đưa vào danh sách ứng viên |
| | [Candidate Manager](candidate_management.md) | Tìm, lọc, cập nhật trạng thái, nhập nhận xét phỏng vấn, chấm người trong pool cho vị trí khác |
| | [Send email](candidate_email.md) | Thư mời phỏng vấn / thư cảm ơn qua Outlook |
| | [Export to Excel](candidate_export.md) | Xuất file báo cáo *Candidates* |
| **Employee** | [Employees](employee_data.md) | Danh sách nhân viên theo file *Personnel Data*, *Bulk Import*, *Copy row* |
| | [Sync with Excel](employee_excel_sync.md) | Đối chiếu với file HC, duyệt từng thay đổi |
| | [Import application form](application_form.md) | AI đọc đơn dự tuyển của nhân viên mới |
| | [Contracts](contract_management.md) | Hợp đồng đã quá hạn hoặc sắp hết hạn |
| | [Resignation](resignation_decision.md) | Danh sách người đã nghỉ, xuất quyết định thôi việc `.docx` |
| | Probation · Performance | Trang chờ, chưa có chức năng |
| **Human Resources** | [Training courses](training_course.md) | Ghi danh, roster, AI đọc chữ ký điểm danh |
| **Office** | [Gate-Open Mail](gate_open_mail.md) | Mail nhờ Security mở cổng cho ứng viên hôm nay |
| | [Interview Follow-up](interview_follow_up.md) | Nhắc gửi kết quả phỏng vấn |
| | [Birthday emails](birthday_email.md) | Gửi thiệp sinh nhật đúng ngày |
| | [Mail Merge](mail_merge.md) | Gửi mail hàng loạt từ Excel + mẫu Word, mỗi người một file PDF; xem trước, gửi thử, nhớ ai đã được gửi |
| **Files & Documents** | [Split Payroll](split_payroll.md) | Tách file lương theo nhà cung cấp |
| | [Quarterly Bonus](quarterly_bonus.md) | Tổng hợp lỗi chấm công theo quý |
| | [PDF → Text](pdf_to_text.md) | Lấy văn bản từ PDF, kể cả bản scan |
| | [AI Image Editor](image_editor.md) | Sửa ảnh bằng câu lệnh |
| **Master Data** | [Master Data](master_data.md) | Danh mục dùng chung |

## Luồng tuyển dụng

```
Thư mục CV → Normalize file names → AI CV Scan → Candidate Manager (lọc, Update status)
           → Send email (mời phỏng vấn) → Update feedback → Export to Excel
```

## Nguyên tắc chung

Áp dụng cho mọi tính năng; các file tính năng không nhắc lại.

- **AI chỉ đọc, không quyết định.** AI dùng Google Gemini với API key đặt ở ⚙️ *Settings*, chỉ gửi đúng file đang xử lý. Không có mạng hoặc key thì phần AI không chạy; phần còn lại vẫn dùng được.
- **Không gửi mail thay người dùng.** Mọi mail đều dừng ở một cửa sổ để người dùng xem rồi tự bấm *Send*.
- **Không ghi đè âm thầm.** Trùng người, trùng file, dữ liệu lệch: app hỏi, và luôn có *Cancel*.
- **Chuột phải trên bảng:** dòng chưa tick → chỉ dòng đó; dòng đang tick → cả nhóm tick.
- **Ngày** hiển thị `dd/MM/yyyy`, để trống được.
- **Việc dài** chạy nền, có thanh tiến trình, hủy được.
- **Dùng chung dữ liệu nhiều máy:** xem [shared_database.md](../technical/shared_database.md).

## Khung một file tính năng

Mọi file trong thư mục này theo đúng khung dưới. Mục không có nội dung thì ghi "Không có", không bỏ mục.

```markdown
# <Tên tính năng — đúng tên trên giao diện>

<Một câu: tính năng làm gì.>

**Vào từ:** <menu → mục> · **Cần:** <điều kiện: Outlook, Excel, API key…>

## 1. Nghiệp vụ & mục đích   — công việc thực tế là gì, app giúp được gì
## 2. Input                  — cần gì, lấy từ đâu (bảng)
## 3. Output                 — ra cái gì, lưu ở đâu
## 4. Các bước               — người dùng bấm gì (đánh số)
## 5. Quy tắc nghiệp vụ      — app tính, quyết định thế nào
## 6. Ngoại lệ               — thiếu / trùng / lỗi thì sao (bảng Tình huống · Xử lý)
## 7. Liên quan              — file code, bảng DB, tính năng khác
```

**Cách viết:** ngắn gọn, mỗi ý nói một lần, chỗ khác thì đặt link. Viết tiếng Việt; tên nút và màn hình giữ tiếng Anh, in nghiêng. Chỉ mô tả trạng thái hiện tại, không kể lịch sử thay đổi. Chi tiết kỹ thuật đặt trong [../technical/](../technical/).
