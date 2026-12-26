# Lưu ý kỹ thuật

## Tóm tắt

Những chỗ dễ làm sai khi sửa code, kèm lý do. Đọc mục liên quan trước khi đụng vào module tương ứng.

## Điền trường merge của file Word

[docx_merge.py](../../app/core/docx_merge.py) — dùng cho [quyết định thôi việc](../business/resignation_decision.md).

- Trường trong file mẫu là **FIELD của Word**, không phải chữ `<<tên>>`. Trong XML mỗi trường là chuỗi run `begin → instrText → separate → kết quả → end`; tìm-thay theo chuỗi ký tự không chạm được. Mỗi trường được thay bằng **một run** mượn định dạng của run kết quả cũ, nên file ra là văn bản tĩnh (`Fields.Count = 0`).
- **Gỡ liên kết nguồn dữ liệu** (`w:mailMerge` trong `settings.xml` + quan hệ `mailMergeSource`); để lại thì mỗi lần mở Word hỏi chạy câu lệnh SQL và đòi file Excel cũ.
- **Giữ nguyên tiền tố namespace.** Thuộc tính như `mc:Ignorable="w14 wp14"` hay `<mc:Choice Requires="wps">` có *giá trị* là tiền tố. `ElementTree` bỏ khai báo "không ai dùng" và đổi tiền tố lạ thành `ns5` → Word báo hỏng file. Phải quét khai báo trên **cả phần XML**, không chỉ thẻ gốc (DrawingML khai `a`, `a14` ngay ở phần tử hình vẽ).
- Định dạng ngày lấy từ khóa `\@ "dd/MM/yyyy"` trong chính file mẫu, nên app truyền `datetime.date`.
- Trường có trong mẫu mà app không biết điền được liệt kê ở hộp tổng kết.

## Bố cục file Personnel Data

[employee_excel.py](../../app/core/employee_excel.py) — `COLUMNS` xếp **đúng thứ tự cột A → CC** của file và là nơi **duy nhất** khai bố cục. Từ đó sinh ra `header_map()` (nhận diện tiêu đề), `ignored_headers()`, `copy_layout()` (*Copy row*) và `table_columns()` (cột trên bảng); form nhập nhân viên lấy thứ tự và nhóm từ `_EMP_COLUMN_GROUPS` của bảng. Thêm một cột vào file = thêm một dòng đúng vị trí.

- *Copy row* là chỗ duy nhất bám **vị trí** cột; mọi lần đọc file đều so tiêu đề với `COLUMNS` (`layout_mismatches`) và cảnh báo kèm chữ cái cột.
- Công thức của *Copy row* viết `{Tiêu đề cột}`, `copy_layout()` đổi thành `INDEX($L:$L,ROW())` với chữ cái suy từ `COLUMNS`. Không dùng `[@Cột]`: sheet của HR là vùng ô thường, không phải Excel Table.
- `header_block()` cắt bảng chính (khối tiêu đề liền nhau đầu tiên). Bên phải còn cột phụ **trùng tên** cột chính (CI–CK giữ CCCD cũ), đọc cả thì giá trị cũ ghi đè giá trị mới.
- `_pick_sheet()` xét hết sheet đang hiện rồi mới tới sheet ẩn: file có bản *backup* ẩn đứng trước sheet đang dùng.
- Cột trùng tên (*Issued date*) trong bảng chính: lần xuất hiện thứ n lấy field thứ n.
- Cột cũ đã bỏ (vd *Country (address)*) vẫn khai với `in_layout=False` để file cũ còn nhập được.
- Cột chỉ app có (ID, CC group, Status…) khai ở `APP_COLUMNS`, chèn bằng mốc `after`.
- Cột tự tính (*Age, Length of service*…) tính bằng `cv_repository.EMPLOYEE_COMPUTED_SQL`, đúng công thức của file.

## Đọc PDF scan bằng Gemini

- PDF luôn được **chuyển từng trang thành PNG** trước khi gửi (150 dpi cho chữ ký, đơn dự tuyển). Gửi thẳng `application/pdf` thì một số model gán chữ ký **lệch lên dòng trên**; cùng model, gửi ảnh thì đọc đúng.
- Không dùng Tesseract — xem [tech_stack.md](tech_stack.md#lựa-chọn-có-chủ-ý).
- Gọi API tự thử lại khi gặp 429/5xx, chờ tăng dần (4 lần; riêng PDF → Text 3 lần).

## Excel COM

[payroll_split.py](../../app/core/payroll_split.py) · [quarter_bonus.py](../../app/core/quarter_bonus.py)

- `DispatchEx` để có tiến trình Excel riêng; luôn `Quit()` trong `finally`.
- Tính lại công thức ở chế độ *Manual* trong lúc sửa, bật lại *Automatic* một lần trước khi lưu.
- Xóa nhiều cụm dòng bằng **một** lệnh `Union(...).EntireRow.Delete()`; xóa từng cụm chậm hơn hàng nghìn lần.
- Dòng cuối lấy từ `UsedRange`, không dùng `End(xlUp)` (bỏ qua dòng ẩn).
- `SaveAs` thẳng lên Google Drive / OneDrive / ổ mạng hay lỗi 1004 → lưu vào thư mục tạm ở `%LOCALAPPDATA%` rồi chép sang.

## Xuất Excel bằng mẫu `{{placeholder}}`

[excel_template.py](../../app/core/excel_template.py) — người dùng tự thiết kế file mẫu. Token thuộc `row_fields` đánh dấu **dòng mẫu**; N phần tử → chèn N−1 dòng, sao chép style và merge của dòng mẫu. Giữ được macro nếu mẫu là `.xlsm`.

## Sheet *Candidates*

[candidate_export.py](../../app/core/candidate_export.py) dựng sheet hoàn toàn bằng code, không đọc file mẫu (file mẫu cũ mang ~90 liên kết ngoài, mở mất ~9 s). Danh sách dropdown nằm ở sheet ẩn `_Lists`.

## Subquery tương quan trong SQLite

Trong subquery, cột của truy vấn ngoài dùng được ở `WHERE` nhưng **không** dùng được ở `ORDER BY` (lỗi `no such column`). Muốn "ưu tiên dòng của đơn này, không có thì dòng mới nhất cùng vị trí" thì viết `COALESCE((subquery theo đơn), (subquery theo vị trí))`, như phần điểm AI trong `cv_repository._candidate_select`.

## Ô chọn gõ được (`SearchableComboBox`)

[widgets.py](../../app_qt/widgets.py) — dùng cho ô *Position* (`FilterSelect(searchable=True)`, form `"searchable": True`, `PositionCombo`), các ô có danh mục của form nhân viên và ô người phỏng vấn.

- Combo gõ được có `currentText()` = **chữ đang gõ**, và `setCurrentText()` chỉ đổi chữ, không đổi mục. Đọc giá trị theo `itemText(currentIndex())`, chọn sẵn bằng `setCurrentIndex`.
- "Lựa chọn trước đó" (mốc quay về khi gõ không khớp) cập nhật qua `currentIndexChanged`. Đổi danh sách/lựa chọn mà chặn signal thì phải gọi `remember_current()`.
- Thêm mục vào combo đang rỗng thì Qt tự chọn mục đầu → muốn "chưa chọn" phải `setCurrentIndex(-1)` sau đó.
- Popup gợi ý khi gõ là của `QCompleter`, không qua `showPopup` → `on_open` được gọi thêm ở phím gõ đầu tiên của mỗi lượt gõ, rồi trả lại chữ đang gõ.
- Đọc giá trị khi người dùng có thể đang gõ dở (bấm Save, bấm Scan) → gọi `settle()` trước.

## Script test và DB dùng chung

Ngoài việc trỏ `cv_repository._db_path` sang bản sao, phải gỡ hook của `shared_db`: module này gắn hook vào `cv_repository` **ngay khi được import** (nhiều tool import nó) và đọc `_db_path()` lúc chạy, nên lượt ghi đầu tiên của script sẽ đẩy bản sao lên thư mục dùng chung. Import xong mới gỡ: `repo.set_connect_hook(None); repo.set_write_hooks(None, None)`.

## Hộp lưu file của Windows

Hộp thoại lưu file chỉ hỏi được có/không khi trùng tên. Nơi cần ba lựa chọn (*Append / Overwrite / Cancel*) truyền `DontConfirmOverwrite` rồi tự hỏi bằng `dialogs.choose()`.
