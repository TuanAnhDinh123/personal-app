# Instructions for AI coding assistants

Xem `README.md` để biết lệnh chạy/build và cài đặt.

## Tài liệu — ĐỌC TRƯỚC KHI LÀM

- **Trước khi sửa, thêm hay trả lời câu hỏi về một tính năng**: mở
  `docs/business/overview.md` (bảng tính năng → file) rồi đọc file nghiệp vụ của
  tính năng đó. Đụng tới DB thì đọc thêm `docs/technical/db_design.md`; đụng tới
  cấu trúc app thì đọc `docs/technical/architecture.md`.
- `docs/technical/`: kiến trúc, thư viện (`tech_stack.md`), `db_design.md`,
  DB dùng chung (`shared_database.md`), lưu ý dễ sai (`implementation_notes.md`).
- `docs/business/`: mỗi tính năng một file, cùng khung mục mô tả ở `overview.md`.
- Tài liệu và code lệch nhau thì **code là đúng**: làm theo code, rồi báo lại chỗ lệch.

## Cập nhật tài liệu sau khi sửa code

- Thêm/sửa tính năng → cập nhật file nghiệp vụ của nó (tính năng mới: tạo file
  theo khung trong `overview.md` và thêm vào bảng tính năng).
- Đổi schema → cập nhật `docs/technical/db_design.md` + thêm lượt mới cuối `cv_schema.MIGRATIONS`.
- Viết ngắn gọn, mỗi ý nói một lần, chỉ mô tả trạng thái hiện tại.

## Ngôn ngữ

- **UI luôn dùng tiếng Anh**: label, tên nút, tiêu đề/nội dung dialog, hint text,
  prompt gửi lên AI và mọi kết quả AI hiển thị cho người dùng (vd nhận xét CV)
  đều viết bằng tiếng Anh.
- **Comment & docstring trong code vẫn viết tiếng Việt như bình thường** — quy
  ước này chỉ áp dụng cho text mà người dùng NHÌN THẤY trên giao diện.
