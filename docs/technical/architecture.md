# Kiến trúc

## Tóm tắt

App desktop PySide6, chạy trên máy người dùng. Tách hai tầng: **giao diện** (`app_qt/`) và **logic nghiệp vụ thuần Python** (`app/core/`, không import Qt). Mỗi tool là một file, tự được phát hiện. Dữ liệu nằm trong một file SQLite ở máy local, có thể đồng bộ qua thư mục mạng ([shared_database.md](shared_database.md)).

## Cấu trúc thư mục

```
main.py                 điểm khởi động
app_qt/                 GIAO DIỆN
├── main_window.py      cửa sổ chính (frameless): sidebar + nội dung
├── base_tool.py        lớp cha của mọi tool
├── registry.py         tự phát hiện tool trong app_qt/tools/
├── tools/              MỖI FILE = 1 TOOL
├── components/         table · form_dialog · crud_panel · modal · progress_dialog · task · flow_layout · column_picker · cv_rename ·
│                       employee_list · coming_soon · resignation_export
├── widgets.py          widget dựng sẵn (API .get()/.set()), DateEdit, icon SVG
├── dialogs.py          hộp thoại info/error/confirm/choose
├── settings_page.py    màn hình Settings
├── profile.py          hồ sơ người dùng (tên + ảnh) ở đáy sidebar
├── sync_status.py      ô trạng thái đồng bộ DB ở sidebar
├── theme.py · theme.qss   bảng màu + "CSS" của app
└── assets/             icon SVG
app/core/               LOGIC (không phụ thuộc UI)
├── config.py · settings.py          cấu hình riêng từng tool · cấu hình chung
├── cv_schema.py · cv_repository.py  schema SQLite · tầng truy cập dữ liệu
├── shared_db.py                     đồng bộ DB qua thư mục mạng
├── employee_excel.py                bố cục file Personnel Data (khai một chỗ duy nhất)
├── outlook.py                       Outlook COM
├── debuglog.py                      ghi log lỗi
└── <một module cho mỗi nghiệp vụ>   ai_cv_scan · payroll_split · quarter_bonus · …
```

## File dữ liệu trên máy

Tất cả ở `%APPDATA%\PersonalToolbox\`:

| File | Nội dung |
|---|---|
| `candidates.sqlite` | Toàn bộ dữ liệu nghiệp vụ |
| `config.json` | Cấu hình: section `general` = Settings chung, mỗi tool một section riêng |
| `mail_merge_sent.json` | Lịch sử gửi của *Mail Merge*: mã băm + thời điểm gửi |
| `debug.log` | Traceback lỗi (đầy 1 MB thì đổi tên `.1`) |

## Tool

Mỗi tool là một class kế thừa `BaseTool` trong `app_qt/tools/`. `registry.py` quét gói này, nên **thêm một file là có thêm một tool** — không phải sửa chỗ nào khác.

| Thuộc tính | Ý nghĩa |
|---|---|
| `name` · `description` · `icon` | Tên, mô tả, icon trên thẻ và sidebar |
| `category` · `order` | Nhóm trên sidebar và thứ tự trong nhóm |
| `action_label` · `action_icon` · `action_style` | Nút chính, gọi `run()` |
| `show_on_home` | `False` = không có thẻ ở Trang chủ (vd các trang Master Data) |
| `show_in_sidebar` | `False` = chỉ mở từ thẻ ở Trang chủ (vd AI Image Editor) |
| `fills_height` | Trang chiếm hết chiều cao cửa sổ |
| `auto_startup` | Gọi `startup(window)` mỗi lần mở app, sau khi cửa sổ hiện |

| Phương thức | Ghi đè khi |
|---|---|
| `build_body(parent)` | Dựng form của tool dạng chuẩn (thẻ + nút chính) |
| `build(parent)` | Tự dựng cả trang (bảng full-height…) |
| `run()` | Xử lý nút chính |
| `extra_actions(parent)` | Thêm nút cạnh nút chính |
| `startup(window)` | Việc tự chạy khi mở app |
| `reload_data()` | Tải lại dữ liệu sau khi DB vừa được kéo về |

Mẫu tối thiểu:

```python
from app_qt import widgets
from app_qt.base_tool import BaseTool


class MyTool(BaseTool):
    name = "My tool"
    description = "One line."
    category = "Office"
    order = 10
    action_label = "Run"

    def build_body(self, parent):
        self.file = widgets.file_row(parent, "Choose file", mode="file")

    def run(self):
        self.info("Done", self.file.get())
```

Tool tự chạy khi mở app (vd *Gate-Open Mail*, *Birthday emails*) lưu dấu "đã chạy hôm nay" bằng `config.py` để không chạy lặp.

## Quy ước

- **UI tiếng Anh, comment/docstring tiếng Việt** (xem `CLAUDE.md`).
- `app/core` không import Qt; tool chỉ là lớp vỏ gọi vào `app/core`.
- Mọi truy cập DB đi qua `cv_repository`; giao diện không viết SQL.
- Việc lâu (gọi AI, Excel COM, đọc file lớn) chạy nền qua `ProgressDialog` / `Task` (QThread).
- Bảng dùng `components/table.DataTable`; menu chuột phải khai bằng `menu_actions`, phạm vi dòng do `DataTable._target_rows` quyết định.
- Danh mục CRUD dùng `components/crud_panel.CrudTablePanel`; cột và ô nhập khai ở `_master_specs()` trong `tools/candidate_db.py`.
- Đổi giao diện toàn app: sửa `theme.py` (màu) hoặc `theme.qss`.

## Liên quan

[tech_stack.md](tech_stack.md) · [db_design.md](db_design.md) · [shared_database.md](shared_database.md) · [implementation_notes.md](implementation_notes.md)
