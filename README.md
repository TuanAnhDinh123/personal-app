# Personal Toolbox

App desktop (Windows, PySide6) gom các việc HR làm hằng tuần vào một chỗ: tuyển dụng, dữ liệu nhân sự, đào tạo và việc văn phòng.
Tài liệu chi tiết: [docs/business/](docs/business/overview.md) (nghiệp vụ) · [docs/technical/](docs/technical/architecture.md) (kỹ thuật).

## Chạy app

| Cách | Dùng khi |
|---|---|
| `Personal_Tool.bat` | Dùng hằng ngày. Lần đầu tự tạo `.venv` và cài thư viện |
| `Debug_Personal_Tool.bat` | App lỗi: mở kèm cửa sổ console để đọc traceback |
| `python main.py` | Chạy tay sau `pip install -r requirements.txt` |
| `.venv/bin/python main.py` | Chạy trên macOS (file `.bat` chỉ chạy được trên Windows), từ thư mục gốc repo |

Cần Python 3 (lúc cài nhớ tick *Add python.exe to PATH*). Tính năng Outlook/Excel cần Office desktop.

## Git

```bash
git status                      # xem file đã đổi
git add .
git commit -m "mô tả"
git push origin main            # đẩy code lên

git pull origin main            # lấy code về
git log --oneline -10           # 10 commit gần nhất
```

File dữ liệu thật của HR (`.xlsx` `.xlsm` `.docx` ở gốc repo) đã bị chặn trong `.gitignore` — **đừng bao giờ commit**.

## Cài đặt lần đầu

Mở ⚙️ **Settings** (đáy sidebar), điền rồi bấm *Save settings*.

| Nhóm | Ô | Cần cho |
|---|---|---|
| *AI (Gemini)* | **Gemini API key** — lấy tại <https://aistudio.google.com/apikey> | Mọi tính năng AI |
| | **AI Model** | Quét CV, đọc đơn, đọc chữ ký, OCR PDF |
| *AI image editing* | *Image model* · *Result resolution* | AI Image Editor |
| *Course roster export* | File Excel mẫu roster | Training courses |
| *Employee data* | File *Personnel Data* (file HC) | Sync with Excel |
| *Resignation decision* | File Word mẫu · thư mục xuất · số quyết định kế tiếp | Quyết định thôi việc |
| *Birthday email* | Thư mục thiệp · tài khoản gửi · tiêu đề · số ngày gửi bù | Birthday emails |
| *Shared database* | Thư mục mạng · *Read-only on this computer* | Dùng chung DB nhiều máy — để trống nếu dùng một máy |

### Chọn model

**AI Model** (bấm ô để tải danh sách model của key):
- Mặc định `gemini-3.6-flash`.
- Free tier giới hạn **theo từng model** (vd 5 request/phút, 20/ngày). Chạm trần thì đổi sang model khác (`gemini-3.5-flash`, `gemini-2.5-flash`) để dùng hạn mức riêng của model đó, hoặc bật billing.

**Image model** (key phải bật billing, tính tiền theo ảnh):

| Model | Khi nào |
|---|---|
| `gemini-nano-banana-2.1` | Mặc định — chất lượng tốt, giá vừa |
| `gemini-3.1-flash-lite-image` | Rẻ, nhanh nhất; luôn ra 1K |
| `gemini-3-pro-image` | Sửa khó (giữ khuôn mặt, chữ nhỏ), đắt gấp nhiều lần |

*Result resolution*: 2K là mặc định; 4K nét hơn nhưng đắt hơn.

## Lỗi hay gặp

| Hiện tượng | Cách xử lý |
|---|---|
| AI báo `429` / `503` | Hết hạn mức của model → đợi một lúc, đổi model, hoặc bật billing |
| *Missing API key* | Chưa điền key ở Settings |
| Sidebar báo *Offline*, không lưu được | Chưa bật VPN / chưa vào được thư mục DB chung — vẫn xem được dữ liệu |
| *"… is saving, try again in a few seconds"* | Máy khác đang ghi DB chung → bấm Save lại sau vài giây |
| *Sync paused* | Hai máy đã ghi lệch nhau → xem [shared_database.md](docs/technical/shared_database.md#thay-đổi-chưa-đẩy--kiểm-tra-an-toàn) |
| Lỗi không rõ nguyên nhân | Đọc `%APPDATA%\PersonalToolbox\debug.log`, hoặc chạy `Debug_Personal_Tool.bat` |

Dữ liệu và cấu hình nằm ở `%APPDATA%\PersonalToolbox\` (`candidates.sqlite`, `config.json`).

## Đóng gói .exe

`build.bat` build từ file `personal_app.spec`, nhưng file này bị `.gitignore` nên không có trong repo. Thiếu spec thì build thẳng:

```bash
pip install pyinstaller
pyinstaller --onefile --noconsole --icon=icon_app.ico --name personal_app ^
  --collect-submodules app_qt.tools ^
  --add-data "icon_app.ico;." --add-data "app_qt/theme.qss;app_qt" --add-data "app_qt/assets;app_qt/assets" ^
  main.py
```

- `--collect-submodules app_qt.tools`: tool được nạp động, thiếu cờ này thì bản `.exe` không có tool nào.
- `--add-data`: icon, QSS và bộ icon SVG được đọc từ đĩa lúc chạy.
- Kết quả: `dist\personal_app.exe`.