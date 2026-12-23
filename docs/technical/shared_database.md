# DB dùng chung & người dùng

## Tóm tắt

Nhiều máy dùng chung một CSDL mà **không máy nào mở SQLite trực tiếp trên ổ mạng** (SQLite qua SMB/VPN dễ hỏng file). Mỗi máy làm việc trên file `.db` ở ổ local; thư mục dùng chung chỉ giữ **bản chủ** và lịch sử. Một khóa ghi bảo đảm mỗi lúc chỉ một máy ghi. Để trống ô *Shared database folder* thì tính năng tắt hẳn, app chạy một máy.

Code: [shared_db.py](../../app/core/shared_db.py) · [cv_repository.py](../../app/core/cv_repository.py) (cổng ghi) · [sync_status.py](../../app_qt/sync_status.py)

## Thư mục dùng chung

```
<shared_db_folder>\
├── candidates.sqlite    bản chủ
├── state.json           version · db_id · updated_by · updated_at · schema_version · reason
├── lock.json            khóa ghi: ai giữ · nhịp tim · đang làm gì
├── release-request.json máy đang chờ nhờ máy giữ khóa nhả sớm
└── history\             candidates-YYYYMMDD-HHMMSS-<tài khoản>.sqlite, giữ 30 bản
```

## Lượt ghi

```
① Xin khóa   ở câu ghi ĐẦU TIÊN của kết nối → tạo lock.json
② Kiểm       bản chủ mới hơn local? → không ghi, nhả khóa, kéo bản mới ở nền
③ Ghi        vào DB local
④ Đẩy lên    hết ân hạn / máy khác xin / đóng app
⑤ Nhả khóa   xóa lock.json — CHỈ SAU KHI ĐÃ ĐẨY XONG
```

| Hằng số | Giá trị | Ý nghĩa |
|---|---|---|
| `GRACE` | 45 s | Giữ khóa sau lượt ghi cuối; các lượt ghi trong khoảng này gom thành **một** lần đẩy |
| `HEARTBEAT` | 5 s | Nhịp tim ghi vào `lock.json` |
| `STALE_AFTER` | 90 s | Nhịp tim đứng quá lâu → máy khác được giành khóa |

**Bất biến:** chỉ nhả khóa khi đã đẩy xong. Nhờ vậy bản local không bao giờ đi trước bản chủ khi không giữ khóa, nên kéo về lúc nào cũng an toàn. Đẩy lỗi thì vẫn giữ khóa, nhịp sau đẩy lại.

| Tình huống | Xử lý |
|---|---|
| Máy khác đang giữ khóa | Chặn **trước khi ghi**, báo *"<tên> (<máy>) is saving … try again in a few seconds"*, ghi `release-request.json` để máy kia đẩy và nhả ngay ở nhịp tim kế tiếp. Form không đóng, bấm Save lại là được |
| App chết khi giữ khóa | Máy khác giành lại sau `STALE_AFTER` (đo bằng đồng hồ của máy đang chờ, không bị lệch giờ). Chính máy đó mở lại thì giành ngay (kiểm bằng pid) |
| Mất mạng khi giữ khóa | Quá nửa `STALE_AFTER` không ghi được nhịp tim → tự ngừng nhận lượt ghi mới |
| Không với tới thư mục (chưa bật VPN) | Xem được, không ghi được |

**Thao tác dài** (*AI CV Scan*, *Screen for another position*, *Bulk Import*, *Sync with Excel*) dùng `shared_db.session(...)`: giành khóa ngay đầu (máy khác đang ghi thì báo trước khi tốn lượt gọi AI), giữ suốt lượt, không đẩy giữa chừng. Không giữ khóa trong lúc người dùng duyệt modal: *Sync with Excel* chỉ giữ lúc ghi; *AI CV Scan* kiểm tra trùng pool (chỉ đọc) và hỏi bảng *Already in the pool* trước khi giành khóa, bảng hỏi cuối lượt cũng chạy sau khi đã nhả session quét.

## Đẩy lên — `push()`

- **Khi:** nhả khóa · đóng app (cửa sổ ẩn ngay, chờ tối đa 60 s, chỉ đẩy khi có thay đổi) · nút *Back up now* ở Settings (cũng phải giành khóa).
- **Cách:** `sqlite3.Connection.backup()` ra file tạm local → `quick_check` → chép lên tên tạm trong thư mục chung → `os.replace()` đè bản chủ. Mất mạng giữa chừng thì bản chủ cũ còn nguyên.
- **Từ chối** khi bản chủ khác `db_id` hoặc **mới hơn** bản local. Máy chỉ đọc không bao giờ đẩy.

## Kéo về — `ensure_fresh()`

- **Khi:** mở app (chờ tối đa 5 s rồi chạy nền) · mỗi 3 phút · nút *Refresh* ở sidebar · sau khi lưu Settings · đầu mỗi `get_connection()`, tối đa 10 s một lần.
- Chỉ đọc `state.json` để so `version`; không mới hơn thì không chép gì.
- Mới hơn → chép về tên tạm cạnh file local, kiểm (`quick_check`, version, `db_id`, schema) → `os.replace()`. Sau đó `forget_current_user()` và chạy lại `init_db()`.
- **Không thay file khi còn kết nối mở:** file đã tải thành *bản chờ*, được thay ở `get_connection()` kế tiếp. Hook trong `get_connection()` không bao giờ chờ ổ mạng, nên VPN treo không làm đứng giao diện.
- Máy được ghi giữ file cũ thành `candidates.sqlite.before-pull` (một bản).
- Kéo xong, các trang đang mở tự tải lại (`BaseTool.reload_data()`).

## Thay đổi chưa đẩy & kiểm tra an toàn

`sync:local_seq` / `sync:pushed_seq` trong `app_meta` đếm lượt ghi. Local có thay đổi chưa đẩy thì **không bao giờ bị thay bằng bản kéo về**.

| Tình huống | Xử lý |
|---|---|
| App tắt khi offline/crash, không ai ghi chen | Lần mở sau tự đẩy nốt |
| …nhưng máy khác đã ghi trong lúc đó | *Sync paused*: không kéo, không đẩy — người quyết định giữ bên nào |
| `schema_version` của bản chủ mới hơn app | Không kéo, báo *"please update the app"* |
| `db_id` local khác bản chủ (hai DB khác nguồn) | Dừng hẳn, báo người dùng |

`db_id` là UUID sinh một lần ở lượt đẩy đầu tiên. Ngoại lệ duy nhất: DB local **chưa từng đồng bộ và chưa có dữ liệu người dùng** (máy mới cài) thì nhận bản chủ luôn.

## Cổng ghi & chế độ chỉ đọc

- Mọi lượt ghi đi qua `_Connection.execute/executemany/executescript` trong `cv_repository.py`: câu ghi đầu tiên của kết nối gọi `_before_first_write()`. Máy chỉ đọc → `ReadOnlyDatabaseError`; không giành được khóa → `DatabaseBusyError` (cả hai là con của `WriteBlockedError`; tool không bắt thì `MainWindow` hiện hộp thoại).
- `init_db()` được miễn: nó chỉ đưa file về đúng cấu trúc app cần (migration, danh mục, dòng `users`), không phải dữ liệu người dùng.
- Máy chỉ đọc (*Read-only on this computer*) có nhãn **READ-ONLY** màu cam ở sidebar.

## Trạng thái ở sidebar

Chấm màu + *Synced 09:15* + nút *Refresh*; ẩn khi chưa cấu hình. Trạng thái: *Synced* · *Uploading…* (giữ tối thiểu 0,8 s) · *Update waiting…* · *Offline* · *Sync paused*. Máy khác giữ khóa thì thêm dòng *"✎ <tên> (<máy>) is editing"*. Chỉ hiện việc đang xảy ra; khoảng ân hạn chạy ngầm không hiện gì.

## Người dùng & dấu vết

- **Bảng `users`:** mỗi máy tự nhận diện bằng **tài khoản Windows** (`os.getlogin()`, lùi về `%USERNAME%`); không đăng nhập. Dòng được tạo ở lần mở app đầu tiên.
- **`created_by` / `updated_by`** ở mọi bảng nghiệp vụ do tầng repository tự điền — chi tiết: [db_design.md](db_design.md#dấu-vết-ai-tạo--ai-sửa).
- **Không phải tính năng bảo mật:** không mật khẩu, không phân quyền. Hai máy trùng tên tài khoản Windows dùng chung một dòng `users`.
- **Hồ sơ** (tên hiển thị + ảnh) sửa bằng cách bấm ảnh ở đáy sidebar ([profile.py](../../app_qt/profile.py)). Ảnh lưu **bytes** trong DB (PNG 128×128), không lưu đường dẫn, để đi theo file DB sang máy khác. Hồ sơ nằm ngoài Settings vì Settings lưu vào `config.json` của từng máy.

## Kiểm thử

Bộ giả lập nhiều tiến trình (mỗi tiến trình một `APPDATA`, tên máy, tài khoản riêng, cùng trỏ một thư mục chung), 11 kịch bản: ghi xen kẽ, gom lượt ghi, thao tác dài, crash, mất mạng khi giữ khóa và khi đang đẩy, hai máy ghi cùng lúc, máy chỉ đọc, đóng app, offline.
