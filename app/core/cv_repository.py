"""Tầng truy cập dữ liệu (data-access layer) cho nghiệp vụ Tuyển dụng & Nhân sự.

Gói toàn bộ thao tác SQLite ở một chỗ để giao diện chỉ việc gọi hàm. Cấu trúc
bảng định nghĩa trong `app/core/cv_schema.py` (file thiết kế DB); mô tả đầy đủ
trong `docs/technical/db_design.md`.

File .db mặc định:
    %APPDATA%\\PersonalToolbox\\candidates.sqlite   (Windows)
    ~/.config/PersonalToolbox/candidates.sqlite      (Linux/macOS — lúc dev)

Cấu trúc DB dựng và cập nhật hoàn toàn bằng `cv_schema.MIGRATIONS`: máy chưa có
DB thì chạy tất cả các lượt, máy đã có thì chỉ chạy phần còn thiếu (xem
`init_db`). Không có cơ chế dựng lại DB nào khác.
"""
import hashlib
import os
import re
import sqlite3
import threading
from datetime import date, datetime

from app.core import cv_schema

# ─────────────────────── Cột được phép ghi cho từng bảng ─────────────────
# (chặn khóa lạ lọt vào câu INSERT/UPDATE)
#
# `created_at`/`updated_at` và `created_by`/`updated_by` KHÔNG bao giờ nằm trong
# các danh sách này: chúng do `_insert_conn()`/`_update_conn()` tự điền, màn
# hình không được ghi đè.

DEPARTMENT_FIELDS = ["department_name", "department_name_vn", "short_name",
                     "manager_name", "description"]
EMPLOYEE_TYPE_FIELDS = ["code", "collar", "description"]
COST_CENTER_FIELDS = ["code", "group_function", "name", "description"]
LEVEL_FIELDS = ["level_name", "sort_order", "description"]
FUNCTION_FIELDS = ["department_id", "function_name", "description"]
CODE_LIST_FIELDS = ["type", "value", "sort_order", "description"]
SKILL_FIELDS = ["name", "aliases", "category", "description"]
MAIL_TEMPLATE_FIELDS = ["name", "type", "mail_cc", "mail_subject", "mail_body"]

POSITION_FIELDS = [
    "department_id", "position_code", "jrf_code", "position_title", "description",
    "required_experience", "salary_level", "starting_date", "level", "headcount",
    "status", "jd_file_path",
    "mail_template_r1_id", "mail_template_r2_id", "mail_template_r3_id", "note",
]
POSITION_REQUIREMENT_FIELDS = [
    "position_id", "jd_hash", "must_have", "nice_to_have", "min_years",
    "education", "major", "language_req", "level", "summary", "model", "parsed_at",
]

# Nhóm "ảnh chụp hồ sơ" — dùng chung giữa `candidates` và `candidate_cvs`, nên
# chép từ bản CV mới nhất sang ứng viên chỉ là một vòng lặp qua danh sách này.
PROFILE_SNAPSHOT_FIELDS = [
    "current_title", "industry", "years_experience", "experience_as_of",
    "education", "major", "languages", "skills_text", "profile_summary",
]
CANDIDATE_FIELDS = [
    "full_name", "email", "phone", "date_of_birth", "gender", "address", "city",
    "pool_status", "first_seen_at", "last_contacted_at", "latest_cv_id",
    "source", "note",
    *PROFILE_SNAPSHOT_FIELDS,
    "expected_salary", "salary_note", "available_from", "willing_to_relocate",
    "preferred_location",
]
CANDIDATE_CV_FIELDS = [
    "candidate_id", "file_path", "file_hash", "received_at", "batch", "source",
    "cv_text", "scanned_at", "scan_model",
    *PROFILE_SNAPSHOT_FIELDS,
]
CANDIDATE_EXPERIENCE_FIELDS = [
    "candidate_id", "cv_id", "company", "job_title", "industry",
    "start_date", "end_date", "as_of_date", "is_current", "description", "sort_order",
]
CANDIDATE_SKILL_FIELDS = [
    "candidate_id", "skill_id", "cv_id", "raw_name", "years", "level", "source",
]
APPLICATION_FIELDS = [
    "candidate_id", "position_id", "cv_id", "origin", "source", "status",
    "final_status", "phone_screen_date", "applied_at", "status_changed_at",
    "closed_at", "note",
]
INTERVIEW_FIELDS = [
    "application_id", "candidate_id", "round", "interview_date", "duration_minutes",
    "mode", "location", "overall_score", "next_step", "status",
    "mail_activity_id",
]
INTERVIEW_FEEDBACK_FIELDS = [
    "interview_id", "employee_id", "interviewer_name", "role", "score", "rating",
    "feedback", "strengths", "weaknesses", "submitted_at",
]
EVALUATION_FIELDS = [
    "candidate_id", "position_id", "application_id", "cv_id", "source",
    "rule_score", "ai_score", "matched_skills", "missing_skills",
    "summary", "strengths", "weaknesses", "model", "jd_hash", "extra_prompt",
    "evaluated_at",
]
ACTIVITY_FIELDS = [
    "candidate_id", "application_id", "type", "round", "occurred_at",
    "scheduled_at", "subject", "content", "mail_template_id", "mail_to",
    "mail_cc", "result", "from_status", "to_status",
]

# `employees` bám sát "Master HC file.xlsx" → rất nhiều cột. Giữ thứ tự NHÓM
# giống cv_schema.py cho dễ đối chiếu. Trạng thái làm việc không nằm trong danh
# sách này vì được suy ra từ `termination_date`.
EMPLOYEE_FIELDS = [
    # định danh + họ tên
    "code", "global_code",
    "full_name", "surname", "name", "middle_name",
    # thông tin cá nhân
    "date_of_birth", "gender", "place_of_birth", "native_place", "nationality",
    "religion", "marriage_status", "marital_status", "spouse_name", "spouse_dob",
    "children_count", "children_names",
    # liên hệ
    "phone", "email", "company_email", "city", "country",
    "permanent_address", "temporary_address",
    "emergency_contact_name", "emergency_contact_phone",
    "emergency_contact_relationship",
    # học vấn
    "education", "major", "graduation_year", "school_name", "qualification",
    "qualification_vn",
    # giấy tờ · ngân hàng · thuế · bảo hiểm
    "id_no", "id_issued_date", "id_issued_place",
    "passport_no", "passport_issued_date",
    "bank_account_no", "bank_address", "tax_code", "dependants",
    "insurance_book_no",
    # tổ chức & công việc
    "department_id", "sub_function", "cost_center_id", "employee_type_id",
    "level_id", "manager_name", "job_title", "current_position",
    "time_in_position", "by_group",
    "labor_type", "production_line", "operator_skill", "driving_forklift",
    "working_hours_per_week", "smart_working_eligible", "er_jrf", "is_interviewer",
    # hợp đồng & thời gian làm việc
    "date_of_employment", "seniority_date", "contract_permanency",
    "direct_indirect", "contract_type",
    "contract_start_date", "contract_end_date", "changing_date",
    "termination_date", "leaving_reason",
    # ghi chú
    "changing_notes", "updated_changing_date", "note",
]
COURSE_FIELDS = ["title", "content", "date", "location", "course_type"]
COURSE_EMPLOYEE_FIELDS = ["course_id", "employee_id", "status", "note"]

# Hồ sơ người dùng. `windows_login` KHÔNG có ở đây: đó là khóa nhận diện máy do
# app tự điền một lần, không phải ô cho người dùng sửa.
USER_FIELDS = ["display_name", "avatar", "note"]

# `updated_at` KHÔNG có trong danh sách (cũng như `created_by`/`updated_by` ở
# mọi bảng): hai helper ghi dữ liệu tự chạm các cột đó. Ngược lại,
# `status`/`sent_at`/`attempts`/`last_error` BẮT BUỘC phải có — thiếu cột nào
# thì lệnh đánh dấu trạng thái thành no-op mà không báo lỗi gì.
BIRTHDAY_EMAIL_FIELDS = [
    "employee_id", "due_date", "status", "attempts", "last_error", "sent_at",
]

# PK của mỗi bảng (dùng cho update/delete generic).
_PK = {
    "users": "user_id",
    "departments": "department_id",
    "functions": "function_id",
    "code_lists": "code_list_id",
    "employee_types": "employee_type_id",
    "cost_centers": "cost_center_id",
    "levels": "level_id",
    "skills": "skill_id",
    "mail_templates": "mail_template_id",
    "positions": "position_id",
    "position_requirements": "requirement_id",
    "candidates": "candidate_id",
    "candidate_cvs": "cv_id",
    "candidate_experiences": "experience_id",
    "candidate_skills": "candidate_skill_id",
    "applications": "application_id",
    "interviews": "interview_id",
    "interview_feedbacks": "feedback_id",
    "candidate_evaluations": "evaluation_id",
    "candidate_activities": "activity_id",
    "employees": "employee_id",
    "courses": "course_id",
    "course_employees": "enrollment_id",
    "birthday_emails": "birthday_email_id",
}


# ════════════════════════════ KẾT NỐI & KHỞI TẠO ════════════════════════

def _db_path() -> str:
    base = os.environ.get("APPDATA") or os.path.join(
        os.path.expanduser("~"), ".config")
    folder = os.path.join(base, "PersonalToolbox")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "candidates.sqlite")


# ─────────────── Đếm kết nối · thay file .db · cổng ghi ───────────────────
#
# File .db local có thể bị THAY NGUYÊN FILE bằng bản kéo về từ thư mục dùng
# chung (`shared_db.ensure_fresh`). Thay file ngay dưới chân một kết nối đang
# mở là hỏng dữ liệu, nên:
#   • `_Connection` tự đếm số kết nối đang mở (tăng lúc mở, giảm lúc đóng);
#   • mở kết nối và thay file cùng giữ `_FILE_LOCK` → không kết nối nào chen
#     vào giữa lúc thay; `replace_db_file()` chỉ thay khi đếm bằng 0.

_FILE_LOCK = threading.RLock()
_COUNT_LOCK = threading.Lock()
_OPEN_CONNECTIONS = 0

# Hàm chạy ở đầu mỗi `get_connection()` — `shared_db` gắn vào để kiểm tra bản
# chủ mới (module này không import `shared_db` vì chiều ngược lại đã có).
_connect_hook = None


def set_connect_hook(fn) -> None:
    global _connect_hook
    _connect_hook = fn


def open_connection_count() -> int:
    with _COUNT_LOCK:
        return _OPEN_CONNECTIONS


def _count_connection(delta: int) -> None:
    global _OPEN_CONNECTIONS
    with _COUNT_LOCK:
        _OPEN_CONNECTIONS += delta


# Câu lệnh GHI: nhận diện bằng từ khóa đầu câu (bỏ qua comment đứng trước).
# `WITH … AS (…) INSERT/UPDATE…` cũng là ghi. `executescript` có nhiều câu nên
# xét đầu MỌI câu (sau mỗi dấu `;`).
_LEADING_COMMENTS = r"(?:\s|--[^\n]*(?:\n|$)|/\*.*?\*/)*"
_WRITE_VERBS = r"(?:INSERT|UPDATE|DELETE|REPLACE|CREATE|DROP|ALTER)\b"
_WRITE_RE = re.compile(r"^" + _LEADING_COMMENTS + _WRITE_VERBS, re.I | re.S)
_WRITE_IN_SCRIPT_RE = re.compile(r"(?:^|;)" + _LEADING_COMMENTS + _WRITE_VERBS,
                                 re.I | re.S)
_CTE_WRITE_RE = re.compile(r"^" + _LEADING_COMMENTS + r"WITH\b.*\)\s*"
                           r"(?:INSERT|UPDATE|DELETE|REPLACE)\b", re.I | re.S)


def is_write_sql(sql: str, script: bool = False) -> bool:
    """Câu SQL (hoặc cả script) có GHI vào DB không."""
    sql = sql or ""
    if script:
        return bool(_WRITE_IN_SCRIPT_RE.search(sql))
    return bool(_WRITE_RE.match(sql) or _CTE_WRITE_RE.match(sql))


class WriteBlockedError(RuntimeError):
    """Lượt ghi bị chặn ở cổng ghi, TRƯỚC khi ghi được gì — dữ liệu không đổi.

    `title` là tiêu đề hộp thoại khi giao diện hiện lỗi này ra.
    """
    title = "Can't save"


class ReadOnlyDatabaseError(WriteBlockedError):
    """Lượt ghi bị chặn vì máy này đang ở chế độ chỉ đọc."""

    title = "Read-only"
    MESSAGE = ("This computer is in read-only mode (Settings → Shared database), "
               "so changes can't be saved here. The data you see comes from the "
               "shared database; make this change on a computer that edits it.")

    def __init__(self, message: str = MESSAGE):
        super().__init__(message)


class DatabaseBusyError(WriteBlockedError):
    """Không giành được khóa ghi của DB dùng chung: máy khác đang ghi, thư mục
    dùng chung không với tới được, hoặc bản chủ vừa có dữ liệu mới hơn."""

    title = "Shared database"


# Hai hàm `shared_db` gắn vào cổng ghi (module này không import `shared_db` vì
# chiều ngược lại đã có):
#   begin(conn)        — câu ghi đầu tiên của kết nối; ném lỗi để chặn lượt ghi.
#   end(conn, failed)  — kết nối đã qua cổng ghi vừa đóng (sau commit/rollback).
_write_begin_hook = None
_write_end_hook = None


def set_write_hooks(begin, end) -> None:
    global _write_begin_hook, _write_end_hook
    _write_begin_hook, _write_end_hook = begin, end


def _before_first_write(conn) -> None:
    """Cổng ghi: chạy ở câu GHI ĐẦU TIÊN của mỗi kết nối, qua được thì các câu
    ghi sau của kết nối đó đi thẳng.

    Máy bật `shared_db_read_only` thì chặn (ném `ReadOnlyDatabaseError`); còn
    lại giao cho `_write_begin_hook` (giành khóa ghi của DB dùng chung). Kết
    nối bảo trì của `init_db()` được miễn — xem `init_db`.
    """
    if conn.maintenance:
        return
    from app.core import settings   # import muộn: settings không cần lúc nạp module
    if settings.get("shared_db_read_only", False):
        raise ReadOnlyDatabaseError()
    hook = _write_begin_hook
    if hook is not None:
        hook(conn)


class _Connection(sqlite3.Connection):
    """Kết nối tự ĐÓNG khi thoát khối `with`, tự đếm, và đi qua cổng ghi.

    `sqlite3.Connection` gốc chỉ commit/rollback ở `__exit__` chứ không đóng
    file, nên file .db còn bị giữ cho tới lượt gom rác. Trên Windows điều đó
    chặn hẳn việc đổi tên DB cũ lúc dựng lại schema (WinError 32).

    Mọi câu lệnh đi qua `execute`/`executemany`/`executescript` (repository
    không dùng cursor riêng) nên cổng ghi đặt ở đây là đủ cho toàn app.
    """

    # True = kết nối bảo trì (migration / seed / dòng `users` của máy) — được
    # ghi kể cả ở chế độ chỉ đọc.
    maintenance = False

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._counted = True
        self._write_checked = False
        self._failed = False
        _count_connection(+1)

    def _release(self):
        if not getattr(self, "_counted", False):
            return
        self._counted = False
        _count_connection(-1)
        hook = _write_end_hook
        if self._write_checked and not self.maintenance and hook is not None:
            try:
                hook(self, self._failed)
            except Exception as exc:
                from app.core import debuglog
                debuglog.exception("_Connection: write end hook failed", exc)

    def close(self):
        try:
            super().close()
        finally:
            self._release()

    def __del__(self):
        # Kết nối bị bỏ rơi không qua close() vẫn phải trả lại lượt đếm, nếu
        # không file .db sẽ không bao giờ được thay nữa.
        self._release()

    def _check_write(self, sql, script=False):
        if self._write_checked or not is_write_sql(sql, script):
            return
        # Đánh dấu TRƯỚC khi gọi cổng: hook của cổng được tự ghi trên chính
        # kết nối này (sổ đếm lượt ghi) mà không vòng lại cổng lần nữa.
        self._write_checked = True
        try:
            _before_first_write(self)
        except BaseException:
            self._write_checked = False
            raise

    def execute(self, sql, *args, **kwargs):
        self._check_write(sql)
        return super().execute(sql, *args, **kwargs)

    def executemany(self, sql, *args, **kwargs):
        self._check_write(sql)
        return super().executemany(sql, *args, **kwargs)

    def executescript(self, sql):
        self._check_write(sql, script=True)
        return super().executescript(sql)

    def __exit__(self, exc_type, exc, tb):
        self._failed = exc_type is not None
        try:
            return super().__exit__(exc_type, exc, tb)
        finally:
            self.close()


def get_connection() -> sqlite3.Connection:
    """Mở kết nối SQLite (row_factory=Row để truy cập cột theo tên).

    Luôn dùng trong khối `with` — thoát khối là commit và ĐÓNG luôn kết nối.
    KHÔNG bật PRAGMA foreign_keys — thiết kế cố tình không dùng khóa ngoại.

    Trước khi mở, gọi `_connect_hook` (kiểm tra bản chủ mới hơn trên thư mục
    dùng chung — hook tự giới hạn tần suất và không chờ ổ mạng). Hook lỗi thì
    chỉ ghi log: không được làm hỏng lượt đọc/ghi của người dùng.
    """
    hook = _connect_hook
    if hook is not None:
        try:
            hook()
        except Exception as exc:
            from app.core import debuglog
            debuglog.exception("get_connection: connect hook failed", exc)
    with _FILE_LOCK:
        conn = sqlite3.connect(_db_path(), factory=_Connection)
    conn.row_factory = sqlite3.Row
    return conn


def replace_db_file(new_path: str, keep_old_as: str | None = None) -> bool:
    """Thay file .db local bằng `new_path` (cùng ổ đĩa → `os.replace` nguyên tử).

    Chỉ thay khi KHÔNG còn kết nối nào mở và không có file journal/WAL sót lại
    (journal cũ nằm cạnh file mới sẽ bị SQLite áp nhầm lên file mới). Trả về
    False nếu phải hoãn — `new_path` giữ nguyên để lần sau thay tiếp.

    `keep_old_as`: đổi tên file cũ sang đây thay vì bỏ đi (bản lưu phòng hờ).
    Thay xong thì quên id người dùng đang nhớ: đó là id trong file cũ.
    """
    db = _db_path()
    with _FILE_LOCK:
        if open_connection_count() != 0:
            return False
        if any(os.path.exists(db + suffix) for suffix in ("-journal", "-wal")):
            return False
        moved_old = False
        try:
            if keep_old_as and os.path.exists(db):
                os.replace(db, keep_old_as)
                moved_old = True
            os.replace(new_path, db)
        except OSError:
            if moved_old and not os.path.exists(db):
                os.replace(keep_old_as, db)
            raise
        forget_current_user()
        return True


# Có dùng được bảng ảo FTS5 hay không (một số bản SQLite không biên dịch kèm).
FTS_AVAILABLE = False


# Bảng ghi dấu vết migration. Phải tồn tại TRƯỚC khi chạy lượt đầu tiên nên tạo
# riêng ở đây, không nằm trong lượt nào cả.
_META_TABLE_SQL = (
    "CREATE TABLE IF NOT EXISTS app_meta (key VARCHAR PRIMARY KEY, value VARCHAR)")


def applied_migrations() -> set[str]:
    """Tên các lượt migration mà file DB hiện tại ĐÃ chạy."""
    if not os.path.exists(_db_path()):
        return set()
    with get_connection() as conn:
        conn.maintenance = True
        conn.execute(_META_TABLE_SQL)
        return {r[0][len("migration:"):] for r in conn.execute(
            "SELECT key FROM app_meta WHERE key LIKE 'migration:%'")}


def init_db() -> None:
    """Chạy các lượt migration CÒN THIẾU + nạp danh mục khởi tạo + nhận diện
    người dùng đang chạy app.

    Gọi mỗi lần mở tool (rẻ — máy đã cập nhật thì chỉ tốn một câu SELECT).

        • Máy chưa có file .db → chạy TẤT CẢ `cv_schema.MIGRATIONS`, bắt đầu từ
          lượt "0001" tạo toàn bộ bảng.
        • Máy đã có DB rồi     → chỉ chạy những lượt chưa có dấu vết trong
          `app_meta`, nên thêm một cột chỉ tốn đúng lượt vừa thêm.

    Mỗi lượt chạy xong mới được đánh dấu, và đánh dấu nằm cùng transaction với
    chính lượt đó → lượt nào lỗi thì DỪNG HẲN (ném lỗi ra ngoài), không đánh
    dấu, lần mở app sau thử lại đúng lượt đó.

    Chạy bằng KẾT NỐI BẢO TRÌ, được ghi kể cả khi máy ở chế độ chỉ đọc: mọi
    thứ nó ghi (cấu trúc bảng, danh mục khởi tạo, dòng `users` của máy này)
    chỉ là đưa file về đúng dạng mà code của app đang chạy cần, không phải dữ
    liệu người dùng nhập. Trên máy chỉ đọc, file local không bao giờ được đẩy
    lên và bị thay nguyên file ở lượt kéo sau, nên các lượt ghi này không lan
    sang máy nào. Chặn nó thì app không mở nổi mỗi khi bản chủ cũ hơn app.
    """
    global FTS_AVAILABLE
    # Máy chưa có file .db → mọi thứ sinh ra trong chính lượt này, không có dữ
    # liệu "cũ" nào để gán người (xem `_backfill_audit`).
    fresh_db = not os.path.exists(_db_path())
    with get_connection() as conn:
        conn.maintenance = True
        conn.execute(_META_TABLE_SQL)
        done = {r[0] for r in conn.execute(
            "SELECT key FROM app_meta WHERE key LIKE 'migration:%'")}

        for name, sql in cv_schema.MIGRATIONS:
            key = f"migration:{name}"
            if key in done:
                continue
            conn.executescript(sql)
            conn.execute("INSERT OR REPLACE INTO app_meta (key, value) VALUES (?, ?)",
                         (key, _now()))
            conn.commit()

        # Bảng ảo tìm kiếm toàn văn để NGOÀI migration: bản SQLite thiếu FTS5 sẽ
        # làm hỏng cả lượt, trong khi thiếu nó app vẫn chạy (tìm kiếm lùi về LIKE).
        try:
            conn.executescript(cv_schema.FTS_SQL)
            FTS_AVAILABLE = True
        except sqlite3.Error:
            FTS_AVAILABLE = False

        _seed_master_data(conn)
        # Dòng `users` của máy này (tạo ở lần đầu mở app trên một tài khoản
        # Windows) — phải có trước lượt ghi đầu tiên thì `created_by` mới điền
        # được. Không đánh dấu ở app_meta: dòng gắn với MÁY chứ không gắn với
        # file .db, máy thứ hai mở cùng file DB phải tự thêm được dòng của mình.
        user_id = current_user_id(conn)
        _backfill_audit(conn, user_id, fresh_db)


# Dấu vết lượt gán ngược dấu vết cho dữ liệu cũ (chạy một lần mỗi file .db).
_AUDIT_BACKFILL_KEY = "backfill:audit:v1"


def _backfill_audit(conn, user_id, fresh_db: bool) -> None:
    """Gán người dùng của máy này cho mọi dòng CÓ TỪ TRƯỚC lượt `0009`.

    Dữ liệu tạo ra trước khi có cột lưu vết thì không truy ngược được ai làm,
    nhưng suốt thời gian đó app chỉ có MỘT người dùng — nên gán hết cho chính
    người chạy lượt thêm cột sát thực tế hơn hẳn là để trống.

    Ba giới hạn:
      • Chạy MỘT LẦN cho mỗi file .db (đánh dấu ở `app_meta`) — máy thứ hai mở
        bản .db đã gán rồi sẽ không gán đè lên bằng id của mình.
      • DB mới tinh thì BỎ QUA: ở đó chưa có dòng nào của ai, chỉ có danh mục
        `SEED_DATA` do app mang sẵn — gán cho người dùng là ghi sai.
      • KHÔNG chạm `updated_at`: đây là vá lại dấu vết, không phải một lượt sửa
        dữ liệu; bump mốc thời gian lên là viết lại lịch sử.

    Chưa tra được người dùng (`user_id` là None) thì không đánh dấu gì cả, lần
    mở app sau thử lại.
    """
    if user_id is None:
        return
    if conn.execute("SELECT 1 FROM app_meta WHERE key = ?",
                    (_AUDIT_BACKFILL_KEY,)).fetchone():
        return
    if not fresh_db:
        for table in _PK:
            if not _table_exists(conn, table):
                continue
            for column in ("created_by", "updated_by"):
                if _has_column(conn, table, column):
                    conn.execute(
                        f"UPDATE {table} SET {column} = ? WHERE {column} IS NULL",
                        (user_id,))
    conn.execute("INSERT OR REPLACE INTO app_meta (key, value) VALUES (?, ?)",
                 (_AUDIT_BACKFILL_KEY, _now()))


def _table_exists(conn, name) -> bool:
    return conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?",
        (name,)).fetchone() is not None


def _seed_master_data(conn: sqlite3.Connection) -> None:
    """Nạp dữ liệu khởi tạo cho các bảng danh mục (cv_schema.SEED_DATA).

    • Mỗi khối seed chỉ chạy MỘT LẦN cho mỗi file .db — đánh dấu bằng khóa
      "seed:<bảng>:v<version>" trong bảng app_meta. Nhờ vậy nếu người dùng xóa
      bớt danh mục thì lần mở sau KHÔNG bị nạp lại.
    • Ngay trong lần nạp, dòng nào đã tồn tại (so theo các cột ở `match`, bỏ
      hoa/thường & khoảng trắng thừa) sẽ được bỏ qua → không tạo bản ghi trùng
      với dữ liệu người dùng đã tự nhập trước đó.
    • Khối có `lookup` = {cột: (bảng, cột khớp, cột id)} thì ô tương ứng trong
      `rows` ghi bằng TÊN — id tự tăng nên không viết thẳng vào SEED_DATA được.
      Tra không ra tên nào thì BỎ QUA dòng đó (thà thiếu còn hơn gắn sai chỗ).
    • Muốn nạp lại: xóa dòng tương ứng trong app_meta (hoặc tăng `version` ở
      SEED_DATA khi bổ sung danh mục mới).
    """
    for table, spec in cv_schema.SEED_DATA.items():
        if not _table_exists(conn, table):
            continue
        key = f"seed:{table}:v{spec.get('version', 1)}"
        if conn.execute("SELECT 1 FROM app_meta WHERE key = ?", (key,)).fetchone():
            continue
        cols = list(spec["columns"])
        match = list(spec.get("match") or cols)
        lookup = spec.get("lookup") or {}
        # {cột: {tên viết thường → id}} — nạp một lần cho cả khối.
        maps = {
            col: {str(r[0]).strip().lower(): r[1] for r in conn.execute(
                f"SELECT {name_col}, {id_col} FROM {ref} WHERE {name_col} IS NOT NULL")}
            for col, (ref, name_col, id_col) in lookup.items()
        }
        placeholders = ", ".join("?" for _ in cols)
        where = " AND ".join(
            f"LOWER(TRIM(COALESCE({c}, ''))) = LOWER(TRIM(?))" for c in match)
        sql = (f"INSERT INTO {table} ({', '.join(cols)}) SELECT {placeholders} "
               f"WHERE NOT EXISTS (SELECT 1 FROM {table} WHERE {where})")
        for row in spec["rows"]:
            values = dict(zip(cols, row))
            for col, table_map in maps.items():
                values[col] = table_map.get(str(values[col]).strip().lower())
            if any(values[c] is None for c in lookup):
                continue
            conn.execute(sql, [values[c] for c in cols] + [values[c] for c in match])
        conn.execute(
            "INSERT OR REPLACE INTO app_meta (key, value) VALUES "
            "(?, datetime('now', 'localtime'))", (key,))


# ═══════════════════════ CRUD generic dùng chung ════════════════════════

def _insert(table: str, allowed: list[str], data: dict) -> int:
    d = {k: data[k] for k in allowed if k in data}
    with get_connection() as conn:
        return _insert_conn(conn, table, allowed, d)


def _insert_conn(conn, table: str, allowed: list[str], data: dict) -> int:
    """Bản dùng lại kết nối đang mở — cho các thao tác nhiều bảng trong 1 lượt."""
    d = {k: data[k] for k in allowed if k in data}
    d.update(_audit_insert(conn, table))
    if not d:
        return conn.execute(f"INSERT INTO {table} DEFAULT VALUES").lastrowid
    cols = list(d)
    ph = ", ".join("?" for _ in cols)
    return conn.execute(
        f"INSERT INTO {table} ({', '.join(cols)}) VALUES ({ph})",
        [d[c] for c in cols]).lastrowid


def _update(table: str, allowed: list[str], row_id: int, data: dict) -> None:
    with get_connection() as conn:
        _update_conn(conn, table, allowed, row_id, data)


def _update_conn(conn, table: str, allowed: list[str], row_id: int, data: dict) -> None:
    d = {k: data[k] for k in allowed if k in data}
    if not d:
        return
    sets = ", ".join(f"{c} = ?" for c in d)
    params = [d[c] for c in d]
    # Bảng chỉ-ghi-thêm (evaluations, activities) không có cột updated_at.
    if _has_column(conn, table, "updated_at"):
        sets += ", updated_at = datetime('now', 'localtime')"
    touch, touch_params = _audit_update(conn, table)
    sets += touch
    params += touch_params
    conn.execute(f"UPDATE {table} SET {sets} WHERE {_PK[table]} = ?",
                 params + [row_id])


def _columns(conn, table: str) -> set:
    return {r[1] for r in conn.execute(f"PRAGMA table_info({table})")}


def _has_column(conn, table: str, column: str) -> bool:
    return column in _columns(conn, table)


def _delete(table: str, row_id: int) -> None:
    with get_connection() as conn:
        conn.execute(f"DELETE FROM {table} WHERE {_PK[table]} = ?", (row_id,))


def _get(table: str, row_id: int):
    with get_connection() as conn:
        return conn.execute(
            f"SELECT * FROM {table} WHERE {_PK[table]} = ?", (row_id,)).fetchone()


def now_text() -> str:
    """Thời điểm hiện tại dạng chuỗi SQLite ('yyyy-mm-dd HH:MM:SS')."""
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


_now = now_text   # tên ngắn dùng nội bộ trong file này


# ════════════ NGƯỜI DÙNG & DẤU VẾT AI TẠO / AI SỬA (users) ══════════════
#
# File .db được copy qua lại giữa hai máy nên mỗi dòng phải tự nói được nó của
# ai. Mỗi máy nhận ra mình bằng TÀI KHOẢN WINDOWS → một dòng `users` → id đó
# được đóng vào `created_by`/`updated_by` NGAY TRONG hai helper ghi dữ liệu bên
# trên, đúng chỗ `updated_at` đang được chạm. Màn hình không phải nhớ gì cả.
#
# KHÔNG phải cơ chế bảo mật: không mật khẩu, không phân quyền, không chặn gì.

# id người dùng đang chạy app — tra một lần rồi giữ trong suốt phiên (mỗi lượt
# ghi đều cần tới). Còn None nghĩa là chưa tra được (bảng `users` chưa tồn tại,
# hoặc hệ điều hành không cho biết tên tài khoản) → lần ghi sau thử lại.
_USER_ID: int | None = None


def windows_login() -> str:
    """Tài khoản Windows đang chạy app, viết thường ("" nếu không tra được).

    Chữ thường vì Windows không phân biệt hoa/thường ở tên tài khoản — không
    chuẩn hóa thì cùng một người đăng nhập kiểu khác là thành hai dòng `users`.
    """
    try:
        candidates = [os.getlogin()]
    except OSError:          # không có console (chạy bằng pythonw, dịch vụ…)
        candidates = []
    candidates += [os.environ.get("USERNAME"), os.environ.get("USER")]
    for value in candidates:
        name = (value or "").strip()
        if name:
            return name.lower()
    return ""


def _resolve_user_id(conn) -> int | None:
    """Tra `user_id` của tài khoản Windows hiện tại, TẠO dòng nếu chưa có.

    Dòng `users` gắn với MÁY chứ không gắn với file .db, nên không dùng kiểu
    đánh dấu một-lần-mỗi-.db như `_seed_master_data()`: máy thứ hai mở đúng file
    DB đó phải tự thêm được dòng của mình.
    """
    login = windows_login()
    if not login or not _table_exists(conn, "users"):
        return None
    row = conn.execute("SELECT user_id FROM users WHERE windows_login = ?",
                       (login,)).fetchone()
    if row is not None:
        return row[0]
    # Tên hiển thị mặc định = chính tên tài khoản; người dùng đặt lại ở Settings.
    return conn.execute(
        "INSERT INTO users (windows_login, display_name) VALUES (?, ?)",
        (login, login)).lastrowid


def current_user_id(conn=None) -> int | None:
    """id của người đang chạy app (None nếu chưa tra được).

    `conn` là kết nối ĐANG MỞ của lượt ghi gọi tới: phải dùng lại nó chứ không
    mở kết nối mới, nếu không lượt tạo dòng `users` sẽ đụng khóa ghi của chính
    lượt ghi đang chạy.
    """
    global _USER_ID
    if _USER_ID is not None:
        return _USER_ID
    if conn is not None:
        _USER_ID = _resolve_user_id(conn)
    else:
        with get_connection() as own:
            _USER_ID = _resolve_user_id(own)
    return _USER_ID


def forget_current_user() -> None:
    """Quên id đã tra, lần ghi sau tra lại từ đầu.

    Cần gọi khi FILE .db bị THAY (lượt đồng bộ kéo bản của máy kia về): id đang
    nhớ là id trong file cũ, file mới cùng một tài khoản Windows có thể mang id
    khác — không quên đi thì mọi dấu vết ghi sau đó trỏ nhầm người.
    """
    global _USER_ID
    _USER_ID = None


def _audit_insert(conn, table: str) -> dict:
    """Cột lưu vết cho một lượt INSERT: {created_by, updated_by} = người đang
    chạy app.

    Bảng nào thiếu cột nào thì bỏ qua đúng cột ấy — bảng chỉ-ghi-thêm chỉ có
    `created_by`, còn `users`/`app_meta` không có cột nào. Đặt cả `updated_by`
    ngay từ lúc tạo để đối xứng với `updated_at` (cột đó cũng được DEFAULT điền
    sẵn), nhờ vậy câu hỏi "dòng này của ai" luôn có câu trả lời.
    """
    have = _columns(conn, table)
    cols = [c for c in ("created_by", "updated_by") if c in have]
    if not cols:
        return {}
    user_id = current_user_id(conn)
    return {} if user_id is None else {c: user_id for c in cols}


def _audit_update(conn, table: str) -> tuple[str, list]:
    """Mẩu SQL ", updated_by = ?" + tham số cho một lượt UPDATE ("" nếu bảng
    không có cột hoặc chưa tra được người dùng).

    Trả về mẩu SQL thay vì ghi thẳng để mấy câu UPDATE viết tay (đổi trạng thái
    mail sinh nhật, ghi nguồn CV…) dùng lại được y như `_update_conn`.
    """
    user_id = current_user_id(conn) if _has_column(conn, table, "updated_by") else None
    return (", updated_by = ?", [user_id]) if user_id is not None else ("", [])


def get_user(user_id):
    return _get("users", user_id)


def list_users():
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM users ORDER BY COALESCE(display_name, windows_login)"
        ).fetchall()


def current_user():
    """Dòng `users` của người đang chạy app (None nếu chưa tra được)."""
    with get_connection() as conn:
        user_id = current_user_id(conn)
        if user_id is None:
            return None
        return conn.execute("SELECT * FROM users WHERE user_id = ?",
                            (user_id,)).fetchone()


def update_user(user_id, data: dict) -> None:
    """Sửa hồ sơ người dùng. `avatar` = bytes ảnh PNG (None để gỡ ảnh)."""
    _update("users", USER_FIELDS, user_id, data)


def user_names() -> dict:
    """{user_id → tên hiển thị} — để đổi `created_by`/`updated_by` thành tên."""
    return {r["user_id"]: (r["display_name"] or r["windows_login"] or
                           f"#{r['user_id']}") for r in list_users()}


# ═══════════════════════════ DANH MỤC DÙNG CHUNG ════════════════════════

def list_departments():
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM departments ORDER BY department_name").fetchall()


def list_departments_with_functions():
    """Phòng ban kèm cột `functions` — tên các nhóm chức năng của phòng ban đó
    nối bằng ", " (bảng ở màn hình Departments hiển thị cột này)."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT d.*, ("
            "  SELECT GROUP_CONCAT(function_name, ', ') FROM ("
            "    SELECT function_name FROM functions"
            "     WHERE department_id = d.department_id"
            "       AND TRIM(COALESCE(function_name, '')) <> ''"
            "     ORDER BY function_name)"
            ") AS functions "
            "FROM departments d ORDER BY d.department_name").fetchall()


def get_department(dept_id):
    return _get("departments", dept_id)


def get_department_form(dept_id):
    """Một phòng ban dưới dạng dict, kèm khóa "functions" = danh sách nhóm chức
    năng nối bằng ", " — form sửa phòng ban đổ thẳng vào ô nhập nhiều dòng."""
    row = _get("departments", dept_id)
    if row is None:
        return None
    data = dict(row)
    data["functions"] = department_functions_text(dept_id)
    return data


def insert_department(data: dict) -> int:
    """Thêm phòng ban. Khóa "functions" (nếu form có gửi) là ô nhập nhiều dòng
    — tách ra ghi sang bảng `functions`, không phải cột của `departments`."""
    data = dict(data)
    functions = data.pop("functions", None)
    dept_id = _insert("departments", DEPARTMENT_FIELDS, data)
    if functions is not None:
        replace_department_functions(dept_id, parse_function_names(functions))
    return dept_id


def update_department(dept_id, data: dict) -> None:
    data = dict(data)
    functions = data.pop("functions", None)
    _update("departments", DEPARTMENT_FIELDS, dept_id, data)
    if functions is not None:
        replace_department_functions(dept_id, parse_function_names(functions))


def delete_department(dept_id) -> None:
    """Xóa phòng ban KÈM các nhóm chức năng của nó: function chỉ hiện ra qua
    phòng ban chứa nó, để lại là thành bản ghi không màn hình nào sửa được."""
    with get_connection() as conn:
        conn.execute("DELETE FROM functions WHERE department_id = ?", (dept_id,))
    _delete("departments", dept_id)


# ────────────── NHÓM CHỨC NĂNG TRONG PHÒNG BAN (functions) ───────────────
# Cột "Function (Common)" của file HC. KHÔNG có màn hình riêng: mỗi function
# đều thuộc một phòng ban nên CRUD nằm ngay trong form phòng ban (một ô nhập
# nhiều dòng) — tách ra hai chỗ chỉ làm người dùng phải nhớ vào đâu trước.

_FUNCTION_SPLIT_RE = re.compile(r"[,;\n]+")


def parse_function_names(text) -> list[str]:
    """Ô nhập nhiều dòng → danh sách tên function.

    Nhận cả xuống dòng lẫn dấu phẩy/chấm phẩy để dán thẳng từ Excel vào cũng
    được. Bỏ tên trùng (không phân biệt hoa/thường), giữ nguyên thứ tự đã gõ.
    """
    out, seen = [], set()
    for part in _FUNCTION_SPLIT_RE.split(str(text or "")):
        name = part.strip()
        if name and name.lower() not in seen:
            seen.add(name.lower())
            out.append(name)
    return out


def list_functions(department_id=None):
    """Nhóm chức năng, kèm tên phòng ban. `department_id` = None → lấy tất cả."""
    sql = ("SELECT f.*, d.department_name FROM functions f "
           "LEFT JOIN departments d ON d.department_id = f.department_id")
    args = []
    if department_id is not None:
        sql += " WHERE f.department_id = ?"
        args.append(department_id)
    sql += " ORDER BY d.department_name, f.function_name"
    with get_connection() as conn:
        return conn.execute(sql, args).fetchall()


def list_function_names() -> list[str]:
    """Tên mọi nhóm chức năng — dùng để kiểm tra cột "Function (Common)" lúc
    import nhân viên."""
    with get_connection() as conn:
        return [r[0] for r in conn.execute(
            "SELECT function_name FROM functions "
            "WHERE TRIM(COALESCE(function_name, '')) <> '' "
            "ORDER BY function_name")]


def department_functions_text(department_id) -> str:
    """Các nhóm chức năng của một phòng ban, nối bằng ", "."""
    return ", ".join(r["function_name"] for r in list_functions(department_id)
                     if r["function_name"])


def replace_department_functions(department_id, names) -> None:
    """Đặt lại danh sách nhóm chức năng của một phòng ban cho khớp `names`.

    Chỉ đụng phần chênh lệch: tên mới thì thêm, tên bị xóa khỏi ô nhập thì xóa
    bản ghi, tên còn nguyên thì GIỮ id cũ (chỉ cập nhật lại cách viết hoa
    thường nếu người dùng sửa). Nhờ vậy sửa một dòng trong ô nhập không xóa
    trắng rồi tạo lại cả cụm — `description` của các function khác vẫn còn.
    """
    wanted = {n.lower(): n for n in names}
    with get_connection() as conn:
        current = conn.execute(
            "SELECT function_id, function_name FROM functions WHERE department_id = ?",
            (department_id,)).fetchall()
        for row in current:
            low = (row["function_name"] or "").strip().lower()
            if low not in wanted:
                conn.execute("DELETE FROM functions WHERE function_id = ?",
                             (row["function_id"],))
                continue
            if wanted[low] != row["function_name"]:
                _update_conn(conn, "functions", FUNCTION_FIELDS, row["function_id"],
                             {"function_name": wanted[low]})
            wanted.pop(low)
        for name in wanted.values():
            _insert_conn(conn, "functions", FUNCTION_FIELDS,
                         {"department_id": department_id, "function_name": name})


def list_employee_types():
    with get_connection() as conn:
        return conn.execute("SELECT * FROM employee_types ORDER BY code").fetchall()


def list_employee_type_codes() -> list[str]:
    """Chỉ lấy danh sách mã (WC, WCA…) — tiện đổ vào ô chọn ở giao diện."""
    return [r["code"] for r in list_employee_types() if r["code"]]


def get_employee_type(type_id):
    return _get("employee_types", type_id)


def insert_employee_type(data: dict) -> int:
    return _insert("employee_types", EMPLOYEE_TYPE_FIELDS, data)


def update_employee_type(type_id, data: dict) -> None:
    _update("employee_types", EMPLOYEE_TYPE_FIELDS, type_id, data)


def delete_employee_type(type_id) -> None:
    _delete("employee_types", type_id)


def list_cost_centers(group_function: str = ""):
    """Danh sách cost center, lọc tùy chọn theo Group Function (VNPlant/Corporate/R&D)."""
    sql = "SELECT * FROM cost_centers"
    params: list = []
    if group_function:
        sql += " WHERE group_function = ?"
        params.append(group_function)
    sql += " ORDER BY code"
    with get_connection() as conn:
        return conn.execute(sql, params).fetchall()


def list_cost_center_codes(group_function: str = "") -> list[str]:
    return [r["code"] for r in list_cost_centers(group_function) if r["code"]]


def get_cost_center(cost_center_id):
    return _get("cost_centers", cost_center_id)


def insert_cost_center(data: dict) -> int:
    return _insert("cost_centers", COST_CENTER_FIELDS, data)


def update_cost_center(cost_center_id, data: dict) -> None:
    _update("cost_centers", COST_CENTER_FIELDS, cost_center_id, data)


def delete_cost_center(cost_center_id) -> None:
    _delete("cost_centers", cost_center_id)


def list_levels():
    """Cấp bậc theo thứ tự sort_order (dòng chưa đặt thứ tự xếp xuống cuối)."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM levels "
            "ORDER BY COALESCE(sort_order, 9999), level_name").fetchall()


def list_level_names() -> list[str]:
    """Tên cấp bậc để đổ vào ô chọn."""
    return [r["level_name"] for r in list_levels() if r["level_name"]]


def get_level(level_id):
    return _get("levels", level_id)


def insert_level(data: dict) -> int:
    return _insert("levels", LEVEL_FIELDS, data)


def update_level(level_id, data: dict) -> None:
    _update("levels", LEVEL_FIELDS, level_id, data)


def delete_level(level_id) -> None:
    _delete("levels", level_id)


# ───────────────── DANH MỤC MỘT CỘT (code_lists) ─────────────────────────
# Nhiều danh mục "chỉ có một cột giá trị" nằm chung một bảng, phân biệt bằng
# `type` (xem cv_schema.CODE_LIST_TYPES). Một màn hình + một ô chọn type phục
# vụ hết, thay vì nhân bản y hệt CRUD cho mỗi danh mục một lần.

def list_code_lists(code_type: str = ""):
    """Giá trị của một danh mục (hoặc tất cả nếu bỏ trống `code_type`), theo
    sort_order — dòng chưa đặt thứ tự xếp xuống cuối."""
    sql = "SELECT * FROM code_lists"
    args = []
    if code_type:
        sql += " WHERE type = ?"
        args.append(code_type)
    sql += " ORDER BY type, COALESCE(sort_order, 9999), value"
    with get_connection() as conn:
        return conn.execute(sql, args).fetchall()


def list_code_values(code_type: str) -> list[str]:
    """Các giá trị của MỘT danh mục — đổ vào dropdown và kiểm tra lúc import."""
    return [r["value"] for r in list_code_lists(code_type) if r["value"]]


def get_code_list(code_list_id):
    return _get("code_lists", code_list_id)


def insert_code_list(data: dict) -> int:
    return _insert("code_lists", CODE_LIST_FIELDS, data)


def update_code_list(code_list_id, data: dict) -> None:
    _update("code_lists", CODE_LIST_FIELDS, code_list_id, data)


def delete_code_list(code_list_id) -> None:
    _delete("code_lists", code_list_id)


# ───────────────────────────── KỸ NĂNG (skills) ──────────────────────────

def list_skills():
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM skills ORDER BY category, name").fetchall()


def get_skill(skill_id):
    return _get("skills", skill_id)


def insert_skill(data: dict) -> int:
    return _insert("skills", SKILL_FIELDS, data)


def update_skill(skill_id, data: dict) -> None:
    _update("skills", SKILL_FIELDS, skill_id, data)


def delete_skill(skill_id) -> None:
    _delete("skills", skill_id)


def _skill_key(text) -> str:
    """Chuẩn hóa tên kỹ năng để so khớp: bỏ hoa/thường, khoảng trắng, dấu câu.

    "Node.js" · "node js" · "NodeJS" → "nodejs".
    """
    return re.sub(r"[^a-z0-9+#]", "", str(text or "").lower())


def skill_lookup() -> dict[str, int]:
    """Bảng tra {tên đã chuẩn hóa → skill_id}, gồm cả tên chính lẫn `aliases`."""
    table: dict[str, int] = {}
    for row in list_skills():
        sid = row["skill_id"]
        names = [row["name"] or ""] + str(row["aliases"] or "").split(";")
        for name in names:
            key = _skill_key(name)
            if key:
                table.setdefault(key, sid)
    return table


def resolve_skill(raw_name, lookup=None, create=False):
    """Tra một tên kỹ năng thô về skill_id (None nếu chưa có trong danh mục).

    `create=True` thì tự thêm vào danh mục `skills` khi chưa có — dùng lúc quét
    CV để danh mục tự lớn dần theo dữ liệu thật.
    """
    key = _skill_key(raw_name)
    if not key:
        return None
    table = skill_lookup() if lookup is None else lookup
    if key in table:
        return table[key]
    if not create:
        return None
    sid = insert_skill({"name": " ".join(str(raw_name).split())})
    table[key] = sid
    return sid


# ───────────────────────── MẪU MAIL (mail_templates) ─────────────────────

# Hậu tố đặt cho bản sao khi bấm Duplicate ở màn hình Mail templates.
_COPY_SUFFIX = "_copy"


def list_mail_templates(template_type: str = ""):
    """Danh sách mẫu mail, lọc tùy chọn theo loại (MAIL_TEMPLATE_TYPE_CHOICES)."""
    sql = "SELECT * FROM mail_templates"
    params: list = []
    if template_type:
        sql += " WHERE type = ?"
        params.append(template_type)
    sql += " ORDER BY type, name"
    with get_connection() as conn:
        return conn.execute(sql, params).fetchall()


def get_mail_template(template_id):
    return _get("mail_templates", template_id)


def insert_mail_template(data: dict) -> int:
    return _insert("mail_templates", MAIL_TEMPLATE_FIELDS, data)


def update_mail_template(template_id, data: dict) -> None:
    _update("mail_templates", MAIL_TEMPLATE_FIELDS, template_id, data)


def delete_mail_template(template_id) -> None:
    _delete("mail_templates", template_id)


def _copy_template_name(name: str, existing: set[str]) -> str:
    """Tên cho bản sao: '<tên>_copy'; đã có rồi thì thêm số ('_copy2', '_copy3'…).

    `existing` là tập tên đang có (đã hạ hoa/thường + strip) để so trùng.
    """
    base = (name or "").strip() + _COPY_SUFFIX
    if base.lower() not in existing:
        return base
    i = 2
    while f"{base}{i}".lower() in existing:
        i += 1
    return f"{base}{i}"


def duplicate_mail_template(template_id) -> int:
    """Nhân bản 1 mẫu mail: chép nguyên nội dung, tên thêm hậu tố '_copy'.

    Trả về id bản mới, hoặc 0 nếu không tìm thấy mẫu gốc.
    """
    row = _get("mail_templates", template_id)
    if row is None:
        return 0
    with get_connection() as conn:
        existing = {(r["name"] or "").strip().lower()
                    for r in conn.execute("SELECT name FROM mail_templates")}
    data = {f: row[f] for f in MAIL_TEMPLATE_FIELDS}
    data["name"] = _copy_template_name(row["name"], existing)
    return _insert("mail_templates", MAIL_TEMPLATE_FIELDS, data)


# ═════════════════════════════ VỊ TRÍ TUYỂN DỤNG ════════════════════════

# Danh sách vị trí trả kèm TÊN của 3 mẫu mail để bảng hiển thị chữ thay vì id.
_POSITION_SELECT = (
    "SELECT p.*, d.department_name, "
    "       t1.name AS mail_template_r1_name, "
    "       t2.name AS mail_template_r2_name, "
    "       t3.name AS mail_template_r3_name "
    "FROM positions p "
    "LEFT JOIN departments d     ON d.department_id = p.department_id "
    "LEFT JOIN mail_templates t1 ON t1.mail_template_id = p.mail_template_r1_id "
    "LEFT JOIN mail_templates t2 ON t2.mail_template_id = p.mail_template_r2_id "
    "LEFT JOIN mail_templates t3 ON t3.mail_template_id = p.mail_template_r3_id "
)


def list_positions():
    with get_connection() as conn:
        return conn.execute(
            _POSITION_SELECT + "ORDER BY p.position_title").fetchall()


def get_position(pos_id):
    return _get("positions", pos_id)


def insert_position(data: dict) -> int:
    return _insert("positions", POSITION_FIELDS, data)


def update_position(pos_id, data: dict) -> None:
    _update("positions", POSITION_FIELDS, pos_id, data)


def delete_position(pos_id) -> None:
    _delete("positions", pos_id)


# ───────────────── YÊU CẦU BÓC TÁCH TỪ JD (position_requirements) ────────

def file_hash(path) -> str:
    """Băm MD5 nội dung một file → nhận diện file trùng dù đã đổi tên.

    Trả về "" nếu không đọc được file.
    """
    try:
        with open(path, "rb") as fh:
            h = hashlib.md5()
            for chunk in iter(lambda: fh.read(1 << 20), b""):
                h.update(chunk)
        return h.hexdigest()
    except OSError:
        return ""


def text_hash(text) -> str:
    """Băm MD5 một chuỗi (dùng cho nội dung JD đã trích xuất)."""
    return hashlib.md5(str(text or "").encode("utf-8", "ignore")).hexdigest()


def get_position_requirements(position_id, jd_hash=""):
    """Bản bóc tách JD của một vị trí.

    Truyền `jd_hash` thì chỉ trả về bản khớp đúng nội dung JD hiện tại (JD đã
    sửa → không khớp → bên gọi biết là phải bóc lại). Không truyền thì trả bản
    mới nhất.
    """
    sql = "SELECT * FROM position_requirements WHERE position_id = ?"
    params: list = [position_id]
    if jd_hash:
        sql += " AND jd_hash = ?"
        params.append(jd_hash)
    sql += " ORDER BY requirement_id DESC LIMIT 1"
    with get_connection() as conn:
        return conn.execute(sql, params).fetchone()


def save_position_requirements(data: dict) -> int:
    """Ghi bản bóc tách JD. Cùng (position_id, jd_hash) thì ghi đè bản cũ."""
    data = dict(data)
    data.setdefault("parsed_at", _now())
    existing = get_position_requirements(data.get("position_id"),
                                         data.get("jd_hash") or "")
    if existing is not None and data.get("jd_hash"):
        _update("position_requirements", POSITION_REQUIREMENT_FIELDS,
                existing["requirement_id"], data)
        return existing["requirement_id"]
    return _insert("position_requirements", POSITION_REQUIREMENT_FIELDS, data)


# ═══════════════════════════════ ỨNG VIÊN ═══════════════════════════════

# Các cột TEXT được ô tìm kiếm toàn văn quét qua. KHÔNG gồm các cột NHẬN XÉT dài
# (profile_summary, cv_text) — gõ 1–2 từ là dòng nào cũng khớp, gây nhiễu.
CANDIDATE_SEARCH_FIELDS = [
    "c.full_name", "c.email", "c.phone", "c.address", "c.city",
    "c.current_title", "c.industry", "c.education", "c.major",
    "c.skills_text", "c.source", "c.note",
]

# ─────────────── NĂM TUYỂN DỤNG (Year) & BATCH CỦA MỘT ĐƠN ───────────────
#
# HR đánh số batch lại từ 1 mỗi năm, nên batch chỉ có nghĩa khi đi kèm năm. Quy
# tắc tính nằm DUY NHẤT ở các hàm dưới đây; cột Year/Batch, bộ lọc và danh sách
# lựa chọn đều sinh SQL từ đây. Chỉ tính lúc truy vấn, không lưu cột nào.
#
#   Year  = năm của applications.applied_at; trống/sai dạng → năm received_at
#           của CV của đơn (đơn không có cv_id thì CV mới nhất) → năm
#           candidates.first_seen_at. Ứng viên chưa có đơn: CV mới nhất →
#           first_seen_at. Không xác định được → NULL.
#   Batch = candidate_cvs.batch của CV nói trên; để NULL khi Year của đơn LỚN
#           HƠN năm nhận CV đó (đơn mới dùng lại CV cũ — số batch thuộc đợt của
#           năm trước).
#
# Các hàm nhận BÍ DANH bảng: `app` = applications (NULL được — ứng viên chưa có
# đơn), `cv` = candidate_cvs nối theo COALESCE(app.cv_id, c.latest_cv_id),
# `cand` = candidates.

def _sql_year_of(expr: str) -> str:
    """Năm (INTEGER) của một cột ngày dạng yyyy-mm-dd (có thể kèm giờ); sai dạng → NULL."""
    return (f"(CASE WHEN {expr} GLOB '[0-9][0-9][0-9][0-9]-[0-9][0-9]-[0-9][0-9]*'"
            f" AND date(substr({expr}, 1, 10)) IS NOT NULL"
            f" THEN CAST(substr({expr}, 1, 4) AS INTEGER) END)")


def _sql_period_year(app: str = "a", cv: str = "acv", cand: str = "c") -> str:
    """Biểu thức Year của đơn `app` (xem quy tắc ở trên)."""
    return (f"COALESCE({_sql_year_of(app + '.applied_at')}, "
            f"{_sql_year_of(cv + '.received_at')}, "
            f"{_sql_year_of(cand + '.first_seen_at')})")


def _sql_period_batch(app: str = "a", cv: str = "acv", cand: str = "c") -> str:
    """Biểu thức Batch của đơn `app` (xem quy tắc ở trên)."""
    return (f"(CASE WHEN {_sql_period_year(app, cv, cand)} > "
            f"{_sql_year_of(cv + '.received_at')} THEN NULL ELSE {cv}.batch END)")


def _sql_cv_join(app: str, cv: str, cand: str = "c") -> str:
    """LEFT JOIN bản CV dùng để tính Year/Batch của đơn `app`."""
    return (f"LEFT JOIN candidate_cvs {cv} "
            f"ON {cv}.cv_id = COALESCE({app}.cv_id, {cand}.latest_cv_id)")


# Mọi "kỳ" có thể hiện trên bảng: mỗi đơn một dòng, ứng viên chưa có đơn một
# dòng (a.* NULL) — nguồn cho danh sách lựa chọn Year/Batch.
_PERIOD_FROM = f"""
FROM candidates c
LEFT JOIN applications a ON a.candidate_id = c.candidate_id
{_sql_cv_join("a", "acv")}
"""


def _period_conds(years, batches, app: str, cv: str):
    """Điều kiện SQL (mở đầu "AND") + tham số cho bộ lọc Year và Batch.

    `years`: các năm đã tick (khớp MỘT trong số đó). `batches`: các cặp
    (year, batch) đã tick — so theo CẶP, chọn 2026·5 và 2027·1 không kéo theo
    2026·1 hay 2027·5. Danh sách rỗng = không lọc.
    """
    conds, params = [], []
    year = _sql_period_year(app, cv)
    if years:
        conds.append(f"AND {year} IN ({','.join('?' * len(years))})")
        params += [int(y) for y in years]
    if batches:
        batch = _sql_period_batch(app, cv)
        conds.append("AND (" + " OR ".join(
            f"({year} = ? AND {batch} = ?)" for _ in batches) + ")")
        for y, b in batches:
            params += [int(y), int(b)]
    return conds, params


def _candidate_select(app_filter: str = "") -> str:
    """Câu SELECT một dòng = một ứng viên + MỘT đơn ứng tuyển + lượt AI chấm.

    Đơn được chọn = đơn MỚI NHẤT thỏa `app_filter` (điều kiện SQL trên bí danh
    `x` = applications, `xp` = positions của đơn đó, `xc` = CV dùng tính
    Year/Batch của đơn đó, mở đầu bằng "AND"). Không truyền điều kiện thì là đơn
    mới nhất. Lọc theo vị trí/bộ phận/trạng thái/năm/batch phải đặt ở đây chứ
    không ở WHERE ngoài: một người có đơn A (cũ) và đơn B (mới), lọc A thì phải
    ra đơn A, không phải loại người đó vì đơn mới nhất là B.

    Ứng viên chưa có đơn nào vẫn có dòng (các cột của đơn để trống). Điểm AI lấy
    lượt chấm của chính đơn đang hiện; chưa có thì lượt mới nhất cùng vị trí.
    Year/Batch theo CV của đơn đang hiện (`acv`); link file CV (`cv_file_path`)
    vẫn là bản CV mới nhất.
    """
    return f"""
SELECT c.*,
       a.application_id, a.position_id, a.status, a.final_status,
       a.applied_at, a.origin, a.phone_screen_date,
       a.source AS application_source, a.note AS application_note,
       p.position_title, p.department_id, d.department_name,
       {_sql_period_year()} AS year, {_sql_period_batch()} AS batch,
       cv.received_at, cv.file_path AS cv_file_path,
       e.ai_score, e.rule_score, e.evaluated_at,
       e.summary AS fit_summary, e.strengths, e.weaknesses,
       (SELECT COUNT(*) FROM applications x WHERE x.candidate_id = c.candidate_id)
           AS application_count,
       -- Ai sửa hồ sơ này gần nhất (DB dùng chung giữa nhiều người) — đổi id ra
       -- tên ngay trong câu truy vấn để màn hình khỏi phải tra bảng `users`.
       (SELECT COALESCE(u.display_name, u.windows_login) FROM users u
         WHERE u.user_id = c.updated_by) AS updated_by_name
FROM candidates c
LEFT JOIN applications a ON a.application_id = (
        SELECT x.application_id FROM applications x
        LEFT JOIN positions xp ON xp.position_id = x.position_id
        {_sql_cv_join("x", "xc")}
        WHERE x.candidate_id = c.candidate_id {app_filter}
        ORDER BY COALESCE(x.applied_at, '') DESC, x.application_id DESC LIMIT 1)
LEFT JOIN positions p     ON p.position_id = a.position_id
LEFT JOIN departments d   ON d.department_id = p.department_id
LEFT JOIN candidate_cvs cv ON cv.cv_id = COALESCE(c.latest_cv_id, a.cv_id)
{_sql_cv_join("a", "acv")}
LEFT JOIN candidate_evaluations e ON e.evaluation_id = COALESCE(
        (SELECT y.evaluation_id FROM candidate_evaluations y
          WHERE y.application_id = a.application_id
          ORDER BY COALESCE(y.evaluated_at, '') DESC, y.evaluation_id DESC LIMIT 1),
        (SELECT y.evaluation_id FROM candidate_evaluations y
          WHERE y.candidate_id = c.candidate_id
            AND (a.position_id IS NULL OR y.position_id = a.position_id)
          ORDER BY COALESCE(y.evaluated_at, '') DESC, y.evaluation_id DESC LIMIT 1))
"""


# Đơn mới nhất của mỗi ứng viên (không lọc).
_CANDIDATE_SELECT = _candidate_select()


def list_years() -> list[int]:
    """Các năm tuyển dụng (Year) đang có dữ liệu, mới nhất trước."""
    with get_connection() as conn:
        rows = conn.execute(
            f"SELECT DISTINCT {_sql_period_year()} AS y {_PERIOD_FROM} "
            "ORDER BY y DESC").fetchall()
    return [r["y"] for r in rows if r["y"] is not None]


def list_year_batches(years=(), position_id=None) -> list[tuple[int, int]]:
    """Các cặp (year, batch) đang có, trong các năm `years` (rỗng = mọi năm) và
    vị trí `position_id` (None = mọi vị trí). Năm mới trước, trong năm thì số
    batch lớn trước. Cặp thiếu năm hoặc thiếu batch bị bỏ."""
    year, batch = _sql_period_year(), _sql_period_batch()
    sql = [f"SELECT DISTINCT {year} AS y, {batch} AS b {_PERIOD_FROM} WHERE 1=1"]
    params: list = []
    if years:
        sql.append(f"AND {year} IN ({','.join('?' * len(years))})")
        params += [int(y) for y in years]
    if position_id:
        sql.append("AND a.position_id = ?")
        params.append(position_id)
    sql.append("ORDER BY y DESC, b DESC")
    with get_connection() as conn:
        rows = conn.execute(" ".join(sql), params).fetchall()
    return [(r["y"], r["b"]) for r in rows
            if r["y"] is not None and r["b"] is not None]


def application_year(application_id):
    """Year của một đơn theo quy tắc chung (None nếu không xác định được)."""
    with get_connection() as conn:
        row = conn.execute(
            f"SELECT {_sql_period_year()} AS y FROM applications a "
            "JOIN candidates c ON c.candidate_id = a.candidate_id "
            f"{_sql_cv_join('a', 'acv')} WHERE a.application_id = ?",
            (application_id,)).fetchone()
    return row["y"] if row is not None else None


def search_candidates(keyword: str = "", position_id=None, status: str = "",
                      department_id=None, pool_status: str = "",
                      years=(), batches=()):
    """Tìm ứng viên — một dòng = một người, kèm MỘT đơn ứng tuyển.

    Từ khóa tách theo khoảng trắng → mỗi từ (token) phải khớp ÍT NHẤT một cột
    text (LIKE, khớp chuỗi con); các token ghép AND với nhau.

    Vị trí / bộ phận / trạng thái / năm / batch lọc ở cấp ĐƠN: dòng hiện đơn mới
    nhất khớp TẤT CẢ các điều kiện đó, người không có đơn nào khớp thì bị loại.
    `years` là các năm đã tick, `batches` các cặp (year, batch) đã tick — trong
    một bộ lọc chỉ cần khớp MỘT giá trị. Không lọc theo đơn thì hiện đơn mới
    nhất. Mọi thao tác trên dòng áp lên `application_id` của đơn đang hiện.

    Ứng viên CHƯA CÓ ĐƠN NÀO: bị loại khi lọc vị trí/bộ phận/trạng thái; khi chỉ
    lọc năm/batch thì xét theo Year/Batch của chính họ (CV mới nhất, ngày vào pool).
    """
    app_conds, app_params = [], []
    if position_id:
        app_conds.append("AND x.position_id = ?")
        app_params.append(position_id)
    if department_id:
        app_conds.append("AND xp.department_id = ?")
        app_params.append(department_id)
    if status:
        app_conds.append("AND x.status = ?")
        app_params.append(status)
    period_conds, period_params = _period_conds(years, batches, "x", "xc")
    # Tham số của điều kiện chọn đơn nằm trong JOIN, đứng TRƯỚC WHERE trong câu
    # SQL → phải đứng trước trong danh sách tham số.
    sql = [_candidate_select(" ".join(app_conds + period_conds)), "WHERE 1=1"]
    params: list = app_params + period_params
    if app_conds:
        sql.append("AND a.application_id IS NOT NULL")
    elif period_conds:
        own_conds, own_params = _period_conds(years, batches, "a", "acv")
        sql.append("AND (a.application_id IS NOT NULL OR (NOT EXISTS ("
                   "SELECT 1 FROM applications z WHERE z.candidate_id = c.candidate_id) "
                   + " ".join(own_conds) + "))")
        params += own_params
    kw = (keyword or "").strip()
    if kw:
        ors = " OR ".join(f"{col} LIKE ?" for col in CANDIDATE_SEARCH_FIELDS)
        for token in kw.split():
            sql.append(f"AND ({ors})")
            params += [f"%{token}%"] * len(CANDIDATE_SEARCH_FIELDS)
    if pool_status:
        sql.append("AND c.pool_status = ?")
        params.append(pool_status)
    sql.append("ORDER BY c.candidate_id DESC")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def get_candidate(candidate_id):
    return _get("candidates", candidate_id)


def get_candidate_full(candidate_id, application_id=None):
    """Ứng viên kèm một đơn & điểm AI (giống dòng trong bảng).

    Truyền `application_id` thì lấy đúng đơn đó (đơn đang hiện trên bảng), không
    truyền thì đơn mới nhất.
    """
    if application_id:
        sql = _candidate_select("AND x.application_id = ?") + " WHERE c.candidate_id = ?"
        params = (application_id, candidate_id)
    else:
        sql = _CANDIDATE_SELECT + " WHERE c.candidate_id = ?"
        params = (candidate_id,)
    with get_connection() as conn:
        return conn.execute(sql, params).fetchone()


def insert_candidate(data: dict) -> int:
    data = dict(data)
    data.setdefault("pool_status", cv_schema.POOL_STATUS_DEFAULT)
    data.setdefault("first_seen_at", _now())
    with get_connection() as conn:
        cid = _insert_conn(conn, "candidates", CANDIDATE_FIELDS, data)
        _sync_fts(conn, cid)
    return cid


def update_candidate(candidate_id, data: dict) -> None:
    with get_connection() as conn:
        _update_conn(conn, "candidates", CANDIDATE_FIELDS, candidate_id, data)
        _sync_fts(conn, candidate_id)


def set_candidate_source(candidate_id, source: str, application_id=None) -> None:
    """Ghi NƠI CUNG CẤP CV (Itviec, VietnamWorks…) cho một ứng viên.

    Cột `source` có ở ba bảng và mô tả cùng một sự việc dưới ba góc: ứng viên
    biết đến từ đâu · đơn này đến từ đâu · bản CV này lấy ở đâu. Chúng phải khớp
    nhau, nếu không mỗi màn hình lại đọc ra một giá trị khác — nên ghi cả ba
    trong một lượt:

      • `candidates.source`
      • `applications.source` của đơn `application_id` (đơn đang hiển thị trên
        bảng); bỏ trống thì không đụng tới đơn nào
      • `candidate_cvs.source` của bản CV mới nhất (`candidates.latest_cv_id`)

    AI quét CV không suy ra được thông tin này (quét cả thư mục thì không biết
    file lấy từ sàn nào) nên đây là chỗ duy nhất điền — bằng tay.
    """
    source = (source or "").strip()
    now = _now()
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "candidates")
        conn.execute(
            f"UPDATE candidates SET source = ?, updated_at = ?{by} "
            "WHERE candidate_id = ?", [source, now] + by_params + [candidate_id])
        if application_id:
            by, by_params = _audit_update(conn, "applications")
            conn.execute(
                f"UPDATE applications SET source = ?, updated_at = ?{by} "
                "WHERE application_id = ?",
                [source, now] + by_params + [application_id])
        by, by_params = _audit_update(conn, "candidate_cvs")
        conn.execute(
            f"UPDATE candidate_cvs SET source = ?, updated_at = ?{by} WHERE cv_id = "
            "(SELECT latest_cv_id FROM candidates WHERE candidate_id = ?)",
            [source, now] + by_params + [candidate_id])


def delete_candidate(candidate_id) -> None:
    """Xóa ứng viên và MỌI dữ liệu con (CV, kinh nghiệm, đơn, phỏng vấn, lịch sử).

    Không có khóa ngoại nên phải tự dọn, nếu không sẽ còn lại dữ liệu mồ côi.
    """
    with get_connection() as conn:
        app_ids = [r[0] for r in conn.execute(
            "SELECT application_id FROM applications WHERE candidate_id = ?",
            (candidate_id,))]
        if app_ids:
            ph = ", ".join("?" for _ in app_ids)
            conn.execute(
                "DELETE FROM interview_feedbacks WHERE interview_id IN "
                f"(SELECT interview_id FROM interviews WHERE application_id IN ({ph}))",
                app_ids)
        for table in ("interviews", "applications", "candidate_activities",
                      "candidate_evaluations", "candidate_skills",
                      "candidate_experiences", "candidate_cvs"):
            conn.execute(f"DELETE FROM {table} WHERE candidate_id = ?", (candidate_id,))
        conn.execute("DELETE FROM candidates WHERE candidate_id = ?", (candidate_id,))
        _delete_fts(conn, candidate_id)


def count_candidates() -> int:
    with get_connection() as conn:
        return conn.execute("SELECT COUNT(*) FROM candidates").fetchone()[0]


# Số chữ số tối thiểu của một SĐT đem đi so trùng — ngắn hơn là rác AI/regex
# đọc nhầm, so vào dễ khớp bừa.
_PHONE_MATCH_MIN_DIGITS = 8


def normalize_email(value) -> str:
    """Email để so trùng: bỏ khoảng trắng, chữ thường."""
    return "".join(str(value or "").split()).lower()


def normalize_phone(value) -> str:
    """SĐT để so trùng: chỉ giữ chữ số, coi +84 / 84 / 0084 đầu số là 0.

    "+84 912.345.678", "84912345678", "0912-345-678" → "0912345678". Chỉ dùng để
    SO SÁNH, không ghi đè SĐT đang lưu.
    """
    digits = re.sub(r"\D", "", str(value or ""))
    if digits.startswith("0084"):
        digits = digits[2:]
    if digits.startswith("84") and len(digits) in (11, 12):
        digits = "0" + digits[2:]
    elif len(digits) == 9 and not digits.startswith("0"):
        digits = "0" + digits       # quên số 0 đầu ("912 345 678")
    return digits


def _phone_keys(value) -> set:
    """Mọi SĐT trong một ô (ô có thể ghi nhiều số "a; b"), đã chuẩn hóa."""
    keys = set()
    for part in re.split(r"[;,/]+", str(value or "")):
        key = normalize_phone(part)
        if len(key) >= _PHONE_MATCH_MIN_DIGITS:
            keys.add(key)
    return keys


def contact_index() -> dict:
    """Chỉ mục email/SĐT của cả pool để so trùng nhiều lần mà chỉ đọc DB một lần.

    {"rows": {candidate_id: Row}, "email": {email: {id…}}, "phone": {sđt: {id…}}}.
    SĐT phải chuẩn hóa trước khi so nên không so được bằng SQL — đọc hết về.
    """
    with get_connection() as conn:
        rows = conn.execute(
            "SELECT candidate_id, full_name, email, phone, pool_status "
            "FROM candidates").fetchall()
    index = {"rows": {}, "email": {}, "phone": {}}
    for r in rows:
        cid = r["candidate_id"]
        index["rows"][cid] = r
        email = normalize_email(r["email"])
        if email:
            index["email"].setdefault(email, set()).add(cid)
        for key in _phone_keys(r["phone"]):
            index["phone"].setdefault(key, set()).add(cid)
    return index


def match_contacts(email=None, phone=None, index=None, exclude_id=None):
    """Người trong pool trùng email hoặc SĐT → [(Row, ["Email", "Phone"])].

    Email so không phân biệt hoa/thường; SĐT so theo dạng chuẩn hóa
    (`normalize_phone`). `index` lấy từ `contact_index()` khi cần so nhiều lần.
    Xếp theo candidate_id tăng dần (người vào pool trước đứng trước).
    """
    index = index if index is not None else contact_index()
    reasons: dict = {}
    key = normalize_email(email)
    for cid in (index["email"].get(key, ()) if key else ()):
        reasons.setdefault(cid, []).append("Email")
    for key in _phone_keys(phone):
        for cid in index["phone"].get(key, ()):
            if "Phone" not in reasons.setdefault(cid, []):
                reasons[cid].append("Phone")
    return [(index["rows"][cid], reasons[cid])
            for cid in sorted(reasons) if cid != exclude_id]


def find_duplicates(email=None, phone=None, exclude_id=None):
    """Ứng viên đã có trong DB trùng email hoặc SĐT (xem `match_contacts`).

    Không truyền gì (hoặc cả hai đều rỗng) thì trả về [].
    """
    return [row for row, _reasons in
            match_contacts(email, phone, exclude_id=exclude_id)]


# ───────────────────── TÌM KIẾM TOÀN VĂN (candidates_fts) ────────────────

def _sync_fts(conn, candidate_id) -> None:
    """Ghi lại dòng FTS của một ứng viên (xóa cũ → chèn mới). Lỗi thì bỏ qua."""
    if not FTS_AVAILABLE:
        return
    try:
        conn.execute("DELETE FROM candidates_fts WHERE candidate_id = ?",
                     (candidate_id,))
        conn.execute("""
            INSERT INTO candidates_fts
                (candidate_id, full_name, current_title, skills_text,
                 profile_summary, cv_text)
            SELECT c.candidate_id, c.full_name, c.current_title, c.skills_text,
                   c.profile_summary, COALESCE(cv.cv_text, '')
            FROM candidates c
            LEFT JOIN candidate_cvs cv ON cv.cv_id = c.latest_cv_id
            WHERE c.candidate_id = ?""", (candidate_id,))
    except sqlite3.Error:
        pass


def _delete_fts(conn, candidate_id) -> None:
    if not FTS_AVAILABLE:
        return
    try:
        conn.execute("DELETE FROM candidates_fts WHERE candidate_id = ?",
                     (candidate_id,))
    except sqlite3.Error:
        pass


def search_fts(query: str, limit: int = 200):
    """Tìm toàn văn (BM25) trên hồ sơ + nội dung CV. Trả [] nếu không có FTS5."""
    q = " ".join(str(query or "").split())
    if not q or not FTS_AVAILABLE:
        return []
    try:
        with get_connection() as conn:
            return conn.execute(
                "SELECT candidate_id, bm25(candidates_fts) AS rank "
                "FROM candidates_fts WHERE candidates_fts MATCH ? "
                "ORDER BY rank LIMIT ?", (q, limit)).fetchall()
    except sqlite3.Error:
        return []


# ═══════════════════ CÁC BẢN CV THEO THỜI GIAN (candidate_cvs) ══════════

def list_candidate_cvs(candidate_id):
    """Các bản CV của một ứng viên, MỚI NHẤT trước."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM candidate_cvs WHERE candidate_id = ? "
            "ORDER BY COALESCE(received_at, '') DESC, cv_id DESC",
            (candidate_id,)).fetchall()


def get_candidate_cv(cv_id):
    return _get("candidate_cvs", cv_id)


def find_cv_by_hash(hash_value):
    """Bản CV đã quét có cùng mã băm nội dung (None nếu chưa từng quét)."""
    if not hash_value:
        return None
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM candidate_cvs WHERE file_hash = ?",
            (hash_value,)).fetchone()


def add_candidate_cv(candidate_id, data: dict) -> int:
    """Thêm một bản CV và trỏ `candidates.latest_cv_id` sang bản này.

    Ảnh chụp hồ sơ (chức danh, số năm, kỹ năng…) được CHÉP lên bảng `candidates`
    để lọc nhanh — bản gốc theo từng thời điểm vẫn nằm nguyên ở đây.
    """
    data = dict(data)
    data["candidate_id"] = candidate_id
    data.setdefault("received_at", date.today().isoformat())
    with get_connection() as conn:
        cv_id = _insert_conn(conn, "candidate_cvs", CANDIDATE_CV_FIELDS, data)
        snapshot = {k: data[k] for k in PROFILE_SNAPSHOT_FIELDS if k in data}
        snapshot["latest_cv_id"] = cv_id
        _update_conn(conn, "candidates", CANDIDATE_FIELDS, candidate_id, snapshot)
        _sync_fts(conn, candidate_id)
    return cv_id


def set_cv_file_path(candidate_id, path) -> None:
    """Cập nhật đường dẫn file của bản CV mới nhất (khi file bị di chuyển)."""
    with get_connection() as conn:
        row = conn.execute(
            "SELECT latest_cv_id FROM candidates WHERE candidate_id = ?",
            (candidate_id,)).fetchone()
        cv_id = row["latest_cv_id"] if row else None
        if cv_id:
            _update_conn(conn, "candidate_cvs", CANDIDATE_CV_FIELDS, cv_id,
                         {"file_path": path})
        else:
            new_id = _insert_conn(
                conn, "candidate_cvs", CANDIDATE_CV_FIELDS,
                {"candidate_id": candidate_id, "file_path": path,
                 "received_at": date.today().isoformat()})
            _update_conn(conn, "candidates", CANDIDATE_FIELDS, candidate_id,
                         {"latest_cv_id": new_id})


def candidate_cv_path(candidate_id) -> str:
    """Đường dẫn file CV mới nhất của một ứng viên ("" nếu chưa có)."""
    with get_connection() as conn:
        row = conn.execute(
            "SELECT cv.file_path FROM candidates c "
            "LEFT JOIN candidate_cvs cv ON cv.cv_id = c.latest_cv_id "
            "WHERE c.candidate_id = ?", (candidate_id,)).fetchone()
    return (row["file_path"] or "").strip() if row and row["file_path"] else ""


# ════════════ DÒNG THỜI GIAN CÔNG VIỆC (candidate_experiences) ══════════

def list_candidate_experiences(candidate_id, cv_id=None):
    sql = "SELECT * FROM candidate_experiences WHERE candidate_id = ?"
    params: list = [candidate_id]
    if cv_id:
        sql += " AND cv_id = ?"
        params.append(cv_id)
    sql += " ORDER BY COALESCE(sort_order, 999), COALESCE(start_date, '') DESC"
    with get_connection() as conn:
        return conn.execute(sql, params).fetchall()


def replace_candidate_experiences(candidate_id, cv_id, items) -> int:
    """Ghi lại toàn bộ kinh nghiệm bóc từ MỘT bản CV (xóa bản cũ của cv đó).

    `items` là list dict theo CANDIDATE_EXPERIENCE_FIELDS. Trả về số dòng đã ghi.
    """
    with get_connection() as conn:
        conn.execute("DELETE FROM candidate_experiences WHERE cv_id = ?", (cv_id,))
        for i, item in enumerate(items or []):
            row = dict(item)
            row["candidate_id"] = candidate_id
            row["cv_id"] = cv_id
            row.setdefault("sort_order", i)
            _insert_conn(conn, "candidate_experiences",
                         CANDIDATE_EXPERIENCE_FIELDS, row)
    return len(items or [])


# Các dạng ngày hay gặp trong CV — thử lần lượt.
_DATE_FORMATS = ["%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%m/%Y", "%Y/%m", "%Y-%m", "%Y"]


def parse_date(value):
    """Chuỗi ngày (nhiều định dạng) → datetime.date; None nếu không đọc được.

    CV hay chỉ ghi tháng/năm hoặc mỗi năm → quy về ngày 01 của kỳ đó.
    """
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    # Chuỗi datetime đầy đủ ("2026-08-15 09:30:00") → cắt lấy phần ngày.
    try:
        return datetime.strptime(text[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


_ISO_DATETIME_FORMATS = ["%Y-%m-%d", "%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S"]


def is_iso_date(value) -> bool:
    """Chuỗi có phải ngày hợp lệ dạng yyyy-mm-dd (có thể kèm giờ HH:MM[:SS]) không.

    Dùng để chặn ngày nhập tay sai dạng ở các cột mà Year đọc ra (applied_at):
    quy tắc Year chỉ hiểu dạng ISO nên giá trị khác sẽ âm thầm rơi về năm khác.
    """
    text = str(value or "").strip()
    for fmt in _ISO_DATETIME_FORMATS:
        try:
            datetime.strptime(text, fmt)
            return True
        except ValueError:
            continue
    return False


def sync_experience_years(candidate_id, cv_id=None) -> dict:
    """Tính lại số năm kinh nghiệm TỪ DÒNG THỜI GIAN rồi ghi đè ảnh chụp.

    Con số AI tự ước lượng trong CV thường lệch với tổng các khoảng thời gian
    thật (bỏ quên thực tập, cộng nhầm giai đoạn chồng nhau). Dòng thời gian có
    ngày tháng cụ thể nên đáng tin hơn — lấy nó làm chuẩn để bảng danh sách và
    màn hình chi tiết luôn hiện cùng một con số.

    Không có dòng kinh nghiệm nào thì giữ nguyên con số AI đưa.
    """
    years = experience_years(candidate_id)
    if not years["at_cv"]:
        return years
    data = {"years_experience": years["at_cv"]}
    if years["as_of"]:
        data["experience_as_of"] = years["as_of"]
    update_candidate(candidate_id, data)
    if cv_id:
        with get_connection() as conn:
            _update_conn(conn, "candidate_cvs", CANDIDATE_CV_FIELDS, cv_id, data)
    return years


def _merge_spans(spans):
    """Gộp các khoảng thời gian chồng nhau → tổng số ngày làm việc thực tế.

    Làm hai việc cùng lúc ở hai công ty (part-time, freelance) thì KHÔNG cộng
    dồn hai lần.
    """
    spans = sorted((s, e) for s, e in spans if s and e and e > s)
    total, cur_s, cur_e = 0, None, None
    for s, e in spans:
        if cur_e is None:
            cur_s, cur_e = s, e
        elif s <= cur_e:
            cur_e = max(cur_e, e)
        else:
            total += (cur_e - cur_s).days
            cur_s, cur_e = s, e
    if cur_e is not None:
        total += (cur_e - cur_s).days
    return total / 365.25


def experience_years(candidate_id, row=None) -> dict:
    """Số năm kinh nghiệm của một ứng viên — HAI con số, không phải một.

    Trả về dict:
        at_cv  — số năm TẠI THỜI ĐIỂM CV. Chắc chắn đúng: CV nói vậy.
        today  — số năm ƯỚC TÍNH ĐẾN HÔM NAY. Chỉ cộng thêm khoảng từ ngày nhận
                 CV tới nay cho các việc lúc đó đang làm dở — không ai biết họ
                 có nhảy việc hay nghỉ hay không, nên đây là SUY ĐOÁN.
        as_of  — mốc thời gian của con số `at_cv` (chuỗi ngày, "" nếu không rõ).
        stale  — hồ sơ đã cũ quá STALE_PROFILE_MONTHS tháng.

    Ưu tiên tính từ `candidate_experiences` (dòng thời gian công việc); không có
    dòng nào thì lùi về cột `candidates.years_experience` + `experience_as_of`.
    """
    today = date.today()
    rows = list_candidate_experiences(candidate_id)
    snapshot = row if row is not None else get_candidate(candidate_id)

    as_of = None
    if snapshot is not None:
        as_of = parse_date(snapshot["experience_as_of"]
                           if "experience_as_of" in snapshot.keys() else None)

    if rows:
        spans_cv, spans_now = [], []
        for r in rows:
            start = parse_date(r["start_date"])
            if not start:
                continue
            ref = parse_date(r["as_of_date"]) or as_of or today
            end = parse_date(r["end_date"])
            spans_cv.append((start, end or ref))
            spans_now.append((start, end or today))
            if as_of is None or ref > as_of:
                as_of = ref
        at_cv, now = _merge_spans(spans_cv), _merge_spans(spans_now)
    else:
        try:
            at_cv = float(snapshot["years_experience"]) if snapshot is not None \
                and snapshot["years_experience"] not in (None, "") else 0.0
        except (TypeError, ValueError):
            at_cv = 0.0
        gap = ((today - as_of).days / 365.25) if as_of else 0.0
        now = at_cv + max(0.0, gap)

    months = ((today.year - as_of.year) * 12 + today.month - as_of.month) if as_of else 0
    return {
        "at_cv": round(at_cv, 1),
        "today": round(now, 1),
        "as_of": as_of.isoformat() if as_of else "",
        "stale": bool(as_of) and months > cv_schema.STALE_PROFILE_MONTHS,
    }


# ═══════════════ KỸ NĂNG CỦA ỨNG VIÊN (candidate_skills) ════════════════

def list_candidate_skills(candidate_id):
    with get_connection() as conn:
        return conn.execute(
            "SELECT cs.*, s.name AS skill_name, s.category "
            "FROM candidate_skills cs "
            "LEFT JOIN skills s ON s.skill_id = cs.skill_id "
            "WHERE cs.candidate_id = ? "
            "ORDER BY COALESCE(s.name, cs.raw_name)", (candidate_id,)).fetchall()


def replace_candidate_skills(candidate_id, cv_id, names, create_missing=True) -> int:
    """Ghi lại kỹ năng của ứng viên từ danh sách tên thô đọc trong CV.

    Mỗi tên được tra về `skills` (kể cả qua `aliases`); chưa có thì tự thêm vào
    danh mục khi `create_missing`. Chỉ mục duy nhất (candidate_id, skill_id)
    chặn trùng, nên gọi lại nhiều lần vẫn an toàn.
    """
    # Tra danh mục (và thêm kỹ năng mới) TRƯỚC khi mở kết nối ghi: `resolve_skill`
    # tự mở kết nối riêng, gọi lồng trong transaction sẽ bị "database is locked".
    lookup = skill_lookup()
    resolved, seen = [], set()
    for name in names or []:
        raw = " ".join(str(name).split())
        if not raw:
            continue
        sid = resolve_skill(raw, lookup, create=create_missing)
        key = sid if sid is not None else _skill_key(raw)
        if key in seen:
            continue
        seen.add(key)
        resolved.append((raw, sid))

    with get_connection() as conn:
        conn.execute("DELETE FROM candidate_skills WHERE candidate_id = ?",
                     (candidate_id,))
        for raw, sid in resolved:
            _insert_conn(conn, "candidate_skills", CANDIDATE_SKILL_FIELDS, {
                "candidate_id": candidate_id, "skill_id": sid, "cv_id": cv_id,
                "raw_name": raw, "source": "CV",
            })
    return len(resolved)


# ═════════════════════ ĐƠN ỨNG TUYỂN (applications) ═════════════════════

_APPLICATION_SELECT = """
SELECT a.*, c.full_name, c.email, c.phone, c.pool_status,
       p.position_title, p.department_id, d.department_name,
       cv.file_path AS cv_file_path, cv.batch
FROM applications a
LEFT JOIN candidates c    ON c.candidate_id = a.candidate_id
LEFT JOIN positions p     ON p.position_id = a.position_id
LEFT JOIN departments d   ON d.department_id = p.department_id
LEFT JOIN candidate_cvs cv ON cv.cv_id = COALESCE(a.cv_id, c.latest_cv_id)
"""


def list_applications(candidate_id=None, position_id=None, status: str = ""):
    """Danh sách đơn ứng tuyển (mới nhất trước), lọc theo ứng viên / vị trí."""
    sql = [_APPLICATION_SELECT, "WHERE 1=1"]
    params: list = []
    if candidate_id:
        sql.append("AND a.candidate_id = ?")
        params.append(candidate_id)
    if position_id:
        sql.append("AND a.position_id = ?")
        params.append(position_id)
    if status:
        sql.append("AND a.status = ?")
        params.append(status)
    sql.append("ORDER BY COALESCE(a.applied_at, '') DESC, a.application_id DESC")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def get_application(application_id):
    return _get("applications", application_id)


def latest_application(candidate_id, position_id=None):
    """Đơn mới nhất của một ứng viên (tùy chọn: cho đúng một vị trí)."""
    rows = list_applications(candidate_id=candidate_id, position_id=position_id)
    return rows[0] if rows else None


def insert_application(data: dict) -> int:
    data = dict(data)
    data.setdefault("status", cv_schema.CANDIDATE_STATUS_DEFAULT)
    data.setdefault("final_status", cv_schema.FINAL_STATUS_DEFAULT)
    data.setdefault("applied_at", _now())
    data.setdefault("status_changed_at", data["applied_at"])
    return _insert("applications", APPLICATION_FIELDS, data)


def update_application(application_id, data: dict) -> None:
    _update("applications", APPLICATION_FIELDS, application_id, data)


def delete_application(application_id) -> None:
    """Xóa đơn kèm các buổi phỏng vấn & nhận xét của đơn đó."""
    with get_connection() as conn:
        conn.execute(
            "DELETE FROM interview_feedbacks WHERE interview_id IN "
            "(SELECT interview_id FROM interviews WHERE application_id = ?)",
            (application_id,))
        conn.execute("DELETE FROM interviews WHERE application_id = ?",
                     (application_id,))
        conn.execute("DELETE FROM applications WHERE application_id = ?",
                     (application_id,))


# Kết cục khiến đơn coi như đã đóng dù trạng thái chưa tới nhánh dừng.
_CLOSING_FINAL_STATUSES = {"fail", "withdraw", "not proceed"}


def is_application_closed(app) -> bool:
    """Đơn đã ĐÓNG chưa — ứng tuyển lại cùng vị trí thì tạo đơn mới hay dùng lại.

    Đóng khi có MỘT trong ba dấu hiệu (Update feedback đổi trạng thái/kết cục mà
    không ghi `closed_at`, nên không chỉ dựa vào cột đó):
      • có `closed_at`;
      • `status` không còn bước kế tiếp (Not Proceed, Ready To Hire…);
      • `final_status` là Fail / Withdraw / Not proceed.
    """
    def val(key):
        try:
            return str(app[key] or "").strip()
        except (KeyError, IndexError):
            return ""

    if val("closed_at"):
        return True
    status = val("status")
    if status and not cv_schema.candidate_next_status(status):
        return True
    return val("final_status").lower() in _CLOSING_FINAL_STATUSES


def open_application(candidate_id, position_id):
    """Đơn CÒN MỞ mới nhất của (ứng viên, vị trí); None nếu không có."""
    with get_connection() as conn:
        rows = conn.execute(
            "SELECT * FROM applications WHERE candidate_id = ? AND position_id = ? "
            "ORDER BY COALESCE(applied_at, '') DESC, application_id DESC",
            (candidate_id, position_id)).fetchall()
    return next((r for r in rows if not is_application_closed(r)), None)


def open_application_from_other_year(app) -> bool:
    """Đơn `app` (đang mở) có Year KHÁC năm hiện tại không.

    Year không xác định được thì coi như cùng năm (dùng lại đơn).
    """
    year = application_year(app["application_id"]) if app is not None else None
    return year is not None and year != datetime.now().year


def ensure_application(candidate_id, position_id, data: dict | None = None,
                       renew_other_year: bool = False) -> int:
    """Lấy đơn còn mở của (ứng viên, vị trí) — không có thì tạo đơn mới.

    Đơn còn mở thì dùng lại nguyên trạng (không đổi `applied_at`, `cv_id`), nên
    chấm lại CV của một người cho cùng vị trí không sinh thêm đơn. Đơn cũ đã
    đóng (`is_application_closed`) thì tạo đơn mới — tính là apply thêm một lần,
    lịch sử đơn cũ giữ nguyên.

    `renew_other_year=True` (quét một file CV MỚI): đơn còn mở nhưng Year khác
    năm hiện tại cũng tạo đơn mới, đơn cũ giữ nguyên — đợt tuyển năm nay không
    dồn vào đơn của năm trước.
    """
    row = open_application(candidate_id, position_id)
    if row is not None and not (renew_other_year
                                and open_application_from_other_year(row)):
        return row["application_id"]
    payload = dict(data or {})
    payload.update({"candidate_id": candidate_id, "position_id": position_id})
    return insert_application(payload)


def application_history(candidate_ids) -> dict:
    """Lịch sử ứng tuyển của một nhóm ứng viên → {candidate_id: [đơn…]}.

    Mỗi đơn (mới nhất trước) kèm: tên vị trí, điểm AI gần nhất cho đơn đó (chưa
    có thì lượt mới nhất cùng vị trí), vòng phỏng vấn gần nhất và kết luận của
    vòng đó. Dùng cho bảng cảnh báo "Already in the pool" và View details.
    """
    out: dict = {}
    with get_connection() as conn:
        for chunk in _chunks(candidate_ids):
            marks = ",".join("?" * len(chunk))
            rows = conn.execute(f"""
                SELECT a.*, p.position_title,
                       (SELECT e.ai_score FROM candidate_evaluations e
                         WHERE e.evaluation_id = COALESCE(
                           (SELECT y.evaluation_id FROM candidate_evaluations y
                             WHERE y.application_id = a.application_id
                             ORDER BY COALESCE(y.evaluated_at, '') DESC,
                                      y.evaluation_id DESC LIMIT 1),
                           (SELECT y.evaluation_id FROM candidate_evaluations y
                             WHERE y.candidate_id = a.candidate_id
                               AND y.position_id = a.position_id
                             ORDER BY COALESCE(y.evaluated_at, '') DESC,
                                      y.evaluation_id DESC LIMIT 1))) AS ai_score,
                       (SELECT i.round FROM interviews i
                         WHERE i.application_id = a.application_id
                         ORDER BY i.round DESC LIMIT 1) AS last_round,
                       (SELECT i.overall_score FROM interviews i
                         WHERE i.application_id = a.application_id
                         ORDER BY i.round DESC LIMIT 1) AS last_round_result
                FROM applications a
                LEFT JOIN positions p ON p.position_id = a.position_id
                WHERE a.candidate_id IN ({marks})
                ORDER BY a.candidate_id, COALESCE(a.applied_at, '') DESC,
                         a.application_id DESC""", list(chunk)).fetchall()
            for r in rows:
                out.setdefault(r["candidate_id"], []).append(r)
    return out


def has_evaluation(candidate_id, position_id) -> bool:
    """Người này đã từng được AI chấm cho vị trí này chưa."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT 1 FROM candidate_evaluations "
            "WHERE candidate_id = ? AND position_id = ? LIMIT 1",
            (candidate_id, position_id)).fetchone() is not None


def set_application_status(application_id, status: str, note: str = "") -> None:
    """Đổi trạng thái đơn + GHI LẠI vào lịch sử (candidate_activities).

    Vào nhánh dừng (không còn bước kế tiếp) thì đóng đơn luôn — `closed_at`.
    """
    app = get_application(application_id)
    if app is None:
        return
    old = app["status"] or ""
    now = _now()
    data = {"status": status, "status_changed_at": now}
    if not cv_schema.candidate_next_status(status):
        data["closed_at"] = now
    update_application(application_id, data)
    log_activity({
        "candidate_id": app["candidate_id"],
        "application_id": application_id,
        "type": "Status change",
        "occurred_at": now,
        "from_status": old,
        "to_status": status,
        "content": note,
    })


# ═══════════════════════ PHỎNG VẤN (interviews) ═════════════════════════

def list_interviews(application_id=None, candidate_id=None):
    """Các buổi phỏng vấn, kèm SỐ người đã gửi nhận xét cho từng buổi."""
    sql = ["SELECT i.*, p.position_title,",
           "  (SELECT COUNT(*) FROM interview_feedbacks f",
           "   WHERE f.interview_id = i.interview_id) AS feedback_count",
           "FROM interviews i",
           "LEFT JOIN applications a ON a.application_id = i.application_id",
           "LEFT JOIN positions p    ON p.position_id = a.position_id",
           "WHERE 1=1"]
    params: list = []
    if application_id:
        sql.append("AND i.application_id = ?")
        params.append(application_id)
    if candidate_id:
        sql.append("AND i.candidate_id = ?")
        params.append(candidate_id)
    sql.append("ORDER BY COALESCE(i.interview_date, '') DESC, i.round DESC")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def get_interview(interview_id):
    return _get("interviews", interview_id)


def insert_interview(data: dict) -> int:
    return _insert("interviews", INTERVIEW_FIELDS, data)


def update_interview(interview_id, data: dict) -> None:
    _update("interviews", INTERVIEW_FIELDS, interview_id, data)


def delete_interview(interview_id) -> None:
    with get_connection() as conn:
        conn.execute("DELETE FROM interview_feedbacks WHERE interview_id = ?",
                     (interview_id,))
        conn.execute("DELETE FROM interviews WHERE interview_id = ?", (interview_id,))


def save_interview(application_id, round_no, data: dict) -> int:
    """Ghi buổi phỏng vấn của MỘT VÒNG (chưa có thì tạo, có rồi thì cập nhật).

    Chỉ mục duy nhất (application_id, round) bảo đảm mỗi vòng đúng một dòng.
    """
    app = get_application(application_id)
    with get_connection() as conn:
        row = conn.execute(
            "SELECT interview_id FROM interviews "
            "WHERE application_id = ? AND round = ?",
            (application_id, round_no)).fetchone()
    payload = dict(data)
    payload.update({"application_id": application_id, "round": round_no})
    if app is not None:
        payload.setdefault("candidate_id", app["candidate_id"])
    if row:
        update_interview(row["interview_id"], payload)
        return row["interview_id"]
    return insert_interview(payload)


def list_interview_feedbacks(interview_id):
    """Nhận xét của từng người phỏng vấn, kèm tên lấy từ `employees` nếu có."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT f.*, "
            "  COALESCE(NULLIF(TRIM(e.full_name), ''), f.interviewer_name) AS display_name, "
            "  e.job_title, d.department_name "
            "FROM interview_feedbacks f "
            "LEFT JOIN employees e   ON e.employee_id = f.employee_id "
            "LEFT JOIN departments d ON d.department_id = e.department_id "
            "WHERE f.interview_id = ? "
            "ORDER BY f.feedback_id", (interview_id,)).fetchall()


# Hai hàm dưới đây là bản "cả nhóm" của list_interviews / list_interview_feedbacks,
# dùng khi xuất Excel hàng loạt: hỏi một lần cho mọi ứng viên đang chọn thay vì
# lặp N lần. Chia mẻ vì SQLite giới hạn số tham số của một câu lệnh.
_SQL_VAR_LIMIT = 500


def _chunks(values, size=_SQL_VAR_LIMIT):
    seq = list(values)
    for i in range(0, len(seq), size):
        yield seq[i:i + size]


def list_interviews_by_applications(application_ids):
    """Mọi buổi phỏng vấn của một NHÓM đơn ứng tuyển, mỗi vòng MỚI NHẤT trước.

    Lấy theo đơn chứ không theo ứng viên: người ứng tuyển hai vị trí thì vòng 1
    của vị trí này không được lẫn sang vị trí kia.
    """
    rows = []
    with get_connection() as conn:
        for chunk in _chunks(application_ids):
            marks = ",".join("?" * len(chunk))
            rows += conn.execute(
                "SELECT i.* FROM interviews i "
                f"WHERE i.application_id IN ({marks}) "
                "ORDER BY i.application_id, i.round, "
                "         COALESCE(i.interview_date, '') DESC, i.interview_id DESC",
                list(chunk)).fetchall()
    return rows


def list_feedbacks_by_interviews(interview_ids):
    """Nhận xét của MỌI buổi phỏng vấn trong danh sách, kèm tên người phỏng vấn."""
    rows = []
    with get_connection() as conn:
        for chunk in _chunks(interview_ids):
            marks = ",".join("?" * len(chunk))
            rows += conn.execute(
                "SELECT f.*, "
                "  COALESCE(NULLIF(TRIM(e.full_name), ''), f.interviewer_name) AS display_name, "
                "  e.job_title "
                "FROM interview_feedbacks f "
                "LEFT JOIN employees e ON e.employee_id = f.employee_id "
                f"WHERE f.interview_id IN ({marks}) "
                "ORDER BY f.interview_id, f.feedback_id", list(chunk)).fetchall()
    return rows


def save_interview_feedbacks(interview_id, entries) -> None:
    """Đặt LẠI toàn bộ nhận xét của một buổi phỏng vấn cho khớp `entries`.

    `entries` là list dict theo INTERVIEW_FEEDBACK_FIELDS; dict nào có sẵn
    `feedback_id` thì được CẬP NHẬT (giữ nguyên `submitted_at` cũ), không có thì
    chèn mới. Dòng đang nằm trong DB mà không còn trong `entries` bị xóa — form
    nhập là nguồn sự thật cho buổi đó, nên xóa người khỏi form là xóa luôn nhận
    xét của họ.
    """
    keep = {e["feedback_id"] for e in entries if e.get("feedback_id")}
    with get_connection() as conn:
        old = {r["feedback_id"] for r in conn.execute(
            "SELECT feedback_id FROM interview_feedbacks WHERE interview_id = ?",
            (interview_id,))}
        for feedback_id in old - keep:
            conn.execute("DELETE FROM interview_feedbacks WHERE feedback_id = ?",
                         (feedback_id,))
        for entry in entries:
            data = dict(entry)
            data["interview_id"] = interview_id
            feedback_id = data.pop("feedback_id", None)
            if feedback_id in old:
                _update_conn(conn, "interview_feedbacks",
                             INTERVIEW_FEEDBACK_FIELDS, feedback_id, data)
            else:
                data.setdefault("submitted_at", _now())
                _insert_conn(conn, "interview_feedbacks",
                             INTERVIEW_FEEDBACK_FIELDS, data)


def get_interview_feedback(feedback_id):
    return _get("interview_feedbacks", feedback_id)


def insert_interview_feedback(data: dict) -> int:
    data = dict(data)
    data.setdefault("submitted_at", _now())
    return _insert("interview_feedbacks", INTERVIEW_FEEDBACK_FIELDS, data)


def update_interview_feedback(feedback_id, data: dict) -> None:
    _update("interview_feedbacks", INTERVIEW_FEEDBACK_FIELDS, feedback_id, data)


def delete_interview_feedback(feedback_id) -> None:
    _delete("interview_feedbacks", feedback_id)


def list_interviewers():
    """Nhân viên có thể mời phỏng vấn: đang làm việc, ưu tiên người đã đánh dấu.

    `is_interviewer = 1` là cờ đánh dấu tay ở màn hình Employees. Không có ai
    được đánh dấu thì trả về toàn bộ nhân viên đang làm việc.
    """
    with get_connection() as conn:
        marked = conn.execute(
            "SELECT e.employee_id, e.full_name, e.job_title, d.department_name "
            "FROM employees e LEFT JOIN departments d "
            "  ON d.department_id = e.department_id "
            "WHERE COALESCE(e.is_interviewer, 0) = 1 "
            f"  AND {_WORKING_SQL} "
            "ORDER BY e.full_name").fetchall()
        if marked:
            return marked
        return conn.execute(
            "SELECT e.employee_id, e.full_name, e.job_title, d.department_name "
            "FROM employees e LEFT JOIN departments d "
            "  ON d.department_id = e.department_id "
            f"WHERE {_WORKING_SQL} "
            "ORDER BY e.full_name").fetchall()


# ═════════════ LỊCH SỬ AI CHẤM ĐIỂM (candidate_evaluations) ═════════════

def list_evaluations(candidate_id=None, position_id=None, limit=0):
    """Lịch sử chấm điểm, MỚI NHẤT trước. Không bao giờ ghi đè nên có bao nhiêu
    lượt chấm thì trả về bấy nhiêu dòng."""
    sql = ["SELECT ev.*, p.position_title, cv.received_at AS cv_received_at,",
           "       cv.file_path AS cv_file_path",
           "FROM candidate_evaluations ev",
           "LEFT JOIN positions p      ON p.position_id = ev.position_id",
           "LEFT JOIN candidate_cvs cv ON cv.cv_id = ev.cv_id",
           "WHERE 1=1"]
    params: list = []
    if candidate_id:
        sql.append("AND ev.candidate_id = ?")
        params.append(candidate_id)
    if position_id:
        sql.append("AND ev.position_id = ?")
        params.append(position_id)
    sql.append("ORDER BY COALESCE(ev.evaluated_at, '') DESC, ev.evaluation_id DESC")
    if limit:
        sql.append(f"LIMIT {int(limit)}")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def latest_evaluation(candidate_id, position_id=None):
    rows = list_evaluations(candidate_id, position_id, limit=1)
    return rows[0] if rows else None


def insert_evaluation(data: dict) -> int:
    """Ghi THÊM một lượt chấm. Không bao giờ sửa/xóa dòng cũ — đó là lịch sử."""
    data = dict(data)
    data.setdefault("evaluated_at", _now())
    return _insert("candidate_evaluations", EVALUATION_FIELDS, data)


def count_evaluations(candidate_id) -> int:
    with get_connection() as conn:
        return conn.execute(
            "SELECT COUNT(*) FROM candidate_evaluations WHERE candidate_id = ?",
            (candidate_id,)).fetchone()[0]


# ═══════════ LỊCH SỬ LIÊN HỆ (candidate_activities) ═════════════════════

def list_activities(candidate_id=None, application_id=None, limit=0):
    sql = ["SELECT ac.*, p.position_title, t.name AS mail_template_name",
           "FROM candidate_activities ac",
           "LEFT JOIN applications a   ON a.application_id = ac.application_id",
           "LEFT JOIN positions p      ON p.position_id = a.position_id",
           "LEFT JOIN mail_templates t ON t.mail_template_id = ac.mail_template_id",
           "WHERE 1=1"]
    params: list = []
    if candidate_id:
        sql.append("AND ac.candidate_id = ?")
        params.append(candidate_id)
    if application_id:
        sql.append("AND ac.application_id = ?")
        params.append(application_id)
    sql.append("ORDER BY COALESCE(ac.occurred_at, '') DESC, ac.activity_id DESC")
    if limit:
        sql.append(f"LIMIT {int(limit)}")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def log_activity(data: dict) -> int:
    """Ghi một sự kiện liên hệ + cập nhật `candidates.last_contacted_at`.

    Chỉ các loại thực sự CHẠM tới ứng viên (Email/Call) mới dời mốc liên hệ
    gần nhất — đổi trạng thái hay ghi chú nội bộ thì không.
    """
    data = dict(data)
    data.setdefault("occurred_at", _now())
    with get_connection() as conn:
        act_id = _insert_conn(conn, "candidate_activities", ACTIVITY_FIELDS, data)
        if data.get("type") in ("Email", "Call") and data.get("candidate_id"):
            _update_conn(conn, "candidates", CANDIDATE_FIELDS,
                         data["candidate_id"],
                         {"last_contacted_at": data["occurred_at"]})
    return act_id


def count_activities(candidate_id) -> int:
    with get_connection() as conn:
        return conn.execute(
            "SELECT COUNT(*) FROM candidate_activities WHERE candidate_id = ?",
            (candidate_id,)).fetchone()[0]


# ═════════════════════════════ NHÂN VIÊN ════════════════════════════════

# Ô "Emergency Contact Name" trong "Master HC file.xlsx" gộp cả tên lẫn số điện
# thoại. Dữ liệu thật có đủ kiểu ngăn cách nên KHÔNG dò theo dấu ngăn mà dò cụm
# CHỈ GỒM chữ số + ký hiệu điện thoại (khoảng trắng, ngoặc, +, /, gạch, chấm)
# nằm ở ĐẦU hoặc CUỐI chuỗi — bắt được cả 3 kiểu đang có trong file:
#     "Nguyễn Văn A ⏎ 0903 991 962"  ·  "Nguyễn Văn A (0913484647)"
#     "0367842223 - Nguyễn Văn A"
_CONTACT_PHONE_TAIL_RE = re.compile(r"[\d(+][\d\s().+/\-]*[\d)]\s*$")
_CONTACT_PHONE_HEAD_RE = re.compile(r"^[\d(+][\d\s().+/\-]*[\d)]")
# Ký tự thừa còn sót ở hai đầu phần TÊN sau khi cắt SĐT ("Nguyễn Văn A-" → "…A").
_CONTACT_SEP_CHARS = " \t\r\n-–—,;:/|"
# Số chữ số tối thiểu để coi cụm đó là số điện thoại (số bàn ngắn nhất ~8 chữ
# số; để 6 cho rộng). Ít hơn → coi như một phần của tên (vd ô chỉ ghi "0").
_CONTACT_PHONE_MIN_DIGITS = 6


def split_contact_name_phone(text) -> tuple[str, str]:
    """Tách ô liên hệ khẩn cấp gộp "tên + số ĐT" → (tên, số ĐT).

    Không thấy số điện thoại thì trả về (cả chuỗi, ""). Nhiều số ngăn bởi "/"
    hoặc "," được gộp lại bằng "; " cho giống quy ước cột `phone`.
    """
    s = " ".join(str(text or "").split(" ")).strip()
    if not s:
        return "", ""
    m = _CONTACT_PHONE_TAIL_RE.search(s)
    if m and _count_digits(m.group()) >= _CONTACT_PHONE_MIN_DIGITS:
        return _tidy_name(s[:m.start()]), _tidy_phone(m.group())
    m = _CONTACT_PHONE_HEAD_RE.match(s)
    if m and _count_digits(m.group()) >= _CONTACT_PHONE_MIN_DIGITS:
        return _tidy_name(s[m.end():]), _tidy_phone(m.group())
    return _tidy_name(s), ""


def _count_digits(text: str) -> int:
    return sum(c.isdigit() for c in text)


def _tidy_name(text: str) -> str:
    return " ".join(text.strip(_CONTACT_SEP_CHARS).split())


def _tidy_phone(text: str) -> str:
    """Gộp nhiều số về "a; b"; bỏ cặp ngoặc bọc cả số ("(0913484647)").

    Chỉ bỏ khi ngoặc bọc TRỌN số — giữ nguyên mã vùng kiểu "(028) 3736 2323".
    """
    parts = []
    for part in re.split(r"[/,;]+", text):
        p = " ".join(part.split())
        if p.startswith("(") and p.endswith(")") and "(" not in p[1:-1]:
            p = p[1:-1].strip()
        if p:
            parts.append(p)
    return "; ".join(parts)


# Các cột TEXT được ô tìm kiếm toàn văn quét qua (bỏ các field đã có ô lọc riêng
# dạng select: department_id, gender, level). Chỉ gồm các cột hay dùng để TRA
# CỨU người — không quét hết ~90 cột (chậm & dễ khớp nhiễu).
EMPLOYEE_SEARCH_FIELDS = [
    "e.code", "e.global_code", "e.full_name", "e.surname", "e.name",
    "e.middle_name", "e.education", "e.phone", "e.email", "e.company_email",
    "e.city", "e.job_title", "e.id_no",
]

# Trạng thái làm việc là cột SUY RA, không lưu trong DB: `termination_date` có
# giá trị (khác NULL/rỗng) = đã nghỉ việc. Mọi truy vấn danh sách nhân viên trả
# thêm cột `work_status` ("Working"/"Resigned") cho giao diện hiển thị.
EMPLOYEE_WORK_STATUS_SQL = (
    "CASE WHEN COALESCE(TRIM(e.termination_date), '') = '' "
    "THEN 'Working' ELSE 'Resigned' END")

# ───────────────────────────── SỐ LIỆU TỰ TÍNH ──────────────────────────────
# Các cột "Figures" của file Excel HC là CÔNG THỨC bên file, không lưu trong DB —
# tính lại mỗi lần truy vấn để không bao giờ cũ (xem migration 0005). Giữ ĐÚNG
# công thức của file để số liệu app khớp số liệu HR đang đọc trên Excel:
#     Year of service = (TODAY() - Date of Employment) / 365
#     Age             = YEAR(NOW()) - YEAR(Date of Birth)
#     Age range / Length of service = phân khoảng từ hai số trên
#
# Cột "Year of birthday (year)" của file KHÔNG có ở đây: công thức của nó trong
# file trùng hệt cột Age (tiêu đề gây hiểu nhầm) nên là cột dư, app bỏ hẳn.
#
# Ngày trong DB là CHUỖI "dd/mm/yyyy" (xem employee_db._cell_str); các hàm ngày
# của SQLite chỉ hiểu ISO nên phải đổi dạng trước. Ô rỗng → trả NULL (ra ô trống
# trên bảng) chứ không phải 0.

def _sql_iso_date(col):
    """Biểu thức SQL: chuỗi ngày "dd/mm/yyyy" → "yyyy-mm-dd" (đã ISO thì giữ)."""
    return (f"CASE WHEN COALESCE(TRIM({col}), '') = '' THEN NULL "
            f"WHEN substr({col}, 3, 1) = '/' "
            f"THEN substr({col}, 7, 4) || '-' || substr({col}, 4, 2) || '-' "
            f"|| substr({col}, 1, 2) ELSE {col} END")


_DOB_ISO = _sql_iso_date("e.date_of_birth")
_HIRE_ISO = _sql_iso_date("e.date_of_employment")
# Tuổi theo NĂM (không xét ngày/tháng) — đúng như công thức của file Excel.
_AGE_SQL = f"CAST(strftime('%Y', 'now') AS INTEGER) - CAST(strftime('%Y', {_DOB_ISO}) AS INTEGER)"
# Thâm niên theo năm, lẻ tới 1 chữ số thập phân (file để số thực thô rất dài).
_SERVICE_SQL = f"ROUND((julianday('now') - julianday({_HIRE_ISO})) / 365.0, 1)"

EMPLOYEE_COMPUTED_SQL = [
    (f"{_SERVICE_SQL}", "years_of_service"),
    (f"{_AGE_SQL}", "age"),
    (f"""CASE WHEN {_AGE_SQL} IS NULL THEN NULL
              WHEN {_AGE_SQL} > 50 THEN 'Over 50'
              WHEN {_AGE_SQL} >= 41 THEN '41-50'
              WHEN {_AGE_SQL} >= 31 THEN '31 - 40'
              WHEN {_AGE_SQL} >= 21 THEN '21 - 30'
              ELSE 'Under 21' END""", "age_range"),
    (f"""CASE WHEN {_SERVICE_SQL} IS NULL THEN NULL
              WHEN {_SERVICE_SQL} > 5 THEN '5 and more'
              WHEN {_SERVICE_SQL} > 3 THEN '3 - 5 years'
              WHEN {_SERVICE_SQL} >= 2 THEN '2 - 3 years'
              WHEN {_SERVICE_SQL} >= 1 THEN '1- 2 years'
              ELSE 'less than 1' END""", "length_of_service"),
]

# GLOBAL SCOPE: mọi nghiệp vụ đọc danh sách nhân viên (list/search/count) MẶC
# ĐỊNH chỉ lấy người ĐANG LÀM VIỆC (termination_date rỗng). Gọi với
# resigned_only=True thì ĐẢO scope: chỉ lấy người ĐÃ NGHỈ (vd màn hình Employees
# khi tick "Only resigned employees"). Hai nhánh loại trừ nhau — không có chế độ
# xem lẫn cả hai, nên mọi danh sách luôn thuần một trạng thái.
_WORKING_SQL = "COALESCE(TRIM(e.termination_date), '') = ''"
_RESIGNED_SQL = "COALESCE(TRIM(e.termination_date), '') <> ''"


def _status_scope_sql(resigned_only: bool) -> str:
    return _RESIGNED_SQL if resigned_only else _WORKING_SQL

# Phần SELECT + JOIN dùng chung cho list/search nhân viên: kèm tên của 4 bảng
# danh mục (bộ phận · cấp bậc · cost center · loại nhân viên) để bảng hiển thị
# TEXT thay vì id, và cột suy ra `work_status`.
_EMPLOYEE_SELECT = [
    # `department_short_name`: mã viết tắt của bộ phận (FIN, IT…) — bảng hiển
    # thị tên đầy đủ, nhưng cột "Department (short)" bên file Excel lưu mã viết
    # tắt nên Copy row phải dán mã này thì import ngược lại mới khớp.
    # `department_name_vn`: tên bộ phận tiếng Việt — quyết định thôi việc là văn
    # bản song ngữ (xem app/core/resignation_decision.py).
    "SELECT e.*, d.department_name, d.department_name_vn,",
    "       d.short_name AS department_short_name,",
    "       l.level_name,",
    "       cc.code AS cost_center_code, cc.group_function AS cost_center_group,",
    "       et.code AS employee_type_code, et.collar,",
    f"      {EMPLOYEE_WORK_STATUS_SQL} AS work_status,",
    ",".join(f" {expr} AS {alias}" for expr, alias in EMPLOYEE_COMPUTED_SQL),
    "FROM employees e",
    "LEFT JOIN departments d     ON d.department_id = e.department_id",
    "LEFT JOIN levels l          ON l.level_id = e.level_id",
    "LEFT JOIN cost_centers cc   ON cc.cost_center_id = e.cost_center_id",
    "LEFT JOIN employee_types et ON et.employee_type_id = e.employee_type_id",
]


def list_employees(resigned_only=False):
    sql = list(_EMPLOYEE_SELECT)
    sql.append(f"WHERE {_status_scope_sql(resigned_only)}")
    sql.append("ORDER BY e.full_name")
    with get_connection() as conn:
        return conn.execute(" ".join(sql)).fetchall()


def list_all_employees():
    """MỌI nhân viên, KHÔNG lọc theo trạng thái làm việc.

    Ngoại lệ DUY NHẤT của GLOBAL SCOPE (xem `_status_scope_sql`), dành cho lượt
    ĐỒNG BỘ với file Excel: lượt đó khớp theo mã NV nên phải nhìn thấy cả người
    đã nghỉ, nếu không họ bị coi là "mã lạ" mỗi lần chạy.
    """
    sql = list(_EMPLOYEE_SELECT)
    sql.append("ORDER BY e.full_name")
    with get_connection() as conn:
        return conn.execute(" ".join(sql)).fetchall()


def search_employees(keyword: str = "", department_id=None, gender: str = "",
                     level_id=None, codes=None, resigned_only=False):
    """Tìm nhân viên: từ khóa quét MỌI cột text; lọc theo bộ phận / giới tính /
    level (các ô select).

    Từ khóa tách theo khoảng trắng → mỗi token phải khớp ÍT NHẤT một cột text
    (LIKE); các token ghép AND. Trả kèm `department_name`/`level_name` để hiển
    thị bảng.

    `codes`: danh sách mã NV (thường dán nguyên cột từ Excel). Nếu có, lọc CHÍNH
    XÁC những nhân viên có `code` nằm trong danh sách (khớp không phân biệt hoa
    thường + bỏ khoảng trắng thừa).

    `resigned_only`: mặc định False → GLOBAL SCOPE, chỉ người đang làm việc
    (`termination_date` rỗng). True → đảo scope, CHỈ người đã nghỉ việc (xem
    `_status_scope_sql`).
    """
    sql = _EMPLOYEE_SELECT + ["WHERE 1=1"]
    params: list = []
    sql.append(f"AND {_status_scope_sql(resigned_only)}")
    kw = (keyword or "").strip()
    if kw:
        ors = " OR ".join(f"{col} LIKE ?" for col in EMPLOYEE_SEARCH_FIELDS)
        for token in kw.split():
            sql.append(f"AND ({ors})")
            params += [f"%{token}%"] * len(EMPLOYEE_SEARCH_FIELDS)
    norm_codes = [c.strip().upper() for c in (codes or []) if c and c.strip()]
    if norm_codes:
        ph = ", ".join("?" for _ in norm_codes)
        sql.append(f"AND UPPER(TRIM(e.code)) IN ({ph})")
        params += norm_codes
    if department_id:
        sql.append("AND e.department_id = ?")
        params.append(department_id)
    if gender:
        sql.append("AND e.gender = ?")
        params.append(gender)
    if level_id:
        sql.append("AND e.level_id = ?")
        params.append(level_id)
    sql.append("ORDER BY e.employee_id DESC")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def count_employees(resigned_only=False) -> int:
    sql = ("SELECT COUNT(*) FROM employees e "
           f"WHERE {_status_scope_sql(resigned_only)}")
    with get_connection() as conn:
        return conn.execute(sql).fetchone()[0]


def get_employee(employee_id):
    return _get("employees", employee_id)


def insert_employee(data: dict) -> int:
    return _insert("employees", EMPLOYEE_FIELDS, data)


def insert_employees(records) -> None:
    """Thêm nhiều nhân viên trong MỘT transaction: lỗi giữa chừng thì không
    dòng nào được ghi."""
    if not records:
        return
    with get_connection() as conn:
        for data in records:
            _insert_conn(conn, "employees", EMPLOYEE_FIELDS, data)


def link_employee_codes(pairs) -> set:
    """Cấp mã NV cho người CHƯA CÓ mã, trong một transaction.

    `pairs` = [(employee_id, mã)]. Trả về tập employee_id ghi được: người đã có
    mã, hoặc mã đã thuộc về người khác, thì câu UPDATE không khớp dòng nào.
    """
    done = set()
    if not pairs:
        return done
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "employees")
        for employee_id, code in pairs:
            cur = conn.execute(
                "UPDATE employees SET code = ?, "
                f"updated_at = datetime('now', 'localtime'){by} "
                "WHERE employee_id = ? AND COALESCE(TRIM(code), '') = '' "
                "AND NOT EXISTS (SELECT 1 FROM employees "
                "WHERE UPPER(TRIM(code)) = UPPER(TRIM(?)))",
                [code, *by_params, employee_id, code])
            if cur.rowcount == 1:
                done.add(employee_id)
    return done


def update_employee(employee_id, data: dict) -> None:
    _update("employees", EMPLOYEE_FIELDS, employee_id, data)


def delete_employee(employee_id) -> None:
    _delete("employees", employee_id)


def find_employees_by_identity(code=None, id_no=None, full_name=None):
    """Tìm nhân viên ĐÃ CÓ trùng với một hồ sơ sắp thêm — dùng khi nhập từng
    người một (thường chưa có mã NV).

    Khớp theo BẤT KỲ dấu hiệu định danh nào: mã NV, số CMND/CCCD, hoặc trùng cả
    họ tên (không phân biệt hoa/thường, bỏ khoảng trắng thừa). Không truyền gì
    thì trả về [].
    """
    conds, params = [], []
    for col, value in (("code", code), ("id_no", id_no), ("full_name", full_name)):
        text = " ".join(str(value or "").split())
        if text:
            conds.append(f"UPPER(TRIM({col})) = UPPER(?)")
            params.append(text)
    if not conds:
        return []
    with get_connection() as conn:
        return conn.execute(
            "SELECT employee_id, code, full_name, date_of_birth, id_no "
            f"FROM employees WHERE {' OR '.join(conds)}", params).fetchall()


# ═══════════════════════ KHÓA HỌC / ĐÀO TẠO ════════════════════════════

def list_courses():
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM courses ORDER BY date DESC, course_id DESC").fetchall()


def get_course(course_id):
    return _get("courses", course_id)


def insert_course(data: dict) -> int:
    return _insert("courses", COURSE_FIELDS, data)


def update_course(course_id, data: dict) -> None:
    _update("courses", COURSE_FIELDS, course_id, data)


def delete_course(course_id) -> None:
    _delete("courses", course_id)


def list_course_employees(course_id):
    """Danh sách nhân viên đã ghi danh vào 1 khóa học (kèm thông tin nhân viên)."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT ce.*, e.code, e.full_name, e.email, e.department_id, "
            "       d.department_name, d.short_name AS department_short "
            "FROM course_employees ce "
            "LEFT JOIN employees e   ON e.employee_id = ce.employee_id "
            "LEFT JOIN departments d ON d.department_id = e.department_id "
            "WHERE ce.course_id = ? "
            "ORDER BY e.full_name", (course_id,)).fetchall()


def list_employee_courses(employee_id):
    """Danh sách khóa học mà 1 nhân viên đã tham gia (kèm thông tin khóa học)."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT ce.*, c.title, c.date, c.location, c.course_type "
            "FROM course_employees ce "
            "LEFT JOIN courses c ON c.course_id = ce.course_id "
            "WHERE ce.employee_id = ? "
            "ORDER BY c.date DESC", (employee_id,)).fetchall()


def enroll_employee(course_id, employee_id, data: dict | None = None) -> int:
    """Ghi danh 1 nhân viên vào 1 khóa học. Bỏ qua nếu đã ghi danh (nhờ unique
    index course_id+employee_id). Trả về enrollment_id (0 nếu đã có sẵn).
    """
    d = {k: (data or {}).get(k) for k in COURSE_EMPLOYEE_FIELDS if k in (data or {})}
    d["course_id"] = course_id
    d["employee_id"] = employee_id
    cols = list(d)
    ph = ", ".join("?" for _ in cols)
    with get_connection() as conn:
        cur = conn.execute(
            f"INSERT OR IGNORE INTO course_employees ({', '.join(cols)}) "
            f"VALUES ({ph})", [d[c] for c in cols])
        return cur.lastrowid or 0


def unenroll_employee(course_id, employee_id) -> None:
    with get_connection() as conn:
        conn.execute(
            "DELETE FROM course_employees WHERE course_id = ? AND employee_id = ?",
            (course_id, employee_id))


def update_enrollment(enrollment_id, data: dict) -> None:
    _update("course_employees", COURSE_EMPLOYEE_FIELDS, enrollment_id, data)


def get_enrollment(enrollment_id):
    return _get("course_employees", enrollment_id)


def search_course_employees(course_id=None, status: str = ""):
    """Lượt ghi danh, lọc theo khóa học / trạng thái học."""
    sql = [
        "SELECT ce.*, c.title AS course_title, c.date AS course_date,",
        "       c.course_type, e.code, e.full_name, e.email,",
        "       d.department_name",
        "FROM course_employees ce",
        "LEFT JOIN courses c     ON c.course_id = ce.course_id",
        "LEFT JOIN employees e   ON e.employee_id = ce.employee_id",
        "LEFT JOIN departments d ON d.department_id = e.department_id",
        "WHERE 1=1",
    ]
    params: list = []
    if course_id:
        sql.append("AND ce.course_id = ?")
        params.append(course_id)
    if status:
        sql.append("AND ce.status = ?")
        params.append(status)
    sql.append("ORDER BY c.date DESC, e.full_name")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def count_course_employees() -> int:
    with get_connection() as conn:
        return conn.execute("SELECT COUNT(*) FROM course_employees").fetchone()[0]


# ══════════════ HÀNG CHỜ MAIL SINH NHẬT (birthday_emails) ═══════════════
#
# Lịch gửi do APP giữ (không còn nhờ DeferredDeliveryTime của Outlook — xem
# migration 0007). Bảng chỉ giữ khóa + trạng thái; email/tên/thiệp tra lại từ
# `employees` + thư mục thiệp lúc gửi. Logic nghiệp vụ ở `app/core/birthday_mail.py`.

# SELECT dùng chung: kèm dữ liệu nhân viên mà cả bảng hiển thị lẫn lúc gửi cần.
# `termination_date` để lúc gửi biết người đó còn làm việc không (nghỉ việc sau
# khi xếp hàng thì không gửi nữa).
_BIRTHDAY_EMAIL_SELECT = [
    # `joined_employee_id` là NULL khi nhân viên đã bị xóa khỏi `employees` —
    # dấu hiệu CHÍNH XÁC cho việc đó (các cột khác đều có thể rỗng hợp lệ).
    "SELECT b.*, e.employee_id AS joined_employee_id,",
    "       e.code AS employee_code, e.full_name, e.name,",
    "       e.company_email, e.email, e.date_of_birth, e.termination_date",
    "FROM birthday_emails b",
    "LEFT JOIN employees e ON e.employee_id = b.employee_id",
]


def list_birthday_emails(status: str = "", year=None):
    """Hàng chờ để hiển thị: lọc theo trạng thái và/hoặc năm của `due_date`."""
    sql = list(_BIRTHDAY_EMAIL_SELECT) + ["WHERE 1=1"]
    params: list = []
    if status:
        sql.append("AND b.status = ?")
        params.append(status)
    if year:
        sql.append("AND b.due_date LIKE ?")
        params.append(f"{int(year)}-%")
    sql.append("ORDER BY b.due_date, e.full_name")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchall()


def get_birthday_email(row_id):
    """Một dòng hàng chờ KÈM dữ liệu nhân viên (khác `_get`, chỉ trả cột của bảng)."""
    sql = " ".join(_BIRTHDAY_EMAIL_SELECT + ["WHERE b.birthday_email_id = ?"])
    with get_connection() as conn:
        return conn.execute(sql, (row_id,)).fetchone()


def find_birthday_email(employee_id, due_date: str):
    """Dòng đã có của đúng một người trong đúng một ngày — dùng để xếp hàng lại
    mà không tạo bản ghi trùng."""
    with get_connection() as conn:
        return conn.execute(
            "SELECT * FROM birthday_emails WHERE employee_id = ? AND due_date = ?",
            (employee_id, due_date)).fetchone()


def due_birthday_emails(today_iso: str, earliest_iso: str):
    """Các dòng ĐÃ TỚI HẠN GỬI: còn `Pending`/`Failed` và `due_date` nằm trong
    khoảng [earliest_iso, today_iso] — tức đúng ngày sinh nhật, hoặc trong hạn
    gửi bù nếu hôm đó không mở app.

    So sánh chuỗi được vì `due_date` lưu ISO 'yyyy-mm-dd' (xem migration 0007).
    """
    sql = " ".join(_BIRTHDAY_EMAIL_SELECT + [
        "WHERE b.status IN (?, ?)",
        "AND b.due_date >= ? AND b.due_date <= ?",
        "ORDER BY b.due_date",
    ])
    with get_connection() as conn:
        return conn.execute(sql, (
            cv_schema.BIRTHDAY_EMAIL_PENDING, cv_schema.BIRTHDAY_EMAIL_FAILED,
            earliest_iso, today_iso)).fetchall()


def insert_birthday_email(data: dict) -> int:
    return _insert("birthday_emails", BIRTHDAY_EMAIL_FIELDS, data)


def update_birthday_email(row_id, data: dict) -> None:
    _update("birthday_emails", BIRTHDAY_EMAIL_FIELDS, row_id, data)


def delete_birthday_email(row_id) -> None:
    _delete("birthday_emails", row_id)


def claim_birthday_email(row_id) -> bool:
    """GIÀNH một dòng trước khi gửi: đổi sang `Sending` và trả về True nếu chính
    lượt này là lượt đổi được.

    `get_connection()` mở kết nối mới mỗi lần gọi nên kiểu "đọc danh sách → lặp
    → ghi" cho phép HAI instance app cùng gửi một mail hai lần. Một câu UPDATE
    có điều kiện là chỗ duy nhất phân xử: chỉ một bên thấy `rowcount == 1`.

    Giành được cả dòng `Missed` để mục "Send now" gửi tay được người đã quá hạn;
    lượt tự động không bị ảnh hưởng vì `due_birthday_emails` không trả dòng đó.
    `Sent`/`Cancelled` là trạng thái cuối, không giành được.
    """
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "birthday_emails")
        cur = conn.execute(
            "UPDATE birthday_emails "
            f"SET status = ?, updated_at = datetime('now', 'localtime'){by} "
            "WHERE birthday_email_id = ? AND status IN (?, ?, ?)",
            [cv_schema.BIRTHDAY_EMAIL_SENDING] + by_params +
            [row_id, cv_schema.BIRTHDAY_EMAIL_PENDING,
             cv_schema.BIRTHDAY_EMAIL_FAILED, cv_schema.BIRTHDAY_EMAIL_MISSED])
        return cur.rowcount == 1


def reset_stale_sending(cutoff: str) -> int:
    """Đưa các dòng kẹt ở `Sending` (app tắt giữa lúc gửi) về `Pending`.

    `cutoff` là mốc 'yyyy-mm-dd HH:MM:SS'; dòng nào giành từ trước mốc đó mà vẫn
    chưa xong thì coi như lượt gửi đã chết. Không có bước này thì một lần app
    crash là dòng đó không bao giờ được gửi nữa.
    """
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "birthday_emails")
        return conn.execute(
            "UPDATE birthday_emails "
            f"SET status = ?, updated_at = datetime('now', 'localtime'){by} "
            "WHERE status = ? AND COALESCE(updated_at, '') < ?",
            [cv_schema.BIRTHDAY_EMAIL_PENDING] + by_params +
            [cv_schema.BIRTHDAY_EMAIL_SENDING, cutoff]).rowcount


def expire_birthday_emails(earliest_iso: str) -> int:
    """Quá hạn gửi bù → `Missed`: dòng còn chờ mà `due_date` đã lùi xa hơn mốc
    sớm nhất còn được gửi. Không tự gửi nữa, chỉ để người dùng nhìn thấy."""
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "birthday_emails")
        return conn.execute(
            "UPDATE birthday_emails "
            f"SET status = ?, updated_at = datetime('now', 'localtime'){by} "
            "WHERE status IN (?, ?) AND due_date < ?",
            [cv_schema.BIRTHDAY_EMAIL_MISSED] + by_params +
            [cv_schema.BIRTHDAY_EMAIL_PENDING, cv_schema.BIRTHDAY_EMAIL_FAILED,
             earliest_iso]).rowcount


def mark_birthday_email_sent(row_id) -> None:
    """Gửi xong. SQL viết tay vì `attempts + 1` là BIỂU THỨC — `_update` chỉ gán
    được giá trị có sẵn."""
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "birthday_emails")
        conn.execute(
            "UPDATE birthday_emails "
            "SET status = ?, sent_at = datetime('now', 'localtime'), "
            "    attempts = COALESCE(attempts, 0) + 1, last_error = NULL, "
            f"    updated_at = datetime('now', 'localtime'){by} "
            "WHERE birthday_email_id = ?",
            [cv_schema.BIRTHDAY_EMAIL_SENT] + by_params + [row_id])


def mark_birthday_email_failed(row_id, error: str,
                              status: str = "", count_attempt: bool = True) -> None:
    """Không gửi được. `status` để trống thì là `Failed` (còn thử lại được);
    truyền `Cancelled` cho trường hợp không bao giờ nên thử lại nữa.

    `count_attempt=False` cho các lỗi KHÔNG PHẢI do lượt gửi này (vd chưa tra
    được thiệp) — không đẩy số lần thử lên oan.
    """
    with get_connection() as conn:
        by, by_params = _audit_update(conn, "birthday_emails")
        conn.execute(
            "UPDATE birthday_emails "
            f"SET status = ?, last_error = ?, "
            f"    attempts = COALESCE(attempts, 0) + {1 if count_attempt else 0}, "
            f"    updated_at = datetime('now', 'localtime'){by} "
            "WHERE birthday_email_id = ?",
            [status or cv_schema.BIRTHDAY_EMAIL_FAILED, error] + by_params + [row_id])


def count_birthday_emails(status: str = "", year=None) -> int:
    sql = ["SELECT COUNT(*) FROM birthday_emails WHERE 1=1"]
    params: list = []
    if status:
        sql.append("AND status = ?")
        params.append(status)
    if year:
        sql.append("AND due_date LIKE ?")
        params.append(f"{int(year)}-%")
    with get_connection() as conn:
        return conn.execute(" ".join(sql), params).fetchone()[0]
