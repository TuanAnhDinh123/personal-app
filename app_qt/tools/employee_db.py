"""Quản lý nhân viên (SQLite) — bản PySide6.

Giao diện dựng theo mẫu tool "Quản lý CV ứng viên": tìm kiếm (từ khóa + lọc bộ
phận / giới tính / level) + bảng liệt kê đầy đủ cột (có checkbox) + CRUD.
Tầng dữ liệu dùng lại app.core.cv_repository (bảng `employees`).
"""
import datetime
import os
import re
from typing import NamedTuple

from PySide6.QtCore import QPoint, Qt
from PySide6.QtWidgets import (
    QCheckBox, QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit, QMenu,
    QTextEdit, QVBoxLayout, QWidget,
)

from app.core import (
    application_form, config, employee_excel, employee_sync, settings, shared_db,
)
from app.core import cv_repository as repo
from app.core import cv_schema
from app_qt import dialogs, theme, widgets
from app_qt.base_tool import BaseTool
from app_qt.components import resignation_export
from app_qt.components.column_picker import ColumnPicker
from app_qt.components.form_dialog import FormDialog
from app_qt.components.modal import ModalDialog
from app_qt.components.progress_dialog import ProgressDialog
from app_qt.components.table import DataTable

try:
    import openpyxl
    _OPENPYXL_OK = True
except ImportError:
    _OPENPYXL_OK = False

# ──────────────── BỐ CỤC FILE EXCEL — KHAI Ở employee_excel.py ─────────────
# Tên cột · thứ tự cột · cột nào bỏ qua · ô nào của Copy row đều nằm MỘT CHỖ ở
# app/core/employee_excel.py (`COLUMNS`). Ở đây chỉ lấy ra dùng: cấu trúc file
# đổi thì sửa bên đó, mọi thứ dưới đây tự đi theo.
_DEPT_TEXT = employee_excel.DEPT_TEXT      # tra theo departments.short_name
_LEVEL_TEXT = employee_excel.LEVEL_TEXT    # tra theo levels.level_name
_CC_TEXT = employee_excel.CC_TEXT          # tra theo cost_centers.code
_ETYPE_TEXT = employee_excel.ETYPE_TEXT    # tra theo employee_types.code

# Tiêu đề cột (đã chuẩn hóa) → field bảng `employees`. Import & đồng bộ KHỚP
# THEO TÊN CỘT, không theo thứ tự, nên đổi chỗ cột hay thêm cột lạ đều không vỡ.
_EXCEL_HEADER_MAP = employee_excel.header_map()

# Tiêu đề CỐ TÌNH bỏ qua khi import — gặp thì im lặng bỏ, không báo "cột lạ".
_EXCEL_IGNORED_HEADERS = employee_excel.ignored_headers()

_norm = employee_excel.norm


def _cell_str(value):
    """Đổi 1 ô Excel → chuỗi. Ngày/giờ → 'dd/mm/yyyy'; còn lại strip chuỗi."""
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%d/%m/%Y")
    return str(value).strip()


_PHONE_SPLIT_RE = re.compile(r"[,;/\n]+")


def _normalize_phones(text):
    """Chuẩn hóa 1 ô số điện thoại → chuỗi nhiều số ngăn cách bởi "; ".

    Cột `phone` có thể chứa nhiều số (1 nhân viên nhiều SĐT) — file Excel
    thường gộp chung 1 ô, ngăn cách bởi dấu phẩy/chấm phẩy/gạch chéo/xuống
    dòng. Ghép lại đồng nhất về "; " để hiển thị & tìm kiếm (LIKE) nhất quán.
    """
    parts = [p.strip() for p in _PHONE_SPLIT_RE.split(text) if p.strip()]
    return "; ".join(parts)


# Dò dòng header THẬT trong N dòng đầu file — file gốc thường có vài dòng
# tiêu đề/logo/ghi chú phía trên (đôi khi bị ẨN) trước khi tới dòng tên cột.
_HEADER_SCAN_ROWS = 20
_HEADER_MIN_MATCHES = 3    # số cột khớp tối thiểu để coi 1 dòng là header thật
_KNOWN_HEADERS = set(_EXCEL_HEADER_MAP) | _EXCEL_IGNORED_HEADERS


def _scan_header(ws):
    """(dòng header, số cột khớp) của một sheet.

    Quét `_HEADER_SCAN_ROWS` dòng đầu, chọn dòng có nhiều ô khớp tên cột đã
    biết (`_EXCEL_HEADER_MAP`/`_EXCEL_IGNORED_HEADERS`) nhất.
    """
    best_row, best_score = 1, -1
    for row_idx, row in enumerate(
            ws.iter_rows(min_row=1, max_row=_HEADER_SCAN_ROWS, values_only=True), start=1):
        score = sum(1 for v in row if v and _norm(v) in _KNOWN_HEADERS)
        if score > best_score:
            best_row, best_score = row_idx, score
    return best_row, best_score


def _find_header_row(ws):
    """Dòng chứa tên cột thật (1-based). Không dòng nào đạt tối thiểu
    `_HEADER_MIN_MATCHES` → coi dòng 1 là header (hành vi cũ, để không vỡ với
    file đơn giản không có phần tiêu đề thừa phía trên).
    """
    row, score = _scan_header(ws)
    return row if score >= _HEADER_MIN_MATCHES else 1


def _pick_sheet(wb):
    """(sheet dữ liệu nhân viên, dòng header) — KHÔNG dùng `wb.active`.

    File HC thật có cả chục sheet (Code, Termination, Draft, print…) và sheet
    đang mở lúc lưu file mới là sheet "active" — file mẫu nhận được active là
    sheet `Code`, import thẳng vào đó thì nuốt nhầm bảng danh mục. Nên:
      1) chỉ xét sheet ĐANG HIỆN: ưu tiên tên chứa "personnel data" (tên có thể
         thừa dấu cách; nhiều sheet khớp thì tên không có "backup" trước), không
         có thì lấy sheet nhiều cột khớp tên cột đã biết nhất,
      2) không sheet hiện nào phù hợp mới xét sheet ẨN, theo cùng cách — file HC
         có bản backup ẩn cùng kiểu tên đứng trước bản đang dùng,
      3) vẫn không sheet nào đạt → quay về sheet active.
    """
    def hidden(ws):
        return ws.sheet_state != "visible"

    for state in (False, True):
        sheets = [ws for ws in wb.worksheets if hidden(ws) is state]
        named = [ws for ws in sheets if "personnel data" in _norm(ws.title)]
        if named:
            ws = min(named, key=lambda w: "backup" in _norm(w.title))
            return ws, _find_header_row(ws)
        scored = [(ws, *_scan_header(ws)) for ws in sheets]
        scored = [c for c in scored if c[2] >= _HEADER_MIN_MATCHES]
        if scored:
            ws, row, _score = max(scored, key=lambda c: c[2])
            return ws, row
    return wb.active, _find_header_row(wb.active)


# ─────────────────────────────────────────────────────────────────────────
#  BỀ RỘNG (px) CÁC CỘT BẢNG NHÂN VIÊN — chỉnh tùy ý ở đây.
#  Cột không khai báo ở đây dùng EMP_COL_WIDTH_DEFAULT.
# ─────────────────────────────────────────────────────────────────────────
EMP_COL_WIDTH_DEFAULT = 130

EMP_COL_WIDTHS = {
    "employee_id":       56,   # vừa đủ 4 ký tự (kể cả padding 8px 2 bên)
    "code":              90,
    "global_code":       100,
    "full_name":         170,
    "surname":           90,
    "middle_name":       100,
    "name":              90,
    "date_of_birth":     95,
    "gender":            70,
    "phone":             160,
    "email":             210,
    "company_email":     210,
    "level_name":        90,
    "department_name":   140,
    "permanent_address": 200,
    "temporary_address": 200,
    "city":              110,
    "work_status":       90,
    "cost_center_code":  95,
    "employee_type_code": 95,
    "collar":            100,
    "emergency_contact_name": 160,
    "emergency_contact_phone": 130,
    "children_count":    80,
    "dependants":        80,
    "age":               60,
    "job_title":         180,
    "manager_name":      160,
    "changing_notes":    220,
    "note":              220,
}

_W = EMP_COL_WIDTHS

# Cột bảng NHÂN VIÊN: (khóa, tiêu đề, canh lề) — sinh từ bố cục file, nên thứ
# tự cột trên bảng LUÔN bám đúng thứ tự cột trong file "Personnel Data" (đọc
# bảng trên app là dò được sang file). Các cột chỉ app mới có (ID, CC group,
# Status, Interviewer…) chèn cạnh cột cùng chủ đề — xem `APP_COLUMNS`.
# Bề rộng từng cột chỉnh ở EMP_COL_WIDTHS phía trên.
_EMP_COLUMN_SPECS = employee_excel.table_columns()

# Cột bảng dạng DataTable cần: (khóa, tiêu đề, rộng, canh lề).
_EMP_COLUMNS = [(key, title, _W.get(key, EMP_COL_WIDTH_DEFAULT), align)
                for key, title, align in _EMP_COLUMN_SPECS]

# THỨ TỰ CỘT KHI COPY DÒNG (chuột phải → Copy row) — cũng sinh từ bố cục file.
#
# Danh sách này ĐỘC LẬP với cột hiển thị: dữ liệu lấy thẳng từ kết quả truy vấn
# nên người dùng ẩn/hiện cột trên UI KHÔNG làm đổi số cột hay thứ tự cột được
# copy. Dán bắt đầu từ CỘT A của một dòng trống trong file (thao tác dùng khi
# THÊM nhân viên mới). Mỗi ô là: khóa cột → dán giá trị · None → ô trống giữ
# chỗ cho cột file có mà DB không lưu · hàm → ô ghép từ nhiều cột · chuỗi mở
# đầu "=" → dán CÔNG THỨC của chính file.
#
# Đây là chỗ DUY NHẤT bám VỊ TRÍ cột (mọi chỗ khác khớp theo tên), nên file
# thêm/bớt một cột là lệch hết từ đó trở đi mà không có dấu hiệu gì — vì vậy
# mỗi lượt đọc file đều đối chiếu lại bố cục, xem `employee_excel.layout_mismatches`.
_EMP_COPY_COLUMNS = employee_excel.copy_layout()

# Đọc row[key] an toàn cho cả sqlite3.Row lẫn dict; thiếu/NULL → "".
_row_value = employee_excel.row_value

# Bảng có ~90 cột → UI KHÔNG hiện hết. Đây là các cột hiện MẶC ĐỊNH; người dùng
# bật/tắt thêm ở modal "Columns" (lựa chọn được lưu lại).
_EMP_DEFAULT_COLUMNS = [
    "code", "global_code", "full_name", "date_of_birth", "gender",
    "phone", "company_email", "manager_name", "department_name",
    "cost_center_code", "job_title",
]

# Nhóm cột cho modal chọn cột. Khai báo là (tên nhóm, KHÓA CỘT MỞ ĐẦU nhóm):
# nhóm được CẮT TRỰC TIẾP từ _EMP_COLUMN_SPECS, mỗi nhóm là một đoạn LIỀN NHAU
# của bảng. Nhờ vậy đọc dọc modal ra ĐÚNG thứ tự cột trên bảng (và do đó đúng
# thứ tự file Excel), còn cột thêm mới vào _EMP_COLUMN_SPECS tự rơi vào nhóm
# chứa nó, không phải khai hai nơi và không bao giờ lệch nhau nữa.
#
# Tên nhóm gọi theo NỘI DUNG của đoạn đó trong file Excel, không phải theo các
# mục của cv_schema.py — file xếp xen kẽ chủ đề (vd "Place of birth" nằm giữa
# khối học vấn và khối giấy tờ) nên nhóm phải bám file mới liền mạch được.
_EMP_COLUMN_SECTIONS = [
    ("Identity",                             "employee_id"),
    ("Personal info",                        "full_name"),
    ("Organization & job",                   "date_of_employment"),
    ("Contract",                             "contract_permanency"),
    ("Termination",                          "termination_date"),
    ("Education",                            "qualification"),
    ("Origin & ID card",                     "place_of_birth"),
    ("Bank · tax · insurance · passport",    "bank_account_no"),
    ("Emergency contact",                    "emergency_contact_name"),
    ("Address & email",                      "city"),
    ("Family · religion",                    "marital_status"),
    ("Job attributes",                       "driving_forklift"),
    ("Figures (computed by the app)",        "years_of_service"),
    ("Classification",                       "labor_type"),
    ("Notes",                                "changing_notes"),
    ("Seniority & position",                 "seniority_date"),
]


def _build_column_groups():
    """[(tên nhóm, [khóa cột…])…] — cắt _EMP_COLUMN_SPECS theo các mốc mở đầu
    khai ở _EMP_COLUMN_SECTIONS. Mốc không tìm thấy (đổi tên cột mà quên sửa)
    bị bỏ qua: nhóm liền trước nuốt luôn đoạn đó thay vì làm mất cột.
    """
    keys = [key for key, _title, _align in _EMP_COLUMN_SPECS]
    marks = sorted((keys.index(first), title)
                   for title, first in _EMP_COLUMN_SECTIONS if first in keys)
    return [(title, keys[i:marks[n + 1][0] if n + 1 < len(marks) else len(keys)])
            for n, (i, title) in enumerate(marks)]


_EMP_COLUMN_GROUPS = _build_column_groups()

# Khóa cột trên bảng → khóa field trên form, cho 4 cột danh mục: bảng hiện TEXT,
# form chọn id.
_FORM_KEYS = {
    "department_name": "department_id",
    "cost_center_code": "cost_center_id",
    "employee_type_code": "employee_type_id",
    "level_name": "level_id",
}

# Section cấu hình để nhớ tập cột người dùng đã chọn (%APPDATA%/…/config.json).
_CFG_SECTION = "employee_db"
_CFG_COLUMNS = "visible_columns"
# Đánh số phiên bản của _EMP_DEFAULT_COLUMNS: TĂNG số này khi đổi danh sách cột
# mặc định → cấu hình đã lưu của người dùng bị bỏ qua MỘT LẦN để họ thấy ngay
# tập cột mặc định mới (không phải tự bấm "Reset to default").
_CFG_COLUMNS_VERSION = "columns_default_version"
_EMP_COLUMNS_VERSION = 2


def _dept_options():
    return {d["department_name"] or f"#{d['department_id']}": d["department_id"]
            for d in repo.list_departments()}


def _level_options():
    """Danh sách cho ô lọc/form Level: lấy theo bảng danh mục `levels` (Master
    Data → Levels), giữ đúng thứ tự sort_order. {tên hiển thị: level_id}."""
    return {r["level_name"] or f"#{r['level_id']}": r["level_id"]
            for r in repo.list_levels()}


def _cost_center_options():
    """{"VN1012 · VNPlant": cost_center_id} — ô chọn cost center trong form."""
    out = {}
    for r in repo.list_cost_centers():
        label = r["code"] or f"#{r['cost_center_id']}"
        if r["group_function"]:
            label += f" · {r['group_function']}"
        out[label] = r["cost_center_id"]
    return out


def _employee_type_options():
    """{"WC · White Collar": employee_type_id} — ô chọn loại nhân viên."""
    out = {}
    for r in repo.list_employee_types():
        label = r["code"] or f"#{r['employee_type_id']}"
        if r["collar"]:
            label += f" · {r['collar']}"
        out[label] = r["employee_type_id"]
    return out


# Ô chọn của form nhân viên: gõ để tìm, chỉ nhận mục có trong danh mục; giá trị
# cũ nằm ngoài danh mục thì giữ lại và cảnh báo (xem FormDialog).
_SEARCHABLE = {"searchable": True, "keep_unknown": True}


def _codes(code_type):
    """Hàm nạp một danh mục Code lists — đọc DB lúc MỞ FORM nên giá trị vừa thêm
    ở Master Data hiện ra ngay."""
    return lambda: repo.list_code_values(code_type)


def _pick(key, label, choices):
    """Ô nhập lưu TEXT, chọn từ danh mục. `choices` = list hoặc hàm trả list."""
    return {"key": key, "label": label, "kind": "choice", "choices": choices,
            "allow_empty": True, **_SEARCHABLE}


def _application_form_catalogs():
    """{field: danh sách giá trị hợp lệ} cho lượt AI đọc đơn dự tuyển."""
    return {
        "gender": cv_schema.EMPLOYEE_GENDER_CHOICES,
        "marital_status": cv_schema.MARITAL_STATUS_CHOICES,
        **{field: repo.list_code_values(code_type) for field, code_type in (
            ("religion", cv_schema.CODE_TYPE_RELIGION),
            ("emergency_contact_relationship", cv_schema.CODE_TYPE_RELATIONSHIP),
            ("city", cv_schema.CODE_TYPE_CITY),
            ("qualification", cv_schema.CODE_TYPE_QUALIFICATION),
            ("qualification_vn", cv_schema.CODE_TYPE_QUALIFICATION_VN),
            ("education", cv_schema.CODE_TYPE_EDUCATION),
            ("id_issued_place", cv_schema.CODE_TYPE_ID_ISSUED_PLACE),
            ("job_title", cv_schema.CODE_TYPE_JOB_TITLE),
        )},
    }


# Bốn cột TEXT trong file Excel được tra sang id của bảng danh mục khi import.
# (sentinel trong rec, field DB, hàm nạp danh mục, cột khớp, cột id, tên cột Excel)
#
# Tên cột Excel lấy từ SSOT — thông báo lỗi phải gọi cột đúng cái tên người
# dùng nhìn thấy khi mở file, nên đổi tên cột bên file là chỗ này tự đổi theo.
_T = employee_excel.file_title

_MASTER_LOOKUPS = (
    (_DEPT_TEXT, "department_id", repo.list_departments,
     "short_name", "department_id", _T(_DEPT_TEXT)),
    (_CC_TEXT, "cost_center_id", repo.list_cost_centers,
     "code", "cost_center_id", _T(_CC_TEXT)),
    (_ETYPE_TEXT, "employee_type_id", repo.list_employee_types,
     "code", "employee_type_id", _T(_ETYPE_TEXT)),
    (_LEVEL_TEXT, "level_id", repo.list_levels,
     "level_name", "level_id", _T(_LEVEL_TEXT)),
)

# Cột dạng "const" (danh sách giá trị cố định, xem cv_schema.py) — không tra
# bảng danh mục nhưng vẫn phải khớp CHÍNH XÁC một trong các giá trị cho phép,
# nếu không import sẽ ghi sai/lệch với UI (dropdown chỉ hiển thị đúng các giá
# trị này). (field DB, tên cột Excel, danh sách giá trị hợp lệ)
_CHOICE_FIELDS = (
    ("gender", _T("gender"), cv_schema.GENDER_CHOICES),
    ("marital_status", _T("marital_status"), cv_schema.MARITAL_STATUS_CHOICES),
    ("contract_permanency", _T("contract_permanency"),
     cv_schema.CONTRACT_PERMANENCY_CHOICES),
    ("direct_indirect", _T("direct_indirect"), cv_schema.DIRECT_INDIRECT_CHOICES),
)

# Cột LƯU TEXT nhưng giá trị phải nằm trong một DANH MỤC ĐỘNG (bảng DB người
# dùng tự sửa ở Master Data). Khác hai nhóm trên: `_MASTER_LOOKUPS` đổi text
# sang id rồi mới lưu, `_CHOICE_FIELDS` so với hằng cứng trong code — còn ở đây
# text được lưu NGUYÊN VĂN, danh mục chỉ đóng vai người gác cổng để mọi nhân
# viên viết giống nhau (lọc/nhóm mới gom đúng).
# (field DB, tên cột Excel, hàm trả danh sách giá trị hợp lệ)
_TEXT_LOOKUPS = (
    ("sub_function", _T("sub_function"), repo.list_function_names),
    ("qualification", _T("qualification"),
     lambda: repo.list_code_values(cv_schema.CODE_TYPE_QUALIFICATION)),
    ("qualification_vn", _T("qualification_vn"),
     lambda: repo.list_code_values(cv_schema.CODE_TYPE_QUALIFICATION_VN)),
    ("id_issued_place", _T("id_issued_place"),
     lambda: repo.list_code_values(cv_schema.CODE_TYPE_ID_ISSUED_PLACE)),
)

# Viết tắt giới tính hay gặp trong file Excel HC ("M"/"F") — coi là hợp lệ,
# tự chuẩn hóa về đúng giá trị trong GENDER_CHOICES trước khi validate/lưu.
_GENDER_ALIASES = {"M": "Male", "F": "Female"}


class _HeaderInfo(NamedTuple):
    """Những gì đọc được từ DÒNG TIÊU ĐỀ của file, ngoài phần dữ liệu.

    fields  – field mà file CÓ cột, kể cả cột trống trơn. Lượt đồng bộ cần đúng
              thông tin này để phân biệt "file không quản cột này" với "ô này
              đã bị xóa trong file".
    unknown – tiêu đề bị bỏ qua: không nhận diện được, hoặc nằm ngoài bảng
              chính (báo lại cho người dùng).
    issues  – chỗ bố cục file lệch so với `employee_excel.COLUMNS`.
    sheet   – tên sheet đã đọc.
    """

    fields: set
    unknown: list
    issues: list
    sheet: str = ""


def _canon_choice(value, choices):
    """Chuẩn hóa 1 giá trị về ĐÚNG CASING trong `choices` (so sánh không phân
    biệt hoa/thường — vd "widowed"/"WIDOWED" đều về "Widowed"). Trả nguyên giá
    trị đã strip nếu không khớp giá trị nào (để validate báo lỗi đúng chỗ).
    """
    v = value.strip()
    low = v.lower()
    for c in choices:
        if low == c.lower():
            return c
    return v


# ───────────────────── ĐỒNG BỘ VỚI FILE EXCEL CỦA HR ────────────────────────
# Nút "Sync with Excel" đọc lại chính file "Personnel Data" (đường dẫn đặt ở
# ⚙️ Settings) rồi đối chiếu từng mã NV với DB. Logic so sánh/ghi nằm ở
# app/core/employee_sync.py, bố cục cột ở app/core/employee_excel.py — ở đây chỉ
# ghép hai thứ lại.

# Bốn cột danh mục lưu ID trong DB → khi so sánh phải đọc TEXT ở cột nối bảng
# tương ứng của dòng truy vấn (xem cv_repository._EMPLOYEE_SELECT).
_SYNC_ROW_KEYS = employee_excel.sync_row_keys()

# Cột KHÔNG đồng bộ: `code` là khóa khớp hai bên nên không bao giờ lệch.
_SYNC_SKIP_FIELDS = {"code"}

# Số dòng "vắng mặt trong file" mà quá thì hỏi lại trước khi mở modal nghỉ việc.
_MAX_RESIGNATION_ROWS = 150


# Số người mới mà quá thì hỏi lại trước khi mở modal thêm người.
_MAX_NEW_ROWS = 150


def _sync_field_specs():
    """[(khóa trong bản ghi Excel, khóa trong dòng DB, nhãn)] — mọi cột đồng bộ
    được. Suy thẳng từ bố cục file nên thêm một cột vào `employee_excel.COLUMNS`
    là lượt đồng bộ tự so thêm cột đó, không phải khai ở hai nơi.
    """
    labels = employee_excel.sync_labels()
    specs, seen = [], set()
    for value in _EXCEL_HEADER_MAP.values():
        for rec_key in (value if isinstance(value, tuple) else (value,)):
            if rec_key in seen or rec_key in _SYNC_SKIP_FIELDS:
                continue
            seen.add(rec_key)
            row_key = _SYNC_ROW_KEYS.get(rec_key, rec_key)
            specs.append((rec_key, row_key, labels.get(row_key, row_key)))
    return specs


def _sync_resolver():
    """Hàm đổi (khóa trong bản ghi Excel, text) → (field DB, giá trị ghi xuống).

    Bốn cột danh mục lưu id nên phải tra bảng master; text không khớp danh mục
    nào trả (None, None) → ô đó không được ghi. Khác Bulk Import (một ô sai là
    chặn cả file): lúc đồng bộ mỗi ô là một thay đổi độc lập, bỏ riêng ô sai vẫn
    ghi đúng được các ô còn lại.

    Ô TRỐNG là lệnh xóa hợp lệ (file có cột đó nhưng để trắng) → cột danh mục
    ghi NULL, tức bỏ liên kết, chứ không phải "không tra được".
    """
    tables = {sentinel: {_norm(r[match_col]): r[id_col]
                         for r in loader() if r[match_col]}
              for sentinel, _field, loader, match_col, id_col, _label in _MASTER_LOOKUPS}
    fields = {sentinel: field for sentinel, field, *_rest in _MASTER_LOOKUPS}

    def resolve(field, value):
        if field not in tables:
            return field, value
        if not _norm(value):
            return fields[field], None
        row_id = tables[field].get(_norm(value))
        return (fields[field], row_id) if row_id is not None else (None, None)

    return resolve


def _value_checker():
    """Hàm kiểm tra (khóa trong bản ghi Excel, giá trị) → None nếu hợp lệ, hoặc
    (tên cột Excel, lý do). Danh mục nạp một lần lúc dựng hàm.

    Ba nhóm cột: `_MASTER_LOOKUPS` (lưu id của bảng danh mục) · `_CHOICE_FIELDS`
    (hằng cứng trong code) · `_TEXT_LOOKUPS` (lưu text, khớp danh mục động; danh
    mục rỗng thì bỏ qua, chặn vì một danh mục chưa có dòng nào là vô lý).
    """
    rules = {}     # khóa → (tên cột, hàm chuẩn hóa, tập hợp lệ, lý do)
    for sentinel, _field, loader, match_col, _id_col, label in _MASTER_LOOKUPS:
        rules[sentinel] = (label, _norm,
                           {_norm(r[match_col]) for r in loader() if r[match_col]},
                           "Not found in master data — add it there, "
                           "or fix the spelling in Excel")
    for field, label, choices in _CHOICE_FIELDS:
        rules[field] = (label, str, set(choices),
                        f"Must be one of: {', '.join(choices)}")
    for field, label, loader in _TEXT_LOOKUPS:
        values = loader()
        if values:
            rules[field] = (label, _norm, {_norm(v) for v in values},
                            "Not in the list — add it in Master Data, "
                            "or fix the spelling in Excel")

    def check(field, value):
        if field not in rules or not value:
            return None
        label, clean, allowed, reason = rules[field]
        return None if clean(value) in allowed else (label, reason)

    return check


def _split_invalid(changes):
    """(ô lệch ghi được, ô lệch có giá trị ngoài danh mục) — ô ngoài danh mục
    được báo lại thay vì cho người dùng tick để ghi một giá trị sai."""
    check = _value_checker()
    good, bad = [], []
    for change in changes:
        (bad if check(change["field"], change["new"]) else good).append(change)
    return good, bad


def _to_record(resolve, rec):
    """Bản ghi Excel → dict đúng cột bảng `employees` (đổi text danh mục sang id;
    ô không tra được thì bỏ, tức để trống)."""
    pairs = (resolve(k, v) for k, v in rec.items() if k != "_row")
    return {field: value for field, value in pairs if field is not None}


def _bullets(lines, limit=10):
    """Danh sách gạch đầu dòng, quá `limit` thì ghi số còn lại."""
    shown = [f"• {line}" for line in lines[:limit]]
    if len(lines) > limit:
        shown.append(f"… and {len(lines) - limit} more")
    return "\n".join(shown)


def _sample(values, limit=6):
    """Vài giá trị đầu để ghép vào dòng cảnh báo — dài quá thì cắt, thêm "…"."""
    shown = ", ".join(str(v) for v in values[:limit])
    return shown + (" …" if len(values) > limit else "")


class _DuplicatesDialog(ModalDialog):
    """Modal cảnh báo người trong file Excel đã có sẵn trong app (Bulk Import).

    `dups` = [{code, full_name, reason}] lấy từ file, kèm lý do bị coi là trùng.
    Trả về True (nhập tiếp, bỏ qua các dòng trùng) / False (hủy) qua .run().
    """

    def __init__(self, parent, dups):
        super().__init__(parent, "md")
        self._result = False
        card, lay = self.build_shell(f"Duplicate employees · {len(dups)}")

        desc = QLabel("These rows look like people who are already in the app, or "
                      "who appear more than once in the file. They will be "
                      "skipped if you continue:")
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        table = DataTable([
            ("code", "Emp code", 110),
            ("full_name", "Name in Excel", 190),
            ("reason", "Why it is a duplicate", 340),
        ], stretch_key="reason")
        table.set_rows(dups)
        table.setMinimumHeight(min(260, self.modal_h))
        lay.addWidget(table, 1)
        self.set_grow_region(table)

        widgets.hint(card, "Run Sync with Excel afterwards: it can link these rows "
                           "to employees who have no employee code yet, and lets "
                           "you decide on people who only look alike.")

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "Import the rest, skip duplicates",
                                      variant="success", icon="check",
                                      command=lambda: self._choose(True)))
        foot.addWidget(widgets.button(card, "Cancel import", variant="neutral",
                                      icon="x", command=lambda: self._choose(False)))
        foot.addStretch(1)
        lay.addLayout(foot)

    def _choose(self, value):
        self._result = value
        self.accept()

    def run(self):
        self.exec()
        return self._result


class _InvalidValuesDialog(ModalDialog):
    """Modal chặn import khi có ô KHÔNG khớp danh mục / danh sách giá trị cố
    định (xem `_MASTER_LOOKUPS` · `_CHOICE_FIELDS` · `_TEXT_LOOKUPS`).

    Không có lựa chọn "vẫn import" — bắt buộc sửa lại file Excel rồi nhập lại
    từ đầu: sai một ô ở các cột này là dữ liệu tra cứu/lọc sai lệch, mà lọt vào
    DB rồi thì phải dò lại từng dòng mới thấy.

    `issues` = list[dict] với khóa row (số dòng Excel), column (tên cột Excel),
    value (giá trị gốc trong ô), reason (lý do không khớp).
    """

    def __init__(self, parent, issues):
        super().__init__(parent, "md")
        card, lay = self.build_shell(f"Invalid values in Excel · {len(issues)}")

        desc = QLabel(
            "These cells don't match master data or the allowed value list. "
            "Fix them in the Excel file, then run Bulk Import again — "
            "nothing has been imported yet.")
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        table = DataTable([
            ("row", "Excel row", 90, "center"),
            ("column", "Column", 220),
            ("value", "Value found", 200),
            ("reason", "Reason", 260),
        ])
        table.set_rows(issues)
        table.setMinimumHeight(min(320, self.modal_h))
        lay.addWidget(table, 1)
        self.set_grow_region(table)

        hint = QLabel("Select a cell and press Ctrl+C (or right-click → Copy) "
                     "to copy a value.")
        hint.setObjectName("Hint")
        hint.setWordWrap(True)
        lay.addWidget(hint)

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "Close", variant="neutral",
                                      icon="x", command=self.accept))
        foot.addStretch(1)
        lay.addLayout(foot)

    def run(self):
        self.exec()


class _TickDialog(ModalDialog):
    """Modal duyệt một danh sách bằng ô tick, nền chung cho *Link employees* và
    *New employees*. Dòng nào có `checked` = True thì tick sẵn."""

    def __init__(self, parent, title, message, columns, rows, ok_label, hints=(),
                 stretch_key=None):
        super().__init__(parent, "lg")
        self._accepted = False
        card, lay = self.build_shell(title)

        desc = QLabel(message)
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        self.table = DataTable(columns, pk="_id", checkable=True,
                               stretch_key=stretch_key)
        self.table.set_rows(rows)
        self.table.set_checked_ids(r["_id"] for r in rows if r["checked"])
        self.table.setMinimumHeight(min(320, self.modal_h))
        lay.addWidget(self.table, 1)
        self.set_grow_region(self.table)

        for text in hints:
            widgets.hint(card, text)

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, ok_label, variant="success",
                                      icon="check", command=self._ok))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        lay.addLayout(foot)

    def _ok(self):
        self._accepted = True
        self.accept()

    def run(self):
        """Các dòng được tick, hoặc [] nếu người dùng hủy."""
        self.exec()
        return self.table.checked_rows() if self._accepted else []


def _link_dialog(parent, links):
    """Modal ghép dòng Excel với người trong app chưa có mã NV."""
    return _TickDialog(
        parent, f"Link employees · {len(links)}",
        "These employee codes are not in the app yet, but each row matches one "
        "employee who has no code. Ticked rows give that employee the code from "
        "the file instead of adding a second record.",
        [("code", "Code in Excel", 110), ("full_name", "Name in Excel", 180),
         ("app_name", "Name in the app", 180), ("basis", "Matched by", 160)],
        links, "Link ticked employees", stretch_key="basis",
        # Mỗi gợi ý vừa một dòng: chữ xuống dòng thì bị bảng đè lên.
        hints=["Matches by name and date of birth are not ticked: check they are "
               "the same person first.",
               "Rows left unticked are not linked, and not added as new employees."])


def _new_employees_dialog(parent, new):
    """Modal thêm những người có trong file mà app chưa có."""
    rows = [{**e, "department": e["rec"].get(_DEPT_TEXT, ""),
             "date_of_employment": e["rec"].get("date_of_employment", ""),
             "termination_date": e["rec"].get("termination_date", "")}
            for e in new]
    hints = ["A value that is not in master data is left blank and listed at the "
             "end; the employee is still added."]
    alike = sum(1 for e in new if e["reason"])
    if alike:
        hints.append(f"⚠ {alike} unticked row(s) look like someone already in the "
                     "app. Tick them only if they are different people.")
    return _TickDialog(
        parent, f"New employees in the Excel file · {len(new)}",
        "These employees are in the Excel file but not in the app. Ticked rows "
        "are added to the app.",
        [("code", "Emp code", 85), ("full_name", "Full name", 150),
         # Cảnh báo đứng cạnh tên: để ở cuối thì khuất khỏi khung nhìn.
         *([("reason", "Check", 400)] if alike else []),
         ("department", "Department", 100),
         ("date_of_employment", "Date of employment", 140, "center"),
         ("termination_date", "Termination date", 130, "center")],
        rows, "Add ticked employees", hints=hints,
        stretch_key=None if alike else "full_name")


class _SyncSummaryDialog(ModalDialog):
    """Hộp tổng kết lượt đồng bộ. Cuộn được: danh sách ô bị bỏ, người chưa ghép…
    có thể dài hơn màn hình, hộp thông báo thường sẽ cắt mất."""

    def __init__(self, parent, title, text):
        super().__init__(parent, "sm")
        card, lay = self.build_shell(title)
        body = QTextEdit(card)
        body.setReadOnly(True)
        body.setPlainText(text)
        body.setMinimumHeight(160)
        lay.addWidget(body, 1)
        self.set_grow_region(body)
        foot = QHBoxLayout()
        foot.addStretch(1)
        foot.addWidget(widgets.button(card, "OK", variant="primary",
                                      command=self.accept))
        lay.addLayout(foot)

    def run(self):
        self.exec()


class _SyncChangesDialog(ModalDialog):
    """Modal duyệt các ô LỆCH giữa file Excel và app trước khi ghi xuống DB.

    Mỗi dòng là MỘT Ô của một nhân viên (không phải cả người): cùng một người có
    thể đúng ở cột này mà sai ở cột kia, gộp cả người thành một dòng thì muốn
    giữ lại một ô là phải bỏ luôn những ô khác. Các dòng tick sẵn — thường thì
    file Excel là bản mới nhất — bỏ tick dòng nào thì ô đó giữ nguyên giá trị
    đang có trong app. Trừ dòng có `keep`: ô xóa giá trị của người vừa ghép mã,
    dữ liệu đó lấy từ đơn dự tuyển mà file chưa kịp có.
    """

    def __init__(self, parent, changes, notes=()):
        super().__init__(parent, "lg")
        self._accepted = False
        card, lay = self.build_shell(f"Sync from Excel · {len(changes)} changes")

        desc = QLabel("The Excel file and the app disagree on these cells. "
                      "Ticked rows overwrite the app value with the Excel value.")
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        self.table = DataTable([
            ("code", "Emp code", 90),
            ("full_name", "Employee", 170),
            ("label", "Field", 150),
            ("old_text", "In the app", 190),
            ("new_text", "In Excel", 190),
        ], pk="_id", checkable=True, stretch_key="new_text")
        self.table.set_rows(changes)
        self.table.set_checked_ids(c["_id"] for c in changes if not c.get("keep"))
        self.table.setMinimumHeight(min(320, self.modal_h))
        lay.addWidget(self.table, 1)
        self.set_grow_region(self.table)

        widgets.hint(card, "Click the header checkbox to tick/untick everything. "
                           "Columns the file doesn't have are never touched.")
        cleared = sum(1 for c in changes if c.get("clears"))
        if cleared:
            widgets.hint(
                card, f'⚠ {cleared} of these rows CLEAR a value: the column is in '
                      f'the file but the cell is empty, shown as '
                      f'"{employee_sync.EMPTY_TEXT}". Untick them if the app value '
                      "should stay.")
        if any(c.get("keep") for c in changes):
            widgets.hint(card, "Cells that would clear a value of a newly linked "
                               "employee are not ticked, to keep the data from "
                               "their application form.")
        for note in notes:
            widgets.hint(card, note)

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "Apply ticked changes", variant="success",
                                      icon="check", command=self._ok))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        lay.addLayout(foot)

    def _ok(self):
        self._accepted = True
        self.accept()

    def run(self):
        """Các dòng được tick, hoặc [] nếu người dùng hủy."""
        self.exec()
        return self.table.checked_rows() if self._accepted else []


class _ResignationsDialog(ModalDialog):
    """Modal cho nhân viên ĐANG LÀM VIỆC trong app mà file Excel không còn dòng
    nào mang mã của họ — nhiều khả năng đã nghỉ việc.

    Không có ô tick: ĐIỀN NGÀY chính là cách chọn. Để trống ngày = chưa kết
    luận gì, người đó vẫn "đang làm việc" như cũ (app không tự suy diễn: vắng
    mặt trong file còn có thể vì HR chưa cập nhật, hay người đó mới vào).
    """

    def __init__(self, parent, rows, no_code=0):
        super().__init__(parent, "lg")
        self._accepted = False
        self._inputs = []   # [(employee_id, DateEdit, QLineEdit)]
        card, lay = self.build_shell(
            f"Employees missing from the Excel file · {len(rows)}")

        desc = QLabel(
            "These employees are still Working in the app, but the Excel file "
            "has no row with their employee code. Fill in a termination date to "
            "mark someone as resigned — leave it empty to keep them unchanged.")
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        body = QWidget()
        col = QVBoxLayout(body)
        col.setContentsMargins(0, 0, 8, 0)
        col.setSpacing(8)
        for row in rows:
            col.addWidget(self._row_card(body, row))
        col.addStretch(1)
        area = widgets.scroll_area(body)
        lay.addWidget(area, 1)
        self.set_grow_region(area)

        if no_code:
            widgets.hint(card, f"⚠ {no_code} working employee(s) have no employee "
                               "code yet and could not be matched against the "
                               "file — they are not listed here.")

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "Save resignations", variant="success",
                                      icon="save", command=self._ok))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        lay.addLayout(foot)

    def _row_card(self, parent, row):
        box = QFrame(parent)
        box.setObjectName("DetailCard")
        h = QHBoxLayout(box)
        h.setContentsMargins(14, 10, 14, 10)
        h.setSpacing(8)

        col = QVBoxLayout()
        col.setSpacing(2)
        name = QLabel(f"{_row_value(row, 'full_name') or '—'}  "
                      f"({_row_value(row, 'code') or 'no code'})", box)
        name.setObjectName("DetailNamePlain")
        col.addWidget(name)
        meta = QLabel(" · ".join(
            str(p) for p in (_row_value(row, "department_name"),
                             _row_value(row, "job_title")) if p) or "—", box)
        meta.setObjectName("DetailMeta")
        col.addWidget(meta)
        h.addLayout(col, 1)

        date = widgets.DateEdit(box)
        date.setFixedWidth(140)
        h.addWidget(date)
        reason = QLineEdit(box)
        reason.setPlaceholderText("Reason for leaving")
        reason.setFixedWidth(240)
        h.addWidget(reason)

        self._inputs.append((row["employee_id"], date, reason))
        return box

    def entries(self):
        """[(employee_id, ngày 'yyyy-mm-dd', lý do)] của các dòng ĐÃ điền ngày."""
        return [(eid, date.get(), reason.text().strip())
                for eid, date, reason in self._inputs if date.get()]

    def _ok(self):
        self._accepted = True
        self.accept()

    def run(self):
        self.exec()
        return self._accepted


class EmployeeDbTool(BaseTool):
    name = "Employees"
    description = "Search, manage work status, export reports."
    icon = "👥"
    category = "Employee"
    order = 10
    fills_height = True

    # Dựng thẳng thẻ full-height (giống CandidateDbTool) thay cho khung mặc định.
    def build(self, parent=None):
        repo.init_db()
        card = widgets.Card(parent)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(22, 10, 22, 18)
        lay.setSpacing(10)
        self._root = card

        widgets.section_label(card, "Search employees")
        self._build_search_bar(lay)

        # Dựng bảng TRƯỚC thanh nút (nút "Columns" cần tham chiếu tới bảng),
        # nhưng thêm vào layout SAU để thứ tự hiển thị vẫn là: nút → bảng.
        #
        # KHÔNG có `on_double`: bảng nhân viên CHỈ ĐỌC. Nguồn sự thật là file
        # Excel "Personnel Data" của HR, dữ liệu vào app qua Bulk Import và nút
        # Sync with Excel — sửa tay trên một dòng thì lượt đồng bộ sau lại thấy
        # lệch và đòi ghi đè, nên mở form sửa ở đây chỉ tạo ra việc làm hai lần.
        self.table = DataTable(_EMP_COLUMNS, pk="employee_id",
                               stretch_key="email",
                               checkable=True, copy_keys=_EMP_COPY_COLUMNS,
                               menu_actions=[
                                   ("Enroll to course", self._enroll_to_course),
                                   ("Export resignation decision",
                                    self._export_resignation)])
        self._build_toolbar(lay)
        lay.addWidget(self.table, 1)

        self.count_lbl = QLabel("")
        self.count_lbl.setObjectName("Hint")
        lay.addWidget(self.count_lbl)

        self._reload()
        return card

    def build_body(self, parent):
        pass

    # -------------------------------------------------------------- tìm kiếm
    def _build_search_bar(self, lay):
        # Hàng 1: tìm theo MÃ NV — dán nguyên cột mã từ Excel (nhiều mã cách nhau
        # bởi dấu cách), khớp CHÍNH XÁC từng mã.
        self.ent_codes = QLineEdit()
        self.ent_codes.setPlaceholderText(
            "Search by employee code — paste multiple codes separated by spaces…")
        self.ent_codes.setClearButtonEnabled(True)
        self.ent_codes.addAction(widgets.svg_icon("idcard", theme.TEXT_MUTED, 16),
                                 QLineEdit.LeadingPosition)
        self.ent_codes.editingFinished.connect(self._reload)
        # Chừa thêm 9px phía trên: ô này là QLineEdit lấp kín băng của nó, còn ô
        # lọc `FilterSelect` ở hàng dưới tự có 9px trống trên/dưới (cao cố định
        # 54px, combo bên trong 36px, canh giữa). Không bù thì hàng đầu chỉ cách
        # nhãn "Search employees" 10px trong khi mọi hàng khác — và cả màn hình
        # Candidates — đều hở 19px.
        codes = QVBoxLayout()
        codes.setContentsMargins(0, 9, 0, 0)
        codes.addWidget(self.ent_codes)
        lay.addLayout(codes)

        # Hàng 2: ô tìm free-text (rộng hơn) + các ô lọc select + nút đặt lại.
        filters = QHBoxLayout()
        filters.setSpacing(10)
        self.ent_kw = QLineEdit()
        self.ent_kw.setPlaceholderText("Search…")
        self.ent_kw.setClearButtonEnabled(True)
        self.ent_kw.addAction(widgets.svg_icon("search", theme.TEXT_MUTED, 16),
                              QLineEdit.LeadingPosition)
        self.ent_kw.editingFinished.connect(self._reload)
        # Ô free-text: cùng CHIỀU CAO với ô select (QLineEdit & QComboBox chung
        # QSS → cao bằng nhau), chỉ chiếm phần rộng còn lại nên NHÌN dài hơn các
        # ô select một chút. Canh giữa theo chiều dọc để thẳng hàng với ô select
        # (ô select cao 54px, ô text ~36px → tự canh giữa cho khớp).
        filters.addWidget(self.ent_kw, 1, Qt.AlignVCenter)

        # Các ô select để bề rộng CỐ ĐỊNH & bằng nhau (nếu không, combo tự giãn
        # theo nội dung dài nhất — vd tên bộ phận — nuốt hết chỗ của ô text).
        self.sel_dept = widgets.FilterSelect("Department")
        self.sel_gender = widgets.FilterSelect("Gender")
        self.sel_level = widgets.FilterSelect("Level")
        self.sel_gender.set_options(cv_schema.GENDER_CHOICES)
        # self.sel_dept / self.sel_level nạp options ở _reload() (đọc từ DB).
        for w in (self.sel_dept, self.sel_gender, self.sel_level):
            w.setFixedWidth(180)
            w.changed.connect(self._reload)
            filters.addWidget(w, 0)

        filters.addWidget(widgets.button(None, "Reset", variant="neutral",
                                         icon="eraser", command=self._clear_filters), 0)
        lay.addLayout(filters)

    def _build_toolbar(self, lay):
        """Thanh nút: chỉ để LỘ việc làm thường xuyên — nhập đơn dự tuyển và
        đồng bộ với file Excel của HR; ba việc thi thoảng mới dùng (Add · Bulk
        Import · Reload) gom vào nút ⋮ bên phải cho thanh nút đỡ rối. Ghi danh
        khóa học vào bằng CHUỘT PHẢI trên bảng (xem menu_actions của DataTable)
        vì nó luôn thao tác trên dòng."""
        bar = QHBoxLayout()
        bar.setSpacing(6)
        B = widgets.button
        bar.addWidget(B(None, "Import application form", variant="primary",
                        icon="file-text", command=self._import_forms))
        bar.addWidget(B(None, "Sync with Excel", variant="info", icon="refresh",
                        command=self._sync_excel))
        bar.addStretch(1)

        # GLOBAL SCOPE (xem cv_repository._status_scope_sql): mặc định chỉ hiện
        # người ĐANG LÀM VIỆC. Tick vào đây thì ĐẢO danh sách — chỉ còn người đã
        # nghỉ việc, không phải gộp cả hai.
        self.chk_resigned_only = QCheckBox("Only resigned employees")
        self.chk_resigned_only.toggled.connect(self._reload)
        bar.addWidget(self.chk_resigned_only, 0, Qt.AlignVCenter)

        bar.addWidget(self._build_column_picker())
        bar.addWidget(self._build_more_button())
        lay.addLayout(bar)

    def _build_more_button(self):
        """Nút ⋮ (vuông, không chữ) mở menu các thao tác ít dùng."""
        self.btn_more = widgets.button(None, "", variant="neutral", icon="more",
                                       command=self._show_more_menu)
        self.btn_more.setFixedWidth(36)
        self.btn_more.setToolTip("More actions")
        return self.btn_more

    def _show_more_menu(self):
        """Menu ⋮ — bung ra ngay dưới nút, canh mép PHẢI (nút nằm sát mép phải)."""
        menu = QMenu(self._root)
        menu.addAction("Add", self._add)
        menu.addAction("Bulk Import", self._batch_import)
        menu.addSeparator()
        menu.addAction("Reload", self._reload)
        corner = self.btn_more.mapToGlobal(self.btn_more.rect().bottomRight())
        menu.exec(corner - QPoint(menu.sizeHint().width(), -4))

    def _build_column_picker(self):
        """Modal tích chọn cột hiển thị; nhớ lựa chọn qua config.json."""
        cfg = config.load(_CFG_SECTION)
        # Cấu hình lưu từ phiên bản cột mặc định CŨ → bỏ qua, dùng mặc định mới.
        saved = (cfg.get(_CFG_COLUMNS)
                 if cfg.get(_CFG_COLUMNS_VERSION) == _EMP_COLUMNS_VERSION else None)

        def _save(keys):
            cfg = config.load(_CFG_SECTION)
            cfg[_CFG_COLUMNS] = list(keys)
            cfg[_CFG_COLUMNS_VERSION] = _EMP_COLUMNS_VERSION
            config.save(_CFG_SECTION, cfg)

        self.col_picker = ColumnPicker(self.table, _EMP_DEFAULT_COLUMNS,
                                       groups=_EMP_COLUMN_GROUPS, on_change=_save,
                                       keep_keys=["code", "full_name"])
        if saved:
            self.col_picker.set_keys(saved, notify=False)
        else:
            _save(self.col_picker.keys())   # ghi luôn phiên bản mới xuống config
        return self.col_picker

    # -------------------------------------------------------------- dữ liệu
    def _reload(self):
        dept_opts = _dept_options()
        self.sel_dept.set_options(dept_opts.keys())
        dept_id = dept_opts.get(self.sel_dept.value())
        # Nạp lại danh mục Level mỗi lần tìm → thêm/sửa cấp bậc ở trang Master
        # Data → Levels là thấy ngay, không cần mở lại tool.
        level_opts = _level_options()
        self.sel_level.set_options(level_opts.keys())
        level_id = level_opts.get(self.sel_level.value())

        resigned_only = self.chk_resigned_only.isChecked()
        rows = repo.search_employees(
            self.ent_kw.text(), department_id=dept_id,
            gender=self.sel_gender.value(), level_id=level_id,
            codes=self.ent_codes.text().split(),
            resigned_only=resigned_only)
        self.table.set_rows(rows)
        # Bảng chỉ chứa MỘT trạng thái nên nói rõ đang đếm nhóm nào, tránh hiểu
        # "Total in DB" là tổng toàn bộ nhân viên.
        scope = "resigned" if resigned_only else "working"
        self.count_lbl.setText(
            f"Showing {len(rows)} {scope} employees · Total {scope} in DB: "
            f"{repo.count_employees(resigned_only=resigned_only)}")

    def _clear_filters(self):
        self.ent_kw.clear()
        self.ent_codes.clear()
        for w in (self.sel_dept, self.sel_gender, self.sel_level):
            w.clear()
        self.chk_resigned_only.setChecked(False)
        self._reload()

    # -------------------------------------------- ghi danh vào khóa học (Enroll)
    # Chuột phải trên bảng → chọn 1 khóa học trong modal → OK: thêm TẤT CẢ dòng
    # trong phạm vi vào bảng course_employees (bỏ qua người đã ghi danh trước đó).
    def _enroll_to_course(self, rows):
        """`rows` do bảng giải sẵn: dòng chuột phải nếu nó chưa tick, cả nhóm
        tick nếu nó nằm trong nhóm (xem DataTable._target_rows)."""
        if not rows:
            return
        courses = repo.list_courses()
        if not courses:
            dialogs.info(self._root, "No courses",
                         "There are no courses to enroll employees into yet.")
            return
        course_id = self._pick_course(courses, len(rows))
        if course_id is None:
            return

        added = skipped = 0
        for row in rows:
            eid = row["employee_id"]
            if eid is None:
                continue
            rid = repo.enroll_employee(
                course_id, eid, {"status": cv_schema.COURSE_STATUS_CHOICES[0]})
            if rid:
                added += 1
            else:
                skipped += 1   # đã ghi danh trước đó (unique course_id+employee_id)

        title = next((c["title"] for c in courses
                      if c["course_id"] == course_id), "") or f"#{course_id}"
        msg = f'Enrolled {added} employees in "{title}".'
        if skipped:
            msg += f"\nSkipped {skipped} already enrolled."
        dialogs.success(self._root, "Done", msg)

    def _pick_course(self, courses, n_selected):
        """Modal chọn 1 khóa học. Trả về course_id đã chọn, hoặc None nếu hủy."""
        dlg = ModalDialog(self._root, "sm")
        card, lay = dlg.build_shell("Enroll to course")

        plural = "s" if n_selected > 1 else ""
        info = QLabel(f"Enroll {n_selected} employee{plural} in a course:")
        info.setObjectName("DialogMsg")
        info.setWordWrap(True)
        lay.addWidget(info)

        lbl = QLabel("Course")
        lbl.setObjectName("FieldLabel")
        lay.addWidget(lbl)
        combo = widgets.ComboBox(card)
        combo.addItems([self._course_label(c) for c in courses])
        lay.addWidget(combo)
        lay.addStretch(1)

        result = {"id": None}

        def _ok():
            i = combo.currentIndex()
            if 0 <= i < len(courses):
                result["id"] = courses[i]["course_id"]
            dlg.accept()

        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "OK", variant="success", icon="check",
                                      command=_ok))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=dlg.reject))
        foot.addStretch(1)
        lay.addLayout(foot)
        dlg.exec()
        return result["id"]

    @staticmethod
    def _course_label(c):
        title = (c["title"] or "").strip() or f"#{c['course_id']}"
        date = (str(c["date"]).strip() if c["date"] else "")
        return f"{title} · {date}" if date else title

    # ------------------------------------------------- quyết định thôi việc
    def _export_resignation(self, rows):
        """Xuất quyết định thôi việc — dùng chung với trang Resignation."""
        resignation_export.export(self._root, rows)

    # ----------------------------------------------------- nhập hàng loạt Excel
    def _batch_import(self):
        if not _OPENPYXL_OK:
            dialogs.error(self._root, "Missing library",
                          "openpyxl is required to read Excel:\n  pip install openpyxl")
            return
        path, _ = QFileDialog.getOpenFileName(
            self._root, "Choose the employee list Excel file", "",
            "Excel (*.xlsx *.xlsm);;All files (*.*)")
        if not path:
            return
        try:
            rows, head = self._read_excel(path)
        except Exception as exc:
            dialogs.error(self._root, "Read error", f"Couldn't read Excel:\n{exc}")
            return
        if not rows:
            dialogs.info(self._root, "Empty", "No valid data rows found.")
            return

        # Cột TEXT tự do (họ tên, địa chỉ, ghi chú…) đi thẳng vào DB. Cột nào
        # có TẬP GIÁ TRỊ HỢP LỆ thì phải khớp: khóa ngoại tới bảng danh mục
        # (department, cost center, employee type, level), giá trị cố định cho
        # dropdown (gender, marital status…), và các cột tra danh mục động
        # (function, qualification, nơi cấp CCCD). Sai một ô là chặn lại ở đây
        # để người dùng sửa Excel rồi import lại, KHÔNG ghi gì cả.
        issues = self._validate_import_rows(rows)
        if issues:
            _InvalidValuesDialog(self._root, issues).run()
            return

        note = ""
        if head.issues:
            note = ("\n\n⚠ The file's column layout differs from what the app "
                    "expects — " + "; ".join(head.issues) + ". Importing is "
                    "safe (it matches by column name), but Copy row pastes by "
                    "position and would be off. Fix "
                    "app/core/employee_excel.py.")
        if head.unknown:
            note += ("\n\nUnrecognized columns (skipped): "
                     + ", ".join(head.unknown[:10])
                     + (" …" if len(head.unknown) > 10 else ""))
        if not dialogs.confirm(
                self._root, "Confirm import",
                f'Found {len(rows)} employees in sheet "{head.sheet}".\n\n'
                f"Import into the DB?{note}",
                ok_label="Import"):
            return

        # Người đã có trong app (trùng mã, trùng CCCD, giống họ tên + ngày sinh)
        # hoặc lặp lại trong file → hỏi lại, không bao giờ ghi thành dòng thứ hai.
        fresh, dups = self._split_duplicates(rows)
        if dups and not _DuplicatesDialog(self._root, dups).run():
            return

        # Giữ khóa ghi của DB dùng chung suốt lượt nhập: máy kia đang ghi thì
        # báo NGAY, trước khi nhập dòng nào.
        try:
            with shared_db.session("a Bulk Import"):
                # Xét lại trên dữ liệu mới nhất: máy khác có thể vừa thêm người.
                fresh, dups = self._split_duplicates(rows)
                resolve = _sync_resolver()
                repo.insert_employees([_to_record(resolve, r) for r in fresh])
        except repo.WriteBlockedError as exc:
            dialogs.warning(self._root, exc.title,
                            f"{exc}\n\nRun Bulk Import again when it's free.")
            return
        added, skipped = len(fresh), len(dups)

        self._reload()
        msg = f"Imported {added} employees."
        if skipped:
            msg += (f"\n\nSkipped {skipped} duplicate row(s). Run Sync with Excel "
                    "to link them to employees who have no employee code yet.")
        dialogs.success(self._root, "Done", msg)

    @staticmethod
    def _split_duplicates(rows):
        """(dòng nhập được, [{code, full_name, reason}] các dòng trùng) — cùng
        quy tắc khớp với *Sync with Excel* (`employee_sync.match_unknown`)."""
        fresh, reasons = [], {}
        matches = employee_sync.match_unknown(rows, repo.list_all_employees())
        for rec, match in matches:
            if match.kind == employee_sync.NEW:
                fresh.append(rec)
            reasons[rec["_row"]] = match.reason
        # Dòng không có trong `reasons` là dòng mang mã app đã có.
        dups = [{"code": r.get("code", ""), "full_name": r.get("full_name", ""),
                 "reason": reasons.get(r["_row"]) or "employee code already in the app"}
                for r in rows if reasons.get(r["_row"], True)]
        return fresh, dups

    @staticmethod
    def _validate_import_rows(rows):
        """Kiểm tra mọi cột có TẬP GIÁ TRỊ HỢP LỆ trước khi import — trả về
        list[dict] {row, field, column, value, reason}, rỗng nếu mọi ô đều khớp.
        Không sửa `rows`.
        """
        check = _value_checker()
        issues = []
        for rec in rows:
            for field, value in rec.items():
                problem = check(field, value)
                if problem:
                    column, reason = problem
                    issues.append({"row": rec["_row"], "field": field,
                                   "column": column, "value": value,
                                   "reason": reason})
        issues.sort(key=lambda i: (i["row"], i["column"]))
        return issues

    @staticmethod
    def _read_excel(path):
        """Đọc file Excel → (list rec, `_HeaderInfo` của dòng tiêu đề).

        KHỚP THEO TÊN CỘT (không theo thứ tự cột): mỗi ô header được chuẩn hóa
        rồi tra `_EXCEL_HEADER_MAP`. Mỗi rec là dict {field DB → giá trị}, riêng
        4 cột danh mục (bộ phận · cost center · loại NV · cấp bậc) giữ TEXT dưới
        khóa sentinel để tra ra id ở bước sau (xem `_batch_import`). Nếu thiếu
        full_name thì ghép từ surname + middle_name + name (thứ tự tên tiếng Việt).

        File có vài cột TRÙNG TÊN ("Issued date", "Changing date") → giá trị map
        là tuple, lần xuất hiện thứ n lấy phần tử thứ n (phần tử cuối dùng lại
        nếu file có nhiều lần hơn).

        Chỉ đọc BẢNG CHÍNH (`employee_excel.header_block`): cột phụ rời bên phải
        bị bỏ qua và báo tên trong `unknown`.

        SHEET và DÒNG HEADER đều phải dò (xem `_pick_sheet`): file HC thật có
        cả chục sheet và sheet "active" lúc lưu file thường không phải sheet dữ
        liệu; phía trên dòng tên cột còn vài dòng tiêu đề/logo (có thể bị ẨN).
        """
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        except PermissionError as exc:
            raise RuntimeError(
                "Windows didn't allow the app to read this file. It may be open "
                "in Excel or locked by another program — close it there, then "
                "try again.") from exc
        try:
            return EmployeeDbTool._read_workbook(wb)
        finally:
            wb.close()     # không đóng thì Windows giữ khóa file của HR

    @staticmethod
    def _read_workbook(wb):
        """Phần đọc của `_read_excel` trên workbook đã mở (bên gọi tự đóng)."""
        ws, header_row = _pick_sheet(wb)
        header = next(
            ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True), None)
        if not header:
            return [], _HeaderInfo(set(), [], [], ws.title)

        col_key = {}       # chỉ số cột → field DB
        unknown = []       # tiêu đề không map được (để báo lại)
        seen = {}          # tiêu đề đã gặp → số lần (xử lý cột trùng tên)
        block = employee_excel.header_block(header)
        for idx, title in enumerate(header):
            if title is None or not str(title).strip():
                continue
            if idx not in block:
                # Kèm chữ cái cột: tên thường trùng với một cột của bảng chính.
                unknown.append(f"{' '.join(str(title).split())} "
                               f"(column {employee_excel.column_letter(idx)})")
                continue
            norm_title = _norm(title)
            key = _EXCEL_HEADER_MAP.get(norm_title)
            if key:
                nth = seen.get(norm_title, 0)
                seen[norm_title] = nth + 1
                if isinstance(key, tuple):
                    key = key[min(nth, len(key) - 1)]
                col_key[idx] = key
            elif norm_title not in _EXCEL_IGNORED_HEADERS:
                unknown.append(str(title).strip())

        present = set(col_key.values())
        # Ô "Emergency Contact Name" của file gộp cả tên lẫn SĐT (tách ra hai
        # cột bên dưới) → có cột đó nghĩa là file quản cả hai field.
        if "emergency_contact_name" in present:
            present.add("emergency_contact_phone")
        # Bố cục file có còn khớp với `employee_excel.COLUMNS` không — Copy row
        # dán theo VỊ TRÍ nên lệch một cột là hỏng mà không lộ ra ở đâu cả.
        info = _HeaderInfo(present, unknown,
                           employee_excel.layout_mismatches(header), ws.title)

        # {field: {giá trị chuẩn hóa → cách viết chuẩn}} — nạp MỘT LẦN cho cả
        # file (mỗi danh mục là một câu truy vấn, không lặp theo từng dòng).
        text_lookups = {field: {_norm(v): v for v in loader()}
                        for field, _label, loader in _TEXT_LOOKUPS}

        rows = []
        for row_num, values in enumerate(
                ws.iter_rows(min_row=header_row + 1, values_only=True),
                start=header_row + 1):
            rec = {"_row": row_num}   # số dòng Excel — chỉ để báo lỗi, không lưu DB
            for idx, key in col_key.items():
                if idx < len(values):
                    v = _cell_str(values[idx])
                    if v == "":
                        continue
                    rec[key] = v
            if rec.get("phone"):
                rec["phone"] = _normalize_phones(rec["phone"])
            if rec.get("gender"):
                # "M"/"F" là viết tắt hay gặp trong file HC — coi là hợp lệ,
                # chuẩn hóa về đúng giá trị của GENDER_CHOICES trước khi validate.
                rec["gender"] = _GENDER_ALIASES.get(
                    rec["gender"].strip().upper(), rec["gender"])
            # Chuẩn hóa hoa/thường cho mọi cột giá trị cố định (_CHOICE_FIELDS)
            # — không phân biệt hoa/thường khi so khớp, nhưng LƯU đúng casing
            # chuẩn để khớp với dropdown trên UI.
            for _field, _label, _choices in _CHOICE_FIELDS:
                if rec.get(_field):
                    rec[_field] = _canon_choice(rec[_field], _choices)
            # Tương tự cho các cột tra danh mục động: khớp không phân biệt
            # hoa/thường, nhưng LƯU đúng cách viết của danh mục để mọi nhân
            # viên đồng nhất. Không khớp thì giữ nguyên cho validate báo lỗi.
            for _field, _table in text_lookups.items():
                if rec.get(_field):
                    rec[_field] = _table.get(_norm(rec[_field]), rec[_field])
            # Ô "Emergency Contact Name" gộp "tên ⏎ số ĐT" → tách sang 2 cột
            # (dùng chung logic với lượt di trú dữ liệu cũ trong cv_schema).
            if rec.get("emergency_contact_name") and not rec.get("emergency_contact_phone"):
                name, phone = repo.split_contact_name_phone(rec["emergency_contact_name"])
                rec["emergency_contact_name"] = name
                if phone:
                    rec["emergency_contact_phone"] = phone
                if not name:
                    rec.pop("emergency_contact_name")
            if not rec.get("full_name"):
                parts = [rec.get("surname"), rec.get("middle_name"), rec.get("name")]
                composed = " ".join(p for p in parts if p)
                if composed:
                    rec["full_name"] = composed
            # Bỏ dòng rỗng hoàn toàn (không có định danh nào).
            if any(rec.get(k) for k in ("full_name", "code", "global_code", "email")):
                rows.append(rec)
        return rows, info

    # ------------------------------------------ đồng bộ với file Excel của HR
    # File "Personnel Data" là NGUỒN SỰ THẬT của HR, nhưng app còn nhận dữ liệu
    # từ đơn dự tuyển nên hai bên trôi khỏi nhau. Nút này đối chiếu lại theo mã
    # NV rồi hỏi người dùng ở bốn bước: (1) mã mới khớp với người chưa có mã →
    # ghép, (2) người mới → thêm, (3) các ô lệch → ghi đè bằng giá trị trong
    # file, (4) người đang làm việc mà file không còn nhắc tới → điền ngày nghỉ
    # việc. KHÔNG có gì được ghi xuống DB trước khi qua modal của bước đó.
    def _sync_excel(self):
        if not _OPENPYXL_OK:
            dialogs.error(self._root, "Missing library",
                          "openpyxl is required to read Excel:\n  pip install openpyxl")
            return
        path = settings.get("hc_excel_path").strip()
        if not path:
            dialogs.error(self._root, "No Excel file configured",
                          "Pick the Personnel Data Excel file in ⚙️ Settings "
                          "(bottom of the sidebar) → Employee data first.")
            return
        if not os.path.exists(path):
            dialogs.error(self._root, "File not found",
                          "The Excel file set in Settings is not there any more:\n"
                          f"{path}")
            return

        # Đọc file (vài MB) + dựng danh sách lệch chạy ở LUỒNG NỀN: làm thẳng ở
        # luồng giao diện thì app đứng hình vài giây, nhìn như treo.
        def job(ctx):
            ctx.status(f"Reading {os.path.basename(path)}…")
            excel_rows, head = self._read_excel(path)
            ctx.log(f'Sheet: "{head.sheet}"')
            ctx.log(f"Read {len(excel_rows)} data row(s) · {len(head.fields)} "
                    "known column(s) in the file.")
            if ctx.cancelled:
                return None
            ctx.status("Comparing with the database…")
            db_rows = repo.list_all_employees()
            plan = employee_sync.build_changes(
                excel_rows, db_rows, _sync_field_specs(),
                present_fields=head.fields)
            changes, unresolved = _split_invalid(plan["changes"])
            missing, no_code = employee_sync.missing_from_excel(db_rows, excel_rows)
            plan.update(employee_sync.classify_new_rows(excel_rows, db_rows))
            plan.update(changes=changes, unresolved=unresolved, missing=missing,
                        no_code=no_code, rows=len(excel_rows),
                        unknown=head.unknown, layout=head.issues,
                        present=head.fields, sheet=head.sheet,
                        clears=sum(1 for c in changes if c["clears"]))
            ctx.log(f"{len(changes)} difference(s), {plan['clears']} of them "
                    f"clearing a value · {len(missing)} employee(s) missing "
                    "from the file.")
            ctx.log(f"{len(plan['links'])} employee(s) to link · "
                    f"{len(plan['new'])} new employee(s).")
            return plan

        def on_finish(dlg, plan):
            if plan is None:
                dlg.set_final_status("Cancelled — nothing was changed.")
                return
            dlg.close()
            self._show_sync_result(plan)

        ProgressDialog(self._root, "Syncing with the Excel file…", busy=True,
                       subtitle=os.path.basename(path)).start(job, on_finish)

    def _show_sync_result(self, plan):
        """Bốn modal duyệt nối tiếp nhau (ghép → người mới → ô lệch → vắng mặt),
        rồi báo lại đã ghi những gì.

        Hủy một modal KHÔNG bỏ các modal sau: mỗi modal là một quyết định rời
        nhau. Khóa ghi chỉ giữ lúc GHI (`_sync_write`), không giữ suốt lúc người
        dùng ngồi duyệt — duyệt bao lâu tùy ý cũng không chặn máy kia.
        """
        if not plan["rows"]:
            dialogs.error(self._root, "Empty file",
                          "No data rows were found in the Excel file "
                          f"(sheet \"{plan['sheet']}\").")
            return
        if not plan["matched"] and not plan["new_codes"]:
            dialogs.error(
                self._root, "No employee codes found",
                f"Not a single row in sheet \"{plan['sheet']}\" has an employee "
                "code, so nothing can be matched. Check that this is the Personnel "
                'Data file and that its "EC" column is still there.')
            return

        done = [f"Sheet read: \"{plan['sheet']}\""]    # những gì đã ghi
        todo = []                                      # những gì còn phải để ý
        if not (plan["links"] or plan["new"] or plan["changes"] or plan["missing"]):
            lines = done + self._sync_notes(plan) + self._people_notes(plan)
            _SyncSummaryDialog(self._root, "Already in sync", "\n\n".join(
                ["Nothing to update: every employee the app could match agrees "
                 "with the file.", *lines])).run()
            return

        ok = (self._sync_links(plan, done, todo)
              and self._sync_new(plan, done, todo))
        if ok:
            # Các dòng cảnh báo đi kèm modal ô lệch; modal đó không hiện thì dồn
            # xuống hộp tổng kết, nếu không sẽ chẳng bao giờ được nói ra.
            notes = self._sync_notes(plan)
            if plan["changes"]:
                ok = self._sync_changes(plan, notes, done)
            else:
                todo += notes
        if ok:
            ok = self._sync_missing(plan, done)

        self._reload()
        if len(done) == 1:
            done.append("Nothing was written.")
        if not ok:
            todo.append("⚠ The sync stopped early because the database couldn't be "
                        "written. Run Sync with Excel again to finish.")
        _SyncSummaryDialog(self._root, "Sync finished" if ok else "Sync stopped",
                           "\n\n".join(done + todo + self._people_notes(plan))).run()

    def _sync_write(self, write):
        """Chạy `write()` trong lúc giữ khóa ghi → (ghi được không, kết quả)."""
        try:
            with shared_db.session("Sync with Excel"):
                return True, write()
        except repo.WriteBlockedError as exc:
            dialogs.warning(self._root, exc.title,
                            f"{exc}\n\nThis step was not saved — run Sync with "
                            "Excel again to finish.")
            return False, None

    def _sync_links(self, plan, done, todo):
        """Bước 1: ghép mã NV cho người chưa có mã. False nếu không ghi được."""
        links = plan["links"]
        if not links:
            return True
        picked = _link_dialog(self._root, links).run()
        linked = []
        if picked:
            ok, linked = self._sync_write(lambda: employee_sync.apply_links(picked))
            if not ok:
                return False
        ids = {e["employee_id"] for e in linked}
        if linked:
            done.append(f"Linked {len(linked)} employee(s) to their employee code.")
            # Người vừa ghép giờ so được theo mã → ô lệch của họ vào modal duyệt.
            extra = employee_sync.build_changes(
                [e["rec"] for e in linked], repo.list_all_employees(),
                _sync_field_specs(), present_fields=plan["present"])["changes"]
            good, bad = _split_invalid(extra)
            plan["changes"] = [
                {**c, "_id": n} for n, c in enumerate(
                    plan["changes"] + [{**c, "keep": c["clears"]} for c in good],
                    start=1)]
            plan["unresolved"] = plan["unresolved"] + bad
            plan["no_code"] = [r for r in plan["no_code"]
                               if r["employee_id"] not in ids]
        left = [e for e in links if e["employee_id"] not in ids]
        if left:
            todo.append(f"⚠ {len(left)} employee(s) not linked — nothing was written "
                        "for them:\n" + _bullets(
                            [f"{e['code']} · {e['full_name']} ↔ {e['app_name']} "
                             f"({e['basis']})" for e in left], limit=len(left)))
        return True

    def _sync_new(self, plan, done, todo):
        """Bước 2: thêm người mới. False nếu không ghi được."""
        new = plan["new"]
        if not new:
            return True
        picked = []
        if self._confirm_new_list(new):
            picked = _new_employees_dialog(self._root, new).run()
        added = []
        if picked:
            # Ô có giá trị ngoài danh mục: để trống ô đó, vẫn thêm người.
            issues = self._validate_import_rows([e["rec"] for e in picked])
            bad = {(i["row"], i["field"]) for i in issues}
            resolve = _sync_resolver()

            def to_record(rec):
                return _to_record(resolve, {
                    k: v for k, v in rec.items() if (rec["_row"], k) not in bad})

            ok, added = self._sync_write(
                lambda: employee_sync.add_new_rows(picked, to_record))
            if not ok:
                return False
            by_row = {e["rec"]["_row"]: e for e in added}
            if added:
                done.append(f"Added {len(added)} new employee(s).")
            blank = [f"{by_row[i['row']]['code']} · {by_row[i['row']]['full_name']} — "
                     f"{i['column']}: \"{i['value']}\""
                     for i in issues if i["row"] in by_row]
            if blank:
                todo.append(
                    f"⚠ {len(blank)} cell(s) of the new employees were left blank: "
                    "the value is not in master data or the allowed list.\n"
                    + _bullets(blank, limit=len(blank)))
            raced = len(picked) - len(added)
            if raced:
                todo.append(f"⚠ {raced} employee(s) were not added because someone "
                            "matching them was saved in the meantime. Run Sync with "
                            "Excel again to check them.")
        skipped = len(new) - len(picked)
        if skipped:
            todo.append(f"{skipped} new employee(s) in the file were not added "
                        "(not ticked, or cancelled).")
        return True

    def _sync_changes(self, plan, notes, done):
        """Bước 3: các ô lệch. False nếu không ghi được."""
        picked = _SyncChangesDialog(self._root, plan["changes"], notes).run()
        if not picked:
            return True
        ok, updated = self._sync_write(
            lambda: employee_sync.apply_changes(picked, resolve=_sync_resolver()))
        if updated:
            done.append(f"Updated {updated} employee(s) from the Excel file.")
        return ok

    def _sync_missing(self, plan, done):
        """Bước 4: người vắng mặt trong file. False nếu không ghi được."""
        if not plan["missing"] or not self._confirm_resignation_list(plan["missing"]):
            return True
        dlg = _ResignationsDialog(self._root, plan["missing"], len(plan["no_code"]))
        if not dlg.run():
            return True
        ok, resigned = self._sync_write(
            lambda: employee_sync.apply_resignations(dlg.entries()))
        if resigned:
            done.append(f"Marked {resigned} employee(s) as resigned.")
        return ok

    @staticmethod
    def _people_notes(plan):
        """Ghi chú về NGƯỜI cần HR kiểm tra bằng tay — chỉ hiện ở hộp tổng kết:
        người không ghép cũng không thêm được, và người đang làm chưa có mã,
        chưa có trong file."""
        notes = []
        blocked, rows = plan["blocked"], plan["not_in_file"]
        if blocked:
            notes.append(
                f"⚠ {len(blocked)} employee(s) in the file were not linked and not "
                "added — check them by hand:\n" + _bullets(
                    [f"{e['code']} · {e['full_name']} — {e['reason']}"
                     for e in blocked], limit=len(blocked)))
        if rows:
            notes.append(f"⚠ {len(rows)} working employee(s) have no employee code and are "
                "not in the file yet — add them to the Personnel Data file "
                "(right-click → Copy row):\n"
                + _bullets([_row_value(r, "full_name") or "—" for r in rows]))
        return notes

    def _confirm_new_list(self, new):
        """Hỏi lại khi số người mới nhiều bất thường: thường là chọn nhầm file."""
        if len(new) <= _MAX_NEW_ROWS:
            return True
        return dialogs.confirm(
            self._root, "Unusually many new employees",
            f"{len(new)} employees in this Excel file are not in the app. That "
            "can mean another file was picked by mistake.\n\nOpen the list "
            "anyway?", ok_label="Open the list")

    def _confirm_resignation_list(self, missing):
        """Hỏi lại khi danh sách "vắng mặt trong file" dài bất thường.

        Cả công ty biến mất khỏi file gần như luôn là chọn nhầm file (hoặc file
        chỉ chứa một bộ phận) chứ không phải cả công ty nghỉ việc. Danh sách dài
        cũng mất vài giây mới dựng xong (mỗi dòng một ô chọn ngày) nên hỏi
        trước vẫn hơn là để người dùng ngồi nhìn app đứng im.
        """
        if len(missing) <= _MAX_RESIGNATION_ROWS:
            return True
        return dialogs.confirm(
            self._root, "Unusually many employees missing",
            f"{len(missing)} working employees have no row in this Excel file. "
            "That usually means the file covers only part of the company, or "
            "another file was picked by mistake.\n\nOpen the list anyway? It "
            "takes a few seconds to build.", ok_label="Open the list")

    @staticmethod
    def _sync_notes(plan):
        """Các dòng cảnh báo kèm theo modal duyệt: những gì lượt đồng bộ KHÔNG
        tự xử lý được, để người dùng biết mà làm tiếp bằng tay."""
        notes = []
        if plan["layout"]:
            notes.append(
                "⚠ The file's column layout no longer matches what the app "
                "expects — " + "; ".join(plan["layout"]) + ". Syncing is safe "
                "(it matches by column name), but Copy row pastes by position "
                "and would be off. Fix app/core/employee_excel.py.")
        if plan["unresolved"]:
            samples = _sample([f"{c['label']} \"{c['new']}\""
                               for c in plan["unresolved"]], limit=4)
            notes.append(
                f"⚠ {len(plan['unresolved'])} cell(s) were left out because their "
                f"value is not in master data or the allowed list ({samples}). "
                "Add the value in Master Data, or fix the spelling in Excel, then "
                "sync again.")
        if plan["duplicate_codes"]:
            notes.append(
                f"⚠ The file has {len(plan['duplicate_codes'])} repeated employee "
                f"code(s) ({_sample(plan['duplicate_codes'])}); only the first row "
                "of each was used.")
        if plan["rows_no_code"]:
            notes.append(f"⚠ {plan['rows_no_code']} row(s) in the file have no "
                         "employee code and were skipped.")
        if plan["unknown"]:
            notes.append("⚠ Unrecognized columns (not compared): "
                         + _sample(plan["unknown"], limit=8))
        return notes

    # ------------------------------------- nhập từ ĐƠN DỰ TUYỂN (AI đọc form)
    # Nhân viên mới tự điền "DLVN Application Form": hoặc gõ thẳng vào file Excel
    # mẫu (phần họ điền là chữ màu), hoặc in ra viết tay rồi HR scan thành PDF.
    # Gemini đọc file → app.core.application_form trả về dict đúng cột bảng
    # `employees`; HR xem lại/sửa trong form nhập liệu rồi mới ghi xuống DB (AI
    # đọc chữ viết tay không phải lúc nào cũng đúng — luôn cần người duyệt).
    def _import_forms(self):
        gen = settings.load()
        api_key = gen.get("api_key", "").strip()
        model = gen.get("ai_model", "").strip() or settings.DEFAULTS["ai_model"]
        if not api_key:
            dialogs.error(self._root, "Missing API key",
                          "No Gemini API key configured.\n\nOpen ⚙️ Settings "
                          "(bottom of the sidebar) to add one.")
            return

        paths, _ = QFileDialog.getOpenFileNames(
            self._root, "Choose the filled application form(s)", "",
            "Application form (*.xlsx *.xlsm *.pdf);;All files (*.*)")
        if not paths:
            return
        bad = [os.path.basename(p) for p in paths
               if not p.lower().endswith(application_form.SUPPORTED_EXTS)]
        if bad:
            dialogs.error(self._root, "Unsupported file",
                          "An application form must be the filled Excel file "
                          "(.xlsx/.xlsm) or a scan of the printed form (.pdf).\n\n"
                          + ", ".join(bad))
            return

        total = len(paths)
        catalogs = _application_form_catalogs()

        def job(ctx):
            # Đọc TUẦN TỰ từng đơn; một đơn lỗi (hết hạn mức key, file hỏng) chỉ
            # bỏ qua đơn đó rồi đọc tiếp, cuối lượt báo lại danh sách lỗi.
            results, errors = [], []
            for i, path in enumerate(paths, start=1):
                if ctx.cancelled:
                    break
                name = os.path.basename(path)
                ctx.status(f"({i}/{total}) {name}")

                def on_retry(attempt, wait, reason, n=name):
                    ctx.log(f"… {n}: {reason} — retry {attempt} in {wait}s")

                try:
                    rec, form_says = application_form.extract(
                        api_key, model, path, catalogs, on_retry=on_retry,
                        should_cancel=lambda: ctx.cancelled)
                except application_form.Cancelled:
                    ctx.log(f"✋ Cancelled while reading {name}.")
                    break
                except Exception as exc:                       # noqa: BLE001
                    errors.append(f"{name}: {exc}")
                    ctx.log(f"⛔ {name}: {exc}")
                    ctx.step()
                    continue
                results.append((name, rec, form_says))
                ctx.log(f"✅ {name} — {rec.get('full_name') or 'no name found'} "
                        f"({len(rec)} fields)")
                ctx.step()
            return results, errors

        def on_finish(dlg, result):
            results, errors = result
            dlg.set_final_status(f"Read {len(results)}/{total} application form(s).")
            if errors:
                dlg.log("\n⚠ Couldn't read:\n" + "\n".join(errors))
            if results:
                dlg.log("\n👉 Review each employee in the form that opens next, "
                        "then press Save to add them to the database.")
                self._review_forms(results)

        dlg = ProgressDialog(self._root, "Reading application forms with AI…",
                             total=total, subtitle=f"Reading {total} form(s) with {model}")
        dlg.start(job, on_finish)

    def _review_forms(self, results):
        """Mở form nhập liệu điền sẵn cho TỪNG đơn đã đọc để HR duyệt rồi lưu."""
        added = 0
        for i, (name, rec, form_says) in enumerate(results, start=1):
            # Ô mà đơn có ghi nhưng không khớp danh mục: để trống, kèm nguyên văn
            # cho HR tự chọn. Chỉ hiển thị, không nằm trong dữ liệu được lưu.
            specs = [{**spec, "notice": f'Form says: "{form_says[spec["key"]]}"'}
                     if spec.get("key") in form_says else spec
                     for spec in self._employee_form_specs()]
            saved = FormDialog(
                self._root, f"Review employee {i}/{len(results)} · {name}",
                specs, rec, on_save=self._save_from_form,
                size="lg").run()
            if saved:
                added += 1
        self._reload()
        msg = (f"Added {added} of {len(results)} employees "
               "from the application forms.")
        if added:
            msg += ("\n\nNext, add them to the Personnel Data file: right-click the "
                    "new employee → Copy row, then paste into an empty row in Excel.")
        dialogs.success(self._root, "Done", msg)

    def _save_from_form(self, data):
        """Ghi 1 nhân viên đọc từ đơn dự tuyển; cảnh báo nếu đã có người trùng.

        Trả về False để FormDialog giữ form mở khi người dùng hủy ở cảnh báo trùng.
        """
        dups = repo.find_employees_by_identity(
            data.get("code"), data.get("id_no"), data.get("full_name"))
        if dups:
            listing = "\n".join(
                f"• #{d['employee_id']} {d['full_name'] or ''}"
                f"{' · ' + d['code'] if d['code'] else ''}"
                f"{' · ID ' + d['id_no'] if d['id_no'] else ''}" for d in dups[:10])
            if not dialogs.confirm(
                    self._root, "Employee may already exist",
                    "The database already has someone with the same name, "
                    f"employee code or ID number:\n\n{listing}\n\nAdd this "
                    "employee anyway?", ok_label="Add anyway"):
                return False
        repo.insert_employee(data)
        self._reload()

    # ------------------------------------------------------------- form specs
    def _employee_form_specs(self):
        """Mọi field nhập được của bảng `employees` (form cuộn được).

        Thứ tự và nhóm KHÔNG khai ở đây mà lấy từ `_EMP_COLUMN_GROUPS`, nên form
        luôn cùng thứ tự với bảng và modal Columns. Cột bảng không có ô nhập (tự
        tính, suy ra) thì không lên form.
        """
        fields = {spec["key"]: spec for spec in self._employee_fields()}
        specs = []
        for title, keys in _EMP_COLUMN_GROUPS:
            group = [fields.pop(key) for key in
                     (_FORM_KEYS.get(k, k) for k in keys) if key in fields]
            if group:
                specs += [{"kind": "section", "label": title}, *group]
        if fields:           # field chưa có cột trên bảng: vẫn phải nhập được
            specs += [{"kind": "section", "label": "Other"}, *fields.values()]
        return specs

    @staticmethod
    def _employee_fields():
        """Ô nhập của từng field — thứ tự ở đây không ảnh hưởng tới form."""
        return [
            {"key": "code", "label": "Employee code (EC)", "kind": "text"},
            {"key": "global_code", "label": "Global code", "kind": "text"},
            {"key": "full_name", "label": "Full name (*)", "kind": "text", "required": True},
            {"key": "surname", "label": "Surname", "kind": "text"},
            {"key": "middle_name", "label": "Middle name", "kind": "text"},
            {"key": "name", "label": "Name", "kind": "text"},
            {"key": "date_of_birth", "label": "Date of birth (dd/mm/yyyy)", "kind": "text"},
            _pick("gender", "Gender",
                  cv_schema.EMPLOYEE_GENDER_CHOICES),
            {"key": "place_of_birth", "label": "Place of birth", "kind": "text"},
            {"key": "native_place", "label": "Native place", "kind": "text"},
            {"key": "nationality", "label": "Nationality", "kind": "text"},
            _pick("religion", "Religion",
                  _codes(cv_schema.CODE_TYPE_RELIGION))
            | {"hint": 'Choose "None" for no religion; '
                       '"— None —" means not filled in.'},
            {"key": "marriage_status", "label": "Marriage status", "kind": "choice",
             "choices": cv_schema.YES_NO_CHOICES, "allow_empty": True},
            _pick("marital_status", "Marital status",
                  cv_schema.MARITAL_STATUS_CHOICES),
            {"key": "spouse_name", "label": "Spouse name", "kind": "text"},
            {"key": "spouse_dob", "label": "Spouse date (dd/mm/yyyy)", "kind": "text"},
            {"key": "children_count", "label": "Number of children", "kind": "int"},
            {"key": "children_names", "label": "Children's names (one per line)",
             "kind": "textarea", "height": 3},
            {"key": "phone", "label": 'Phone (separate multiple with "; ")', "kind": "text"},
            {"key": "email", "label": "Personal email", "kind": "text"},
            {"key": "company_email", "label": "Company email", "kind": "text"},
            _pick("city", "City (address)",
                  _codes(cv_schema.CODE_TYPE_CITY)),
            {"key": "permanent_address", "label": "Permanent address", "kind": "text"},
            {"key": "temporary_address", "label": "Temporary address", "kind": "text"},
            {"key": "emergency_contact_name", "label": "Emergency contact name",
             "kind": "text"},
            {"key": "emergency_contact_phone", "label": "Emergency contact phone",
             "kind": "text"},
            _pick("emergency_contact_relationship", "Relationship",
                  _codes(cv_schema.CODE_TYPE_RELATIONSHIP)),
            _pick("education", "Education level",
                  _codes(cv_schema.CODE_TYPE_EDUCATION)),
            {"key": "major", "label": "Major (one per line)", "kind": "textarea",
             "height": 3},
            {"key": "graduation_year", "label": "Year of graduated", "kind": "text"},
            {"key": "school_name", "label": "School name", "kind": "text"},
            _pick("qualification", "Qualification",
                  _codes(cv_schema.CODE_TYPE_QUALIFICATION)),
            _pick("qualification_vn", "Qualification (VN)",
                  _codes(cv_schema.CODE_TYPE_QUALIFICATION_VN)),
            {"key": "id_no", "label": "ID no.", "kind": "text"},
            {"key": "id_issued_date", "label": "ID issued date (dd/mm/yyyy)",
             "kind": "text"},
            _pick("id_issued_place", "ID issued place",
                  _codes(cv_schema.CODE_TYPE_ID_ISSUED_PLACE)),
            {"key": "passport_no", "label": "Passport no.", "kind": "text"},
            {"key": "passport_issued_date",
             "label": "Passport issued date (dd/mm/yyyy)", "kind": "text"},
            {"key": "bank_account_no", "label": "Bank account no.", "kind": "text"},
            {"key": "bank_address", "label": "Bank address", "kind": "text"},
            {"key": "tax_code", "label": "Personal tax code", "kind": "text"},
            {"key": "dependants", "label": "Dependants", "kind": "int"},
            {"key": "insurance_book_no", "label": "Insurance book no.", "kind": "text"},
            {"key": "department_id", "label": "Department", "kind": "dropdown",
             "options": _dept_options, **_SEARCHABLE},
            _pick("sub_function", "Function (Common)", repo.list_function_names),
            {"key": "cost_center_id", "label": "New cost center", "kind": "dropdown",
             "options": _cost_center_options, **_SEARCHABLE},
            {"key": "employee_type_id", "label": "Employee type (IBC/DBC/WC)",
             "kind": "dropdown", "options": _employee_type_options, **_SEARCHABLE},
            {"key": "level_id", "label": "Job level", "kind": "dropdown",
             "options": _level_options, **_SEARCHABLE},
            {"key": "manager_name", "label": "Full name of manager", "kind": "text"},
            _pick("job_title", "Job title (description)",
                  _codes(cv_schema.CODE_TYPE_JOB_TITLE)),
            {"key": "current_position", "label": "Current position", "kind": "text"},
            {"key": "time_in_position", "label": "Time in position", "kind": "text"},
            _pick("by_group", "By group",
                  _codes(cv_schema.CODE_TYPE_BY_GROUP)),
            _pick("labor_type", "Type of labor",
                  _codes(cv_schema.CODE_TYPE_LABOR_TYPE)),
            _pick("production_line", "Production line (internal)",
                  _codes(cv_schema.CODE_TYPE_PRODUCTION_LINE)),
            {"key": "operator_skill", "label": "Operator skill", "kind": "text"},
            {"key": "driving_forklift", "label": "Driving forklift", "kind": "text"},
            _pick("working_hours_per_week", "Working hour/week",
                  _codes(cv_schema.CODE_TYPE_WORKING_HOURS)),
            _pick("smart_working_eligible", "Smart working policy eligible",
                  _codes(cv_schema.CODE_TYPE_SMART_WORKING)),
            {"key": "er_jrf", "label": "#ER/JRF", "kind": "text"},
            # Đánh dấu để lọc sẵn danh sách người phỏng vấn khi nhập kết quả
            # phỏng vấn ứng viên (xem cv_repository.list_interviewers).
            {"key": "is_interviewer", "label": "Interviews candidates",
             "kind": "choice", "choices": ["1", "0"], "allow_empty": True},
            {"key": "date_of_employment", "label": "Date of employment (dd/mm/yyyy)",
             "kind": "text"},
            {"key": "seniority_date", "label": "Seniority date (dd/mm/yyyy)",
             "kind": "text"},
            _pick("contract_permanency", "Permanent/Temporary contract",
                  cv_schema.CONTRACT_PERMANENCY_CHOICES),
            _pick("direct_indirect", "Direct/Indirect",
                  cv_schema.DIRECT_INDIRECT_CHOICES),
            _pick("contract_type", "Type of contract",
                  _codes(cv_schema.CODE_TYPE_CONTRACT_TYPE)),
            {"key": "contract_start_date",
             "label": "Starting date of contract (dd/mm/yyyy)", "kind": "text"},
            {"key": "contract_end_date",
             "label": "Ending date of contract (dd/mm/yyyy)", "kind": "text"},
            {"key": "changing_date", "label": "Changing date (dd/mm/yyyy)",
             "kind": "text"},
            {"key": "termination_date", "label": "Termination date (dd/mm/yyyy)",
             "kind": "text", "hint": "Filled = resigned"},
            {"key": "leaving_reason", "label": "Reason for leaving", "kind": "text"},
            {"key": "changing_notes", "label": "Changing notes", "kind": "textarea",
             "height": 3},
            {"key": "updated_changing_date",
             "label": "Updated changing date (dd/mm/yyyy)", "kind": "text"},
            {"key": "note", "label": "Note", "kind": "textarea", "height": 3},
        ]

    def _add(self):
        def _save(data):
            repo.insert_employee(data)
            self._reload()

        FormDialog(self._root, "Add employee", self._employee_form_specs(), None,
                   on_save=_save, size="lg").run()
