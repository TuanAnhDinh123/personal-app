"""Đồng bộ bảng `employees` với file Excel "Personnel Data" của HR.

Khớp theo **MÃ NHÂN VIÊN**: mỗi dòng Excel tìm đúng một nhân viên trong DB rồi
so từng cột; kết quả là danh sách thay đổi để giao diện hỏi lại người dùng
TRƯỚC khi ghi (module này không tự ghi gì khi so sánh). Mã chưa có trong app thì
tìm tiếp theo số CCCD, rồi họ tên + ngày sinh (xem `PeopleIndex`) để phân biệt
người mới thật với người đã lưu mà chưa có mã. Chiều ngược lại: nhân
viên đang làm việc mà file không còn dòng nào mang mã của họ được gom riêng để
người dùng điền ngày nghỉ việc.

Module KHÔNG biết gì về bố cục file Excel (tên sheet, dòng header, tên cột) —
bên gọi đọc file rồi truyền vào các bản ghi đã chuẩn hóa cùng danh sách cột cần
so (`fields`), nên logic ở đây chỉ làm việc trên dict.

Hai quy ước quan trọng:

* **Ô TRỐNG LÀ MỘT GIÁ TRỊ, nhưng chỉ khi FILE CÓ CỘT ĐÓ.** Bên gọi truyền vào
  `present_fields` — tập field mà dòng header của file có cột tương ứng — nên
  phân biệt được hai chuyện khác hẳn nhau: *cột file không quản* (giữ nguyên dữ
  liệu app, vd cột chỉ có trong đơn dự tuyển) và *ô đã bị xóa trong file* (đề
  nghị xóa luôn bên app). Không có `present_fields` thì không đề nghị xóa gì.
* **So sánh KHOAN DUNG** (xem `same_value`): bỏ qua khác biệt về khoảng trắng,
  hoa/thường, cách viết ngày và cách viết số. Hai bên cùng một dữ liệu mà hiện
  lên thành "thay đổi" thì danh sách duyệt đầy nhiễu, người dùng sẽ tick bừa.
"""
import datetime
import re
import unicodedata
from typing import NamedTuple

from app.core import cv_repository as repo

# Các dạng ngày gặp trong dữ liệu: DB lưu "dd/mm/yyyy" (kiểu file Excel), còn ô
# chọn ngày trên giao diện trả "yyyy-mm-dd".
_DATE_FORMATS = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y")

# Dạng ngày LƯU XUỐNG DB — bám theo dữ liệu import từ Excel (xem
# employee_db._cell_str) để mọi cột ngày trong bảng cùng một kiểu viết.
DB_DATE_FORMAT = "%d/%m/%Y"

# Chữ thay cho ô trống trên bảng duyệt (giá trị lưu xuống vẫn là chuỗi rỗng).
EMPTY_TEXT = "(blank)"


def _text(value) -> str:
    """Giá trị bất kỳ → chuỗi đã gộp khoảng trắng, chuẩn hóa Unicode NFC.

    NFC là bắt buộc khi so chữ tiếng Việt: cùng một cái tên, file Excel có thể
    lưu dạng tổ hợp (NFD) còn DB lưu dạng dựng sẵn, so chuỗi thô sẽ lệch.
    """
    if value is None:
        return ""
    return " ".join(unicodedata.normalize("NFC", str(value)).split())


def _as_date(text: str):
    """Chuỗi ngày → `datetime.date`, hoặc None nếu không phải ngày."""
    for fmt in _DATE_FORMATS:
        try:
            return datetime.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _as_number(text: str):
    """Chuỗi số → float, hoặc None nếu không phải số. Nhận cả "1.0" lẫn "1,0"."""
    try:
        return float(text.replace(",", "."))
    except ValueError:
        return None


def same_value(app_value, excel_value) -> bool:
    """Hai giá trị có coi như GIỐNG NHAU không (để không báo thay đổi giả)?

    Giống nhau khi: cùng rỗng · cùng một ngày dù viết khác kiểu · cùng một số
    dù viết khác kiểu (0 ≡ "0" ≡ "0.0") · cùng chuỗi khi bỏ qua hoa/thường và
    khoảng trắng thừa.
    """
    a, b = _text(app_value), _text(excel_value)
    if a == b:
        return True
    if not a or not b:
        return False
    da, db = _as_date(a), _as_date(b)
    if da and db:
        return da == db
    na, nb = _as_number(a), _as_number(b)
    if na is not None and nb is not None:
        return na == nb
    return a.lower() == b.lower()


def _same_cell(field, app_value, excel_value) -> bool:
    """`same_value`, riêng số CCCD thì so như lúc khớp người: file làm mất số 0 ở
    đầu mà coi là lệch thì lượt đồng bộ sẽ ghi đè số đúng bằng số thiếu."""
    if field == "id_no":
        key = id_key(app_value)
        if key and key == id_key(excel_value):
            return True
    return same_value(app_value, excel_value)


def _code_key(value) -> str:
    """Mã NV chuẩn hóa để tra bảng — bỏ khoảng trắng, không phân biệt hoa/thường."""
    return _text(value).upper()


# ───────────────────── KHỚP NGƯỜI KHI MÃ NV KHÔNG KHỚP ─────────────────────

# Căn cứ khớp — hiện nguyên văn trên giao diện.
BASIS_ID = "ID no."
BASIS_NAME = "Name + date of birth"

# Kết luận cho một dòng Excel có mã mà app chưa có (hoặc không có mã).
NEW = "new"                 # không giống ai trong app
LINK = "link"               # đúng một người chưa có mã → ghép được
LOOKALIKE = "lookalike"     # trùng họ tên + ngày sinh nhưng không đủ căn cứ ghép
AMBIGUOUS = "ambiguous"     # khớp nhiều người → không ghép, không thêm
OTHER_CODE = "other_code"   # CCCD của người đã có mã khác → không ghép, không thêm
REPEATED = "repeated"       # chính file có nhiều dòng cho người này


class Match(NamedTuple):
    """Kết quả khớp một dòng Excel: kết luận, căn cứ, các dòng DB liên quan."""

    kind: str
    basis: str = ""
    rows: tuple = ()
    reason: str = ""


def id_key(value) -> str:
    """Số CCCD/CMND chuẩn hóa để so: bỏ khoảng trắng, ký tự phân cách và số 0 ở
    đầu (Excel làm mất số 0 khi ô là kiểu số). Không có chữ số nào ("N/A", "-")
    → "" = coi như không có số."""
    text = re.sub(r"\.0+$", "", _text(value))   # ô số thực: "79…123.0"
    key = "".join(c for c in text if c.isalnum()).upper().lstrip("0")
    return key if any(c.isdigit() for c in key) else ""


def _name_key(name, dob):
    """(họ tên, ngày sinh) để so, hoặc None nếu thiếu một trong hai."""
    text, date = _text(name).lower(), _as_date(_text(dob))
    return (text, date) if text and date else None


class PeopleIndex:
    """Tra người trong app theo số CCCD, rồi theo họ tên + ngày sinh."""

    def __init__(self, db_rows):
        self._by_id, self._by_name = {}, {}
        for row in db_rows:
            key = id_key(_row_value(row, "id_no"))
            if key:
                self._by_id.setdefault(key, []).append(row)
            key = _name_key(_row_value(row, "full_name"),
                            _row_value(row, "date_of_birth"))
            if key:
                self._by_name.setdefault(key, []).append(row)

    def find(self, rec) -> Match:
        """Khớp một dòng Excel mà mã NV của nó CHƯA có trong app.

        Họ tên + ngày sinh chỉ đủ để ghép khi một trong hai bên không có số
        CCCD; hai số khác nhau thì chỉ là "giống nhau", để người dùng quyết.
        """
        rec_id = id_key(rec.get("id_no"))
        hits = self._by_id.get(rec_id, []) if rec_id else []
        if hits:
            coded = [r for r in hits if _code_key(_row_value(r, "code"))]
            if coded:
                return Match(OTHER_CODE, BASIS_ID, tuple(coded),
                             f"same ID no. as {_who(coded[0])}")
            if len(hits) > 1:
                return Match(AMBIGUOUS, BASIS_ID, tuple(hits),
                             f"same ID no. as {len(hits)} employees in the app")
            return Match(LINK, BASIS_ID, tuple(hits),
                         f"same ID no. as {_who(hits[0])}")

        key = _name_key(rec.get("full_name"), rec.get("date_of_birth"))
        hits = self._by_name.get(key, []) if key else []
        if not hits:
            return Match(NEW)
        usable = [r for r in hits
                  if not rec_id or not id_key(_row_value(r, "id_no"))]
        no_code = [r for r in usable if not _code_key(_row_value(r, "code"))]
        if no_code and len(usable) > 1:
            return Match(AMBIGUOUS, BASIS_NAME, tuple(usable),
                         f"same name and date of birth as {len(usable)} "
                         "employees in the app")
        reason = f"same name and date of birth as {_who((no_code or hits)[0])}"
        if no_code:
            return Match(LINK, BASIS_NAME, tuple(no_code), reason)
        return Match(LOOKALIKE, BASIS_NAME, tuple(hits), reason)


def _who(row) -> str:
    """"Tên (mã)" của một dòng DB, để ghép vào câu giải thích."""
    return (f"{_text(_row_value(row, 'full_name')) or '—'} "
            f"({_text(_row_value(row, 'code')) or 'no code'})")


def match_unknown(excel_rows, db_rows) -> list:
    """[(dòng Excel, Match)] cho mọi dòng mà mã NV chưa có trong app, kể cả dòng
    không có mã. Dòng có mã đã có trong app không nằm trong kết quả.

    Xét cả trùng NGAY TRONG FILE: mã lặp lại (từ dòng thứ hai), hai mã khác nhau
    cùng một số CCCD, hay hai dòng cùng khớp một người trong app.
    """
    known = {_code_key(_row_value(r, "code")) for r in db_rows} - {""}
    seen, owners, rows = set(), {}, []
    for n, rec in enumerate(excel_rows):
        code = _code_key(rec.get("code"))
        repeated = bool(code) and code in seen
        seen.add(code)
        if not repeated and id_key(rec.get("id_no")):
            # Dòng không có mã: mỗi dòng tính là một người riêng.
            owners.setdefault(id_key(rec.get("id_no")), set()).add(code or n)
        if code not in known:
            rows.append((rec, repeated))

    index = PeopleIndex(db_rows)
    out, claims = [], {}
    for rec, repeated in rows:
        if repeated:
            match = Match(REPEATED, reason="repeated employee code in the file")
        else:
            match = index.find(rec)
            if (match.kind != OTHER_CODE
                    and len(owners.get(id_key(rec.get("id_no")), ())) > 1):
                match = Match(REPEATED, BASIS_ID, match.rows,
                              "several rows in the file share this ID no.")
        if match.kind == LINK:
            employee_id = match.rows[0]["employee_id"]
            claims[employee_id] = claims.get(employee_id, 0) + 1
        out.append((rec, match))
    return [(rec, Match(AMBIGUOUS, m.basis, m.rows,
                        f"several rows in the file match {_who(m.rows[0])}")
             if m.kind == LINK and claims[m.rows[0]["employee_id"]] > 1 else m)
            for rec, m in out]


def classify_new_rows(excel_rows, db_rows) -> dict:
    """Chia các dòng Excel có mã mà app chưa có thành ba nhóm cho giao diện:

        links   – ghép được vào một người chưa có mã (`checked`: khớp theo CCCD)
        new     – thêm mới được (`checked` = False nếu giống một người đã có)
        blocked – không ghép, không thêm, chỉ báo: {code, full_name, reason}
        not_in_file – người đang làm, chưa có mã, không dòng nào nhắc tới
    """
    links, new, blocked, seen = [], [], [], set()
    for rec, match in match_unknown(excel_rows, db_rows):
        if match.kind != LOOKALIKE:
            seen.update(r["employee_id"] for r in match.rows)
        code = _text(rec.get("code"))
        # Dòng không mã và mã lặp lại đã có ghi chú riêng (xem `build_changes`).
        if not code or (match.kind == REPEATED and not match.basis):
            continue
        entry = {"code": code, "full_name": _text(rec.get("full_name")),
                 "reason": match.reason, "rec": rec}
        if match.kind == LINK:
            row = match.rows[0]
            links.append({**entry, "_id": len(links) + 1,
                          "employee_id": row["employee_id"],
                          "app_name": _text(_row_value(row, "full_name")),
                          "basis": match.basis,
                          "checked": match.basis == BASIS_ID})
        elif match.kind in (NEW, LOOKALIKE):
            new.append({**entry, "_id": len(new) + 1,
                        "checked": match.kind == NEW})
        else:
            blocked.append(entry)
    _missing, no_code = missing_from_excel(db_rows, excel_rows)
    return {"links": links, "new": new, "blocked": blocked,
            "not_in_file": [r for r in no_code if r["employee_id"] not in seen]}


def apply_links(entries) -> list:
    """Ghi mã NV cho các cặp đã duyệt → những cặp ghi được. Gọi trong lúc giữ
    khóa ghi: cặp mà máy khác vừa cấp mã hoặc vừa dùng mã đó thì bị bỏ qua."""
    done = repo.link_employee_codes([(e["employee_id"], e["code"]) for e in entries])
    return [e for e in entries if e["employee_id"] in done]


def add_new_rows(entries, to_record) -> list:
    """Thêm những người đã duyệt → những người thêm được.

    Gọi trong lúc giữ khóa ghi: đọc lại DB và khớp lại, vì trong lúc người dùng
    duyệt, máy khác có thể đã thêm chính người đó. `to_record(rec)` đổi bản ghi
    Excel thành dict đúng cột DB.
    """
    db_rows = repo.list_all_employees()
    known = {_code_key(_row_value(r, "code")) for r in db_rows}
    index = PeopleIndex(db_rows)
    todo = []
    for entry in entries:
        key = _code_key(entry["code"])
        kind = index.find(entry["rec"]).kind
        # Người giống một người đã có chỉ được thêm khi người dùng đã thấy cảnh báo.
        allowed = kind == NEW or (kind == LOOKALIKE and entry["reason"])
        if (key and key in known) or not allowed:
            continue
        todo.append(entry)
    repo.insert_employees([to_record(e["rec"]) for e in todo])
    return todo


def build_changes(excel_rows, db_rows, fields, present_fields=None,
                  key_field="code") -> dict:
    """So mọi dòng Excel với dữ liệu trong DB → gói kết quả cho giao diện.

    `fields` = [(khóa trong bản ghi Excel, khóa trong dòng DB, nhãn hiển thị)].
    Hai khóa tách nhau vì bốn cột danh mục (bộ phận · cost center · loại NV ·
    cấp bậc) lưu **id** trong DB: bản ghi Excel giữ text dưới một khóa sentinel,
    còn dòng DB đọc text ra từ cột nối bảng (`department_short_name`…).

    `present_fields` = tập field mà FILE CÓ CỘT (dù cột đó trống trơn). Ô trống
    ở một cột như vậy là lệnh XÓA; field không nằm trong tập này thì file không
    quản, dữ liệu app giữ nguyên.

    Trả về dict:
        changes        – [dict] mỗi ô lệch một dòng (đã đánh số `_id` để tick)
        clears         – số dòng trong `changes` là lệnh xóa
        new_codes      – mã NV có trong file mà app chưa có
        duplicate_codes– mã xuất hiện nhiều lần trong file (chỉ lấy dòng đầu)
        rows_no_code   – số dòng Excel không có mã NV (không khớp được ai)
        matched        – số nhân viên khớp được theo mã
    """
    by_code = {}
    for row in db_rows:
        key = _code_key(row["code"])
        if key:
            by_code.setdefault(key, row)

    present = set(present_fields or ())
    changes, new_codes, duplicate_codes = [], [], []
    rows_no_code = clears = 0
    seen_codes = set()
    for rec in excel_rows:
        key = _code_key(rec.get(key_field))
        if not key:
            rows_no_code += 1
            continue
        if key in seen_codes:
            duplicate_codes.append(_text(rec.get(key_field)))
            continue
        seen_codes.add(key)
        row = by_code.get(key)
        if row is None:
            new_codes.append(_text(rec.get(key_field)))
            continue
        for rec_key, row_key, label in fields:
            excel_value = _text(rec.get(rec_key))
            # Ô trống: là lệnh XÓA nếu file có cột đó, còn cột file không quản
            # thì bỏ qua — app giữ nguyên dữ liệu đến từ nguồn khác.
            if not excel_value and rec_key not in present:
                continue
            app_value = _row_value(row, row_key)
            if _same_cell(rec_key, app_value, excel_value):
                continue
            clearing = not excel_value
            clears += clearing
            changes.append({
                "_id": len(changes) + 1,
                "employee_id": row["employee_id"],
                "code": _text(row["code"]),
                "full_name": _text(row["full_name"]),
                "field": rec_key,
                "label": label,
                "old": _text(app_value),
                "new": excel_value,
                # Cột hiển thị riêng: ô trống mà để trắng trên bảng thì nhìn
                # không ra là "xóa giá trị đang có" hay "không có gì xảy ra".
                "old_text": _text(app_value) or EMPTY_TEXT,
                "new_text": excel_value or EMPTY_TEXT,
                "clears": clearing,
            })
    return {
        "changes": changes,
        "clears": clears,
        "new_codes": new_codes,
        "duplicate_codes": duplicate_codes,
        "rows_no_code": rows_no_code,
        "matched": len(seen_codes) - len(new_codes),
    }


def _row_value(row, key):
    """Đọc row[key] an toàn cho cả sqlite3.Row lẫn dict; thiếu/NULL → ""."""
    try:
        value = row[key]
    except (KeyError, IndexError):
        return ""
    return "" if value is None else value


def missing_from_excel(db_rows, excel_rows, key_field="code"):
    """(nhân viên đang làm việc mà file KHÔNG nhắc tới, những người chưa có mã NV).

    Chỉ xét người **đang làm việc**: người đã nghỉ thì file không còn liệt kê là
    chuyện đương nhiên. Người chưa có mã NV (mới nhập tay từ đơn dự tuyển, HR
    chưa cấp mã) không khớp được theo mã nên để riêng — coi họ là "đã nghỉ" chỉ
    vì thiếu mã là sai.
    """
    in_excel = {_code_key(rec.get(key_field)) for rec in excel_rows}
    in_excel.discard("")
    missing, no_code = [], []
    for row in db_rows:
        if _text(_row_value(row, "work_status")) != "Working":
            continue
        key = _code_key(_row_value(row, "code"))
        if not key:
            no_code.append(row)
        elif key not in in_excel:
            missing.append(row)
    return missing, no_code


def apply_changes(changes, resolve=None) -> int:
    """Ghi các thay đổi người dùng đã duyệt → số nhân viên được cập nhật.

    Gom theo nhân viên rồi ghi MỘT câu UPDATE cho mỗi người (thay vì mỗi ô một
    câu). `resolve(field, value) -> (field DB, giá trị)` để bên gọi đổi text của
    cột danh mục sang id; trả về field None thì bỏ qua ô đó.
    """
    by_employee = {}
    for change in changes:
        field, value = change["field"], change["new"]
        if resolve is not None:
            field, value = resolve(field, value)
        if field is None:
            continue
        by_employee.setdefault(change["employee_id"], {})[field] = value
    for employee_id, data in by_employee.items():
        repo.update_employee(employee_id, data)
    return len(by_employee)


def apply_resignations(entries) -> int:
    """Ghi ngày nghỉ việc + lý do → số nhân viên được đánh dấu đã nghỉ.

    `entries` = [(employee_id, ngày nghỉ 'yyyy-mm-dd', lý do)]. Dòng KHÔNG có
    ngày bị bỏ qua hoàn toàn: trạng thái làm việc suy ra từ `termination_date`
    nên ghi lý do mà thiếu ngày thì người đó vẫn "đang làm việc", chỉ tổ để lại
    một dòng lý do lơ lửng.
    """
    saved = 0
    for employee_id, date_iso, reason in entries:
        date_text = to_db_date(date_iso)
        if not date_text:
            continue
        repo.update_employee(employee_id, {
            "termination_date": date_text,
            "leaving_reason": _text(reason),
        })
        saved += 1
    return saved


def to_db_date(value) -> str:
    """Ngày từ ô chọn ('yyyy-mm-dd') → dạng lưu trong DB ('dd/mm/yyyy').

    Chuỗi rỗng/không phải ngày → "" (bên gọi hiểu là chưa nhập).
    """
    date = _as_date(_text(value))
    return date.strftime(DB_DATE_FORMAT) if date else ""
