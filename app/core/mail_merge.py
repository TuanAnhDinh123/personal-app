"""Trộn mail hàng loạt: Excel (danh sách) + Word (mẫu mail) → Outlook.

Mỗi dòng Excel là một mail kèm một file PDF riêng. Các chỗ {Tên cột} trong file
Word được thay bằng giá trị của dòng đó. Chính Word chuyển file mẫu sang HTML, và
Outlook hiển thị mail bằng cùng bộ máy với Word, nên mail giữ đúng định dạng.
"""
import datetime
import html
import os
import re
import shutil
import stat
import tempfile
import unicodedata
import urllib.parse
import zipfile
from dataclasses import dataclass
from typing import NamedTuple
from xml.etree import ElementTree

from app.core import mail_merge_history, outlook

COL_EMAIL = "Email"
COL_PATH = "Path"
NAME_TITLES = ("Họ tên", "Họ và tên", "Full name", "Name")

# Trạng thái một dòng trong bảng người nhận, xếp theo thứ tự ưu tiên.
NEED_FIXING, FAILED, SENT, CHECK, READY = "fix", "failed", "sent", "check", "ready"

_MAX_SAME_PDF = 3       # số dòng trùng PDF nêu tên trong một cảnh báo

_WD_FORMAT_FILTERED_HTML = 10
_MSO_ENCODING_UTF8 = 65001

# Word hay cắt "{Họ tên}" thành nhiều run nên giữa hai ngoặc có thể có thẻ HTML.
_KEY_RE = re.compile(r"\{((?:<[^>]+>|[^<>{}])*)\}")
_TAG_RE = re.compile(r"<[^>]+>")
# Các đoạn cùng style không giãn cách nhau (vd bullet), trừ đoạn cuối nhóm.
_TIGHT_RE = re.compile(r"(<p class=\w+CxSp(?:First|Middle))(?: style='([^']*)')?")
_IMG_RE = re.compile(r'(<img\b[^>]*?\bsrc=")([^"]+)(")', re.IGNORECASE)
_SUBJECT_RE = re.compile(r"\s*(?:subject|tiêu đề)\s*:", re.IGNORECASE)


class Template(NamedTuple):
    subject: str    # đã escape HTML, còn nguyên {key}
    head: str       # phần đầu trang HTML (CSS), không chứa key
    body: str       # còn nguyên {key}
    images: dict    # {cid: đường dẫn file ảnh}
    folder: tempfile.TemporaryDirectory     # giữ thư mục ảnh tới khi gửi xong


class Row(NamedTuple):
    number: int     # số dòng trong Excel
    values: dict    # {norm_key(tên cột): giá trị dạng chữ}

    @property
    def email(self):
        return self.values[norm_key(COL_EMAIL)]

    @property
    def path(self):
        # "Copy as path" của Windows kèm sẵn dấu ngoặc kép.
        return self.values[norm_key(COL_PATH)].strip('"')


def _clean(text):
    return " ".join(unicodedata.normalize("NFC", str(text)).split())


def norm_key(text):
    """Dạng so khớp của tên cột / key: NFC, bỏ khoảng trắng thừa, không kể hoa thường."""
    return _clean(text).casefold()


# ---------------------------------------------------------------- Excel
def _cell_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime.date):        # gồm cả datetime
        return value.strftime("%d/%m/%Y")
    if isinstance(value, datetime.time):
        return value.strftime("%H:%M")
    if isinstance(value, float):
        value = round(value, 10)                # 0.1 + 0.2 → 0.3
        if value.is_integer():
            value = int(value)
    return str(value).strip()


def _read_sheet(path, max_row=None):
    """Các dòng của sheet đầu tiên, mỗi dòng là list chữ."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        ws.reset_dimensions()    # file do phần mềm khác xuất hay ghi sai vùng dữ liệu
        return [[_cell_text(v) for v in row]
                for row in ws.iter_rows(max_row=max_row, values_only=True)]
    finally:
        wb.close()


def read_headers(path):
    """Tên các cột (dòng 1), bỏ cột không tiêu đề."""
    rows = _read_sheet(path, max_row=1)
    return [_clean(h) for h in rows[0] if h] if rows else []


def read_rows(path):
    """Đọc danh sách → (tên cột, [Row]). Thiếu cột bắt buộc hoặc trùng tên cột
    thì ném ValueError."""
    sheet = _read_sheet(path)
    titles = [_clean(h) for h in sheet[0]] if sheet else []
    keys = [norm_key(t) for t in titles]

    missing = [c for c in (COL_EMAIL, COL_PATH) if norm_key(c) not in keys]
    if missing:
        raise ValueError(f"Missing column(s) in row 1 of the Excel file: {', '.join(missing)}")
    repeated = sorted({t for t, k in zip(titles, keys) if k and keys.count(k) > 1})
    if repeated:
        raise ValueError(f"Column title used more than once: {', '.join(repeated)}")

    rows = []
    for number, cells in enumerate(sheet[1:], start=2):
        if any(cells):
            cells = cells + [""] * (len(keys) - len(cells))
            rows.append(Row(number, {k: v for k, v in zip(keys, cells) if k}))
    return [t for t in titles if t], rows


def _file_stat(path):
    """os.stat của file, None nếu không có file."""
    try:
        info = os.stat(path)
    except (OSError, ValueError):
        return None
    return info if stat.S_ISREG(info.st_mode) else None


def file_stamp(path):
    """Dấu nhận biết file đã đổi: (đường dẫn, thời gian sửa, dung lượng). None
    nếu không có file."""
    info = _file_stat(path)
    return info and (mail_merge_history.norm_path(path), info.st_mtime_ns, info.st_size)


# ---------------------------------------------------------------- bảng người nhận
@dataclass
class Recipient:
    row: Row
    problem: str = ""       # lý do không gửi được
    warning: str = ""       # gửi được nhưng nên xem lại
    send_id: str = ""       # "" khi chưa có file Word hoặc không có PDF
    sent: datetime.datetime | None = None
    failed: str = ""        # lỗi của lần gửi vừa rồi

    @property
    def state(self):
        if self.problem:
            return NEED_FIXING
        if self.failed:
            return FAILED
        if self.sent:
            return SENT
        return CHECK if self.warning else READY

    @property
    def can_send(self):
        return not self.problem

    @property
    def ticked_by_default(self):
        return self.state in (READY, FAILED)

    @property
    def status(self):
        return {NEED_FIXING: f"Need fixing: {self.problem}",
                FAILED: f"Failed: {self.failed}",
                SENT: f"Sent {self.sent:%d/%m/%Y %H:%M}" if self.sent else "",
                CHECK: f"Check: {self.warning}",
                READY: "Ready"}[self.state]


@dataclass
class Listing:
    """Kết quả một lần nạp bảng. Các ô `*_error` là câu báo cho người dùng."""
    headers: list
    recipients: list
    name_key: str = ""          # khóa cột tên trong Row.values, "" = không có
    bad_keys: tuple = ()        # key trong Word không khớp cột nào
    excel_stamp: tuple | None = None
    word_stamp: tuple | None = None
    excel_error: str = ""
    word_error: str = ""
    history_error: str = ""


def _same_pdf(rows):
    """{số dòng: [số các dòng khác dùng cùng PDF]}; rỗng nếu MỌI dòng chung một PDF."""
    groups = {}
    for row in rows:
        if row.path:
            groups.setdefault(mail_merge_history.norm_path(row.path), []).append(row.number)
    if any(len(numbers) == len(rows) for numbers in groups.values()):
        return {}
    return {n: [m for m in numbers if m != n]
            for numbers in groups.values() if len(numbers) > 1 for n in numbers}


def _recipient(row, word, used, same):
    """`used`: {khóa cột: tên cột} mà mẫu Word có dùng; `same`: kết quả _same_pdf."""
    problems = []
    if "@" not in row.email:     # gồm cả ô lỗi #N/A của công thức
        problems.append("no email")
    info = _file_stat(row.path) if row.path else None
    if not row.path:
        problems.append("no file path")
    elif info is None:
        problems.append(f"file not found: {row.path}")

    warnings = []
    empty = [title for key, title in used.items() if not row.values[key]]
    if empty:
        warnings.append(f"empty: {', '.join(empty)}")
    others = same.get(row.number)
    if others:
        text = ", ".join(map(str, others[:_MAX_SAME_PDF]))
        more = ", …" if len(others) > _MAX_SAME_PDF else ""
        warnings.append(f"same PDF as row{'s' if len(others) > 1 else ''} {text}{more}")

    key = (mail_merge_history.send_id(word, row.email, row.path, info)
           if word and info else "")
    return Recipient(row, "; ".join(problems), "; ".join(warnings), key)


def load_list(excel, word, history, failed=None):
    """Nạp bảng người nhận → Listing. Không mở Word, không ném lỗi do file của
    người dùng.

    `failed`: {(số dòng, mã gửi): lỗi} của lần gửi vừa rồi.
    """
    result = Listing([], [])
    if not excel:
        return result
    # Lấy dấu TRƯỚC khi đọc: file đổi trong lúc đọc thì bước gửi vẫn nhận ra.
    result.excel_stamp = file_stamp(excel)
    if result.excel_stamp is None:
        result.excel_error = "Excel file not found."
        return result
    try:
        result.headers, rows = read_rows(excel)
    except Exception as exc:
        result.excel_error = f"Couldn't read the Excel file: {exc}"
        try:
            result.headers = read_headers(excel)    # vẫn cho copy key
        except Exception:
            pass
        return result

    titles = {norm_key(h): h for h in result.headers}
    names = {norm_key(t) for t in NAME_TITLES}
    result.name_key = next((k for k in titles if k in names), "")

    used = {}
    if word:
        result.word_stamp = file_stamp(word)
        if result.word_stamp is None:
            result.word_error = "Word template not found."
        else:
            try:
                texts = read_docx_text(word)
            except Exception as exc:
                result.word_error = f"Couldn't read the Word template: {exc}"
            else:
                result.bad_keys = tuple(_bad_keys(texts, result.headers))
                keys = [norm_key(k) for k in _keys_in(texts)]
                used = {k: titles[k] for k in keys if k in titles}

    try:
        sent = history.entries()
    except OSError as exc:
        sent = history.unsaved()
        result.history_error = (
            f"The sending history can't be read ({exc}), so emails sent earlier may show "
            "as Ready. Check the list carefully before sending.")
    kept = history.take_broken()
    if kept:
        result.history_error = (
            "The sending history was damaged and can't be read, so emails sent earlier "
            "now show as Ready. Check the list carefully before sending.\n\n"
            f"The damaged file was kept as:\n{kept}")

    same = _same_pdf(rows)
    template = word if result.word_stamp else ""
    for row in rows:
        item = _recipient(row, template, used, same)
        item.sent = sent.get(item.send_id)
        item.failed = (failed or {}).get((row.number, item.send_id), "")
        result.recipients.append(item)
    return result


def split_cc(text):
    """Tách ô CC (nhận cả ";" và ",") → (chuỗi cho Outlook, [mục không phải email])."""
    parts = outlook._split_addresses(text)
    return "; ".join(parts), [p for p in parts if "@" not in p]


# ---------------------------------------------------------------- đọc nhanh .docx
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# Chữ bị xóa / bị dời đi trong Track Changes: Word không đưa vào mail.
_DROPPED = {f"{_W}del", f"{_W}moveFrom"}
_BREAKS = {f"{_W}tab", f"{_W}br", f"{_W}cr"}


def read_docx_text(path):
    """Chữ của từng đoạn trong file .docx (đã escape HTML), không cần mở Word.

    Word hay cắt "{Họ tên}" thành nhiều run nên phải ghép các run cùng đoạn.
    """
    if not zipfile.is_zipfile(path):
        raise ValueError("it isn't a valid .docx file.")
    with zipfile.ZipFile(path) as archive:
        root = ElementTree.fromstring(archive.read("word/document.xml"))

    texts = []

    def walk(node, parts):
        for child in node:
            if child.tag in _DROPPED:
                continue
            if child.tag == f"{_W}p":       # kể cả đoạn trong text box lồng bên trong
                inner = []
                walk(child, inner)
                texts.append(html.escape("".join(inner), quote=False))
            elif child.tag == f"{_W}t":
                parts.append(child.text or "")
            elif child.tag in _BREAKS:
                parts.append(" ")
            elif child.tag == f"{_W}noBreakHyphen":
                parts.append("-")
            else:
                walk(child, parts)

    walk(root, [])
    return texts


# ---------------------------------------------------------------- Word → HTML
def _escape(text):
    """Escape HTML, giữ xuống dòng trong ô Excel."""
    return html.escape(text, quote=False).replace("\r\n", "\n").replace("\n", "<br>")


def _take_subject(doc):
    """Lấy tiêu đề mail từ đoạn "Subject:" rồi xóa đoạn đó khỏi tài liệu."""
    for para in doc.Paragraphs:
        # Word trả gạch nối không ngắt dòng dưới dạng ký tự \x1e.
        text = _clean(para.Range.Text.replace("\x1e", "-"))
        match = _SUBJECT_RE.match(text)
        if match:
            para.Range.Delete()
            return text[match.end():].strip()
    return ""


def _export_html(source, folder):
    """Nhờ Word xuất file mẫu ra HTML trong `folder` → (tiêu đề, đường dẫn HTML)."""
    import pythoncom
    from win32com.client import DispatchEx

    # Làm trên bản sao: file gốc có thể đang mở, và đoạn "Subject:" sẽ bị xóa.
    copy = os.path.join(folder, "mail.docx")
    shutil.copyfile(source, copy)
    target = os.path.join(folder, "mail.html")

    pythoncom.CoInitialize()
    try:
        word = DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            # Truyền sẵn mật khẩu để file có khóa báo lỗi ngay thay vì hiện hộp
            # hỏi mật khẩu mà người dùng không thấy.
            doc = word.Documents.Open(copy, ConfirmConversions=False, ReadOnly=False,
                                      AddToRecentFiles=False, PasswordDocument="-")
            doc.TrackRevisions = False
            doc.AcceptAllRevisions()
            if doc.Comments.Count:
                doc.DeleteAllComments()
            subject = _take_subject(doc)
            doc.WebOptions.Encoding = _MSO_ENCODING_UTF8
            doc.WebOptions.AllowPNG = True
            doc.SaveAs2(target, _WD_FORMAT_FILTERED_HTML)
            doc.Close(0)
        finally:
            word.Quit(0)
    finally:
        pythoncom.CoUninitialize()
    return subject, target


def read_template(path):
    """Đọc file .docx → Template. Thiếu dòng tiêu đề mail thì ném ValueError."""
    if not zipfile.is_zipfile(path):
        raise ValueError("The Word template isn't a valid .docx file.")
    folder = tempfile.TemporaryDirectory(prefix="mail_merge_", ignore_cleanup_errors=True)
    subject, target = _export_html(path, folder.name)
    if not subject:
        raise ValueError('The Word template needs a line starting with "Subject:" '
                         "followed by the mail subject.")
    with open(target, encoding="utf-8-sig") as fh:
        page = fh.read()

    # Ảnh nằm ở file rời cạnh file HTML → đổi sang "cid:" để nhúng vào mail.
    images = {}

    def embed(match):
        file = os.path.join(folder.name, urllib.parse.unquote(html.unescape(match[2])))
        if not os.path.isfile(file):
            return match[0]
        cid = f"img_{os.path.basename(file)}"
        images[cid] = file
        return f"{match[1]}cid:{cid}{match[3]}"

    page = _IMG_RE.sub(embed, page)
    # Khoảng cách 0 của các đoạn này chỉ nằm trong CSS, Word đọc lại thì bỏ qua
    # nên bullet bị giãn ra → ghi thẳng vào từng đoạn.
    page = _TIGHT_RE.sub(
        lambda m: f"{m[1]} style='margin-bottom:0in;{m[2] or ''}'", page)
    # Phần đầu trang chứa CSS, cũng dùng dấu { } → tách ra để không lẫn với key.
    cut = page.index("<body")
    return Template(html.escape(subject, quote=False), page[:cut], page[cut:],
                    images, folder)


# ---------------------------------------------------------------- thay key
def _key_name(inner):
    return _clean(html.unescape(_TAG_RE.sub("", inner)))


def _keys_in(texts):
    return [_key_name(inner) for text in texts for inner in _KEY_RE.findall(text)]


def unknown_keys(template, headers):
    """Các key trong mẫu không khớp cột nào, kể cả ngoặc nhọn thiếu một bên."""
    return _bad_keys((template.subject, template.body), headers)


def _bad_keys(texts, headers):
    known = {norm_key(h) for h in headers}
    bad = []
    for text in texts:
        for inner in _KEY_RE.findall(text):
            name = _key_name(inner)
            if norm_key(name) not in known:
                bad.append("{" + name + "}")
        rest = _TAG_RE.sub("", _KEY_RE.sub("", text))
        for match in re.finditer(r"[{}]", rest):
            around = html.unescape(rest[max(0, match.start() - 15):match.end() + 15])
            bad.append(f"unpaired {match.group()} near “{_clean(around)}”")
    return list(dict.fromkeys(bad))


def _fill(text, values):
    """Thay {key} bằng giá trị đã escape; định dạng nằm trong key được giữ lại."""
    def replace(match):
        inner = match.group(1)
        value = _escape(values[norm_key(_key_name(inner))])
        # Đặt giá trị vào chỗ đoạn chữ đầu tiên: '{<b>Họ</b> tên}' → '<b>An</b>'.
        parts, filled = [], False
        for token in re.split(r"(<[^>]+>)", inner):
            if _TAG_RE.fullmatch(token):
                parts.append(token)
            elif token and not filled:
                parts.append(value)
                filled = True
        return "".join(parts)

    return _KEY_RE.sub(replace, text)


def render(template, row):
    """(tiêu đề dạng chữ thuần, nội dung HTML) của một dòng."""
    subject = _TAG_RE.sub(" ", _fill(template.subject, row.values))
    return (_clean(html.unescape(subject)),
            template.head + _fill(template.body, row.values))


class TemplateCache:
    """Giữ mẫu đã đọc; chỉ mở Word lại khi file Word thay đổi."""

    def __init__(self):
        self._stamp = None
        self._template = None

    def get(self, path, headers):
        """(dấu của file, Template). Mẫu có key lạ thì ném ValueError."""
        stamp = file_stamp(path)
        if (stamp is None or stamp != self._stamp
                or not all(map(os.path.isfile, self._template.images.values()))):
            self._stamp = None
            self._template = read_template(path)
            self._stamp = stamp
        bad = unknown_keys(self._template, headers)
        if bad:
            raise ValueError("These keys in the Word template don't match any Excel "
                             "column. Nothing was sent.\n• " + "\n• ".join(bad))
        return stamp, self._template


def send_row(template, row, cc="", account=""):
    subject, body = render(template, row)
    outlook.send_mail(row.email, subject, "", cc=cc, html=body,
                      account_smtp=account or None, attachments=[row.path],
                      inline_images=template.images)


def current_send_id(word, row):
    """Mã của lần gửi, tính theo file PDF ngay lúc này. Mất file thì ném lỗi."""
    info = _file_stat(row.path)
    if info is None:
        raise FileNotFoundError(f"file not found: {row.path}")
    return mail_merge_history.send_id(word, row.email, row.path, info)


def send_test(template, row, to, account=""):
    """Gửi mail của `row` tới `to` để xem thử: không CC, không ghi lịch sử."""
    subject, body = render(template, row)
    outlook.send_mail(to, f"[TEST] {subject}", "", html=body,
                      account_smtp=account or None, attachments=[row.path],
                      inline_images=template.images)


def preview_row(template, row):
    """Mở mail trong Outlook, không gửi. To và CC để trống để không lỡ tay gửi đi."""
    subject, body = render(template, row)
    outlook.create_mail("", subject, html=body, attachments=[row.path],
                        inline_images=template.images)
