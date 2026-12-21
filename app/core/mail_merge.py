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
import tempfile
import unicodedata
import urllib.parse
import zipfile
from typing import NamedTuple

from app.core import outlook

COL_EMAIL = "Email"
COL_PATH = "Path"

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


def check_rows(rows):
    """Chia thành (dòng gửi được, [(dòng, lý do bỏ qua)])."""
    ready, skipped = [], []
    for row in rows:
        reasons = []
        if "@" not in row.email:     # gồm cả ô lỗi #N/A của công thức
            reasons.append("no email")
        if not row.path:
            reasons.append("no file path")
        elif not os.path.isfile(row.path):
            reasons.append(f"file not found: {row.path}")
        if reasons:
            skipped.append((row, ", ".join(reasons)))
        else:
            ready.append(row)
    return ready, skipped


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


def unknown_keys(template, headers):
    """Các key trong mẫu không khớp cột nào, kể cả ngoặc nhọn thiếu một bên."""
    known = {norm_key(h) for h in headers}
    bad = []
    for text in (template.subject, template.body):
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


def send_row(template, row, cc="", account=""):
    subject, body = render(template, row)
    outlook.send_mail(row.email, subject, "", cc=cc, html=body,
                      account_smtp=account or None, attachments=[row.path],
                      inline_images=template.images)
