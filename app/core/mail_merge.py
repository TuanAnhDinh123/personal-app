"""Trộn mail hàng loạt: Excel (danh sách) + Word (mẫu mail) → Outlook.

Mỗi dòng Excel là một mail kèm một file PDF riêng. Các chỗ {Tên cột} trong file
Word được thay bằng giá trị của dòng đó.
"""
import datetime
import html
import os
import re
import unicodedata
import zipfile
from typing import NamedTuple
from xml.etree import ElementTree

from app.core import outlook

COL_EMAIL = "Email"
COL_PATH = "Path"

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# Thẻ chỉ bọc ngoài nội dung (link, content control, chữ thêm bằng Track
# Changes…) → đi xuyên qua. Chữ đã xóa (w:del) không nằm ở đây nên bị bỏ.
_WRAPPERS = {_W + t for t in ("sdt", "sdtContent", "hyperlink", "ins", "moveTo",
                              "smartTag", "customXml", "fldSimple")}

# Outlook không cho thẻ trong bảng kế thừa font từ ngoài nên đặt ở từng đoạn.
_P_OPEN = '<p style="margin:0;font-family:Calibri,Arial,sans-serif;font-size:11pt">'

# Word hay cắt "{Họ tên}" thành nhiều run nên giữa hai ngoặc có thể có thẻ HTML.
_KEY_RE = re.compile(r"\{((?:<[^>]+>|[^<>{}])*)\}")
_TAG_RE = re.compile(r"<[^>]+>")
_SUBJECT_RE = re.compile(r"\s*(?:subject|tiêu đề)\s*:", re.IGNORECASE)


class Template(NamedTuple):
    subject: str    # đã escape HTML, còn nguyên {key}
    html: str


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
def _items(node):
    """Các phần tử con, đi xuyên qua thẻ bọc ngoài."""
    for child in node:
        if child.tag in _WRAPPERS:
            yield from _items(child)
        else:
            yield child


def _run_text(run):
    """Chữ thuần của một run; xuống dòng là '\\n'."""
    parts = []
    for node in run:
        if node.tag == _W + "t":
            parts.append(node.text or "")
        elif node.tag in (_W + "br", _W + "cr"):
            parts.append("\n")
        elif node.tag == _W + "tab":
            parts.append("\t")
        elif node.tag == _W + "noBreakHyphen":
            parts.append("-")
    return "".join(parts)


def _escape(text):
    """Escape HTML, giữ xuống dòng, tab và nhiều dấu cách liền nhau."""
    text = html.escape(text, quote=False)
    return (text.replace("\r\n", "\n").replace("\n", "<br>")
                .replace("\t", "&nbsp;" * 4).replace("  ", " &nbsp;"))


def _run_html(run):
    text = _escape(_run_text(run))
    if not text:
        return ""
    props = run.find(_W + "rPr")
    if props is None:
        return text

    def val(tag):
        """None = không có thẻ; "" = có thẻ mà không ghi giá trị (tức là bật)."""
        node = props.find(_W + tag)
        return None if node is None else node.get(_W + "val", "")

    def on(tag):
        return val(tag) not in (None, "0", "false", "off", "none")

    style = []
    if re.fullmatch(r"[0-9A-Fa-f]{6}", val("color") or ""):     # bỏ "auto"
        style.append(f"color:#{val('color')}")
    if (val("sz") or "").isdigit():
        style.append(f"font-size:{int(val('sz')) / 2:g}pt")     # w:sz tính bằng nửa point
    if style:
        text = f'<span style="{";".join(style)}">{text}</span>'
    for tag in ("u", "i", "b"):
        if on(tag):
            text = f"<{tag}>{text}</{tag}>"
    return text


def _runs(paragraph):
    return [n for n in _items(paragraph) if n.tag == _W + "r"]


def _block_html(node):
    """HTML của một đoạn hoặc một bảng; phần tử khác → chuỗi rỗng."""
    if node.tag == _W + "p":
        return f"{_P_OPEN}{''.join(map(_run_html, _runs(node))) or '&nbsp;'}</p>"
    if node.tag != _W + "tbl":
        return ""
    out = ['<table border="1" cellspacing="0" cellpadding="5" '
           'style="border-collapse:collapse">']
    for tr in _items(node):
        if tr.tag != _W + "tr":
            continue
        out.append("<tr>")
        for tc in _items(tr):
            if tc.tag != _W + "tc":
                continue
            span = tc.find(f"{_W}tcPr/{_W}gridSpan")
            attr = "" if span is None else f' colspan="{span.get(_W + "val")}"'
            out.append(f"<td{attr}>{''.join(map(_block_html, _items(tc)))}</td>")
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def read_template(path):
    """Đọc file .docx → Template. Thiếu dòng tiêu đề mail thì ném ValueError."""
    try:
        with zipfile.ZipFile(path) as zf:
            root = ElementTree.fromstring(zf.read("word/document.xml"))
    except (zipfile.BadZipFile, KeyError):
        raise ValueError("The Word template isn't a valid .docx file.") from None

    subject, blocks = None, []
    for node in _items(root.find(_W + "body")):
        if subject is None and node.tag == _W + "p":
            text = _clean("".join(map(_run_text, _runs(node))))
            match = _SUBJECT_RE.match(text)
            if match:
                subject = html.escape(text[match.end():].strip(), quote=False)
                continue
        blocks.append(_block_html(node))
    if not subject:
        raise ValueError('The Word template needs a line starting with "Subject:" '
                         "followed by the mail subject.")
    return Template(subject, "".join(blocks))


# ---------------------------------------------------------------- thay key
def _key_name(inner):
    return _clean(html.unescape(_TAG_RE.sub("", inner)))


def unknown_keys(template, headers):
    """Các key trong mẫu không khớp cột nào, kể cả ngoặc nhọn thiếu một bên."""
    known = {norm_key(h) for h in headers}
    bad = []
    for text in template:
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
    return _clean(html.unescape(subject)), _fill(template.html, row.values)


def send_row(template, row, cc="", account=""):
    subject, body = render(template, row)
    outlook.send_mail(row.email, subject, "", cc=cc, html=body,
                      account_smtp=account or None, attachments=[row.path])
