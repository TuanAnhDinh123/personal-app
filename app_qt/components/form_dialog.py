"""Form nhập liệu tổng quát (frameless, bo góc) — bản Qt của _open_entity_form.

Dựng field từ danh sách `specs`. Mỗi spec là dict {"key","label","kind"[,...]}:
    kind ∈ text | int | decimal | textarea | file | dropdown | choice | section
  - dropdown: "options" = dict {tên → id} (hoặc callable trả dict).
  - choice:   "choices" = list[str] (hoặc callable trả list); "allow_empty"
              (mặc định False).
  - dropdown · choice đều nhận:
      "searchable": True   → gõ được để lọc; xóa trắng ô = None (mặc định False).
      "keep_unknown": True → (cần searchable) giá trị hiện có nằm ngoài danh
              sách thì giữ nguyên và cảnh báo dưới ô, thay vì thành None.
  - file:     "filetypes" = list[(nhãn, "*.ext *.ext2")].
  - section:  chỉ hiện tiêu đề nhóm.
  - "required": True → bắt buộc nhập.
  - "hint":     dòng chữ nhỏ mờ ngay dưới ô — giải thích cách nhập cho những ô
                mà nhìn thôi không đoán ra quy ước (vd ô nhập nhiều dòng).
  - "notice":   dòng cảnh báo dưới ô — điều cần xem lại của RIÊNG bản ghi này.
"""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QFileDialog, QHBoxLayout, QLabel, QLineEdit, QSizePolicy, QVBoxLayout,
    QWidget,
)

from app_qt import dialogs, widgets
from app_qt.components.modal import ModalDialog

_NONE = "— None —"


def _num(text, kind):
    s = str(text).strip()
    if not s:
        return None
    try:
        return int(float(s)) if kind == "int" else float(s)
    except ValueError:
        return None


def _picked(combo):
    """Tên mục ĐANG CHỌN ("" = chưa chọn). Đọc theo index: `currentText()` của ô
    gõ được là chữ đang gõ, chưa chắc là một mục thật."""
    return combo.itemText(combo.currentIndex())


def _filter_str(filetypes):
    if not filetypes:
        return "All files (*.*)"
    return ";;".join(f"{label} ({pat})" for label, pat in filetypes)


class FormDialog(ModalDialog):
    def __init__(self, parent, title, specs, current=None, on_save=None,
                 on_delete=None, size="sm"):
        super().__init__(parent, size)
        self._specs = specs
        self._current = current
        self._on_save = on_save
        self._on_delete = on_delete
        self._getters = {}
        self._searchables = []   # ô dropdown gõ được — chốt chữ gõ dở trước khi lưu
        self._required = {}
        self._saved = False
        self._has_grow = False   # có field "grow" → field đó nở, không thêm stretch cuối

        card, lay = self.build_shell(title)

        # thân form cuộn được
        form = QWidget()
        self._form_col = QVBoxLayout(form)
        self._form_col.setContentsMargins(0, 0, 8, 0)
        self._form_col.setSpacing(4)
        self._build_fields(form)
        # Có field nở (grow) → nó chiếm hết chỗ trống; không nở → đẩy field lên trên.
        if not self._has_grow:
            self._form_col.addStretch(1)

        sa = widgets.scroll_area(form)   # viewport trong suốt → không còn nền xám
        lay.addWidget(sa, 1)
        self.set_grow_region(sa)         # cao = modal_h (đổi cỡ là cao lên thật)

        # footer
        foot = QHBoxLayout()
        foot.setContentsMargins(0, 6, 0, 0)
        foot.addWidget(widgets.button(card, "Save", variant="success", icon="save",
                                      command=self._save))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        if on_delete is not None:
            foot.addWidget(widgets.button(card, "Delete", variant="danger", icon="trash",
                                          command=self._delete))
        lay.addLayout(foot)

    # ------------------------------------------------------------- dựng field
    def _cur(self, key):
        c = self._current
        if c is None:
            return ""
        try:
            v = c[key]
        except (KeyError, IndexError):
            return ""
        return "" if v is None else v

    def _label(self, form, text):
        lbl = QLabel(text, form)
        lbl.setObjectName("FieldLabel")
        lbl.setContentsMargins(0, 8, 0, 2)
        self._form_col.addWidget(lbl)

    def _notice(self, form, text):
        """Dòng cảnh báo ngay dưới ô vừa thêm."""
        lbl = QLabel(text, form)
        lbl.setObjectName("FieldNotice")
        lbl.setTextFormat(Qt.PlainText)   # chữ lấy từ dữ liệu, không phải HTML
        lbl.setWordWrap(True)
        lbl.setContentsMargins(0, 2, 0, 0)
        self._form_col.addWidget(lbl)
        return lbl

    def _searchable_combo(self, form, names, cur_name, unknown=""):
        """Ô chọn gõ được. `cur_name` = mục chọn sẵn ("" = chưa chọn).

        `unknown` = nhãn của giá trị hiện có nhưng nằm ngoài danh sách: thêm tạm
        thành một mục và chọn sẵn, để bấm Save mà không đụng tới ô thì giá trị
        còn nguyên. Mục này không tham gia khớp khi gõ.
        """
        # Xóa hết chữ rồi rời ô = bỏ chọn (giá trị None, như '— None —').
        combo = widgets.SearchableComboBox(form, allow_none=True)
        combo.set_unmatched({_NONE, unknown} if unknown else {_NONE})
        combo.addItems([_NONE, *names, *([unknown] if unknown else [])])
        # Chọn theo INDEX: setCurrentText của combo gõ được chỉ đổi chữ.
        combo.setCurrentIndex(max(combo.findText(unknown or cur_name or _NONE), 0))
        self._form_col.addWidget(combo)
        self._searchables.append(combo)
        if unknown:
            lbl = self._notice(form, f'Current value "{unknown}" is not in the list. '
                                     "It is kept unless you choose another one.")
            combo.currentIndexChanged.connect(
                lambda i, c=combo: lbl.setVisible(c.itemText(i) == unknown))
        return combo

    def _add_field(self, widget, grow=False):
        """Thêm widget vào form. `grow=True` → widget nở kín chiều cao còn lại của
        modal (dùng cho ô soạn thảo dài như nội dung mail)."""
        if grow:
            widget.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
            self._form_col.addWidget(widget, 1)   # stretch → ăn hết chỗ trống
            self._has_grow = True
        else:
            self._form_col.addWidget(widget)

    def _build_fields(self, form):
        for spec in self._specs:
            kind = spec.get("kind", "text")
            key = spec.get("key")
            label = spec.get("label", "")

            if kind == "section":
                widgets.section_label(form, label)
                continue
            if spec.get("required"):
                self._required[key] = label

            if kind in ("text", "int", "decimal"):
                self._label(form, label)
                edit = QLineEdit(form)
                val = self._cur(key)
                if val != "":
                    edit.setText(str(val))
                self._form_col.addWidget(edit)
                if kind == "text":
                    self._getters[key] = lambda e=edit: e.text().strip() or None
                else:
                    self._getters[key] = lambda e=edit, k=kind: _num(e.text(), k)

            elif kind == "textarea":
                self._label(form, label)
                box = widgets.TextEdit(form)
                box.setAcceptRichText(False)
                grow = spec.get("grow")
                if grow:
                    box.setMinimumHeight(max(60, spec.get("height", 3) * 22))
                else:
                    box.setFixedHeight(max(60, spec.get("height", 3) * 22))
                box.setPlainText(str(self._cur(key)))
                self._add_field(box, grow)
                self._getters[key] = lambda b=box: b.toPlainText().strip() or None

            elif kind == "richtext":
                from app_qt.richtext import RichText
                self._label(form, label)
                rt = RichText(form, height=spec.get("height", 8))
                rt.set_html(str(self._cur(key)))
                self._add_field(rt, spec.get("grow"))
                # Lưu HTML nếu có chữ; ô rỗng → None (QTextEdit vẫn sinh khung HTML
                # dù không có nội dung, nên phải soi phần text thuần để quyết định).
                self._getters[key] = lambda r=rt: (r.get_html()
                                                   if r.get_text().strip() else None)

            elif kind == "file":
                self._label(form, label)
                row = QHBoxLayout(); row.setSpacing(8)
                edit = QLineEdit(form); edit.setText(str(self._cur(key)))
                row.addWidget(edit, 1)
                ft = spec.get("filetypes")

                def _pick(e=edit, f=ft):
                    p, _ = QFileDialog.getOpenFileName(self, "Choose file", "", _filter_str(f))
                    if p:
                        e.setText(p)

                row.addWidget(widgets.button(form, "Browse…", variant="neutral",
                                             icon="folder", command=_pick))
                self._form_col.addLayout(row)
                self._getters[key] = lambda e=edit: e.text().strip() or None

            elif kind == "dropdown":
                opts = spec["options"]() if callable(spec["options"]) else spec["options"]
                self._label(form, label)
                try:
                    cur_id = self._current[key] if self._current is not None else None
                except (KeyError, IndexError):
                    cur_id = None
                cur_name = next((n for n, i in opts.items() if i == cur_id), _NONE)
                if spec.get("searchable"):
                    unknown = ""
                    if (spec.get("keep_unknown") and cur_name == _NONE
                            and cur_id is not None):
                        unknown = f"#{cur_id}"
                        opts = {**opts, unknown: cur_id}
                    combo = self._searchable_combo(
                        form, [n for n in opts if n != unknown], cur_name, unknown)
                else:
                    combo = widgets.ComboBox(form)
                    combo.addItems([_NONE] + list(opts))
                    combo.setCurrentIndex(max(combo.findText(cur_name), 0))
                    self._form_col.addWidget(combo)
                self._getters[key] = lambda c=combo, o=opts: o.get(_picked(c))

            elif kind == "choice":
                choices = spec["choices"]
                choices = list(choices() if callable(choices) else choices)
                allow_empty = spec.get("allow_empty", False)
                values = ([_NONE] + choices) if allow_empty else choices
                self._label(form, label)
                cur = self._cur(key)
                if spec.get("searchable"):
                    names = list(dict.fromkeys(choices))   # danh mục có thể trùng tên
                    text = str(cur).strip()
                    # Chỉ lệch hoa/thường thì vẫn là mục đó.
                    match = next((n for n in names if n == text), None) or next(
                        (n for n in names if n.lower() == text.lower()), "")
                    unknown = text if spec.get("keep_unknown") and not match else ""
                    combo = self._searchable_combo(form, names, match, unknown)
                else:
                    combo = widgets.ComboBox(form)
                    combo.addItems(values)
                    combo.setCurrentText(
                        cur if cur else (_NONE if allow_empty else choices[0]))
                    self._form_col.addWidget(combo)
                self._getters[key] = lambda c=combo: (
                    None if _picked(c) in ("", _NONE) else _picked(c))

            if spec.get("notice"):
                self._notice(form, spec["notice"])
            if spec.get("hint"):
                hint = QLabel(spec["hint"], form)
                hint.setObjectName("Hint")
                hint.setWordWrap(True)
                hint.setContentsMargins(0, 2, 0, 0)
                self._form_col.addWidget(hint)

    # ------------------------------------------------------------- lưu
    def _save(self):
        for combo in self._searchables:
            combo.settle()
        data = {k: g() for k, g in self._getters.items()}
        for k, lbl in self._required.items():
            if not data.get(k):
                dialogs.warning(self, "Missing information", f'Please enter "{lbl}".')
                return
        if self._on_save is not None:
            if self._on_save(data) is False:
                return   # giữ form mở (vd người dùng hủy khi báo trùng)
        self._data = data
        self._saved = True
        self.accept()

    def _delete(self):
        # on_delete tự lo xác nhận + xóa; trả về False để giữ form mở (vd hủy xác nhận).
        if self._on_delete is not None and self._on_delete() is not False:
            self.reject()

    def run(self):
        """Trả về data dict nếu lưu (khi không dùng on_save), hoặc True/False."""
        self.exec()
        if self._on_save is not None:
            return self._saved
        return getattr(self, "_data", None) if self._saved else None
