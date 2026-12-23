"""Bảng cảnh báo "Already in the pool" + ô chọn vị trí — dùng chung cho AI CV Scan
và "Screen for another position" của Candidate Manager.

`PoolMatchDialog` liệt kê từng mục (một file CV, hoặc một ứng viên đang chọn) kèm
người trùng trong pool, lý do trùng, pool status, số lần apply và LỊCH SỬ TỪNG
ĐƠN, rồi cho HR chọn riêng cách xử lý từng mục. Chỉ hiển thị và hỏi — không đọc
ghi DB (lịch sử truyền vào sẵn), nên mở được khi KHÔNG giữ khóa DB dùng chung.
"""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox, QFrame, QHBoxLayout, QLabel, QSizePolicy, QStackedWidget,
    QVBoxLayout, QWidget,
)

from app.core import cv_repository as repo
from app.core import cv_screening
from app_qt import dialogs, theme, widgets
from app_qt.components.modal import ModalDialog
from app_qt.components.table import DataTable

# Các cách xử lý một mục.
SCREEN = "screen"        # chấm theo JD + thêm vào vị trí (ghi DB)
SKIP = "skip"            # không gọi AI, không ghi DB
SEPARATE = "separate"    # tạo ứng viên riêng (chỉ khi file khác nội dung)
EXPORT = "export"        # chỉ xuất ra Excel (kết quả AI đã có, chưa lưu DB)

_ROW_H = 36              # cao một dòng của DataTable (xem components/table.py)

_HISTORY_COLUMNS = [
    ("position_title", "Position", 160),
    ("applied", "Applied", 90, "center"),
    ("status", "Status", 124, "center"),
    ("final_status", "Result", 90, "center"),
    ("score", "AI score", 66, "center"),
    ("interview", "Last interview", 120, "w"),
]


def _val(row, key):
    try:
        v = row[key]
    except (KeyError, IndexError, TypeError):
        return ""
    return "" if v is None else str(v).strip()


def _int_text(value):
    try:
        return str(int(float(value)))
    except (TypeError, ValueError):
        return ""


def _history_rows(apps):
    """Đơn ứng tuyển (`repo.application_history`) → dòng của bảng lịch sử."""
    rows = []
    for a in apps:
        rnd = _val(a, "last_round")
        interview = ""
        if rnd:
            interview = f"Round {rnd}"
            if _val(a, "last_round_result"):
                interview += f" · {_val(a, 'last_round_result')}"
        rows.append({
            "position_title": _val(a, "position_title") or "(no position)",
            "applied": _val(a, "applied_at")[:10],
            "status": _val(a, "status"),
            "final_status": _val(a, "final_status"),
            "score": _int_text(_val(a, "ai_score")),
            "interview": interview,
        })
    return rows


def history_table(parent, apps):
    """Bảng lịch sử từng đơn (mới nhất trước); chưa có đơn nào → một dòng chữ."""
    if not apps:
        lbl = QLabel("No applications yet.", parent)
        lbl.setObjectName("AIEmpty")
        return lbl
    table = DataTable(_HISTORY_COLUMNS, stretch_key="position_title", parent=parent)
    table.set_rows(_history_rows(apps))
    table.setFixedHeight(_ROW_H * (len(apps) + 1) + 4)
    table.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    # Không để bề rộng các cột ép cả hộp thoại rộng ra (sinh thanh cuộn ngang):
    # bảng co theo thẻ, cột Position giãn/co phần còn lại.
    table.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
    return table


def _compact(combo, chars):
    """Ô chọn không đòi rộng theo option DÀI NHẤT (tên vị trí, tên người dài làm
    thẻ tràn ngang) — chỉ tối thiểu `chars` ký tự, danh sách bung ra vẫn đủ rộng."""
    combo.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
    combo.setMinimumContentsLength(chars)
    return combo


def _banner(parent, text, color):
    """Dải cảnh báo nổi bật: nền tông nhạt của `color`, chữ đậm."""
    lbl = QLabel(text, parent)
    lbl.setWordWrap(True)
    r, g, b = widgets._hex_to_rgb(color)
    lbl.setStyleSheet(
        f"background: rgba({r},{g},{b},0.14); color:{color}; border-radius:8px;"
        " padding:6px 10px; font-weight:700;")
    return lbl


def candidate_caption(row, reasons, apps):
    """'#12 Nguyễn Văn A · Pool: Active · Applied 3 times · Matched by: Email'."""
    count = len(apps)
    parts = [f"#{row['candidate_id']} {_val(row, 'full_name') or '(no name)'}",
             f"Pool: {_val(row, 'pool_status') or '—'}",
             f"Applied {count} time{'s' if count != 1 else ''}"]
    if reasons:
        parts.append("Matched by: " + ", ".join(reasons))
    return " · ".join(parts)


def is_caution(row) -> bool:
    """Pool status cần cảnh báo nổi bật và mặc định Skip (Do Not Contact / Hired)."""
    return _val(row, "pool_status") in cv_screening.CAUTION_POOL_STATUSES


class _EntryCard(QFrame):
    """Một mục của bảng cảnh báo: người trùng (chọn được nếu nhiều) + cách xử lý."""

    def __init__(self, parent, entry, actions):
        super().__init__(parent)
        self.setObjectName("DetailCard")
        self._entry = entry
        self._matches = entry["matches"]
        self._skip_ids = set(entry.get("skip_ids") or ())
        # Chỉ giữ các cách xử lý mục này cho phép (file trùng nội dung thì không
        # tạo được ứng viên riêng — file_hash là UNIQUE).
        self._actions = [(label, value) for label, value in actions
                         if value in entry["allowed"]]

        v = QVBoxLayout(self)
        v.setContentsMargins(16, 12, 16, 12)
        v.setSpacing(8)

        head = QHBoxLayout()
        head.setSpacing(10)
        title = QLabel(entry["label"], self)
        title.setObjectName("DetailName")
        title.setWordWrap(True)
        head.addWidget(title, 1)
        self.action = widgets.ComboBox(self)
        for label, value in self._actions:
            self.action.addItem(label, value)
        _compact(self.action, 22)
        head.addWidget(self.action, 0, Qt.AlignTop)
        v.addLayout(head)

        if entry.get("sub"):
            sub = QLabel(entry["sub"], self)
            sub.setObjectName("AIEmpty")
            sub.setWordWrap(True)
            sub.setTextInteractionFlags(Qt.TextSelectableByMouse)
            v.addWidget(sub)

        self.pick = None
        if len(self._matches) > 1:
            line = QHBoxLayout()
            line.setSpacing(8)
            lbl = QLabel(f"Matches {len(self._matches)} people in the pool — "
                         "pick the right one:", self)
            lbl.setObjectName("FieldLabel")
            line.addWidget(lbl)
            self.pick = _compact(widgets.ComboBox(self), 24)
            for row, reasons in self._matches:
                self.pick.addItem(
                    f"#{row['candidate_id']} {_val(row, 'full_name') or '(no name)'}"
                    f"  ({', '.join(reasons)})")
            line.addWidget(self.pick, 1)
            v.addLayout(line)

        # Mỗi người trùng một trang chi tiết; đổi người → đổi trang + mặc định.
        self._stack = QStackedWidget(self)
        for row, reasons in self._matches:
            self._stack.addWidget(self._detail_page(row, reasons))
        v.addWidget(self._stack)

        if self.pick is not None:
            self.pick.currentIndexChanged.connect(self._on_pick)
        self._on_pick(0)

    def _detail_page(self, row, reasons):
        page = QWidget(self)
        col = QVBoxLayout(page)
        col.setContentsMargins(0, 0, 0, 0)
        col.setSpacing(6)
        cid = row["candidate_id"]
        apps = self._entry["history"].get(cid, [])
        if is_caution(row):
            col.addWidget(_banner(
                page, f"⚠ Pool status is \"{_val(row, 'pool_status')}\" — "
                      "skipped by default. Screen only if you're sure.",
                theme.PALETTE["--danger"]))
        note = (self._entry.get("notes") or {}).get(cid)
        if note:
            col.addWidget(_banner(page, note, theme.PALETTE["--warning"]))
        cap = QLabel(candidate_caption(row, reasons, apps), page)
        cap.setObjectName("AILabel")
        cap.setWordWrap(True)
        cap.setTextInteractionFlags(Qt.TextSelectableByMouse)
        col.addWidget(cap)
        col.addWidget(history_table(page, apps))
        return page

    def _on_pick(self, idx):
        self._stack.setCurrentIndex(idx)
        # Trang chi tiết cao khác nhau (số đơn khác nhau) → co stack theo trang
        # đang hiện thay vì theo trang cao nhất.
        for i in range(self._stack.count()):
            self._stack.widget(i).setVisible(i == idx)
        self._stack.setFixedHeight(self._stack.widget(idx).sizeHint().height())
        row, _reasons = self._matches[idx]
        default = (SKIP if is_caution(row) or row["candidate_id"] in self._skip_ids
                   else self._entry.get("default", SCREEN))
        self.set_action(default)

    def set_action(self, value) -> bool:
        """Chọn cách xử lý `value` nếu mục này cho phép; trả về có đặt được không."""
        i = self.action.findData(value)
        if i >= 0:
            self.action.setCurrentIndex(i)
        return i >= 0

    def result(self):
        """(cách xử lý, candidate_id của người trùng đang chọn)."""
        idx = self.pick.currentIndex() if self.pick is not None else 0
        return self.action.currentData(), self._matches[idx][0]["candidate_id"]


class PoolMatchDialog(ModalDialog):
    """Hỏi HR cách xử lý từng mục trùng pool. `.run()` → list (action, candidate_id)
    theo đúng thứ tự `entries`, hoặc None nếu Cancel.

    Mỗi `entry` là dict:
        label     tiêu đề mục (tên file CV, hoặc tên ứng viên)
        sub       dòng phụ (tùy chọn), vd thông tin đọc được từ CV
        matches   [(Row ứng viên, [lý do…])] — nhiều người thì cho chọn
        history   {candidate_id: [đơn…]} từ repo.application_history
        allowed   tập cách xử lý được phép cho mục này
        default   cách xử lý mặc định (mặc định SCREEN)
        skip_ids  candidate_id mặc định Skip (vd đã có đơn mở ở vị trí này)
        notes     {candidate_id: dòng cảnh báo vàng}
    Pool status Do Not Contact / Hired luôn có dải cảnh báo đỏ và mặc định Skip.
    """

    def __init__(self, parent, title, intro, entries, screen_label, hint=""):
        super().__init__(parent, "lg")
        self._result = None
        actions = [(screen_label, SCREEN), ("Skip", SKIP),
                   ("Create separate candidate", SEPARATE),
                   ("Export to Excel only", EXPORT)]
        used = set().union(*(e["allowed"] for e in entries)) if entries else set()
        self._bulk_actions = [(label, value) for label, value in actions if value in used]

        card, lay = self.build_shell(title)
        desc = QLabel(intro)
        desc.setObjectName("DialogMsg")
        desc.setWordWrap(True)
        lay.addWidget(desc)

        body = QWidget()
        col = QVBoxLayout(body)
        col.setContentsMargins(0, 0, 8, 0)
        col.setSpacing(12)
        self._cards = []
        for entry in entries:
            c = _EntryCard(body, entry, actions)
            col.addWidget(c)
            self._cards.append(c)
        col.addStretch(1)
        sa = widgets.scroll_area(body)
        lay.addWidget(sa, 1)
        self.set_grow_region(sa)

        if hint:
            h = QLabel(hint)
            h.setObjectName("Hint")
            h.setWordWrap(True)
            lay.addWidget(h)

        foot = QHBoxLayout()
        foot.setSpacing(8)
        foot.addWidget(widgets.button(card, "Continue", variant="primary",
                                      icon="check", command=self._confirm))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        if len(self._cards) > 1:
            lbl = QLabel("Set every row to:")
            lbl.setObjectName("FieldLabel")
            foot.addWidget(lbl)
            self._bulk = _compact(widgets.ComboBox(card), 14)
            for label, value in self._bulk_actions:
                self._bulk.addItem(label, value)
            foot.addWidget(self._bulk)
            foot.addWidget(widgets.button(card, "Apply to all", variant="neutral",
                                          icon="check", command=self._apply_all))
        lay.addLayout(foot)

    def _apply_all(self):
        value = self._bulk.currentData()
        missed = [c for c in self._cards if not c.set_action(value)]
        if missed:
            dialogs.info(self, "Not available for every row",
                         f"{len(missed)} row(s) can't use \"{self._bulk.currentText()}\" "
                         "(e.g. the exact same CV file can't become a separate "
                         "candidate) — they kept their current choice.")

    def _confirm(self):
        self._result = [c.result() for c in self._cards]
        self.accept()

    def run(self):
        self.exec()
        return self._result


class PositionCombo(widgets.SearchableComboBox):
    """Ô chọn VỊ TRÍ tuyển dụng — file JD lấy theo vị trí (positions.jd_file_path).

    Gõ được để lọc; ẩn vị trí Closed (quy tắc chung `cv_screening.position_choices`).
    Danh sách nạp lại từ DB mỗi lần bấm mở và ở phím gõ đầu tiên, nên vị trí/JD
    vừa thêm hoặc vừa đóng ở trang "Positions" thấy ngay, không cần mở lại tool.

    Mặc định CHƯA CHỌN gì: không tự nhảy về vị trí đầu danh sách, vì chấm CV
    nhầm vị trí tốn lượt AI mà không ai để ý. Vị trí đang chọn bị đóng (hoặc
    bị xóa) → ô về trống.
    """

    def __init__(self, parent=None):
        super().__init__(parent, allow_none=True)
        self._rows = {}          # nhãn hiển thị → sqlite3.Row của vị trí
        self.on_open = self.reload   # nạp lại khi bung / khi bắt đầu gõ
        self.reload()

    @staticmethod
    def _describe(row, title):
        """'Backend Dev · IT' (thêm '⚠ no JD file' nếu vị trí chưa gắn JD).

        KHÔNG kèm tên file JD: Qt lấy bề rộng tối thiểu của combo theo option
        DÀI NHẤT, nên một nhãn dài đẩy cả trang rộng ra — nội dung tràn khỏi
        thẻ và sinh thanh cuộn ngang. Nhãn gọn cũng là quy ước chung của các
        màn khác (xem candidate_db._position_options).
        """
        dept = (row["department_name"] or "").strip()
        left = f"{title} · {dept}" if dept else title
        return left if (row["jd_file_path"] or "").strip() else f"{left}  —  ⚠ no JD file"

    def _selected_row(self):
        i = self.currentIndex()
        return self._rows.get(self.itemText(i)) if i >= 0 else None

    def reload(self):
        cur = self._selected_row()
        try:
            choices = cv_screening.position_choices(describe=self._describe)
        except Exception:   # noqa: BLE001 — DB lỗi/chưa có: để list rỗng, báo khi chạy
            choices = []
        self._rows = dict(choices)
        self.blockSignals(True)
        self.clear()
        self.addItems(list(self._rows))
        self.blockSignals(False)
        self.select_position(cur["position_id"] if cur is not None else None)

    def select_position(self, pos_id):
        """Chọn vị trí theo id (vd nhớ lựa chọn lần trước). Không có trong danh
        sách (đã Closed / đã xóa / id rỗng) → để trống."""
        i = -1
        if pos_id not in (None, ""):
            i = next((n for n, row in enumerate(self._rows.values())
                      if str(row["position_id"]) == str(pos_id)), -1)
        self.blockSignals(True)
        self.setCurrentIndex(i)
        self.blockSignals(False)
        if i < 0 and self.lineEdit().text():
            self.lineEdit().clear()
        self.remember_current()

    def current_row(self):
        """sqlite3.Row của vị trí đang chọn (None nếu chưa chọn / danh sách rỗng).
        Chốt chữ đang gõ dở trước khi đọc (bấm nút chạy khi ô vẫn đang gõ)."""
        self.settle()
        return self._selected_row()


class PositionPickDialog(ModalDialog):
    """Chọn vị trí để chấm lại các ứng viên đang chọn. `.run()` → Row vị trí / None.

    Vị trí phải có JD đọc được (`cv_screening.load_position_jd`); `.jd` và
    `.jd_hash` giữ nội dung JD đã đọc để bên gọi khỏi đọc lại.
    """

    def __init__(self, parent, count):
        super().__init__(parent, "sm")
        self._result = None
        self.jd = self.jd_hash = ""
        card, lay = self.build_shell("Screen for another position")
        msg = QLabel(f"Pick the position to screen {count} candidate(s) for. The AI "
                     "scores each person's latest CV against that position's JD; "
                     "you'll see their application history before anything runs.")
        msg.setObjectName("DialogMsg")
        msg.setWordWrap(True)
        lay.addWidget(msg)
        lbl = QLabel("Position")
        lbl.setObjectName("FieldLabel")
        lay.addWidget(lbl)
        self.combo = PositionCombo(card)
        lay.addWidget(self.combo)
        lay.addStretch(1)
        foot = QHBoxLayout()
        foot.addWidget(widgets.button(card, "Continue", variant="primary",
                                      icon="check", command=self._confirm))
        foot.addWidget(widgets.button(card, "Cancel", variant="neutral", icon="x",
                                      command=self.reject))
        foot.addStretch(1)
        lay.addLayout(foot)

    def _confirm(self):
        pos = self.combo.current_row()
        if pos is None:
            if self.combo.count():
                dialogs.warning(self, "No position", "Please choose a position.")
            else:
                dialogs.warning(self, "No position",
                                "There are no open positions — add one with a JD "
                                "file under Master Data → Positions.")
            return
        try:
            self.jd, self.jd_hash = cv_screening.load_position_jd(pos)
        except cv_screening.JdError as exc:
            dialogs.error(self, exc.title, exc.message)
            return
        self._result = pos
        self.accept()

    def run(self):
        self.exec()
        return self._result
