"""Thư viện widget dựng sẵn (PySide6) — bản thay thế cho app/ui/widgets.py.

Giữ NGUYÊN tên hàm (file_row, text_row, text_area, dropdown, checkbox,
section_label, hint, button…) và giao diện `.get()/.set()` của giá trị trả về,
để khi port từng tool sang chỉ phải sửa tối thiểu.

Khác biệt với bản Tk: mỗi hàm nhận `parent` là QWidget CÓ SẴN layout dạng cột
(QVBoxLayout). Widget tự thêm mình vào layout đó — y như .pack() trước đây.
"""
import os
import time
import unicodedata

from PySide6.QtCore import (
    QDate, QEvent, QPointF, QRectF, QSize, QSortFilterProxyModel, Qt, Signal,
)
from PySide6.QtGui import QColor, QIcon, QImage, QMouseEvent, QPainter, QPen, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QApplication, QCalendarWidget, QCheckBox, QComboBox, QCompleter, QDateEdit,
    QFileDialog, QFrame, QHBoxLayout, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QPushButton, QStyle, QStyleOptionComboBox, QTextEdit,
    QVBoxLayout, QWidget,
)

from app_qt import theme


# ----- Widget nền: chuẩn hoá hành vi Tab & lăn chuột cho toàn app -----
class ComboBox(QComboBox):
    """QComboBox KHÔNG đổi lựa chọn khi lăn chuột.

    Mặc định Qt bắt sự kiện wheel để nhảy option → cuộn trang/modal bị 'kẹt' khi
    con trỏ vô tình dừng trên select-box. Ta bỏ qua (ignore) wheel để nó truyền
    lên cha (vùng cuộn/hộp thoại) — trang vẫn cuộn bình thường. Khi popup đang mở,
    sự kiện wheel đi vào view của popup (không qua đây) nên vẫn cuộn danh sách được.

    Danh sách bung ra LUÔN RỘNG VỪA option dài nhất, không bó theo bề ngang ô.

    `on_open` (tùy chọn): callable chạy NGAY TRƯỚC khi bung danh sách — dùng để
    nạp lại option từ DB, đảm bảo luôn tươi mới (trang bị cache vẫn cập nhật kịp).
    """

    on_open = None

    def wheelEvent(self, e):
        e.ignore()

    def showPopup(self):
        if callable(self.on_open):
            self.on_open()
        self._widen_popup()
        super().showPopup()

    def _widen_popup(self):
        """Nới danh sách bung ra cho vừa option DÀI NHẤT.

        Style Windows ghim bề ngang popup đúng bằng bề ngang ô combo (style
        Fusion thì không) → ô lọc bị khoá 180px cho thẳng hàng sẽ cắt cụt những
        nhãn dài (tên vị trí tuyển dụng) thành "Automation Test Too…", không đọc
        đủ để mà chọn. Popup là cửa sổ RỜI nên rộng hơn ô được, chỉ chặn trên
        bằng bề ngang màn hình.
        """
        view = self.view()
        fm = view.fontMetrics()
        longest = max((fm.horizontalAdvance(self.itemText(i))
                       for i in range(self.count())), default=0)
        # Chừa chỗ cho đệm/viền của popup + thanh cuộn dọc khi danh sách dài.
        pad = 28 + self.style().pixelMetric(QStyle.PM_ScrollBarExtent)
        screen = self.screen() or QApplication.primaryScreen()
        cap = screen.availableGeometry().width() - 64 if screen else longest + pad
        view.setMinimumWidth(min(max(longest + pad, self.width()), cap))


def fold(text):
    """Bỏ dấu tiếng Việt + hạ chữ thường, để gõ 'phuong' vẫn tìm ra 'Phương'.

    (đ/Đ phải thay tay vì NFD không tách được dấu gạch ngang của nó.)
    """
    s = (text or "").replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()


class _FoldFilterModel(QSortFilterProxyModel):
    """Giữ lại những dòng CHỨA chuỗi đang gõ (so sánh sau khi bỏ dấu)."""

    _needle = ""
    skip = frozenset()   # mục KHÔNG hiện khi đang gõ (vd '— All —', '— None —')

    def set_needle(self, text):
        self._needle = fold(text.strip())
        self.invalidateFilter()

    def filterAcceptsRow(self, row, parent):
        if not self._needle:
            return True
        text = self.sourceModel().index(row, 0, parent).data()
        return text not in self.skip and self._needle in fold(text)


class _FoldCompleter(QCompleter):
    """Completer nhường việc lọc cho `_FoldFilterModel`.

    QCompleter chỉ biết khớp trên chính chuỗi hiển thị (nguyên dấu) nên không
    tự tìm không dấu được. `splitPath` là móc chạy mỗi lần gõ — dùng nó để nạp
    chuỗi đang gõ vào proxy, rồi trả về tiền tố RỖNG để completer hiện đúng
    những dòng proxy đã lọc (hợp với chế độ UnfilteredPopupCompletion).
    """

    def splitPath(self, path):
        self.model().set_needle(path)
        return [""]


class SearchableComboBox(ComboBox):
    """ComboBox GÕ ĐƯỢC để lọc — dành cho danh sách dài (nhân viên, vị trí...).

    Danh sách vài chục người thì cuộn tìm bằng mắt rất chậm; ô này cho gõ vài
    ký tự bất kỳ trong tên — khớp CHỨA, không phân biệt hoa thường và KHÔNG cần
    gõ dấu ('phuong di' ra 'Lê Phương Di') — rồi chọn trong gợi ý bung ra.

    Giá trị vẫn LUÔN là một mục có trong danh sách — gõ là để tìm, không phải
    để nhập tự do: rời ô mà text đang dở dang thì tự khớp về mục duy nhất chứa
    nó, không khớp được thì quay lại lựa chọn trước đó. Nhờ vậy chỗ dùng không
    phải hứng những cái tên gõ nhầm.

    Đọc/ghi giá trị bằng `.currentText()` / `.setCurrentText()` như ComboBox
    thường (muốn chọn tên ngoài danh sách thì `addItem` tên đó trước). Đổi
    danh sách/lựa chọn bằng code mà chặn signal thì gọi `remember_current()`
    để mốc "lựa chọn trước đó" không bị cũ.

    `allow_none=True`: ô được ở trạng thái CHƯA CHỌN (index -1) — xóa hết chữ
    rồi rời ô thì về -1; không khớp mà trước đó chưa chọn thì cũng về -1. Mặc
    định (False) không khớp gì sẽ về mục đầu danh sách.

    `on_open` (của ComboBox) chạy cả khi bung danh sách lẫn ở PHÍM GÕ ĐẦU TIÊN
    của mỗi lượt gõ (popup gợi ý khi gõ không đi qua showPopup) — một lượt gõ
    chỉ nạp lại một lần, không theo từng phím.
    """

    def __init__(self, parent=None, allow_none=False):
        super().__init__(parent)
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.NoInsert)
        self.lineEdit().setPlaceholderText("Type to search…")
        self._allow_none = allow_none
        self._unmatched = frozenset()
        self._fresh = False     # lượt gõ hiện tại đã nạp lại danh sách chưa

        self._filter = _FoldFilterModel(self)
        self._filter.setSourceModel(self.model())
        comp = _FoldCompleter(self._filter, self)
        comp.setCompletionMode(QCompleter.UnfilteredPopupCompletion)
        comp.setCaseSensitivity(Qt.CaseInsensitive)
        self.setCompleter(comp)
        # Popup của completer là cửa sổ RỜI (không nằm trong combo) nên rule
        # "QComboBox QAbstractItemView" không với tới — đặt tên để QSS bắt được.
        comp.popup().setObjectName("ComboPopup")

        self._accepted = ""
        self.remember_current()
        self.currentIndexChanged.connect(self.remember_current)
        self.lineEdit().editingFinished.connect(self._settle_text)
        self.lineEdit().textEdited.connect(self._on_text_edited)

    def set_unmatched(self, texts):
        """Các mục không tham gia khớp khi gõ (dòng '— All —' / '— None —'):
        vẫn chọn được bằng chuột, chỉ không hiện trong gợi ý và không được tự
        chọn khi chữ gõ "khớp duy nhất"."""
        self._unmatched = frozenset(texts)
        self._filter.skip = self._unmatched

    def remember_current(self, *_):
        """Ghi nhận mục đang chọn làm "lựa chọn trước đó" (mốc để quay về khi
        chữ gõ không khớp). Đọc theo index, không theo chữ đang gõ."""
        i = self.currentIndex()
        self._accepted = self.itemText(i) if i >= 0 else ""

    def showPopup(self):
        super().showPopup()        # on_open đã nạp lại danh sách
        self._fresh = True

    def _on_text_edited(self, text):
        """Phím gõ đầu tiên của lượt → nạp lại danh sách (on_open) rồi trả lại
        đúng chữ đang gõ, vì nạp lại xóa/đặt lại ô nhập."""
        if self._fresh:
            return
        self._fresh = True
        if not callable(self.on_open):
            return
        edit = self.lineEdit()
        pos = edit.cursorPosition()
        self.on_open()
        if edit.text() != text:
            edit.setText(text)
            edit.setCursorPosition(pos)

    def settle(self):
        """Chốt chữ đang gõ dở thành một mục thật — gọi trước khi đọc giá trị
        (vd bấm Save khi ô vẫn đang gõ)."""
        self._settle_text()

    def _settle_text(self):
        """Chốt text đang gõ dở thành một mục thật (rời ô, Enter, hoặc settle())."""
        self._fresh = False
        text = self.currentText().strip()
        if not text and self._allow_none:
            self._select(-1)
            return
        i = self.findText(text, Qt.MatchFixedString)
        if i < 0 and text:
            # 'phuong' chỉ ra đúng một người thì chọn luôn — gõ tắt là đủ.
            hits = [n for n in range(self.count())
                    if self.itemText(n) not in self._unmatched
                    and fold(text) in fold(self.itemText(n))]
            i = hits[0] if len(hits) == 1 else -1
        if i < 0 and self._accepted:
            i = self.findText(self._accepted, Qt.MatchFixedString)
        if i < 0 and not self._allow_none:
            i = 0 if self.count() else -1
        self._select(i)

    def _select(self, i):
        self.setCurrentIndex(i)
        # Index vốn đã là -1 thì setCurrentIndex(-1) không đổi gì → phải tự xóa
        # chữ gõ dở, kẻo ô hiện chữ mà giá trị là "chưa chọn".
        if i < 0 and self.lineEdit().text():
            self.lineEdit().clear()
        self.remember_current()


class TextEdit(QTextEdit):
    """QTextEdit với Tab CHUYỂN FOCUS thay vì chèn ký tự tab.

    Mặc định QTextEdit nuốt phím Tab để chèn tab/dấu cách → không đi tiếp được
    sang ô sau bằng bàn phím. Bật tabChangesFocus để Tab/Shift+Tab điều hướng
    focus như mọi ô nhập khác (muốn chèn tab thật thì dùng Ctrl+Tab)."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.setTabChangesFocus(True)

    def set_visible_rows(self, rows):
        """Khoá chiều cao ô vừa đúng `rows` dòng chữ.

        Đo theo font + đệm/viền thật của ô (QSS đổi padding thì chiều cao đi
        theo) thay vì nhân một con số px đoán chừng — đúng 3 dòng là 3 dòng,
        không dư một nửa dòng cụt.
        """
        self.ensurePolished()      # QSS mới quyết định đệm/viền → phải chờ nó
        m = self.contentsMargins()  # đã gồm cả padding lẫn border của QSS
        text = self.fontMetrics().lineSpacing() * rows
        self.setFixedHeight(int(text + 2 * self.document().documentMargin())
                            + m.top() + m.bottom())


def calendar_qss():
    """QSS cho QCalendarWidget — dùng cho lịch rời lẫn lịch bung của DateEdit.

    QSS toàn cục của QTableView/::item bị QCalendarWidget kế thừa (ô ngày bị bo
    góc, đệm sai, header ngày/tuần co thành '…'). Ghi đè bằng selector cụ thể
    hơn để lịch gọn gàng, đúng tông màu app.
    """
    P = theme.PALETTE
    return f"""
    QCalendarWidget QWidget {{ alternate-background-color: {P['--input-bg']};
        color: {P['--text']}; }}
    QCalendarWidget QAbstractItemView {{
        background: {P['--input-bg']}; color: {P['--text']};
        selection-background-color: transparent; selection-color: #ffffff;
        outline: none; border: none; border-radius: 0;
        gridline-color: transparent; padding: 2px;
    }}
    QCalendarWidget QAbstractItemView::item {{
        border: none; border-radius: 8px; padding: 2px; }}
    /* Nền ô ngày được chọn do RIÊNG rule này vẽ (bo góc), nên
       selection-background-color ở trên phải trong suốt: nếu tô màu, Qt vẽ
       thêm một hình chữ nhật VUÔNG phía dưới và bốn góc của nó lòi ra ngoài
       viên thuốc bo góc, trông như viền tím quanh ngày đang chọn. */
    QCalendarWidget QAbstractItemView::item:selected {{
        background: {P['--accent']}; color: #ffffff;
        border: none; border-radius: 8px; }}
    QCalendarWidget QAbstractItemView:disabled {{ color: {P['--text-faint']}; }}
    QCalendarWidget QHeaderView::section {{
        background: transparent; color: {P['--text-muted']};
        border: none; padding: 4px 0; font-weight: 600; }}
    QCalendarWidget #qt_calendar_navigationbar {{
        background: {P['--card-bg']};
        border-top-left-radius: 10px; border-top-right-radius: 10px; }}
    QCalendarWidget QToolButton {{
        color: {P['--text']}; background: transparent; font-size: 13px;
        font-weight: 600; padding: 5px 12px; border-radius: 8px; margin: 3px; }}
    QCalendarWidget QToolButton:hover {{ background: {P['--accent-soft']}; }}
    QCalendarWidget QToolButton::menu-indicator {{ image: none; }}
    QCalendarWidget QMenu {{ background: {P['--card-bg']}; color: {P['--text']};
        border: 1px solid {P['--border-strong']}; border-radius: 8px; }}
    QCalendarWidget QSpinBox {{ background: {P['--input-bg']}; color: {P['--text']};
        border: 1px solid {P['--border-strong']}; border-radius: 8px;
        padding: 2px 6px; }}
    /* Khung ngoài: không có border thì lịch nổi lên nền không rõ ràng, nhìn
       như bị "trôi" giữa trang — viền + bo góc cho nó thành một khối rõ ràng. */
    Calendar {{ background: {P['--card-bg']};
        border: 1px solid {P['--border-strong']}; border-radius: 12px; }}
    """



class Calendar(QCalendarWidget):
    """Lịch của app: style theo palette + khoanh viền NGÀY HÔM NAY.

    QSS không có pseudo-state nào cho "hôm nay" nên viền phải vẽ tay ở
    paintCell. Hôm nay CHỈ có viền (không tô nền) để phân biệt rõ với ngày đang
    chọn — ô đang chọn mới là ô tô đầy màu accent. Ngày đang chọn trùng hôm nay
    thì bỏ viền, vì nền đầy đã nói rõ hơn.
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        # QWidget ghép từ nhiều widget con (thanh điều hướng + bảng ngày) không
        # tự vẽ nền/viền riêng của nó — phải bật cờ này thì rule "Calendar {...}"
        # ở trên (nền + viền + bo góc) mới thực sự hiện ra.
        self.setAttribute(Qt.WA_StyledBackground, True)
        self.setStyleSheet(calendar_qss())
        self.setGridVisible(False)
        self.setVerticalHeaderFormat(QCalendarWidget.NoVerticalHeader)
        self.setHorizontalHeaderFormat(QCalendarWidget.ShortDayNames)

    def sizeHint(self):
        # QSS thêm đệm cho từng ô ngày (dễ đọc, dễ bấm hơn mặc định) nhưng
        # sizeHint gốc của Qt không cộng phần cao thêm đó vào — khoảng nửa số
        # tháng trong năm cần đủ 6 hàng thì hàng cuối bị lòi ra ngoài khung popup.
        # Cộng dư hẳn một hàng để tháng nào cũng đủ chỗ.
        size = super().sizeHint()
        return QSize(size.width(), size.height() + 34)

    def showEvent(self, e):
        super().showEvent(e)
        # Ô ngày chưa nhập neo ở 01/1900 (DateEdit.EMPTY) — bung lịch mà cứ hiện
        # đúng trang đó thì phải bấm lùi hơn trăm năm mới tới hôm nay. Ô rỗng thì
        # mở ngay tháng hiện tại; ô đã có ngày thì vẫn hiện đúng trang của ngày đó.
        if self.selectedDate() == QDate(1900, 1, 1):
            today = QDate.currentDate()
            self.setCurrentPage(today.year(), today.month())

    def paintCell(self, painter, rect, date):
        super().paintCell(painter, rect, date)
        if date != QDate.currentDate() or date == self.selectedDate():
            return
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        pen = QPen(QColor(theme.PALETTE["--accent"]))
        pen.setWidthF(1.4)
        painter.setPen(pen)
        painter.setBrush(Qt.NoBrush)
        # Viền trùng khít viên thuốc của ngày đang chọn (bán kính 8 như QSS).
        painter.drawRoundedRect(QRectF(rect).adjusted(1.2, 1.2, -1.2, -1.2), 8, 8)
        painter.restore()


class DateEdit(QDateEdit):
    """Ô chọn ngày có lịch bung ra, và ĐỂ TRỐNG được.

    QDateEdit luôn phải mang một ngày nào đó, nên `EMPTY` (ngày nhỏ nhất) đóng
    vai "chưa nhập" và `specialValueText` cho nó hiển thị thành ô rỗng — nhờ vậy
    vòng phỏng vấn chưa diễn ra không bị điền sẵn một ngày vô nghĩa.

    Ô CHỈ CHỌN, không gõ tay: ô nhập bên trong để read-only nên ngày luôn hợp
    lệ, và bấm chuột trái ở bất kỳ đâu trong ô đều bung lịch ra.

    Đọc/ghi bằng `.get()` / `.set()` theo chuỗi `yyyy-mm-dd` (khớp cách SQLite
    lưu ngày trong app); chuỗi có kèm giờ thì phần giờ bị cắt bỏ.
    """

    EMPTY = QDate(1900, 1, 1)

    def __init__(self, parent=None, display="dd/MM/yyyy"):
        super().__init__(parent)
        self.setCalendarPopup(True)
        self.setDisplayFormat(display)
        self.setMinimumDate(self.EMPTY)
        # Chuỗi RỖNG bị Qt hiểu là "tắt special value text" → ô lại hiện
        # 01/01/1900. Một dấu cách mới cho ra ô trắng như mong muốn.
        self.setSpecialValueText(" ")
        self.setDate(self.EMPTY)
        self.setCalendarWidget(Calendar(self))
        # Read-only ở ô nhập bên trong (KHÔNG phải setReadOnly của cả widget —
        # cái đó khoá luôn nút bung lịch): ngày chỉ đến từ lịch nên không còn
        # cảnh gõ dở "0/2/199" thành ngày rác, mà .setDate() vẫn ghi được text.
        self.lineEdit().setReadOnly(True)
        # Ô nhập là widget CON phủ kín phần chữ: mọi cú click ở giữa ô rơi vào
        # nó, không bao giờ tới mousePressEvent bên dưới — phải chặn từ đây.
        # Con trỏ cũng phải đặt riêng cho nó (widget con không kế thừa cursor).
        self.lineEdit().installEventFilter(self)
        self.lineEdit().setCursor(Qt.PointingHandCursor)
        self.setCursor(Qt.PointingHandCursor)

    def eventFilter(self, obj, e):
        if (obj is self.lineEdit()
                and e.type() in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick)
                and e.button() == Qt.LeftButton):
            self._open_calendar()
            return True                      # nuốt luôn, khỏi đặt con trỏ nháy
        return super().eventFilter(obj, e)

    def _open_calendar(self):
        """Bung lịch y như vừa bấm vào nút lịch.

        Qt không mở API nào cho việc này; đường duy nhất là để QDateTimeEdit tự
        xử một cú bấm rơi đúng vào nút của nó.
        """
        pos = self._calendar_button_center()
        QApplication.sendEvent(self, QMouseEvent(
            QEvent.MouseButtonPress, pos, self.mapToGlobal(pos.toPoint()).toPointF(),
            Qt.LeftButton, Qt.LeftButton, Qt.NoModifier))

    def _calendar_button_center(self):
        """Tâm nút bung lịch, tính theo style đang chạy.

        Qt chỉ mở lịch khi cú bấm rơi đúng vào nút (SC_ComboBoxArrow), mà bề
        rộng nút do QSS ::drop-down quyết định — hỏi thẳng style thay vì đoán
        một con số cố định thì đổi QSS cũng không làm hỏng.
        """
        opt = QStyleOptionComboBox()
        opt.initFrom(self)
        opt.editable = True
        opt.subControls = QStyle.SC_All
        r = self.style().subControlRect(QStyle.CC_ComboBox, opt,
                                        QStyle.SC_ComboBoxArrow, self)
        if r.isEmpty():
            return QPointF(self.width() - 15, self.height() / 2)
        return QPointF(r.center())

    def mousePressEvent(self, e):
        # Phần rìa ô (viền, khoảng đệm) không có widget con che nên click rơi
        # thẳng vào đây — dời sang nút lịch để "bấm đâu cũng ra lịch".
        if e.button() == Qt.LeftButton:
            e = QMouseEvent(e.type(), self._calendar_button_center(),
                            e.globalPosition(), e.button(), e.buttons(),
                            e.modifiers())
        super().mousePressEvent(e)

    def wheelEvent(self, e):
        # Lăn chuột KHÔNG đổi ngày — để cuộn trang/modal không vô tình sửa dữ
        # liệu khi con trỏ dừng trên ô (cùng lý do với ComboBox ở trên).
        e.ignore()

    def keyPressEvent(self, e):
        # Delete / Backspace = xóa trắng ô, vì lịch không có cách nào bỏ chọn.
        if e.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.clear_date()
            return
        super().keyPressEvent(e)

    def clear_date(self):
        self.setDate(self.EMPTY)

    def get(self):
        """'yyyy-mm-dd', hoặc '' khi để trống."""
        d = self.date()
        return "" if d == self.EMPTY else d.toString("yyyy-MM-dd")

    def set(self, value):
        """Nhận 'yyyy-mm-dd' (thừa phần giờ cũng được), date/datetime, hoặc rỗng."""
        text = str(value or "").strip()[:10]
        d = QDate.fromString(text, "yyyy-MM-dd") if text else QDate()
        self.setDate(d if d.isValid() and d >= self.EMPTY else self.EMPTY)


def date_row(parent, label, value=""):
    """Nhãn + ô chọn ngày, tự thêm vào layout cột của `parent`. Trả về DateEdit."""
    block, v = _field_block(parent, label)
    edit = DateEdit(block)
    edit.set(value)
    v.addWidget(edit)
    return edit


# ----- Icon line (SVG) tô màu theo yêu cầu (crisp, thay cho emoji nhòe) -----
_icon_cache = {}


def svg_pixmap(name, color, px=18):
    """Render icon line SVG (assets/icons/<name>.svg) rồi tô thành `color`.

    Đơn sắc: vẽ hình rồi dùng SourceIn phủ màu → icon sắc nét ở mọi kích cỡ.
    """
    key = (name, color, px)
    if key in _icon_cache:
        return _icon_cache[key]
    path = os.path.join(os.path.dirname(__file__), "assets", "icons", f"{name}.svg")
    if not os.path.isfile(path):
        return QPixmap()
    r = QSvgRenderer(path)
    dpr = 2
    img = QImage(px * dpr, px * dpr, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    p = QPainter(img)
    r.render(p)
    p.setCompositionMode(QPainter.CompositionMode_SourceIn)
    p.fillRect(img.rect(), QColor(color))
    p.end()
    pm = QPixmap.fromImage(img)
    pm.setDevicePixelRatio(dpr)
    _icon_cache[key] = pm
    return pm


def svg_icon(name, color, px=18):
    """QIcon từ icon line, kèm sẵn bản dùng khi widget bị vô hiệu.

    Phải tự cấp bản Disabled: nút primary/success có icon màu TRẮNG, mà nút vô
    hiệu lại đổ nền sáng — để Qt tự làm mờ thì icon trắng biến mất hẳn, nút trông
    như bị vỡ. Bản Disabled tô bằng màu chữ nhạt nên luôn còn nhìn thấy.
    """
    icon = QIcon(svg_pixmap(name, color, px))
    icon.addPixmap(svg_pixmap(name, theme.PALETTE["--text-faint"], px),
                   QIcon.Disabled)
    return icon


def add_shadow(widget, blur=48, dy=12, alpha=70):
    """No-op: bóng đổ đã được gỡ khỏi toàn bộ thẻ/hộp thoại. Giữ hàm (và tham số)
    để các nơi gọi cũ không phải đổi; lề chừa quanh thẻ vẫn giữ nguyên bố cục."""
    return widget


# Trước đây là vùng đệm quanh thẻ để chứa bóng; bóng đã gỡ nên = 0. Giữ hằng số
# (và các chỗ '+ CARD_PAD') để không phải sửa loạt công thức căn lề: giờ mép
# NHÌN THẤY của thẻ = mép widget, nên cộng thêm 0.
#
# LƯU Ý QUAN TRỌNG: padding thẻ→nội dung = contentsMargins của LAYOUT con, KHÔNG
# phải pad. Qt để layout con GHI ĐÈ contentsMargins của widget, nên hai lề không
# cộng dồn. Viền thẻ vẽ tại mép widget (pad=0) → lề layout con hiện đúng là
# padding thấy được. (Khi pad>0 như thẻ Trang chủ: padding = lề layout − pad.)
CARD_PAD = 0


class Card(QFrame):
    """Thẻ trắng bo góc, viền 1px, TỰ VẼ bằng QPainter (không QSS #Card).

    `pad` = khoảng CHỪA NGOÀI viền thẻ (mặc định 0). Trang chủ dùng pad>0 để tạo
    khe hở giữa các thẻ trong lưới. Viền vẽ thụt vào `pad`; padding bên trong do
    contentsMargins của layout con quyết định (Qt cho layout con ghi đè lề widget
    → hai lề không cộng dồn, xem ghi chú ở CARD_PAD).
    """

    def __init__(self, parent=None, *, pad=CARD_PAD, radius=16, dy=6,
                 alpha=7, tint=(15, 23, 42), fill=None, border=None):
        super().__init__(parent)
        self.setFrameShape(QFrame.NoFrame)
        self.setAttribute(Qt.WA_StyledBackground, False)
        self._pad = pad
        self._radius = radius
        self._dy = dy
        self._alpha = alpha               # độ mờ MỖI lớp bóng (cộng dồn khi chồng)
        self._spread = max(1, pad - dy)   # số lớp; +dy để lớp dưới cùng không lố pad
        self._tint = tint
        self._fill = QColor(fill or theme.CARD_BG)
        # Không còn bóng → viền phải rõ hơn để thẻ tách khỏi nền (nếu không thẻ
        # trắng trên nền xám rất nhạt gần như 'chìm', trông vỡ bố cục).
        self._border = QColor(border or theme.BORDER_STRONG)
        super().setContentsMargins(pad, pad, pad, pad)

    def _card_rect(self):
        r = self.rect()
        return QRectF(r.adjusted(self._pad, self._pad, -self._pad, -self._pad))

    def _colors(self):
        """(fill, border) — tách riêng để lớp con đổi màu theo trạng thái."""
        return self._fill, self._border

    def paintEvent(self, _e):
        r = self._card_rect()
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setPen(Qt.NoPen)
        # Bóng đã gỡ — chỉ vẽ nền thẻ. Vẫn chừa CARD_PAD quanh thẻ để mọi chỗ
        # căn theo mép thẻ (dùng CARD_PAD) giữ nguyên bố cục.
        # Nền thẻ + viền 1px
        fill, border = self._colors()
        p.setBrush(fill)
        pen = QPen(border)
        pen.setWidthF(1.0)
        p.setPen(pen)
        p.drawRoundedRect(r, self._radius, self._radius)


# ---------------------------------------------------------------- tiện ích
def _col(parent):
    """Trả về layout cột của `parent`; tạo nếu chưa có."""
    lay = parent.layout()
    if lay is None:
        lay = QVBoxLayout(parent)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
    return lay


def _field_block(parent, label_text):
    """Khối 1 trường: nhãn nhỏ ở trên + vùng chứa input bên dưới. Trả về block."""
    block = QWidget(parent)
    v = QVBoxLayout(block)
    v.setContentsMargins(0, 3, 0, 6)
    v.setSpacing(5)
    lbl = QLabel(label_text, block)
    lbl.setObjectName("FieldLabel")
    v.addWidget(lbl)
    _col(parent).addWidget(block)
    return block, v


# ---------------------------------------------------------------- value holders
class StringValue:
    """Bọc QLineEdit cho giống tk.StringVar: .get() / .set()."""

    def __init__(self, line_edit: QLineEdit):
        self._w = line_edit

    def get(self):
        return self._w.text()

    def set(self, value):
        self._w.setText(str(value) if value is not None else "")

    @property
    def widget(self):
        return self._w


class TextValue:
    """Bọc QTextEdit cho giống ô nhập nhiều dòng."""

    def __init__(self, text_edit: QTextEdit):
        self._w = text_edit

    def get(self):
        return self._w.toPlainText()

    def set(self, value):
        self._w.setPlainText(str(value) if value is not None else "")

    def get_html(self):
        return self._w.toHtml()

    @property
    def widget(self):
        return self._w


class BoolValue:
    """Bọc QCheckBox cho giống tk.BooleanVar."""

    def __init__(self, checkbox: QCheckBox):
        self._w = checkbox

    def get(self):
        return self._w.isChecked()

    def set(self, value):
        self._w.setChecked(bool(value))

    @property
    def widget(self):
        return self._w


class ChoiceValue:
    """Bọc QComboBox."""

    def __init__(self, combo: QComboBox):
        self._w = combo

    def get(self):
        return self._w.currentText()

    def set(self, value):
        v = str(value) if value is not None else ""
        i = self._w.findText(v)
        if i >= 0:
            self._w.setCurrentIndex(i)
        elif self._w.isEditable():
            # Combobox cho gõ tay (vd ô Model): giữ giá trị dù chưa có trong list.
            self._w.setCurrentText(v)

    @property
    def widget(self):
        return self._w


# ---------------------------------------------------------------- nhãn / ghi chú
def section_label(parent, text):
    # QLabel trơn không có layout con nên setContentsMargins() trên chính nó
    # bị Qt bỏ qua khi đặt vào layout của cha (margins chỉ ăn khi widget có
    # layout con riêng dùng nó). Phải bọc 1 lớp QWidget+QVBoxLayout thì margin
    # mới thật sự tạo khoảng cách.
    box = QWidget(parent)
    lay = QVBoxLayout(box)
    # Cách khối TRÊN nhiều hơn khối CỦA NÓ (bên dưới) một chút, để tiêu đề
    # đọc rõ là thuộc về khối ngay dưới thay vì lơ lửng giữa hai khối.
    lay.setContentsMargins(0, 12, 0, 0)
    lay.setSpacing(0)
    lbl = QLabel(text, box)
    lbl.setObjectName("SectionLabel")
    lay.addWidget(lbl)
    _col(parent).addWidget(box)
    return lbl


def hint(parent, text):
    lbl = QLabel(text, parent)
    lbl.setObjectName("Hint")
    lbl.setWordWrap(True)
    lbl.setContentsMargins(0, 2, 0, 2)
    _col(parent).addWidget(lbl)
    return lbl


# ---------------------------------------------------------------- ô nhập
def text_row(parent, label, placeholder=""):
    """Ô nhập chữ 1 dòng. Trả về StringValue (.get()/.set())."""
    block, v = _field_block(parent, label)
    edit = QLineEdit(block)
    if placeholder:
        edit.setPlaceholderText(placeholder)
    v.addWidget(edit)
    return StringValue(edit)


def digit_entry(parent, label, placeholder=""):
    """Ô nhập chỉ cho phép chữ số."""
    from PySide6.QtGui import QIntValidator
    block, v = _field_block(parent, label)
    edit = QLineEdit(block)
    edit.setValidator(QIntValidator(0, 10_000_000, edit))
    if placeholder:
        edit.setPlaceholderText(placeholder)
    v.addWidget(edit)
    return StringValue(edit)


def text_area(parent, label, value="", height=8):
    """Ô nhập chữ nhiều dòng. Trả về TextValue."""
    block, v = _field_block(parent, label)
    edit = TextEdit(block)
    edit.setAcceptRichText(False)
    edit.setFixedHeight(max(60, height * 20))
    if value:
        edit.setPlainText(value)
    v.addWidget(edit)
    return TextValue(edit)


def richtext_area(parent, label, value="", height=8):
    """Ô soạn thảo có định dạng (B/I/U/màu/bullet). Trả về RichText.

    Đọc/ghi bằng .get_html() / .get_text() / .set_html() — dùng cho các ô soạn
    thân mail để gửi đi dạng HTML.
    """
    from app_qt.richtext import RichText   # import cục bộ: richtext lại dùng widgets
    block, v = _field_block(parent, label)
    editor = RichText(block, height=height)
    editor.set_html(value)
    v.addWidget(editor)
    return editor


def dropdown(parent, label, options):
    """Danh sách chọn (combobox). Trả về ChoiceValue."""
    block, v = _field_block(parent, label)
    combo = ComboBox(block)
    combo.addItems([str(o) for o in options])
    v.addWidget(combo)
    return ChoiceValue(combo)


class FilterSelect(QWidget):
    """Ô lọc dạng select có 'nhãn nổi' (floating label — giống Material).

    • Chưa chọn gì  → hiện `title` mờ ở giữa (placeholder) = nghĩa là 'tất cả'.
    • Chọn 1 option → `title` thu nhỏ nổi lên góc trên, giá trị hiện bên dưới,
      viền chuyển màu nhấn.

    Phát tín hiệu `changed` mỗi khi NGƯỜI DÙNG đổi lựa chọn (để tìm ngay); thao
    tác đổi options/cleared bằng code KHÔNG phát tín hiệu.

    API gần giống một ChoiceValue rút gọn:
        .set_options(labels)  – nạp danh sách (giữ lựa chọn cũ nếu còn)
        .value()              – nhãn đang chọn, "" nghĩa là 'tất cả'
        .clear()              – về 'tất cả'

    `searchable=True`: gõ được để lọc danh sách (bên trong là SearchableComboBox).
    `changed` chỉ phát khi đã CHỐT được một lựa chọn khác lần trước — click/
    Enter chọn một mục, hoặc rời ô khi chữ gõ khớp đúng một mục; không phát
    theo từng phím. Rời ô khi chữ gõ không khớp / khớp nhiều mục → quay về lựa
    chọn trước đó (kể cả 'tất cả'); xóa hết chữ rồi rời ô → 'tất cả'.
    """

    changed = Signal()
    _ALL = "— All —"   # dòng đầu trong menu để bỏ chọn, quay về 'tất cả'

    def __init__(self, title, parent=None, allow_all=True, searchable=False):
        super().__init__(parent)
        self._title = title
        # allow_all=False → KHÔNG có dòng '— Tất cả —'; luôn có đúng 1 lựa chọn
        # thực (option đầu tiên) → dùng cho ô bắt buộc chọn 1 (vd 1 khóa học).
        self._allow_all = allow_all
        self._first = 1 if allow_all else 0   # index option THỰC đầu tiên
        self._searchable = searchable
        self._committed = ""                  # giá trị lần chốt gần nhất
        self.setFixedHeight(54)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        if searchable:
            self.combo = SearchableComboBox(self, allow_none=allow_all)
            # Ô gõ được hiện placeholder của ô nhập, không phải của combo.
            self.combo.lineEdit().setPlaceholderText(title)
            self.combo.set_unmatched({self._ALL})
            self.combo.activated.connect(self._commit)
            # Nối SAU SearchableComboBox._settle_text (nối trong __init__ của
            # nó) → chạy khi chữ gõ đã được chốt thành một mục.
            self.combo.lineEdit().editingFinished.connect(self._commit)
        else:
            self.combo = ComboBox(self)
            self.combo.activated.connect(self._on_activated)
        self.combo.setPlaceholderText(title)   # hiện khi currentIndex == -1
        lay.addWidget(self.combo)

        # Nhãn nổi (chỉ hiện khi đã chọn) — đặt đè lên góc trên-trái ô.
        self.float_lbl = QLabel(title, self)
        self.float_lbl.setObjectName("FloatLabel")
        self.float_lbl.hide()

    def set_options(self, labels):
        cur = self.value()
        self.combo.blockSignals(True)
        self.combo.clear()
        if self._allow_all:
            self.combo.addItem(self._ALL)                 # index 0 = bỏ chọn
        self.combo.addItems([str(x) for x in labels])
        i = self.combo.findText(cur) if cur else -1
        if i >= self._first:
            self.combo.setCurrentIndex(i)                 # giữ lựa chọn cũ nếu còn
        elif self._allow_all:
            self.combo.setCurrentIndex(-1)                # -1 → placeholder 'tất cả'
        else:
            self.combo.setCurrentIndex(0 if self.combo.count() else -1)  # option đầu
        self.combo.blockSignals(False)
        self._settled_by_code()

    def set_open_hook(self, callback):
        """Đăng ký hàm chạy mỗi khi người dùng bung dropdown (để nạp lại option
        từ DB → luôn tươi mới dù trang đã bị cache). Ô `searchable` gọi cả ở
        phím gõ đầu tiên của mỗi lượt gõ."""
        self.combo.on_open = callback

    def value(self):
        # Đọc theo INDEX: ô gõ được có currentText() là chữ đang gõ dở.
        i = self.combo.currentIndex()
        return self.combo.itemText(i) if i >= self._first else ""

    def set_value(self, label):
        """Chọn sẵn 1 option theo nhãn (đặt mặc định bằng code). KHÔNG phát tín
        hiệu `changed`; nhãn rỗng / không có trong danh sách → về 'tất cả'
        (allow_all=True) hoặc option đầu (allow_all=False)."""
        i = self.combo.findText(str(label)) if label else -1
        if i >= self._first:
            self.combo.setCurrentIndex(i)
        elif self._allow_all:
            self.combo.setCurrentIndex(-1)
        else:
            self.combo.setCurrentIndex(0 if self.combo.count() else -1)
        self._settled_by_code()

    def clear(self):
        # allow_all=False không có 'tất cả' → về option đầu thay vì bỏ chọn.
        self.combo.setCurrentIndex(-1 if self._allow_all else
                                   (0 if self.combo.count() else -1))
        self._settled_by_code()

    def _settled_by_code(self):
        """Sau khi code đổi danh sách/lựa chọn (không phát `changed`): cập nhật
        mốc 'lựa chọn trước đó' + giá trị đã chốt, rồi vẽ lại nhãn nổi."""
        if self._searchable:
            if self.combo.currentIndex() < 0 and self.combo.lineEdit().text():
                self.combo.lineEdit().clear()
            self.combo.remember_current()
        self._committed = self.value()
        self._sync()

    def _on_activated(self, idx):
        if self._allow_all and idx <= 0:   # chọn '— Tất cả —' → về placeholder
            self.combo.setCurrentIndex(-1)
        self._sync()
        self.changed.emit()

    def _commit(self, *_):
        """(searchable) Chốt lựa chọn của người dùng; phát `changed` nếu khác
        lần chốt trước — activated và editingFinished có thể cùng chạy cho một
        lần chọn nên phải so giá trị để không tìm hai lần."""
        if self._allow_all and self.combo.currentIndex() == 0:
            self.combo.setCurrentIndex(-1)     # '— All —' → placeholder
        self.combo.remember_current()
        self._sync()
        value = self.value()
        if value != self._committed:
            self._committed = value
            self.changed.emit()

    def _sync(self):
        """Đồng bộ nhãn nổi + trạng thái viền theo việc đã chọn hay chưa."""
        floated = self.combo.currentIndex() >= self._first
        # Ô hẹp cắt cụt nhãn dài bằng "…" → cho xem đủ qua tooltip khi rê chuột.
        self.combo.setToolTip(self.value() if floated else "")
        self.float_lbl.setVisible(floated)
        self.combo.setProperty("floated", "true" if floated else "false")
        self.combo.style().unpolish(self.combo)
        self.combo.style().polish(self.combo)

    def resizeEvent(self, e):
        self.float_lbl.adjustSize()
        self.float_lbl.move(13, 7)
        super().resizeEvent(e)


class _SummaryCombo(ComboBox):
    """Ô thu gọn của MultiFilterSelect: chỉ để HIỂN THỊ (giữ nguyên kiểu dáng
    QComboBox theo QSS), mọi lần "bung" đều chuyển sang danh sách tick riêng."""

    def __init__(self, owner, parent=None):
        super().__init__(parent)
        self._owner = owner

    def showPopup(self):
        self._owner.open_popup()

    def hidePopup(self):
        pass

    def keyPressEvent(self, e):
        # Phím mở danh sách như QComboBox; phím khác (mũi tên trái/phải, chữ
        # cái…) bỏ qua — QComboBox gốc sẽ đổi mục đang chọn của ô hiển thị.
        if e.key() in (Qt.Key_Down, Qt.Key_Up, Qt.Key_Space, Qt.Key_Return,
                       Qt.Key_Enter, Qt.Key_F4):
            self._owner.open_popup()
            return
        e.ignore()


class _CheckList(QListWidget):
    """Danh sách tick bên trong popup của MultiFilterSelect.

    Bấm chuột vào dòng hoặc Space ở dòng đang trỏ → phát `toggled`, KHÔNG đóng.
    Esc / Enter / Tab → đóng popup chứa nó.
    """

    toggled = Signal(int)   # hàng vừa bấm / Space

    def __init__(self, parent=None):
        super().__init__(parent)
        # Dùng chung kiểu dáng với popup gợi ý của SearchableComboBox (theme.qss).
        self.setObjectName("ComboPopup")
        self.setSelectionMode(QListWidget.SingleSelection)
        self.setUniformItemSizes(True)
        self.setMouseTracking(True)

    def mousePressEvent(self, e):
        item = self.itemAt(e.position().toPoint())
        if item is None:
            return
        self.setCurrentItem(item)
        self.toggled.emit(self.row(item))

    def mouseDoubleClickEvent(self, e):
        # Nhấn đúp = hai lần bấm: lần thứ hai cũng phải đảo tick.
        self.mousePressEvent(e)

    def mouseReleaseEvent(self, e):
        pass                              # tránh QListWidget đổi lựa chọn lần nữa

    def mouseMoveEvent(self, e):
        item = self.itemAt(e.position().toPoint())
        if item is not None:
            self.setCurrentItem(item)     # rê chuột tô sáng như menu

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Space:
            if self.currentRow() >= 0:
                self.toggled.emit(self.currentRow())
            return
        if e.key() in (Qt.Key_Escape, Qt.Key_Return, Qt.Key_Enter, Qt.Key_Tab,
                       Qt.Key_Backtab):
            self.window().hide()
            return
        super().keyPressEvent(e)


class _CheckPopup(QFrame):
    """Cửa sổ Qt.Popup chứa `_CheckList`.

    Qt tự đóng popup khi bấm ra ngoài (QWidget.mousePressEvent của chính khung
    này). Nền khung trong suốt để góc bo của danh sách (QSS) không lòi góc vuông.
    """

    closed = Signal()

    def __init__(self, parent=None):
        super().__init__(parent, Qt.Popup | Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        self.list = _CheckList(self)
        lay.addWidget(self.list)

    def hideEvent(self, e):
        super().hideEvent(e)
        self.closed.emit()


class MultiFilterSelect(QWidget):
    """Ô lọc CHỌN NHIỀU — trông như FilterSelect (nhãn nổi, viền, chiều cao).

    • Bấm vào → bung danh sách có ô tick. Tick/bỏ tick không đóng danh sách;
      đóng khi bấm ra ngoài, Esc hoặc Enter.
    • Dòng đầu "— All —" bỏ hết tick. Không tick gì = 'tất cả'.
    • Ô thu gọn: 1 giá trị → giá trị đó; nhiều giá trị → "2026, 2027", không
      đủ chỗ thì "3 selected". Tooltip liệt kê đủ.

    Phát `changed` MỘT lần khi danh sách đóng mà lựa chọn khác lúc mở — không
    phát theo từng tick. Đổi options/lựa chọn bằng code không phát tín hiệu.

    Mỗi option là (nhãn, giá trị); giá trị là thứ bên gọi dùng để lọc (vd cặp
    (year, batch)), nhãn chỉ để hiển thị.
        .set_options(items)  – nạp danh sách, giữ các giá trị đang tick còn có
        .values()            – list giá trị đang tick (theo thứ tự option)
        .set_values(values)  – tick sẵn bằng code
        .clear()             – về 'tất cả'
    """

    changed = Signal()
    _ALL = FilterSelect._ALL
    _MAX_ROWS = 12          # số dòng tối đa nhìn thấy trước khi phải cuộn

    def __init__(self, title, parent=None):
        super().__init__(parent)
        self._title = title
        self._options = []          # [(nhãn, giá trị)]
        self._checked = set()       # giá trị đang tick
        self._at_open = None        # lựa chọn lúc bung danh sách
        self.setFixedHeight(54)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        self.combo = _SummaryCombo(self, self)
        self.combo.setPlaceholderText(title)
        lay.addWidget(self.combo)

        self.float_lbl = QLabel(title, self)
        self.float_lbl.setObjectName("FloatLabel")
        self.float_lbl.hide()

        self._popup = _CheckPopup(self)
        self._popup.list.toggled.connect(self._on_toggled)
        self._popup.closed.connect(self._on_closed)
        self._closed_at = 0.0       # lúc popup vừa đóng (time.monotonic)

    # ------------------------------------------------------------ API
    def set_options(self, items):
        """`items`: list (nhãn, giá trị) hoặc list nhãn (giá trị = nhãn)."""
        self._options = [(str(it[0]), it[1]) if isinstance(it, tuple) else (str(it), it)
                         for it in items]
        present = {v for _l, v in self._options}
        self._checked &= present
        self._sync()

    def values(self):
        return [v for _l, v in self._options if v in self._checked]

    def labels(self):
        return [lbl for lbl, v in self._options if v in self._checked]

    def set_values(self, values):
        present = {v for _l, v in self._options}
        self._checked = {v for v in values if v in present}
        self._sync()

    def clear(self):
        self._checked = set()
        self._sync()

    # ------------------------------------------------------------ popup
    def open_popup(self):
        # Bấm lên chính ô này để đóng popup: Qt đóng popup rồi vẫn chuyển cú
        # bấm đó cho ô → không chặn thì danh sách bung lại ngay lập tức.
        if self._popup.isVisible() or time.monotonic() - self._closed_at < 0.25:
            return
        self._at_open = set(self._checked)
        self._fill_popup()
        self._place_popup()
        self._popup.show()
        self._popup.list.setFocus()

    def _fill_popup(self):
        lst = self._popup.list
        lst.clear()
        for text in [self._ALL] + [lbl for lbl, _v in self._options]:
            item = QListWidgetItem(text)
            # Không bật ItemIsUserCheckable: Qt sẽ tự đảo tick khi bấm đúng ô
            # vuông, cộng với việc tự đảo ở mousePressEvent thành ra đảo hai lần.
            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            lst.addItem(item)
        self._paint_checks()
        lst.setCurrentRow(0)

    def _paint_checks(self):
        lst = self._popup.list
        # "— All —" hiện tick khi không chọn gì (= đang lọc tất cả).
        lst.item(0).setCheckState(Qt.Unchecked if self._checked else Qt.Checked)
        for i, (_lbl, v) in enumerate(self._options, start=1):
            lst.item(i).setCheckState(Qt.Checked if v in self._checked else Qt.Unchecked)

    def _place_popup(self):
        lst = self._popup.list
        fm = lst.fontMetrics()
        longest = max((fm.horizontalAdvance(lst.item(i).text())
                       for i in range(lst.count())), default=0)
        # Đệm item + ô tick + viền/đệm popup + thanh cuộn khi danh sách dài.
        width = max(self.combo.width(),
                    longest + 72 + self.style().pixelMetric(QStyle.PM_ScrollBarExtent))
        row_h = max(lst.sizeHintForRow(0), fm.height() + 12)
        height = row_h * min(lst.count(), self._MAX_ROWS) + 12
        pos = self.combo.mapToGlobal(self.combo.rect().bottomLeft())
        screen = self.screen() or QApplication.primaryScreen()
        if screen is not None:
            area = screen.availableGeometry()
            width = min(width, area.width() - 16)
            if pos.y() + height > area.bottom():       # không đủ chỗ dưới → bung lên
                pos.setY(self.combo.mapToGlobal(self.combo.rect().topLeft()).y() - height)
            pos.setX(max(area.left(), min(pos.x(), area.right() - width)))
        self._popup.setFixedSize(width, height)
        self._popup.move(pos)

    def _on_toggled(self, row):
        if row == 0:
            self._checked = set()
        else:
            v = self._options[row - 1][1]
            self._checked ^= {v}
        self._paint_checks()
        self._sync()

    def _on_closed(self):
        self._closed_at = time.monotonic()
        if self._at_open is None:
            return
        changed = self._at_open != self._checked
        self._at_open = None
        if changed:
            self.changed.emit()

    # ------------------------------------------------------------ hiển thị
    def _summary(self, labels):
        if len(labels) <= 1:
            return labels[0] if labels else ""
        joined = ", ".join(labels)
        # Chừa chỗ cho đệm trái + mũi tên bung của QSS.
        room = self.combo.width() - 48
        if self.combo.fontMetrics().horizontalAdvance(joined) <= room:
            return joined
        return f"{len(labels)} selected"

    def _sync(self):
        labels = self.labels()
        floated = bool(labels)
        self.combo.blockSignals(True)
        self.combo.clear()
        if floated:
            self.combo.addItem(self._summary(labels))
            self.combo.setCurrentIndex(0)
        else:
            self.combo.setCurrentIndex(-1)
        self.combo.blockSignals(False)
        self.combo.setToolTip("\n".join(labels) if floated else "")
        self.float_lbl.setVisible(floated)
        self.combo.setProperty("floated", "true" if floated else "false")
        self.combo.style().unpolish(self.combo)
        self.combo.style().polish(self.combo)

    def resizeEvent(self, e):
        self.float_lbl.adjustSize()
        self.float_lbl.move(13, 7)
        super().resizeEvent(e)
        self._sync()          # bề ngang đổi → có thể phải đổi "a, b" ↔ "N selected"


class _FetchCombo(ComboBox):
    """Combobox tự TẢI danh sách lựa chọn khi người dùng bấm mở.

    `fetch_fn()` chạy ở luồng nền (tránh treo UI), trả về list[str] hoặc ném lỗi.
    Cho phép gõ tay (editable) để vẫn nhập được giá trị tùy ý. Trạng thái tải /
    lỗi hiển thị qua nhãn gắn bằng `bind_status`.
    """

    # Kết quả từ luồng nền → phát tín hiệu để cập nhật UI ở luồng chính (an toàn).
    _loaded = Signal(list)
    _failed = Signal(str)

    def __init__(self, fetch_fn, parent=None, noun="models",
                 empty_text="No models available for this key.", keep_blank=False):
        super().__init__(parent)
        self.setEditable(True)
        self.setInsertPolicy(QComboBox.NoInsert)
        self._noun = noun
        self._empty_text = empty_text
        self._keep_blank = keep_blank
        self._fetch_fn = fetch_fn
        self._loading = False
        self._fetched_once = False
        self._status = None
        self._loaded.connect(self._on_loaded)
        self._failed.connect(self._on_failed)

    def bind_status(self, label):
        self._status = label

    def reset(self):
        """Cho phép tải lại danh sách ở lần mở kế tiếp (vd khi API key đổi)."""
        self._fetched_once = False

    def showPopup(self):
        if not self._loading and not self._fetched_once:
            self._start_fetch()
        super().showPopup()

    def _start_fetch(self):
        import threading
        self._loading = True
        self._set_status(f"Loading {self._noun}…")

        def work():
            try:
                models = list(self._fetch_fn() or [])
                self._loaded.emit(models)
            except Exception as exc:  # noqa: BLE001 — báo mọi lỗi lại cho UI
                self._failed.emit(str(exc))

        threading.Thread(target=work, daemon=True).start()

    def _on_loaded(self, models):
        self._loading = False
        self._fetched_once = True
        current = self.currentText()
        self.blockSignals(True)
        self.clear()
        self.addItems(models)
        if current:
            i = self.findText(current)
            self.setCurrentIndex(i) if i >= 0 else self.setEditText(current)
        elif self._keep_blank:
            # Thêm mục vào combo rỗng thì Qt tự chọn mục đầu → trả lại ô trống.
            self.setCurrentIndex(-1)
            self.setEditText("")
        self.blockSignals(False)
        self._set_status("" if models else self._empty_text)
        # Người dùng vẫn đang mở danh sách → mở lại để thấy list vừa tải.
        if self.view().isVisible():
            self.hidePopup()
            self.showPopup()

    def _on_failed(self, msg):
        self._loading = False
        self._set_status(f"Couldn't load {self._noun}: {msg}")
        if self.view().isVisible():
            self.hidePopup()

    def _set_status(self, text):
        if self._status is None:
            return
        self._status.setText(text)
        self._status.setVisible(bool(text))


def model_select_row(parent, label, fetch_fn, **options):
    """Ô chọn Model: combobox bấm vào sẽ tự gọi `fetch_fn()` lấy danh sách model.

    fetch_fn() trả về list[str] (chạy nền). Cho gõ tay nếu muốn model ngoài list.
    Trả về ChoiceValue (.get()/.set()) như dropdown; `.widget.reset()` để buộc
    tải lại ở lần mở sau.

    `options` cho danh sách không phải model AI: `noun` (chữ trong "Loading …"),
    `empty_text` (khi danh sách rỗng), `keep_blank=True` (ô đang trống thì tải
    xong vẫn trống, không tự chọn mục đầu).
    """
    block, v = _field_block(parent, label)
    combo = _FetchCombo(fetch_fn, block, **options)
    v.addWidget(combo)
    status = QLabel("", block)
    status.setObjectName("Hint")
    status.setWordWrap(True)
    status.hide()
    v.addWidget(status)
    combo.bind_status(status)
    return ChoiceValue(combo)


def checkbox(parent, label, checked=True):
    """Công tắc bật/tắt. Trả về BoolValue."""
    cb = QCheckBox(label, parent)
    cb.setChecked(checked)
    _col(parent).addWidget(cb)
    return BoolValue(cb)


def file_row(parent, label, mode="file", file_filter=""):
    """Ô chọn file/thư mục: nhãn + ô đường dẫn + nút Chọn. Trả về StringValue.

    mode: "file" (mở file) | "folder" (chọn thư mục) | "save" (lưu file .xlsx).
    file_filter: loại file hiện trong hộp Browse ở mode "file", vd "Excel (*.xlsx)".
    """
    block, v = _field_block(parent, label)
    row = QHBoxLayout()
    row.setSpacing(8)
    edit = QLineEdit(block)
    row.addWidget(edit, 1)

    def browse():
        if mode == "folder":
            path = QFileDialog.getExistingDirectory(parent, "Choose folder")
        elif mode == "save":
            path, _ = QFileDialog.getSaveFileName(
                parent, "Save file", "", "Excel (*.xlsx)")
        else:
            path, _ = QFileDialog.getOpenFileName(
                parent, "Choose file", "", file_filter)
        if path:
            edit.setText(path)

    btn = button(block, "Browse…", variant="neutral", command=browse)
    row.addWidget(btn)
    v.addLayout(row)
    return StringValue(edit)


def open_path(path) -> None:
    """Mở file/thư mục bằng ứng dụng mặc định của hệ điều hành.

    Ném OSError khi mở không được (không có ứng dụng gắn với đuôi file, file đã
    bị xóa…) — chỗ gọi tự quyết định báo lỗi thế nào.
    """
    try:
        os.startfile(path)              # chỉ có trên Windows
    except AttributeError:
        import subprocess
        subprocess.Popen(["xdg-open", path])


def export_target_row(parent, label):
    """Chọn ĐÍCH xuất: nút Thư mục hoặc File Excel. Trả về StringValue."""
    block, v = _field_block(parent, label)
    row = QHBoxLayout()
    row.setSpacing(8)
    edit = QLineEdit(block)
    row.addWidget(edit, 1)

    def pick_folder():
        p = QFileDialog.getExistingDirectory(parent, "Choose folder")
        if p:
            edit.setText(p)

    def pick_file():
        p, _ = QFileDialog.getOpenFileName(parent, "Choose Excel file", "", "Excel (*.xlsx)")
        if p:
            edit.setText(p)

    row.addWidget(button(block, "Folder", variant="neutral", command=pick_folder))
    row.addWidget(button(block, "Excel file", variant="neutral", command=pick_file))
    v.addLayout(row)
    return StringValue(edit)


# ---------------------------------------------------------------- nút
# emoji nhỏ đứng trước chữ, thay cho icon vector vẽ tay ở bản Tk.
def button(parent, text="", variant="primary", icon=None, command=None):
    """Nút chuẩn của app. variant ∈ primary/success/danger/warning/info/neutral.
    icon: tên icon line trong assets/icons (vẽ sắc nét, tô theo màu chữ nút)."""
    btn = QPushButton(text, parent)
    btn.setProperty("variant", variant)
    btn.setCursor(Qt.PointingHandCursor)
    if icon:
        fg = theme.TEXT if variant == "neutral" else "#ffffff"
        btn.setIcon(svg_icon(icon, fg, 16))
        btn.setIconSize(QSize(16, 16))
    if command is not None:
        btn.clicked.connect(lambda *_: command())
    return btn


# ---------------------------------------------------------------- chip icon
def icon_badge(parent, emoji, color, size=44):
    """Chip vuông bo góc: nền tông nhạt của `color` + icon line màu `color`.

    `emoji` là icon cũ của tool (vd "🤖"); tự tra sang icon line qua icons.name_for.
    """
    from app_qt.icons import name_for
    lbl = QLabel(parent)
    lbl.setFixedSize(size, size)
    lbl.setAlignment(Qt.AlignCenter)
    lbl.setPixmap(svg_pixmap(name_for(emoji), color, int(size * 0.52)))
    r, g, b = _hex_to_rgb(color)
    lbl.setStyleSheet(
        f"background: rgba({r},{g},{b},0.14); border-radius: {int(size * 0.28)}px;")
    return lbl


def _hex_to_rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


# ---------------------------------------------------------------- vùng cuộn
def scroll_area(child: QWidget):
    """Bọc `child` trong vùng cuộn dọc (nội dung co giãn theo bề ngang).

    Viewport của QScrollArea mặc định tự vẽ nền xám hệ thống (#efefef) → phải
    ép trong suốt để nó ăn theo nền cha (một nền duy nhất cho toàn trang).
    """
    from PySide6.QtWidgets import QScrollArea
    sa = QScrollArea()
    sa.setWidgetResizable(True)
    sa.setFrameShape(QFrame.NoFrame)
    sa.setStyleSheet(
        "QScrollArea { background: transparent; border: none; }"
        "QScrollArea > QWidget { background: transparent; }")
    sa.viewport().setAutoFillBackground(False)
    sa.setWidget(child)
    # setWidget bật autoFillBackground của child (nền Window #efefef) → tắt đi để
    # child trong suốt, ăn theo một nền duy nhất của trang.
    child.setAutoFillBackground(False)
    return sa
