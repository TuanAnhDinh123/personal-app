"""Khung trang DANH SÁCH NHÂN VIÊN chỉ đọc: ô tìm kiếm + bảng + dòng đếm.

Dùng chung cho các trang trong nhóm Employee (Contracts, Resignation). Trang con
khai báo cột và cài `fetch_rows()`; muốn có ô lọc thì ghi đè `build_filters()`.
"""
from abc import abstractmethod

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QHBoxLayout, QLabel, QLineEdit, QVBoxLayout

from app.core import cv_repository as repo
from app_qt import theme, widgets
from app_qt.base_tool import BaseTool
from app_qt.components.table import DataTable


class _ListCard(widgets.Card):
    """Thẻ báo cho trang mỗi lần được mở lại.

    Trang dựng một lần rồi giữ trong bộ nhớ, còn dữ liệu nhân viên thì đổi ở
    trang khác (vd *Sync with Excel*) → phải đọc lại khi quay về.
    """

    def __init__(self, on_show, parent=None):
        super().__init__(parent)
        self._on_show = on_show

    def showEvent(self, e):
        super().showEvent(e)
        if not e.spontaneous():        # bỏ qua lúc chỉ khôi phục cửa sổ
            self._on_show()


class EmployeeListTool(BaseTool):
    category = "Employee"
    fills_height = True
    show_on_home = False

    # --- Trang con khai báo ---
    columns: list = []             # cột của DataTable: (khóa, tiêu đề, rộng, canh lề)
    checkable: bool = False

    def build(self, parent=None):
        repo.init_db()
        self._rows = None          # dòng đang hiện — xem _reload
        card = _ListCard(self._reload, parent)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(22, 10, 22, 18)
        lay.setSpacing(10)
        self._root = self._page = card

        widgets.section_label(card, "Search employees")
        bar = QHBoxLayout()
        bar.setSpacing(10)
        bar.addStrut(54)           # cao bằng FilterSelect, kể cả trang không có ô lọc
        self.ent_kw = QLineEdit()
        self.ent_kw.setPlaceholderText("Search…")
        self.ent_kw.setClearButtonEnabled(True)
        self.ent_kw.addAction(widgets.svg_icon("search", theme.TEXT_MUTED, 16),
                              QLineEdit.LeadingPosition)
        self.ent_kw.editingFinished.connect(self._reload)
        bar.addWidget(self.ent_kw, 1, Qt.AlignVCenter)
        self.build_filters(bar)
        lay.addLayout(bar)

        # Không đặt stretch_key: cột giãn bị bóp gần hết khi cửa sổ hẹp. Bảng tự
        # nới cột cuối khi thừa chỗ, thiếu chỗ thì cuộn ngang.
        self.table = DataTable(self.columns, pk="employee_id",
                               checkable=self.checkable,
                               menu_actions=self.menu_actions())
        lay.addWidget(self.table, 1)

        self.count_lbl = QLabel("")
        self.count_lbl.setObjectName("Hint")
        lay.addWidget(self.count_lbl)

        self._reload()
        return card

    def build_body(self, parent):
        pass

    def build_filters(self, bar) -> None:
        """Thêm ô lọc vào bên phải ô tìm kiếm (mặc định không có)."""

    def menu_actions(self) -> list:
        """Thao tác riêng của trang trong menu chuột phải (mặc định không có)."""
        return []

    @abstractmethod
    def fetch_rows(self, keyword: str) -> list:
        """Các dòng cần hiện, đã sắp xếp."""

    @abstractmethod
    def count_text(self, rows) -> str:
        """Nội dung dòng đếm dưới bảng."""

    def _reload(self):
        rows = self.fetch_rows(self.ent_kw.text())
        # Dữ liệu y như cũ thì để nguyên bảng: nạp lại sẽ làm mất các dòng đang
        # tick (vd người dùng ghé Settings chọn file mẫu rồi quay lại xuất).
        if rows != self._rows:
            self._rows = rows
            self.table.set_rows(rows)
        self.count_lbl.setText(self.count_text(rows))
