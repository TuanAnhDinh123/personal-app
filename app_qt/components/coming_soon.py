"""Trang chờ: một thẻ có tên trang, mô tả và dòng "Coming soon"."""
from PySide6.QtWidgets import QLabel, QVBoxLayout

from app_qt import widgets
from app_qt.base_tool import BaseTool


class ComingSoonTool(BaseTool):
    category = "Employee"
    fills_height = True
    show_on_home = False

    # Tự dựng thẻ thay cho khung mặc định vì khung đó luôn có nút thực hiện.
    def build(self, parent=None):
        card = widgets.Card(parent)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(22, 20, 22, 18)
        lay.setSpacing(6)
        for text, style in ((self.name, "SectionLabel"),
                            (self.description, "PageSubtitle"),
                            ("Coming soon", "Hint")):
            label = QLabel(text, card)
            label.setObjectName(style)
            lay.addWidget(label)
        lay.addStretch(1)
        self._page = card
        return card

    def build_body(self, parent):
        pass
