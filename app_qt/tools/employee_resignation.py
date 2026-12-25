"""Trang Resignation — người đã nghỉ việc, xuất quyết định thôi việc."""
import datetime

from app.core import cv_repository as repo
from app.core.employee_excel import row_value
from app.core.resignation_decision import parse_date
from app_qt.components import resignation_export
from app_qt.components.employee_list import EmployeeListTool


class EmployeeResignationTool(EmployeeListTool):
    name = "Resignation"
    description = "Employees who have left, and their resignation decisions."
    icon = "📄"
    order = 50
    checkable = True
    columns = [
        ("code", "Code", 90, "w"),
        ("full_name", "Full name", 170, "w"),
        ("department_name", "Department", 140, "w"),
        ("job_title", "Job title", 150, "w"),
        ("termination_date", "Termination date", 130, "center"),
        ("leaving_reason", "Leaving reason", 190, "w"),
    ]

    def menu_actions(self):
        return [("Export resignation decision",
                 lambda rows: resignation_export.export(self._root, rows))]

    def fetch_rows(self, keyword):
        # Mới nghỉ nhất lên đầu; ngày không đọc được xếp cuối.
        return sorted(
            repo.search_employees(keyword, resigned_only=True),
            key=lambda r: (parse_date(row_value(r, "termination_date"))
                           or datetime.date.min),
            reverse=True)

    def count_text(self, rows):
        return (f"Showing {len(rows)} resigned employees · Total resigned in DB: "
                f"{repo.count_employees(resigned_only=True)}")
