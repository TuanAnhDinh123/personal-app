"""Trang Contracts — hợp đồng sắp hết hạn của người đang làm việc (chỉ đọc)."""
from app.core import cv_repository as repo
from app.core import employee_contracts
from app_qt import widgets
from app_qt.components.employee_list import EmployeeListTool


class EmployeeContractsTool(EmployeeListTool):
    name = "Contracts"
    description = "See which employee contracts are about to end."
    icon = "📝"
    order = 30
    columns = [
        ("code", "Code", 65, "w"),
        ("full_name", "Full name", 140, "w"),
        ("department_name", "Department", 110, "w"),
        ("job_title", "Job title", 105, "w"),
        ("manager_name", "Manager", 105, "w"),
        ("contract_type", "Type of contract", 115, "w"),
        ("contract_start_date", "Start date", 95, "center"),
        ("contract_end_date", "End date", 95, "center"),
        ("days_left", "Days left", 78, "center"),
    ]

    def build_filters(self, bar):
        self.sel_expiry = widgets.FilterSelect("Contract end", allow_all=False)
        self.sel_expiry.set_options(employee_contracts.FILTERS)
        self.sel_expiry.set_value(employee_contracts.DEFAULT_FILTER)
        self.sel_expiry.setFixedWidth(180)
        self.sel_expiry.changed.connect(self._reload)
        bar.addWidget(self.sel_expiry, 0)

    def fetch_rows(self, keyword):
        return employee_contracts.expiring(
            repo.search_employees(keyword), self.sel_expiry.value())

    def count_text(self, rows):
        return f"Showing {len(rows)} contract{'' if len(rows) == 1 else 's'}"
