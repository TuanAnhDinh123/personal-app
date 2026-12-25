"""Trang Probation (thử việc) — trang chờ, chưa có chức năng."""
from app_qt.components.coming_soon import ComingSoonTool


class EmployeeProbationTool(ComingSoonTool):
    name = "Probation"
    description = "Follow employees through their probation period."
    icon = "📋"
    order = 20
