"""Theo dõi HẠN HỢP ĐỒNG của nhân viên đang làm việc (trang *Contracts*).

Chỉ đọc: nhận các dòng nhân viên đã truy vấn sẵn, tính số ngày còn lại rồi lọc
và sắp xếp. Không truy cập DB, không phụ thuộc giao diện.
"""
import datetime

from app.core.employee_excel import row_value
from app.core.resignation_decision import parse_date

OVERDUE = "Overdue"
ALL = "All"

# Ô lọc → số ngày còn lại (nhỏ nhất, lớn nhất), tính CẢ hai đầu. Hôm nay là 0
# nên các mốc "Next" gồm hôm nay và không gồm người quá hạn. None = không chặn.
_RANGES = {
    OVERDUE: (None, -1),
    "Next 15 days": (0, 15),
    "Next 30 days": (0, 30),
    "Next 60 days": (0, 60),
}
FILTERS = [*_RANGES, ALL]
DEFAULT_FILTER = "Next 30 days"


def _in_range(days, bounds) -> bool:
    if days is None:              # ngày không đọc được: chỉ hiện ở "All"
        return False
    low, high = bounds
    return (low is None or days >= low) and days <= high


def expiring(rows, filter_label=DEFAULT_FILTER, today=None) -> list:
    """Các dòng (dict) có ngày hết hạn khớp ô lọc, thêm khóa `days_left`.

    Hết hạn sớm nhất lên đầu; ngày không đọc được có `days_left` = None và xếp
    cuối. Người không có ngày hết hạn (hợp đồng không thời hạn) bị bỏ qua.
    """
    today = today or datetime.date.today()
    bounds = _RANGES.get(filter_label)          # None = "All"
    out = []
    for row in rows:
        if not str(row_value(row, "contract_end_date")).strip():
            continue
        end = parse_date(row_value(row, "contract_end_date"))
        days = (end - today).days if end else None
        if bounds is None or _in_range(days, bounds):
            out.append({**dict(row), "days_left": days})
    out.sort(key=lambda r: (r["days_left"] is None, r["days_left"] or 0))
    return out
