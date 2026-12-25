# Contracts

Danh sách hợp đồng lao động đã quá hạn hoặc sắp hết hạn của người đang làm việc.

**Vào từ:** *Employee → Contracts* · **Cần:** Không có

## 1. Nghiệp vụ & mục đích

HR phải biết trước hợp đồng nào sắp hết hạn để kịp gia hạn hoặc chấm dứt. Trang này lọc sẵn theo ngày hết hạn, không phải dò trong file *Personnel Data*.

## 2. Input

| Nguồn | Ý nghĩa |
|---|---|
| Bảng nhân viên | Người đang làm việc và có *Ending date of contract*. Dữ liệu vào app qua [*Employees*](employee_data.md) |

## 3. Output

Bảng chỉ đọc: thông tin nhân viên, loại hợp đồng, ngày bắt đầu, ngày hết hạn và *Days left* (số ngày còn lại; số âm = đã quá hạn).

## 4. Các bước

1. Mở *Contracts*: mặc định hiện hợp đồng hết hạn trong 30 ngày tới.
2. Đổi khoảng thời gian ở ô *Contract end*, hoặc gõ từ khóa rồi Enter.

## 5. Quy tắc nghiệp vụ

| Ô lọc | *Days left* |
|---|---|
| *Overdue* | Dưới 0 |
| *Next 15 / 30 / 60 days* | Từ 0 (hôm nay) đến hết 15 / 30 / 60 |
| *All* | Mọi hợp đồng có ngày hết hạn |

- Ngày hết hạn gần nhất lên đầu, nên ở *All* người quá hạn lâu nhất đứng trước.
- Người đã có *Termination date* không hiện, kể cả khi ngày đó còn ở tương lai.

## 6. Ngoại lệ

| Tình huống | Xử lý |
|---|---|
| Không có ngày hết hạn | Không hiện ở ô lọc nào |
| Ngày hết hạn không đọc được | Chỉ hiện ở *All*, *Days left* để trống, xếp cuối |

## 7. Liên quan

- Code: [employee_contracts.py](../../app_qt/tools/employee_contracts.py) (trang) · [employee_contracts.py](../../app/core/employee_contracts.py) (lọc, sắp xếp) · [employee_list.py](../../app_qt/components/employee_list.py) (khung trang)
- Bảng: [`employees`](../technical/db_design.md#employees--nhân-viên)
