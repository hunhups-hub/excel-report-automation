"""เขียนรายงาน .xlsx พร้อมจัดรูปแบบและกราฟ"""

import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

SHEET_MONTHLY = "สรุปรายเดือน"
SHEET_TOP = "สินค้าขายดี"
SHEET_DATA = "ข้อมูลรวม"
SHEET_ISSUES = "ปัญหาที่พบ"

_MONTHLY_HEADERS = {"month": "เดือน", "quantity": "จำนวนชิ้น", "amount": "ยอดขาย"}
_TOP_HEADERS = {
    "rank": "อันดับ",
    "product": "สินค้า",
    "quantity": "จำนวนชิ้น",
    "amount": "ยอดขาย",
}
_DATA_HEADERS = {
    "date": "วันที่",
    "product": "สินค้า",
    "quantity": "จำนวน",
    "unit_price": "ราคาต่อหน่วย",
    "amount": "ยอดขาย",
    "source_file": "ไฟล์ต้นทาง",
}

_NUMBER_FORMATS = {
    "จำนวนชิ้น": "#,##0",
    "จำนวน": "#,##0",
    "ยอดขาย": "#,##0.00",
    "ราคาต่อหน่วย": "#,##0.00",
    "วันที่": "yyyy-mm-dd",
}


def _style_sheet(ws) -> None:
    """หัวตารางตัวหนา + สีพื้น, ตรึงแถวหัว, format ตัวเลข, ปรับความกว้างคอลัมน์"""
    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"

    for col in ws.iter_cols(min_row=1):
        header = col[0].value
        fmt = _NUMBER_FORMATS.get(header)
        if fmt:
            for cell in col[1:]:
                cell.number_format = fmt
        longest = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(longest + 4, 10), 50)


def _add_monthly_chart(ws, row_count: int) -> None:
    """กราฟแท่งยอดขายรายเดือน วางไว้ข้างตาราง"""
    chart = BarChart()
    chart.type = "col"
    chart.title = "ยอดขายรายเดือน"
    chart.x_axis.title = "เดือน"
    chart.y_axis.title = "ยอดขาย"
    chart.legend = None
    # Excel รุ่นใหม่จะซ่อนแกนถ้าไม่ตั้งค่านี้
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    # ถ้าไม่ตั้ง overlay=False ชื่อกราฟ/ชื่อแกนจะทับพื้นที่กราฟ
    chart.title.overlay = False
    chart.x_axis.title.overlay = False
    chart.y_axis.title.overlay = False

    values = Reference(ws, min_col=3, min_row=1, max_row=row_count + 1)  # คอลัมน์ ยอดขาย
    months = Reference(ws, min_col=1, min_row=2, max_row=row_count + 1)  # คอลัมน์ เดือน
    chart.add_data(values, titles_from_data=True)
    chart.set_categories(months)
    chart.width = 18
    chart.height = 9
    ws.add_chart(chart, "F2")


def write_report(path, monthly, top, combined, issues) -> None:
    """เขียนรายงานลงไฟล์ path (ถ้าไฟล์เปิดค้างอยู่ใน Excel จะโยน PermissionError)"""
    monthly_out = monthly.rename(columns=_MONTHLY_HEADERS)
    top_out = top.rename(columns=_TOP_HEADERS)
    data_out = (
        combined[list(_DATA_HEADERS)]
        .sort_values("date")
        .rename(columns=_DATA_HEADERS)
    )
    if issues:
        issues_out = pd.DataFrame(
            [{"ไฟล์": i.file, "ปัญหา": i.problem} for i in issues]
        )
    else:
        issues_out = pd.DataFrame({"ไฟล์": ["-"], "ปัญหา": ["ไม่พบปัญหา"]})

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        monthly_out.to_excel(writer, sheet_name=SHEET_MONTHLY, index=False)
        top_out.to_excel(writer, sheet_name=SHEET_TOP, index=False)
        data_out.to_excel(writer, sheet_name=SHEET_DATA, index=False)
        issues_out.to_excel(writer, sheet_name=SHEET_ISSUES, index=False)

        for ws in writer.book.worksheets:
            _style_sheet(ws)
        _add_monthly_chart(writer.sheets[SHEET_MONTHLY], len(monthly_out))
