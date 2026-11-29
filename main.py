"""จุดเริ่มต้นของโปรแกรม

ตัวอย่าง: python main.py --input data --output report.xlsx
"""

import argparse
import sys
from pathlib import Path

from sales_report.loader import load_all
from sales_report.summary import monthly_totals, top_products
from sales_report.writer import write_report


def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description="รวมไฟล์ยอดขาย (.csv/.xlsx) ในโฟลเดอร์ แล้วสร้างรายงานสรุป .xlsx"
    )
    parser.add_argument("--input", default="data", help="โฟลเดอร์ที่เก็บไฟล์ยอดขาย (ค่าเริ่มต้น: data)")
    parser.add_argument("--output", default="report.xlsx", help="ไฟล์รายงานที่จะสร้าง (ค่าเริ่มต้น: report.xlsx)")
    return parser.parse_args(argv)


def main(argv=None) -> int:
    """คืนค่า 0 = สำเร็จ, 1 = มีปัญหา"""
    # กันข้อความภาษาไทยพังเมื่อ console ไม่ใช่ UTF-8
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    args = parse_args(argv)
    input_dir = Path(args.input)
    output = Path(args.output)

    if not input_dir.is_dir():
        print(f"ไม่พบโฟลเดอร์ '{input_dir}' (สร้างข้อมูลตัวอย่างด้วย: python scripts/generate_sample_data.py)")
        return 1

    result = load_all(input_dir)

    print(f"อ่านไฟล์สำเร็จ {result.files_read} ไฟล์, รวม {len(result.data):,} แถว")
    for issue in result.issues:
        print(f"  ! {issue.file}: {issue.problem}")

    if result.data.empty:
        print("ไม่มีข้อมูลที่ใช้ได้เลย จึงไม่สร้างรายงาน")
        return 1

    monthly = monthly_totals(result.data)
    top = top_products(result.data, n=10)

    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        write_report(output, monthly, top, result.data, result.issues)
    except PermissionError:
        print(f"เขียนไฟล์ '{output}' ไม่ได้ ถ้าเปิดอยู่ใน Excel ให้ปิดก่อนแล้วรันใหม่")
        return 1

    print(f"สร้างรายงานแล้ว: {output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
