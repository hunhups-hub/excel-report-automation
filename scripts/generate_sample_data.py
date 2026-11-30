"""สร้างข้อมูลยอดขายปลอมไว้ลองรัน

ตัวอย่าง: python scripts/generate_sample_data.py --out data
สร้างไฟล์ .csv และ .xlsx สลับกัน ไฟล์แบบร้านจริง 1 ไฟล์ และไฟล์ที่มีปัญหา 2 ไฟล์ไว้ทดสอบระบบกันล่ม
"""

import argparse
import calendar
import random
from datetime import date
from pathlib import Path

import pandas as pd

PRODUCTS = {
    "ปากกาลูกลื่น": 15,
    "สมุดโน้ต A5": 45,
    "แฟ้มเอกสาร": 30,
    "กระดาษ A4 (รีม)": 120,
    "แฟลชไดรฟ์ 32GB": 180,
    "เมาส์ไร้สาย": 250,
    "คีย์บอร์ด": 590,
    "หูฟัง": 390,
    "สายชาร์จ USB-C": 99,
    "แบตสำรอง": 450,
    "โคมไฟตั้งโต๊ะ": 320,
    "ที่เย็บกระดาษ": 85,
    "เทปกาว": 25,
    "กระเป๋าเอกสาร": 690,
    "ปฏิทินตั้งโต๊ะ": 60,
}


def make_month(year: int, month: int, rng: random.Random, rows: int = 120) -> pd.DataFrame:
    """สร้างรายการขายปลอมของหนึ่งเดือน"""
    last_day = calendar.monthrange(year, month)[1]
    names = list(PRODUCTS)
    weights = list(range(len(names), 0, -1))  # สินค้าต้นลิสต์ขายดีกว่า
    records = []
    for _ in range(rows):
        product = rng.choices(names, weights=weights)[0]
        records.append(
            {
                "date": date(year, month, rng.randint(1, last_day)),
                "product": product,
                "quantity": rng.randint(1, 10),
                "unit_price": PRODUCTS[product],
            }
        )
    return pd.DataFrame(records)


def write_real_shop_sample(out: Path) -> None:
    """ไฟล์ยอดขายหน้าตาแบบร้านจริง ใช้ลองฟีเจอร์ที่ loader รองรับทั้งหมด

    - มีหัวรายงานอยู่ข้างบน หัวตารางไม่ได้อยู่แถวแรก
    - วันที่เป็น พ.ศ. แบบ วัน/เดือน/ปี
    - ยอดมีลูกน้ำ "บาท" และ "฿"
    - ไม่มีจำนวนต่อหน่วยและราคาต่อหน่วย มีแค่ยอดรวม
    """
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.append(["ร้านสมชายเครื่องเขียน"])
    ws.append(["รายงานยอดขายประจำเดือนกรกฎาคม 2569"])
    ws.append([])
    ws.append(["วันที่ขาย", "ชื่อรายการ", "ชิ้น", "ยอดรวม"])
    rows = [
        ("03/07/2569", "ยางลบ", 10, "150 บาท"),
        ("05/07/2569", "กรรไกร", 2, "฿240"),
        ("08/07/2569", "กาวแท่ง", 6, "180"),
        ("10/07/2569", "ไส้ดินสอ", 12, "96 บาท"),
        ("11/07/2569", "ลวดเย็บกระดาษ", 5, "1,200 บาท"),
        ("12/07/2569", "ยางลบ", 4, "฿60"),
        ("15/07/2569", "กรรไกร", 3, "1,050"),
        ("18/07/2569", "กาวแท่ง", 8, 240),
        ("22/07/2569", "ไส้ดินสอ", 20, "160 บาท"),
        ("25/07/2569", "ลวดเย็บกระดาษ", 2, "฿480"),
        ("30/07/2569", "ยางลบ", 15, "2,250 บาท"),
    ]
    for row in rows:
        ws.append(list(row))
    wb.save(out / "sales_2569_07_real_shop.xlsx")


def main() -> None:
    parser = argparse.ArgumentParser(description="สร้างข้อมูลยอดขายตัวอย่าง")
    parser.add_argument("--out", default="data", help="โฟลเดอร์ปลายทาง (ค่าเริ่มต้น: data)")
    args = parser.parse_args()

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    rng = random.Random(42)  # seed คงที่ ให้ได้ข้อมูลเดิมทุกครั้ง

    for month in range(1, 7):
        df = make_month(2026, month, rng)
        name = f"sales_2026_{month:02d}"

        if month == 3:
            # แทรกแถวผิดไว้ 2 แถว (ระบบต้องตัดทิ้งแล้วไปต่อ)
            df["date"] = df["date"].astype(object)
            df["quantity"] = df["quantity"].astype(object)
            df.loc[0, "date"] = "ไม่ใช่วันที่"
            df.loc[1, "quantity"] = "abc"
        if month == 5:
            # ใช้หัวคอลัมน์ภาษาไทย (ระบบรองรับ)
            df = df.rename(
                columns={
                    "date": "วันที่",
                    "product": "สินค้า",
                    "quantity": "จำนวน",
                    "unit_price": "ราคาต่อหน่วย",
                }
            )

        if month % 2 == 1:
            df.to_csv(out / f"{name}.csv", index=False, encoding="utf-8-sig")
        else:
            df.to_excel(out / f"{name}.xlsx", index=False)

    write_real_shop_sample(out)

    # ไฟล์ที่มีปัญหา
    (out / "broken.xlsx").write_bytes(b"this is not a real excel file")
    make_month(2026, 6, rng, rows=5).drop(columns=["unit_price"]).to_csv(
        out / "missing_columns.csv", index=False, encoding="utf-8-sig"
    )

    print(f"สร้างข้อมูลตัวอย่างในโฟลเดอร์ '{out}' แล้ว")


if __name__ == "__main__":
    main()
