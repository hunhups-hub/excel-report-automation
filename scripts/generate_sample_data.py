"""สร้างข้อมูลยอดขายปลอมไว้ลองรัน

ตัวอย่าง: python scripts/generate_sample_data.py --out data
สร้างไฟล์ .csv และ .xlsx สลับกัน พร้อมไฟล์ที่มีปัญหา 2 ไฟล์ไว้ทดสอบระบบกันล่ม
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

    # ไฟล์ที่มีปัญหา
    (out / "broken.xlsx").write_bytes(b"this is not a real excel file")
    make_month(2026, 6, rng, rows=5).drop(columns=["unit_price"]).to_csv(
        out / "missing_columns.csv", index=False, encoding="utf-8-sig"
    )

    print(f"สร้างข้อมูลตัวอย่างในโฟลเดอร์ '{out}' แล้ว")


if __name__ == "__main__":
    main()
