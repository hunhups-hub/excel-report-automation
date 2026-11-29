import pandas as pd
import pytest


@pytest.fixture
def sales_folder(tmp_path):
    """โฟลเดอร์ทดสอบที่ข้อมูลถูกต้อง รู้ยอดที่คาดหวังล่วงหน้า

    ม.ค.: ปากกา 2x10 + สมุด 1x100           = 120 (3 ชิ้น)
    ก.พ.: ปากกา 3x10 + สมุด 2x100 + ปากกา 1x10 = 240 (6 ชิ้น)
    """
    folder = tmp_path / "data"
    folder.mkdir()

    pd.DataFrame(
        {
            "date": ["2026-01-05", "2026-01-20", "2026-02-03"],
            "product": ["ปากกา", "สมุด", "ปากกา"],
            "quantity": [2, 1, 3],
            "unit_price": [10, 100, 10],
        }
    ).to_csv(folder / "jan.csv", index=False, encoding="utf-8-sig")

    # ไฟล์ Excel หัวคอลัมน์ภาษาไทย
    pd.DataFrame(
        {
            "วันที่": ["2026-02-10", "2026-02-11"],
            "สินค้า": ["สมุด", "ปากกา"],
            "จำนวน": [2, 1],
            "ราคาต่อหน่วย": [100, 10],
        }
    ).to_excel(folder / "feb.xlsx", index=False)

    return folder
