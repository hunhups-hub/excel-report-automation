import pandas as pd

from sales_report.loader import find_files, load_all


def test_reads_csv_and_xlsx_with_thai_headers(sales_folder):
    result = load_all(sales_folder)
    assert result.files_read == 2
    assert len(result.data) == 5
    assert result.issues == []
    assert result.data["amount"].sum() == 360


def test_broken_file_is_skipped_not_crash(sales_folder):
    (sales_folder / "broken.xlsx").write_bytes(b"not an excel file")
    result = load_all(sales_folder)
    assert result.files_read == 2
    assert [i.file for i in result.issues] == ["broken.xlsx"]
    assert len(result.data) == 5


def test_missing_columns_file_is_skipped(sales_folder):
    (sales_folder / "missing.csv").write_text("date,product,quantity\n2026-01-01,a,1\n", encoding="utf-8")
    result = load_all(sales_folder)
    assert result.files_read == 2
    assert len(result.issues) == 1
    assert "unit_price" in result.issues[0].problem


def test_amount_column_used_without_unit_price(sales_folder):
    (sales_folder / "amt.csv").write_text(
        "วันที่ขาย,สินค้า,จำนวน,ยอดรวม\n2026-05-01,ปากกา,3,100\n", encoding="utf-8"
    )
    result = load_all(sales_folder)
    assert result.issues == []
    row = result.data[result.data["source_file"] == "amt.csv"].iloc[0]
    assert row["amount"] == 100 and row["quantity"] == 3


def test_amount_wins_over_quantity_times_price(sales_folder):
    (sales_folder / "both.csv").write_text(
        "date,product,quantity,unit_price,amount\n2026-05-01,a,2,10,15\n", encoding="utf-8"
    )
    result = load_all(sales_folder)
    assert result.data[result.data["source_file"] == "both.csv"]["amount"].iloc[0] == 15


def test_missing_quantity_defaults_to_one(sales_folder):
    (sales_folder / "noqty.csv").write_text(
        "date,product,unit_price\n2026-05-01,a,40\n", encoding="utf-8"
    )
    result = load_all(sales_folder)
    row = result.data[result.data["source_file"] == "noqty.csv"].iloc[0]
    assert row["quantity"] == 1 and row["amount"] == 40


def test_missing_amount_and_unit_price_is_skipped(sales_folder):
    (sales_folder / "noprice.csv").write_text(
        "date,product,quantity\n2026-05-01,a,1\n", encoding="utf-8"
    )
    result = load_all(sales_folder)
    assert result.files_read == 2
    assert "amount" in result.issues[0].problem


# ---- ข้อ 2: ชื่อคอลัมน์ที่รู้จัก ----


def test_new_thai_aliases_are_recognised(tmp_path):
    (tmp_path / "a.csv").write_text(
        "วันที่ขาย,ชื่อรายการ,ชิ้น,จำนวนเงิน\n2026-05-01,ยางลบ,3,90\n", encoding="utf-8"
    )
    (tmp_path / "b.csv").write_text(
        "วัน,รายการสินค้า,จำนวนชิ้น,รวมเงิน\n2026-05-02,กาว,2,50\n", encoding="utf-8"
    )
    (tmp_path / "c.csv").write_text(
        "วันที่สั่งซื้อ,รายการ,qty,sales\n2026-05-03,ไม้บรรทัด,1,20\n", encoding="utf-8"
    )
    result = load_all(tmp_path)
    assert result.issues == []
    assert result.files_read == 3
    assert result.data["amount"].sum() == 160
    assert result.data["quantity"].sum() == 6


def test_header_matching_ignores_spaces_dots_and_case(tmp_path):
    (tmp_path / "a.csv").write_text(
        "Order Date, Product Name ,Unit.Price,Q ty\n", encoding="utf-8"
    )  # หัวตารางอย่างเดียวไม่มีข้อมูล แค่ต้องไม่ขึ้นว่าขาดคอลัมน์
    (tmp_path / "b.csv").write_text(
        "ว ัน ที่,สินค้า,ราคา ต่อ หน่วย,จำนวน\n2026-05-01,ยางลบ,30,2\n", encoding="utf-8"
    )
    (tmp_path / "c.csv").write_text(
        "D.A.T.E,I tem,Unit Price,QTY\n2026-05-01,ยางลบ,30,2\n", encoding="utf-8"
    )
    result = load_all(tmp_path)
    assert result.files_read == 2
    assert result.data["amount"].sum() == 120
    assert [i.file for i in result.issues] == ["a.csv"]
    assert "ไม่มีแถวที่ใช้ได้เลย" in result.issues[0].problem  # เจอหัวตาราง แต่ไม่มีข้อมูล


# ---- ข้อ 3: ตัวเลขมีลูกน้ำ / บาท / ฿ ----


def test_numbers_with_commas_baht_and_symbol(tmp_path):
    (tmp_path / "n.csv").write_text(
        "date,product,amount\n"
        '2026-05-01,a,"1,200"\n'
        '2026-05-02,b,"1,200.50 บาท"\n'
        "2026-05-03,c,฿450\n"
        "2026-05-04,d,300 บาท\n",
        encoding="utf-8",
    )
    result = load_all(tmp_path)
    assert result.issues == []
    assert list(result.data["amount"]) == [1200, 1200.5, 450, 300]


def test_commas_in_quantity_and_unit_price(tmp_path):
    (tmp_path / "n.csv").write_text(
        'date,product,quantity,unit_price\n2026-05-01,a,"1,000","2,500 บาท"\n', encoding="utf-8"
    )
    result = load_all(tmp_path)
    assert result.data["amount"].iloc[0] == 2_500_000


def test_text_numbers_in_excel_cells(tmp_path):
    pd.DataFrame(
        {"date": ["2026-05-01"], "product": ["a"], "amount": ["฿1,500 บาท"]}
    ).to_excel(tmp_path / "x.xlsx", index=False)
    assert load_all(tmp_path).data["amount"].iloc[0] == 1500


# ---- ข้อ 4: ปี พ.ศ. และ วัน/เดือน/ปี ----


def test_buddhist_year_dayfirst_text(tmp_path):
    (tmp_path / "be.csv").write_text(
        "date,product,amount\n"
        "05/01/2569,a,10\n"  # 5 ม.ค. 2026 ไม่ใช่ 1 พ.ค.
        "31/12/2568,b,10\n"
        "2569-03-02,c,10\n",  # ปีขึ้นก่อน ต้องไม่สลับวัน/เดือน
        encoding="utf-8",
    )
    result = load_all(tmp_path)
    assert result.issues == []
    assert list(result.data["date"].dt.strftime("%Y-%m-%d")) == [
        "2026-01-05",
        "2025-12-31",
        "2026-03-02",
    ]


def test_ce_dates_keep_working_and_iso_is_not_swapped(tmp_path):
    (tmp_path / "ce.csv").write_text(
        "date,product,amount\n2026-03-02,a,10\n05/01/2026,b,10\n2026/03/02,c,10\n",
        encoding="utf-8",
    )
    result = load_all(tmp_path)
    assert list(result.data["date"].dt.strftime("%Y-%m-%d")) == [
        "2026-03-02",
        "2026-01-05",
        "2026-03-02",
    ]


def test_buddhist_year_real_excel_dates(tmp_path):
    from datetime import datetime

    pd.DataFrame(
        {"date": [datetime(2569, 1, 5), datetime(2026, 1, 6)], "product": ["a", "b"], "amount": [1, 2]}
    ).to_excel(tmp_path / "x.xlsx", index=False)
    result = load_all(tmp_path)
    assert list(result.data["date"].dt.strftime("%Y-%m-%d")) == ["2026-01-05", "2026-01-06"]


# ---- ข้อ 5: หัวตารางไม่อยู่แถวแรก ----


def test_header_row_below_report_title_csv(tmp_path):
    (tmp_path / "t.csv").write_text(
        "ร้านสมชาย\nรายงานยอดขาย\n\nวันที่,สินค้า,ยอดรวม\n2026-05-01,a,10\n2026-05-02,b,20\n",
        encoding="utf-8",
    )
    result = load_all(tmp_path)
    assert result.issues == []
    assert result.data["amount"].sum() == 30


def test_header_row_below_report_title_xlsx(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.append(["ร้านสมชาย"])
    ws.append([])
    ws.append(["วันที่ขาย", "ชื่อรายการ", "ยอดรวม"])
    ws.append(["2026-05-01", "a", 10])
    wb.save(tmp_path / "t.xlsx")
    result = load_all(tmp_path)
    assert result.issues == []
    assert result.data["amount"].sum() == 10


def test_header_row_after_search_limit_is_not_found(tmp_path):
    lines = ["title"] * 10 + ["date,product,amount", "2026-05-01,a,10"]  # หัวตารางอยู่แถวที่ 11
    (tmp_path / "t.csv").write_text("\n".join(lines) + "\n", encoding="utf-8")
    result = load_all(tmp_path)
    assert result.files_read == 0
    assert "ขาดคอลัมน์" in result.issues[0].problem


def test_header_row_at_tenth_row_is_found(tmp_path):
    lines = ["title"] * 9 + ["date,product,amount", "2026-05-01,a,10"]  # แถวที่ 10
    (tmp_path / "t.csv").write_text("\n".join(lines) + "\n", encoding="utf-8")
    assert load_all(tmp_path).files_read == 1


def test_first_row_header_wins_over_later_lookalike(tmp_path):
    (tmp_path / "t.csv").write_text(
        "date,product,amount\n2026-05-01,a,10\ndate,product,amount\n", encoding="utf-8"
    )
    result = load_all(tmp_path)
    assert result.files_read == 1
    assert len(result.data) == 1
    assert "1" in result.issues[0].problem  # แถวซ้ำหัวตารางถูกตัดทิ้ง 1 แถว


# ---- ไฟล์ตัวอย่างแบบร้านจริง (ครบทั้ง 5 แบบ) ----


def test_real_shop_sample_file(tmp_path):
    import importlib.util
    from pathlib import Path

    script = Path(__file__).resolve().parent.parent / "scripts" / "generate_sample_data.py"
    spec = importlib.util.spec_from_file_location("generate_sample_data", script)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    module.write_real_shop_sample(tmp_path)

    result = load_all(tmp_path)
    assert result.issues == []
    assert result.files_read == 1
    assert len(result.data) == 11
    assert result.data["amount"].sum() == 6106
    assert result.data["quantity"].sum() == 87
    assert result.data["date"].min().strftime("%Y-%m-%d") == "2026-07-03"
    assert result.data["date"].max().strftime("%Y-%m-%d") == "2026-07-30"


def test_bad_rows_are_dropped_and_reported(sales_folder):
    (sales_folder / "bad.csv").write_text(
        "date,product,quantity,unit_price\n"
        "2026-03-01,ปากกา,2,10\n"
        "not-a-date,ปากกา,2,10\n"
        "2026-03-02,ปากกา,abc,10\n",
        encoding="utf-8",
    )
    result = load_all(sales_folder)
    assert result.files_read == 3
    assert len(result.data) == 6  # 5 เดิม + 1 แถวที่ถูกต้อง
    assert "2" in result.issues[0].problem  # ตัดทิ้ง 2 แถว


def test_old_thai_encoding_csv_is_read(sales_folder):
    (sales_folder / "old.csv").write_bytes(
        "date,product,quantity,unit_price\n2026-04-01,ปากกา,1,10\n".encode("cp874")
    )
    result = load_all(sales_folder)
    assert result.files_read == 3
    assert "ปากกา" in set(result.data["product"])


def test_excel_lock_file_is_ignored(sales_folder):
    (sales_folder / "~$feb.xlsx").write_bytes(b"lock")
    assert "~$feb.xlsx" not in [p.name for p in find_files(sales_folder)]


def test_empty_folder_gives_empty_result(tmp_path):
    result = load_all(tmp_path)
    assert result.data.empty
    assert result.files_read == 0
