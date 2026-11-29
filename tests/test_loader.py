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
