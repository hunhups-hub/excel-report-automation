from openpyxl import load_workbook

from main import main


def test_end_to_end_creates_report(sales_folder, tmp_path):
    out = tmp_path / "report.xlsx"
    assert main(["--input", str(sales_folder), "--output", str(out)]) == 0

    wb = load_workbook(out)
    assert wb.sheetnames == ["สรุปรายเดือน", "สินค้าขายดี", "ข้อมูลรวม", "ปัญหาที่พบ"]
    assert len(wb["สรุปรายเดือน"]._charts) == 1
    assert wb["สรุปรายเดือน"]["A2"].value == "2026-01"
    assert wb["สรุปรายเดือน"]["C2"].value == 120


def test_report_still_made_when_some_files_broken(sales_folder, tmp_path):
    (sales_folder / "broken.xlsx").write_bytes(b"garbage")
    out = tmp_path / "report.xlsx"
    assert main(["--input", str(sales_folder), "--output", str(out)]) == 0

    issues_sheet = load_workbook(out)["ปัญหาที่พบ"]
    assert issues_sheet["A2"].value == "broken.xlsx"


def test_no_usable_data_returns_1(tmp_path):
    empty = tmp_path / "empty"
    empty.mkdir()
    out = tmp_path / "report.xlsx"
    assert main(["--input", str(empty), "--output", str(out)]) == 1
    assert not out.exists()


def test_missing_input_folder_returns_1(tmp_path):
    assert main(["--input", str(tmp_path / "nope"), "--output", str(tmp_path / "r.xlsx")]) == 1
