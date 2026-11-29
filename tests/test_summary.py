import pandas as pd

from sales_report.loader import load_all
from sales_report.summary import monthly_totals, top_products


def test_monthly_totals(sales_folder):
    monthly = monthly_totals(load_all(sales_folder).data)
    assert list(monthly["month"]) == ["2026-01", "2026-02"]
    assert list(monthly["quantity"]) == [3, 6]
    assert list(monthly["amount"]) == [120, 240]


def test_top_products_sorted_by_amount(sales_folder):
    top = top_products(load_all(sales_folder).data)
    assert list(top["product"]) == ["สมุด", "ปากกา"]  # สมุด 300 > ปากกา 60
    assert list(top["amount"]) == [300, 60]
    assert list(top["rank"]) == [1, 2]


def test_top_products_limited_to_n():
    df = pd.DataFrame(
        {
            "date": pd.to_datetime(["2026-01-01"] * 15),
            "product": [f"p{i}" for i in range(15)],
            "quantity": [1] * 15,
            "unit_price": range(1, 16),
            "amount": range(1, 16),
        }
    )
    top = top_products(df, n=10)
    assert len(top) == 10
    assert top.iloc[0]["product"] == "p14"  # ยอดสูงสุดต้องอยู่อันดับ 1
