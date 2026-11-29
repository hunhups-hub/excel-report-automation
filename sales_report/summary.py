"""คำนวณตารางสรุปจากข้อมูลที่รวมแล้ว"""

import pandas as pd


def monthly_totals(df: pd.DataFrame) -> pd.DataFrame:
    """ยอดรวมรายเดือน: คอลัมน์ month (YYYY-MM), quantity, amount เรียงตามเดือน"""
    month = df["date"].dt.strftime("%Y-%m").rename("month")
    return (
        df.groupby(month)[["quantity", "amount"]]
        .sum()
        .sort_index()
        .reset_index()
    )


def top_products(df: pd.DataFrame, n: int = 10) -> pd.DataFrame:
    """สินค้าขายดี n อันดับแรก เรียงตามยอดขายมากไปน้อย"""
    top = (
        df.groupby("product")[["quantity", "amount"]]
        .sum()
        .sort_values("amount", ascending=False)
        .head(n)
        .reset_index()
    )
    top.insert(0, "rank", range(1, len(top) + 1))
    return top
