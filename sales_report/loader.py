"""อ่านไฟล์ยอดขายทั้งโฟลเดอร์ ตรวจคอลัมน์ ทำความสะอาดข้อมูล

หลักการ: ไฟล์ไหนมีปัญหา ให้จดไว้ใน issues แล้วข้ามไป ห้ามทำให้โปรแกรมล่ม
"""

from dataclasses import dataclass
from pathlib import Path
from typing import NamedTuple

import pandas as pd

# คอลัมน์มาตรฐานที่ต้องมีครบ
REQUIRED = ["date", "product", "quantity", "unit_price"]

# ชื่อคอลัมน์ที่ยอมรับ (พิมพ์เล็ก ใช้ _ แทนช่องว่าง) -> ชื่อมาตรฐาน
_ALIASES = {
    "date": ["date", "order_date", "วันที่"],
    "product": ["product", "item", "product_name", "สินค้า", "ชื่อสินค้า"],
    "quantity": ["quantity", "qty", "จำนวน"],
    "unit_price": ["unit_price", "price", "ราคา", "ราคาต่อหน่วย"],
}
ALIAS_TO_STANDARD = {
    alias: standard for standard, aliases in _ALIASES.items() for alias in aliases
}

SUPPORTED_SUFFIXES = {".csv", ".xlsx"}


class Issue(NamedTuple):
    """ปัญหาที่พบในไฟล์หนึ่งไฟล์"""

    file: str
    problem: str


@dataclass
class LoadResult:
    data: pd.DataFrame  # ข้อมูลที่รวมแล้ว
    issues: list  # รายการ Issue
    files_read: int  # จำนวนไฟล์ที่อ่านได้


def find_files(folder) -> list:
    """หาไฟล์ .csv/.xlsx ในโฟลเดอร์ (ไม่รวมไฟล์ชั่วคราว ~$ ของ Excel)"""
    return sorted(
        p
        for p in Path(folder).iterdir()
        if p.is_file()
        and p.suffix.lower() in SUPPORTED_SUFFIXES
        and not p.name.startswith("~$")
    )


def read_file(path: Path) -> pd.DataFrame:
    """อ่านไฟล์หนึ่งไฟล์ ถ้าอ่านไม่ได้จะโยน error ให้ผู้เรียกจัดการ"""
    if path.suffix.lower() == ".csv":
        # utf-8-sig = ไฟล์จาก Excel ที่บันทึกเป็น UTF-8, cp874 = ไฟล์ภาษาไทยแบบเก่า
        for encoding in ("utf-8-sig", "cp874"):
            try:
                return pd.read_csv(path, encoding=encoding)
            except UnicodeDecodeError:
                continue
        raise ValueError("อ่านรหัสตัวอักษรของไฟล์ไม่ได้")
    return pd.read_excel(path)  # อ่าน sheet แรก


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """เปลี่ยนชื่อคอลัมน์ให้เป็นชื่อมาตรฐาน (ไม่สนตัวพิมพ์/ช่องว่าง)"""
    mapping = {}
    for col in df.columns:
        key = str(col).strip().lower().replace(" ", "_")
        if key in ALIAS_TO_STANDARD:
            mapping[col] = ALIAS_TO_STANDARD[key]
    df = df.rename(columns=mapping)
    return df.loc[:, ~df.columns.duplicated()]  # กันคอลัมน์ชื่อซ้ำหลังเปลี่ยนชื่อ


def clean_rows(df: pd.DataFrame):
    """แปลงชนิดข้อมูล ตัดแถวที่ใช้ไม่ได้ และคำนวณยอดขาย

    คืนค่า (ตารางที่สะอาด, จำนวนแถวที่ตัดทิ้ง)
    """
    df = df[REQUIRED].copy()
    df["date"] = pd.to_datetime(df["date"], errors="coerce", format="mixed")
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df["unit_price"] = pd.to_numeric(df["unit_price"], errors="coerce")

    before = len(df)
    df = df.dropna(subset=REQUIRED)
    df["product"] = df["product"].astype(str).str.strip()
    df = df[df["product"] != ""]

    df["amount"] = df["quantity"] * df["unit_price"]
    return df.reset_index(drop=True), before - len(df)


def load_all(folder) -> LoadResult:
    """อ่านทุกไฟล์ในโฟลเดอร์แล้วรวมเป็นตารางเดียว"""
    frames = []
    issues = []

    for path in find_files(folder):
        try:
            df = normalize_columns(read_file(path))

            missing = [c for c in REQUIRED if c not in df.columns]
            if missing:
                issues.append(Issue(path.name, "ขาดคอลัมน์: " + ", ".join(missing)))
                continue

            clean, dropped = clean_rows(df)
            if clean.empty:
                issues.append(Issue(path.name, f"ไม่มีแถวที่ใช้ได้เลย (ตัดทิ้ง {dropped} แถว)"))
                continue
            if dropped:
                issues.append(Issue(path.name, f"ตัดทิ้ง {dropped} แถวที่ข้อมูลผิดหรือไม่ครบ"))

            clean["source_file"] = path.name
            frames.append(clean)
        except Exception as exc:  # ไฟล์เสียแบบไหนก็ตาม ต้องไม่ทำให้ทั้งโปรแกรมล่ม
            issues.append(Issue(path.name, f"อ่านไฟล์ไม่ได้ ({type(exc).__name__}: {str(exc)[:100]})"))

    if frames:
        data = pd.concat(frames, ignore_index=True)
    else:
        data = pd.DataFrame(columns=REQUIRED + ["amount", "source_file"])
    return LoadResult(data=data, issues=issues, files_read=len(frames))
