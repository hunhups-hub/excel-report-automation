"""อ่านไฟล์ยอดขายทั้งโฟลเดอร์ ตรวจคอลัมน์ ทำความสะอาดข้อมูล

หลักการ: ไฟล์ไหนมีปัญหา ให้จดไว้ใน issues แล้วข้ามไป ห้ามทำให้โปรแกรมล่ม
"""

import csv
import io
import re
from dataclasses import dataclass
from pathlib import Path
from typing import NamedTuple

import pandas as pd

# คอลัมน์ที่ต้องมีจริงๆ (นอกจากนี้ต้องมี amount หรือ unit_price อย่างใดอย่างหนึ่ง)
REQUIRED = ["date", "product"]
# คอลัมน์ผลลัพธ์หลังทำความสะอาด
OUTPUT_COLUMNS = ["date", "product", "quantity", "unit_price", "amount"]

# ชื่อคอลัมน์ที่ยอมรับ -> ชื่อมาตรฐาน (ตอนเทียบไม่สนตัวพิมพ์ ช่องว่าง จุด และ _)
_ALIASES = {
    "date": ["date", "order_date", "วันที่", "วันที่ขาย", "วันที่สั่งซื้อ", "วัน"],
    "product": [
        "product", "item", "product_name",
        "สินค้า", "ชื่อสินค้า", "ชื่อรายการ", "รายการ", "รายการสินค้า",
    ],
    "quantity": ["quantity", "qty", "จำนวน", "จำนวนชิ้น", "ชิ้น"],
    "unit_price": ["unit_price", "price", "ราคา", "ราคาต่อหน่วย"],
    "amount": [
        "amount", "total", "sales",
        "ยอดรวม", "ยอดขาย", "จำนวนเงิน", "รวม", "รวมเงิน",
    ],
}


def _key(name) -> str:
    """ทำชื่อคอลัมน์ให้เทียบกันได้: ตัวพิมพ์เล็ก และตัดช่องว่าง จุด _ ออก"""
    return re.sub(r"[\s._]", "", str(name)).lower()


ALIAS_TO_STANDARD = {
    _key(alias): standard for standard, aliases in _ALIASES.items() for alias in aliases
}

HEADER_SEARCH_ROWS = 10  # ไล่หาหัวตารางในกี่แถวแรก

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


def _read_csv_raw(path: Path) -> pd.DataFrame:
    """อ่าน CSV ทุกช่องเป็นข้อความ ไม่ถือว่าแถวใดเป็นหัวตาราง (แถวสั้นยาวไม่เท่ากันได้)"""
    # utf-8-sig = ไฟล์จาก Excel ที่บันทึกเป็น UTF-8, cp874 = ไฟล์ภาษาไทยแบบเก่า
    for encoding in ("utf-8-sig", "cp874"):
        try:
            text = path.read_bytes().decode(encoding)
        except UnicodeDecodeError:
            continue
        rows = list(csv.reader(io.StringIO(text, newline="")))
        width = max((len(r) for r in rows), default=0)
        return pd.DataFrame([r + [""] * (width - len(r)) for r in rows], dtype=object)
    raise ValueError("อ่านรหัสตัวอักษรของไฟล์ไม่ได้")


def find_header_row(raw: pd.DataFrame) -> int:
    """หาแถวหัวตารางใน HEADER_SEARCH_ROWS แถวแรก (แถวที่มี date, product และ amount/unit_price)

    ไม่เจอเลยให้ใช้แถวแรก เพื่อให้ขึ้นแจ้งว่าขาดคอลัมน์ตามปกติ
    """
    for i in range(min(HEADER_SEARCH_ROWS, len(raw))):
        found = {ALIAS_TO_STANDARD.get(_key(cell)) for cell in raw.iloc[i]}
        if set(REQUIRED) <= found and found & {"amount", "unit_price"}:
            return i
    return 0


def read_file(path: Path) -> pd.DataFrame:
    """อ่านไฟล์หนึ่งไฟล์ ถ้าอ่านไม่ได้จะโยน error ให้ผู้เรียกจัดการ"""
    if path.suffix.lower() == ".csv":
        raw = _read_csv_raw(path)
    else:
        raw = pd.read_excel(path, header=None)  # อ่าน sheet แรก

    # ช่องว่างล้วนถือว่าว่าง
    raw = raw.map(lambda v: v.strip() if isinstance(v, str) else v)
    raw = raw.replace("", float("nan"))

    if raw.empty:
        return raw
    header = find_header_row(raw)
    df = raw.iloc[header + 1 :].reset_index(drop=True)
    df.columns = list(raw.iloc[header])
    return df.dropna(how="all")  # แถวว่างทั้งแถวไม่นับเป็นข้อมูลผิด


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """เปลี่ยนชื่อคอลัมน์ให้เป็นชื่อมาตรฐาน (ไม่สนตัวพิมพ์/ช่องว่าง/จุด)"""
    mapping = {}
    for col in df.columns:
        key = _key(col)
        if key in ALIAS_TO_STANDARD:
            mapping[col] = ALIAS_TO_STANDARD[key]
    df = df.rename(columns=mapping)
    return df.loc[:, ~df.columns.duplicated()]  # กันคอลัมน์ชื่อซ้ำหลังเปลี่ยนชื่อ


_NUMBER_NOISE = re.compile(r"[,\s฿]|บาท")


def to_number(series: pd.Series) -> pd.Series:
    """แปลงเป็นตัวเลข ตัดลูกน้ำ ช่องว่าง "บาท" และ "฿" ออกก่อน (1,200 บาท -> 1200)"""
    cleaned = series.map(lambda v: _NUMBER_NOISE.sub("", v) if isinstance(v, str) else v)
    return pd.to_numeric(cleaned, errors="coerce")


_BE_YEAR = re.compile(r"(?<!\d)(24(?:0[1-9]|[1-9]\d)|2[5-9]\d\d)(?!\d)")  # 2401-2999
_YEAR_FIRST = re.compile(r"^\d{4}\D")  # 2026-01-05 (ปีขึ้นก่อน)


def _be_to_ce(text: str) -> str:
    """ปี พ.ศ. (มากกว่า 2400) ในข้อความ -> ค.ศ. โดยลบ 543"""
    return _BE_YEAR.sub(lambda m: str(int(m.group(1)) - 543), text)


def _fix_be_datetime(value):
    """วันที่ที่เป็นชนิดวันที่อยู่แล้วแต่ปีเป็น พ.ศ."""
    year = getattr(value, "year", None)
    if isinstance(year, int) and year > 2400:
        return value.replace(year=year - 543)
    return value


def parse_dates(series: pd.Series) -> pd.Series:
    """แปลงเป็นวันที่ อ่านไม่ได้ให้เป็นค่าว่าง

    - ปี พ.ศ. (มากกว่า 2400) ลบ 543
    - แบบ วัน/เดือน/ปี อ่านวันก่อนเดือน แต่แบบ ปี-เดือน-วัน (2026-03-02) อ่านตามปกติ
    """
    is_text = series.map(lambda v: isinstance(v, str))
    pieces = []

    text = series[is_text].map(_be_to_ce)
    year_first = text.str.match(_YEAR_FIRST)
    for part, dayfirst in ((text[year_first], False), (text[~year_first], True)):
        if len(part):
            pieces.append(pd.to_datetime(part, errors="coerce", format="mixed", dayfirst=dayfirst))

    other = series[~is_text]
    if len(other):
        pieces.append(pd.to_datetime(other.map(_fix_be_datetime), errors="coerce"))

    if not pieces:
        return pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    return pd.concat(pieces).reindex(series.index)


def clean_rows(df: pd.DataFrame):
    """แปลงชนิดข้อมูล ตัดแถวที่ใช้ไม่ได้ และคำนวณยอดขาย

    คืนค่า (ตารางที่สะอาด, จำนวนแถวที่ตัดทิ้ง)
    """
    has_quantity = "quantity" in df.columns
    has_amount = "amount" in df.columns

    df = df.reindex(columns=OUTPUT_COLUMNS).copy()  # คอลัมน์ที่ไม่มีจะเป็นว่าง
    df["date"] = parse_dates(df["date"])
    for col in ("quantity", "unit_price", "amount"):
        df[col] = to_number(df[col])

    if not has_quantity:
        df["quantity"] = 1  # ไม่มีจำนวน = ขายครั้งละ 1
    if not has_amount:
        df["amount"] = df["quantity"] * df["unit_price"]

    # แถวต้องมีครบ: วันที่ สินค้า ยอดรวม (และจำนวน ถ้าไฟล์มีคอลัมน์นี้)
    needed = ["date", "product", "amount"] + (["quantity"] if has_quantity else [])
    before = len(df)
    df = df.dropna(subset=needed)
    df["product"] = df["product"].astype(str).str.strip()
    df = df[df["product"] != ""]

    return df.reset_index(drop=True), before - len(df)


def load_all(folder) -> LoadResult:
    """อ่านทุกไฟล์ในโฟลเดอร์แล้วรวมเป็นตารางเดียว"""
    frames = []
    issues = []

    for path in find_files(folder):
        try:
            df = normalize_columns(read_file(path))

            missing = [c for c in REQUIRED if c not in df.columns]
            if "amount" not in df.columns and "unit_price" not in df.columns:
                missing.append("amount หรือ unit_price")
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
        data = pd.DataFrame(columns=OUTPUT_COLUMNS + ["source_file"])
    return LoadResult(data=data, issues=issues, files_read=len(frames))
