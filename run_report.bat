@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"

if not exist data mkdir data

echo ติดตั้งส่วนที่ต้องใช้ (ครั้งแรกอาจใช้เวลาสักครู่)...
py -m pip install -r requirements.txt -q
if errorlevel 1 goto :fail

echo.
echo กำลังสร้างรายงานจากไฟล์ในโฟลเดอร์ data ...
py main.py --input data --output report.xlsx
if errorlevel 1 goto :fail

echo.
echo เสร็จแล้ว กำลังเปิดรายงาน
start "" report.xlsx
goto :end

:fail
echo.
echo เกิดปัญหา อ่านข้อความด้านบน หรือดูหัวข้อ "แก้ปัญหาที่เจอบ่อย" ในคู่มือ

:end
echo.
pause
