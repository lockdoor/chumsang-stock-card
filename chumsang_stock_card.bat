@echo off
:: 1. ย้ายไปยังโฟลเดอร์ที่เก็บไฟล์ Python ไว้
cd /d "C:\Path\To\Your\Project\stock_card"

:: 2. เรียกใช้งาน Virtual Environment (สมมติว่าชื่อโฟลเดอร์ venv)
call .venv\Scripts\activate.bat

:: 3. สั่งรันโค้ด Python (ตัวโค้ดจะดึงวันที่ปัจจุบันมาใช้เองโดยอัตโนมัติ)
python chumsang_stock_card.py
python chumsang_stock_card_v2.py --current-date

:: 4. (ทางเลือก) ปิดการใช้งาน Virtual Environment และปิดหน้าต่าง
deactivate
exit
