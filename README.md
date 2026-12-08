# Stock Card

โปรเจกต์นี้ใช้ [uv](https://docs.astral.sh/uv/) จัดการ Python environment และ dependencies โดยกำหนดให้ใช้ Python 3.12

## ข้อกำหนด

- ติดตั้ง `uv` ตาม [คู่มือการติดตั้ง](https://docs.astral.sh/uv/getting-started/installation/)
- Python 3.12 จะติดตั้งผ่าน `uv` ได้ในขั้นตอนด้านล่าง

## สร้าง virtual environment

เปิด terminal ในโฟลเดอร์โปรเจกต์ แล้วรัน:

```bash
uv python install 3.12
uv sync
```

`uv sync` จะสร้าง `.venv` หากยังไม่มี และติดตั้ง dependencies รวมถึงกลุ่ม `dev` สำหรับใช้งาน Jupyter notebooks

หากต้องการสร้าง environment แยกก่อน ให้ใช้:

```bash
uv venv --python 3.12
uv sync
```

เปิดใช้งาน environment ด้วยคำสั่งตามระบบปฏิบัติการ:

```powershell
# Windows PowerShell
.venv\Scripts\Activate.ps1
```

```bat
:: Windows Command Prompt
.venv\Scripts\activate.bat
```

```bash
# macOS / Linux
source .venv/bin/activate
```

หรือไม่ต้อง activate ก็รันคำสั่งผ่าน `uv` ได้โดยตรง:

```bash
uv run python chumsang_stock_card.py
uv run python chumsang_stock_card.py 2026-03-19
```

สคริปต์เดิมโหลดค่าการเชื่อมต่อจาก `.env` เช่นเดียวกัน โดยใช้ `CHUMSANG_DB_SERVER`, `CHUMSANG_DB_NAME`, `CHUMSANG_DB_USER`, `CHUMSANG_DB_PASSWORD` และ `CHUMSANG_DB_PORT` (ค่าเริ่มต้น `1433`) และเชื่อมต่อแบบ read-only

สร้าง stock-card report ด้วยเวอร์ชันใหม่:

```bash
uv run python chumsang_stock_card_v2.py --from-date 2026-03-19 --to-date 2026-03-20
uv run python chumsang_stock_card_v2.py --from-date 2026-03-19
uv run python chumsang_stock_card_v2.py --current-date
uv run python chumsang_stock_card_v2.py
```

กำหนดโฟลเดอร์สำหรับรายงานที่สร้างอัตโนมัติของทั้ง v2 และสคริปต์เดิมด้วย `OUTPUT_DIR` ใน `.env` ได้ เช่น `OUTPUT_DIR=..` จะบันทึกไว้ในโฟลเดอร์แม่ของโปรเจกต์ เพราะ path สัมพัทธ์อ้างอิงจากโฟลเดอร์โปรเจกต์ ไม่ใช่ตำแหน่งที่เปิด terminal หากไม่กำหนดหรือเว้นว่าง จะสร้างโฟลเดอร์ `output` ในโปรเจกต์ให้อัตโนมัติ บน Windows ใช้ได้ทั้ง path สัมพัทธ์ เช่น `OUTPUT_DIR=..\reports` หรือ path แบบ absolute เช่น `OUTPUT_DIR=C:/StockCard/reports`; relative path ย้ายโปรเจกต์ไปเครื่องอื่นได้สะดวกกว่า ส่วน absolute path เหมาะเมื่อกำหนดตำแหน่งจัดเก็บตายตัว `--output` ยังคงระบุไฟล์ปลายทางโดยตรงสำหรับ v2 และมีลำดับความสำคัญเหนือ `OUTPUT_DIR`

วันที่รับเป็น ISO 8601 (`YYYY-MM-DD` หรือ `YYYY-MM-DDTHH:MM:SS`) วันสิ้นสุดเป็น inclusive; ค่า `YYYY-MM-DD` หรือ datetime ที่เวลาเที่ยงคืนจะครอบคลุมทั้งวัน ส่วน datetime ที่มีเวลาอื่นใช้เวลานั้นเป็นขอบเขตสิ้นสุด `--current-date` จะ query ตั้งแต่เที่ยงคืนตามเวลาท้องถิ่นของเครื่องจนถึงเวลาปัจจุบันที่เริ่มสร้างรายงาน และใช้ร่วมกับ `--from-date` หรือ `--to-date` ไม่ได้ ถ้ามีเฉพาะ `--from-date` จะ query ถึงเวลาปัจจุบัน ถ้ามีเฉพาะ `--to-date` จะ query ตั้งแต่ต้นข้อมูลถึงวันนั้น และถ้าไม่ระบุทั้งคู่จะ query ทุกข้อมูลของ SKU ใน template

ระหว่าง query จะแสดงสถานะเป็น batch และจำกัด timeout ต่อ query 60 วินาที ปรับได้ด้วย `CHUMSANG_DB_QUERY_TIMEOUT` ใน `.env` การค้นหา SKU ใช้ parameterized `IN` กับ index ของ `ProductCode` ในฐานข้อมูลเดิม

หาก SKU ใน template ไม่มีอยู่ใน `tmProduct` รายงานจะคงรหัส SKU ไว้ แต่เว้นช่องยอดว่างและใส่ `missing` ในคอลัมน์หมายเหตุ สินค้าที่มีอยู่แต่ไม่มีรายการเคลื่อนไหวจะแสดงยอดเป็นศูนย์

สามารถเรียกจาก Python caller เช่น FastAPI ได้ด้วย `generate_report(from_date, to_date, database_config)` ใน `chumsang_stock_card_v2.py`; ส่ง `datetime` หรือ `None` สำหรับวันแต่ละตัว และจัดการ output path ที่ฟังก์ชันคืนค่า

## Workshop: ตรวจสอบ SKU

เปิด `workshop_sku_validation.ipynb` หลังรัน `uv sync` โดย notebook จะโหลดการตั้งค่าจาก `.env` อัตโนมัติ ใช้ key `CHUMSANG_DB_SERVER`, `CHUMSANG_DB_NAME`, `CHUMSANG_DB_USER`, `CHUMSANG_DB_PASSWORD` และตั้ง `CHUMSANG_DB_PORT` ได้ (ค่าเริ่มต้น `1433`)

เก็บ credentials ไว้ใน `.env` เฉพาะเครื่อง ห้าม commit ไฟล์นี้

## จัดการ dependencies

เพิ่ม dependency ที่ใช้ตอนรันโปรแกรม:

```bash
uv add ชื่อแพ็กเกจ
```

เพิ่ม dependency สำหรับพัฒนา:

```bash
uv add --dev ชื่อแพ็กเกจ
```

`pyproject.toml` ใช้ประกาศ dependencies โดยตรง ส่วน `uv.lock` เก็บเวอร์ชันที่ resolve แล้วและควร commit เข้าระบบ version control เพื่อให้ติดตั้งซ้ำได้ตรงกัน

`requirements.txt` คงไว้สำหรับเครื่องมือหรือ workflow เดิมที่ยังใช้ pip เท่านั้น หากต้องการอัปเดตไฟล์นี้จาก lockfile ให้รัน:

```bash
uv export --no-dev --format requirements.txt -o requirements.txt
```
