import pytds
import pandas as pd
import os
from pathlib import Path
from dotenv import load_dotenv
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import Font, PatternFill, Alignment

import sys
from datetime import date, datetime

load_dotenv(Path(__file__).with_name(".env"), override=False)

required_database_settings = (
    "CHUMSANG_DB_SERVER",
    "CHUMSANG_DB_NAME",
    "CHUMSANG_DB_USER",
    "CHUMSANG_DB_PASSWORD",
)
missing_database_settings = [
    setting for setting in required_database_settings if not os.getenv(setting)
]
if missing_database_settings:
    sys.exit(
        "Error: Missing database settings in .env: "
        + ", ".join(missing_database_settings)
    )

try:
    DB_PORT = int(os.getenv("CHUMSANG_DB_PORT", "1433"))
except ValueError:
    sys.exit("Error: CHUMSANG_DB_PORT must be an integer.")

if len(sys.argv) > 1:
    try:
        # Validate date format to prevent invalid input and add a layer of security
        SELECT_DATE = datetime.combine(date.fromisoformat(sys.argv[1]), datetime.min.time())
    except ValueError:
        sys.exit("Error: Invalid date format. Please use YYYY-MM-DD (e.g., 2026-03-10).")
else:
    SELECT_DATE = datetime.combine(date.today(), datetime.min.time())

# String version for the output filename
SELECT_DATE_STR = SELECT_DATE.strftime('%Y-%m-%d')

# IMPORTANT: You MUST specify tds_version=pytds.tds_base.TDS71 for SQL Server 2000
with pytds.connect(
    server=os.environ["CHUMSANG_DB_SERVER"],
    database=os.environ["CHUMSANG_DB_NAME"],
    user=os.environ["CHUMSANG_DB_USER"],
    password=os.environ["CHUMSANG_DB_PASSWORD"],
    port=DB_PORT,
    readonly=True,
    tds_version=pytds.tds_base.TDS71  # <--- Critical for SQL Server 2000 (v8.00)
) as conn:
    with conn.cursor() as cursor:
        sql_query = """
            SELECT 
                s.ProductCode, 
                MAX(p.ProductNameT) as ProductNameT, 
                MAX(p.QtyStock) as QtyStock, 
                SUM(s.QtyIn) as QtyIn, 
                SUM(s.QtyOut) as QtyOut
            FROM ttStockCard as s
            LEFT JOIN tmProduct as p
            ON s.ProductCode = p.ProductCode
            WHERE s.DocDate = %s
            GROUP BY s.ProductCode
            ORDER BY s.ProductCode"""
        # Execute query using parameterized inputs to prevent SQL Injection
        cursor.execute(sql_query, (SELECT_DATE,))
        columns = [desc[0] for desc in cursor.description]
        df = pd.DataFrame.from_records(cursor.fetchall(), columns=columns)

        # requirement 2026-03-17 user want to watch all product balance
        sql_query_all_products = """
            SELECT
                ProductCode,
                ProductNameT,
                QtyStock
            FROM tmProduct
            ORDER BY QtyStock DESC"""
        cursor.execute(sql_query_all_products)
        columns_all_products = [desc[0] for desc in cursor.description]
        df_all_products = pd.DataFrame.from_records(cursor.fetchall(), columns=columns_all_products)


df['DateBal'] = df['QtyIn'] - df['QtyOut']
df['BeforeDeduct'] = df['QtyStock'] - df['DateBal']

output_dir_value = os.getenv("OUTPUT_DIR")
if output_dir_value and output_dir_value.strip():
    output_dir = Path(output_dir_value).expanduser()
    if not output_dir.is_absolute():
        output_dir = Path(__file__).parent / output_dir
    output_dir = output_dir.resolve()
else:
    output_dir = Path(__file__).with_name("output")
output_dir.mkdir(parents=True, exist_ok=True)

output_file = output_dir / f'stock_card_{SELECT_DATE_STR}.xlsx'

# requirement 2026-03-18 user want to watch specific 20 products
WEG = ['5001', '5002', '15929', '15829', '6801', '6802', '6803', '6804', '6806', '68029',
       '2164', '2501', '2488', '24886', '1191', '1181', '8981', '6891']
WEG_product_code = [f'WEG{code}' for code in WEG]

HB = ['10', '15', '20', '30', '40']
HB_product_code = [f'HB{code}A' for code in HB]

WNG = ['5001', '5002', '15923', '6801', '6802', '6803', '6804', '6806']
WNG_product_code = [f'WNG{code}' for code in WNG]

WEG_H = ['15929', '1191', '2164']
WEG_H_product_code = [f'WEG{code}H' for code in WEG_H]

WEG_ORTHER = [
    'WEG5531MB', 'WEG5531MH', 
    'WEG6801MB', 'WEG6801MH',
    'WEG6802MB', 'WEG6802MH',
    'WEG6803MB', 'WEG6803MH',]

select_products = []
select_products += WEG_product_code
select_products += HB_product_code
select_products += WNG_product_code
select_products += WEG_H_product_code
select_products += WEG_ORTHER
specific_product_df = df_all_products[df_all_products['ProductCode'].isin(select_products)]
specific_product_df.sort_values(by='ProductCode', inplace=True)

# Save to Excel with formatting
with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
    df.to_excel(writer, sheet_name='Stock Card', index=None)
    stock_card_sheet: Worksheet = writer.sheets['Stock Card']
    stock_card_sheet.column_dimensions['A'].width = 15  # ProductCode
    stock_card_sheet.column_dimensions['B'].width = 30  # ProductNameT
    stock_card_sheet.column_dimensions['C'].width = 12  # QtyStock
    stock_card_sheet.column_dimensions['D'].width = 12  # QtyIn
    stock_card_sheet.column_dimensions['E'].width = 12  # QtyOut
    stock_card_sheet.column_dimensions['F'].width = 12  # DateBal
    stock_card_sheet.column_dimensions['G'].width = 14  # BeforeDeduct
    for cell in stock_card_sheet[1]:
            cell.font = Font(bold=True, color='FFFFFF', size=12)
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)

    df_all_products.to_excel(writer, sheet_name='All Products', index=None)
    all_products_sheet: Worksheet = writer.sheets['All Products']
    all_products_sheet.column_dimensions['A'].width = 15  # ProductCode
    all_products_sheet.column_dimensions['B'].width = 30  # ProductNameT
    all_products_sheet.column_dimensions['C'].width = 12  # QtyStock
    for cell in all_products_sheet[1]:
            cell.font = Font(bold=True, color='FFFFFF', size=12)
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
    
    specific_product_df.to_excel(writer, sheet_name='Specific Products', index=None)
    specific_products_sheet: Worksheet = writer.sheets['Specific Products']
    specific_products_sheet.column_dimensions['A'].width = 15  # ProductCode
    specific_products_sheet.column_dimensions['B'].width = 30  # ProductNameT
    specific_products_sheet.column_dimensions['C'].width = 12  # QtyStock
    for cell in specific_products_sheet[1]:
            cell.font = Font(bold=True, color='FFFFFF', size=12)
            cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            cell.alignment = Alignment(horizontal='center', vertical='top', wrap_text=True)
