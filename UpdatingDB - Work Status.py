import pandas as pd
import sqlite3
from datetime import datetime, timedelta

# ---------------------------
# CONFIG
# ---------------------------
EXCEL_FILE = r"C:\Payment Voucher\download.xlsx"          # Path to your Excel file
COLUMN_NAME = "Invoice No."       # Column in Excel to match
DB_FILE = r"R:\DJO_DATABASE\jo_tracker.2024.db"         # Your SQLite database file
TABLE_NAME = "invoices"          # Table to update

# ---------------------------
# LOAD EXCEL DATA
# ---------------------------
df = pd.read_excel(EXCEL_FILE)

# Clean invoice numbers
df[COLUMN_NAME] = df[COLUMN_NAME].astype(str).str.strip()

conn = sqlite3.connect(DB_FILE)

df[[COLUMN_NAME]].to_sql(
    "temp_excel",
    conn,
    if_exists="replace",
    index=False
)

# ---------------------------
# CONNECT TO SQLITE
# ---------------------------
cursor = conn.cursor()

current_date = datetime.now().strftime("%Y-%m-%d")

# # ---------------------------
# # UPDATE DB RECORDS
# # ---------------------------
query = f"""
UPDATE {TABLE_NAME}
SET work_status = 'done',
    work_end_date = ?
WHERE work_status = 'pending'
AND invoice_no IN (
    SELECT "{COLUMN_NAME}" FROM temp_excel
)
"""

cursor.execute(query, (current_date,))
conn.commit()

print(f"✔ Rows updated: {cursor.rowcount}")

print("✔ Working status updated to 'complete' for all matching entries.")
