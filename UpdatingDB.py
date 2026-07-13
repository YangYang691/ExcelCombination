import pandas as pd
import sqlite3
from datetime import datetime, timedelta

# ---------------------------
# CONFIG
# ---------------------------
EXCEL_FILE = r"C:\Payment Voucher\Monthly Report\Update Remark.xlsx"          # Path to your Excel file
COLUMN_NAME = "Invoice No."       # Column in Excel to match
DB_FILE = r"R:\DJO_DATABASE\jo_tracker.2024.db"         # Your SQLite database file
TABLE_NAME = "invoices"          # Table to update

# ---------------------------
# LOAD EXCEL DATA
# ---------------------------
df = pd.read_excel(EXCEL_FILE, header=None)

print(df.columns)

invoice_remark_pairs = (
    df[[0, 1]]
    .dropna(subset=[0])  # invoice_no must exist
    .astype(str)
    .values.tolist()
)

print(f"Found {len(invoice_remark_pairs)} records in Excel.")

# ---------------------------
# CONNECT TO SQLITE
# ---------------------------
conn = sqlite3.connect(DB_FILE)
cursor = conn.cursor()

current_date = datetime.now().strftime("%Y-%m-%d")

# # ---------------------------
# # UPDATE DB RECORDS
# # ---------------------------
update_query = f"""
    UPDATE {TABLE_NAME}
    SET admin_remark = ?
    WHERE invoice_no = ?
"""

for invoice_no, admin_remark in invoice_remark_pairs:
    cursor.execute(update_query, (admin_remark, invoice_no))

conn.commit()
cursor.close()
conn.close()

print("✔ Working status updated to 'complete' for all matching entries.")
