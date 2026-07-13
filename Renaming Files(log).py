import os
import shutil
import pandas as pd
from datetime import datetime, timedelta

current_datetime = datetime.now()
yesterday_datetime = current_datetime - timedelta(days=1)

# Check if yesterday is a Sunday
if yesterday_datetime.weekday() == 6:  # 6 represents Sunday
    # If it is Sunday, go back to the last Friday
    yesterday_datetime -= timedelta(days=2)  # Go back 2 days to Friday

new_date = yesterday_datetime.strftime('%Y%m%d')
year = str(yesterday_datetime.year)
month = yesterday_datetime.strftime('%m')
# sub_directory = '2024\202405\20240514\KULOP\EMC\' + concatefile
new_month = year + month

sub_path = fr"{year}\{new_month}\{new_date}"

# === DATE LOGIC ===
today = datetime.today()
if today.day == 1:
    target_date = today - timedelta(days=1)
else:
    target_date = today

sheet_name = f"{str(target_date.year)[-2:]}{target_date.month:02d}"
print(f"📘 Using Excel sheet: {sheet_name}")


# === CONFIG ===
pdf_folder = fr"X:\RPA_DJO\0.RAW\7.PenangPort\{sub_path}"
excel_file = r"X:\RPA_DJO\0.SETTING\2026.INVOICE.xlsx"   # <-- path to your Excel file
# output_folder = fr"X:\RPA_DJO\1.TODO\1.Westports\{sub_path}\KULOP\CN\"
output_folder = os.path.join(r"X:\RPA_DJO\1.TODO\7.PenangPort", sub_path, "PENOP")


# print(output_folder)

# Make sure output folder exists
os.makedirs(output_folder, exist_ok=True)

# === READ EXCEL FILE ===
# Assume Excel has columns: Invoice, Amount, InvoiceDate
df = pd.read_excel(excel_file,sheet_name=sheet_name, dtype=str)

# Normalize column names
# df.columns = df.columns.str.strip().str.lower()

# Build lookup dictionary: invoice -> (amount, invoice_date)
lookup = {}
for _, row in df.iterrows():
    inv = str(row['Reference(Invoice No)']).strip()
    amt = str(row['Invoice Amount']).strip()
    date = str(row['Invoice Date']).strip()
    currency = str(row['Currency']).strip()

    # Convert to YYYYMMDD
    if pd.notna(date) and hasattr(date, 'strftime'):
        date = date.strftime('%Y%m%d')
    else:
        date = str(date).split()[0].replace("-", "")

    # Format amount with 2 decimals and add currency prefix
    try:
        amt = f"MYR{float(amt):,.2f}"
    except Exception:
        amt = f"MYR{amt}"

    lookup[inv] = (amt, date)

# === PROCESS PDF FILES ===
pdf_files = [f for f in os.listdir(pdf_folder) if f.lower().endswith(".pdf")]

for pdf in pdf_files:
    invoice_no_raw = os.path.splitext(pdf)[0]  # remove .pdf

    # Step 1: search as-is
    invoice_no_search = invoice_no_raw
    
    if invoice_no_search not in lookup:
        # Step 2: try replacing "-" with "/"
        invoice_no_search = invoice_no_raw.replace("-", "/")

    # === STEP 2: If not found, try converting '-' to '/' for possible patterns ===
    if invoice_no_search not in lookup:
        # Replace only the last 2 '-' with '/'
        invoice_no_search = invoice_no_raw.replace("-", "/", 2)  # can adjust if pattern changes

    if invoice_no_search in lookup:
        amount, inv_date = lookup[invoice_no_search]

        # # ✅ Skip if amount is not a credit note (doesn't start with '-')
        # if not str(amount).startswith("MYR-") and not str(amount).startswith("-"):
        #     print(f"⏭️ Skipped (not credit note): {invoice_no_raw} ({amount})")
        #     continue

        # Remove commas (for filenames)
        amount = amount.replace(",", "")

        # Always use the original raw filename (with "-") in the new file
        new_name = f"{invoice_no_raw}~{inv_date}~{currency}{amount}.pdf"

        src = os.path.join(pdf_folder, pdf)
        dst = os.path.join(output_folder, new_name)

        shutil.copy2(src, dst)
        print(f"Renamed: {pdf} -> {new_name}")
    else:
        print(f"Invoice not found in Excel: {invoice_no_raw}")

print("Processing completed.")
