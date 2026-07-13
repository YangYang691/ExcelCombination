import os
import shutil
import pandas as pd
from datetime import datetime, timedelta

# === HELPER FUNCTIONS ===
def normalize_invoice(inv):
    """Normalize invoice for matching"""
    if not inv:
        return ""
    return (
        str(inv)
        .strip()
        .upper()
        .replace("-", "")
        .replace("/", "")
        .replace(" ", "")
    )

def format_invoice(inv_raw):
    """Rebuild invoice with proper '-' formatting"""

    inv = str(inv_raw).strip().upper()

    # Extract prefix (everything before first digit)
    match = re.match(r"^([^\d]+)(.*)$", inv)
    
    if not match:
        return inv  # fallback

    prefix = match.group(1).rstrip("-/")
    rest = match.group(2)

    # Extract all number groups
    numbers = re.findall(r"\d+", rest)

    # Join numbers with "-"
    formatted_numbers = "-".join(numbers)

    return f"{prefix}-{formatted_numbers}"


# === DATE LOGIC FOR FOLDER ===
current_datetime = datetime.now()
# current_datetime = datetime.strptime('2026-03-20', '%Y-%m-%d')
yesterday_datetime = current_datetime - timedelta(days=1)

# If Sunday → go back to Friday
if yesterday_datetime.weekday() == 6:
    yesterday_datetime -= timedelta(days=2)

new_date = yesterday_datetime.strftime('%Y%m%d')
year = str(yesterday_datetime.year)
month = yesterday_datetime.strftime('%m')
new_month = year + month

sub_path = fr"{year}\{new_month}\{new_date}"

# === DATE LOGIC FOR EXCEL SHEET ===
today = datetime.today()
if today.day < 4:
    target_date = today - timedelta(days=1)
else:
    target_date = today

sheet_name = f"{str(target_date.year)[-2:]}{target_date.month:02d}"
print(f"📘 Using Excel sheet: {sheet_name}")

# === CONFIG ===
pdf_folder = fr"X:\RPA_DJO\0.RAW\9.vendorinvoice@coscon.com\{sub_path}"
excel_file = r"X:\RPA_DJO\0.SETTING\2026.INVOICE.xlsx"
output_folder = fr"C:\RPA_DJO\1.TODO\9.vendorinvoice@coscon.com\{sub_path}"

os.makedirs(output_folder, exist_ok=True)

# === READ EXCEL ===
df = pd.read_excel(excel_file, sheet_name=sheet_name, dtype=str)

# === BUILD LOOKUP ===
lookup = {}

for _, row in df.iterrows():
    inv_raw = row['Reference(Invoice No)']
    inv = normalize_invoice(inv_raw)

    amt = str(row['Invoice Amount']).strip()
    date = row['Invoice Date']
    currency = str(row['Currency']).strip()

    # Format date → YYYYMMDD
    if pd.notna(date) and hasattr(date, 'strftime'):
        date = date.strftime('%Y%m%d')
    else:
        date = str(date).split()[0].replace("-", "")

    # Format amount
    try:
        amt = f"{float(amt):,.2f}"
    except Exception:
        pass

    lookup[inv] = (amt, date, currency)

# === PROCESS PDFs ===
pdf_files = [f for f in os.listdir(pdf_folder) if f.lower().endswith(".pdf")]

for pdf in pdf_files:
    invoice_no_raw = os.path.splitext(pdf)[0]

    # Normalize for matching
    invoice_no_search = normalize_invoice(invoice_no_raw)

    if invoice_no_search in lookup:
        amount, inv_date, currency = lookup[invoice_no_search]

        # Clean amount for filename
        amount = amount.replace(",", "")

        # Rebuild invoice format with "-"
        formatted_invoice = format_invoice(invoice_no_search)

        new_name = f"{formatted_invoice}~{inv_date}~{currency}{amount}.pdf"

        src = os.path.join(pdf_folder, pdf)
        dst = os.path.join(output_folder, new_name)

        shutil.copy2(src, dst)
        print(f"Renamed: {pdf} -> {new_name}")
    else:
        print(f"❌ Invoice not found in Excel: {invoice_no_raw}")

print("✅ Processing completed.")