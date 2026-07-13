import pandas as pd
import sqlite3
from datetime import datetime, timedelta
import numpy as np
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import os
from openpyxl import load_workbook
from openpyxl.styles import Alignment,Border, Side
import re


# ---------------------------
# CONFIG
# ---------------------------
CBS_FILE = r"C:\Payment Voucher\CBS And IRIS4 Comparison\CBS Comparison.xlsx"
CBS_Shipowner = "Shipowner"
CBS_Vendor = "Vendor"
CBS_Amount = "Total Amt."
CBS_JOAmount = "JO Amount"
CBS_LocalAmount = "Local Amount"
CBS_InvoiceNo = "Invoice No."
CBS_Currency = "Currency"
TJOB_File = r"C:\Payment Voucher\CBS And IRIS4 Comparison\Download_T_JOB_20260629.xlsx" 
TJOB_Shipowner = "Carrier"
TJOB_Vendor = "Supplier"
TJOB_Amount = "Total Cost"
TJOB_InvoiceNo = "Ref.#"
TJOB_CreatedBy = "Create By"
NTJOB_File = r"C:\Payment Voucher\CBS And IRIS4 Comparison\NT_JOB_ALL_20260629.xlsx"
NTJOB_Shipowner = "Carrier"
NTJOB_Vendor = "Supplier"
NTJOB_Amount = "Total Cost"
NTJOB_InvoiceNo = "Ref. #"
NTJOB_CreatedBy = "Created By"

CBS_df = pd.read_excel(CBS_FILE, dtype={CBS_InvoiceNo: str})
TJOB_df = pd.read_excel(TJOB_File)
NTJOB_df = pd.read_excel(NTJOB_File)

CBSexcel_cols = [
    CBS_Shipowner,
    CBS_Vendor,
    CBS_Amount,
    CBS_InvoiceNo,
    CBS_Currency,
    CBS_JOAmount,
    CBS_LocalAmount,
]

CBS_df = CBS_df[CBSexcel_cols]

TJOBexcel_cols = [
    TJOB_Shipowner,
    TJOB_Vendor,
    TJOB_Amount,
    TJOB_InvoiceNo,
    TJOB_CreatedBy,
]

TJOB_df = TJOB_df[TJOBexcel_cols]

NTJOBexcel_cols = [
    NTJOB_Shipowner,
    NTJOB_Vendor,
    NTJOB_Amount,
    NTJOB_InvoiceNo,
    NTJOB_CreatedBy,
]

NTJOB_df = NTJOB_df[NTJOBexcel_cols]

def normalize_invoice(val):
    if pd.isna(val):
        return None

    val = str(val).strip()
    val = val.replace("\u00A0", "")   # remove non-breaking space
    val = val.replace(".0", "")       # Excel numeric artifact
    # return val.lstrip("0")            # remove leading zeros

    return val

def clean_amount(val):
    if pd.isna(val):
        return 0.0

    val_str = str(val)

    val_str = val_str.replace(',', '')

    # Remove anything that is NOT digit, dot, or minus
    val_str = re.sub(r"[^\d\.\-]", "", val_str)

    try:
        return float(val_str)   
    except:
        return 0.0
    
def extract_amount_currency(val):
    if pd.isna(val):
        return 0.0, None
    
    val_str = str(val).strip()
    
    # Look for currency code at the start (e.g., MYR, USD)
    match = re.match(r'^([A-Z]{2,3})\s*(.*)', val_str)
    if match:
        currency = match.group(1)
        val_str = match.group(2)  # remove currency from string
    else:
        currency = None
    
    # Remove commas
    val_str = val_str.replace(',', '')
    
    # Remove anything that is NOT digit, dot, or minus
    val_str = re.sub(r"[^\d\.\-]", "", val_str)
    
    try:
        amount = float(val_str)
    except:
        amount = 0.0
    
    return amount, currency

TJOB_df["_key"] = TJOB_df["Ref.#"].apply(normalize_invoice)

NTJOB_df["_key"] = NTJOB_df["Ref. #"].apply(normalize_invoice)

CBS_df["_key"] = CBS_df["Invoice No."].apply(normalize_invoice)

CBS_df['Total_Amount'] = CBS_df[CBS_Amount].apply(clean_amount)
# Extract numeric value and currency for TJOB
TJOB_df[['Total_Cost', 'Currency']] = TJOB_df[TJOB_Amount].apply(
    lambda x: pd.Series(extract_amount_currency(x))
)

# Extract numeric value and currency for NTJOB
NTJOB_df[['Total_Cost', 'Currency']] = NTJOB_df[NTJOB_Amount].apply(
    lambda x: pd.Series(extract_amount_currency(x))
)
def combine_unique(values):
    vals = [
        str(v).strip().upper()
        for v in values
        if pd.notna(v) and str(v).strip() != ""
    ]
    return ",".join(sorted(set(vals)))

TJOB_df = (
    TJOB_df
    .groupby("_key", as_index=False)
    .agg({
        TJOB_Shipowner: combine_unique, 
        TJOB_Vendor: "first",
        TJOB_CreatedBy: combine_unique,
        'Total_Cost': "sum",
        'Currency': "first"       # <-- keep Currency
    })
)

NTJOB_df = (
    NTJOB_df
    .groupby("_key", as_index=False)
    .agg({
        NTJOB_Shipowner: combine_unique,  # 🔥 FIX HERE
        NTJOB_Vendor: "first",
        NTJOB_CreatedBy: combine_unique,
        'Total_Cost': "sum",
        'Currency': "first"       # <-- keep Currency
    })
)

CBS_df["_key"] = CBS_df["_key"].astype(str)
TJOB_df["_key"] = TJOB_df["_key"].astype(str)
NTJOB_df["_key"] = NTJOB_df["_key"].astype(str)

# Standardize Carrier names
def standardize_carrier(val):
    if pd.isna(val):
        return val
    
    parts = str(val).split(",")
    mapped = []
    
    for p in parts:
        p = p.strip().upper()
        if p == "COSCON":
            mapped.append("COS")
        elif p == "COSCONSEA":
            mapped.append("SEA")
        else:
            mapped.append(p)
    
    return ",".join(sorted(set(mapped)))

# Apply to Carrier columns
TJOB_df[TJOB_Shipowner] = TJOB_df[TJOB_Shipowner].apply(standardize_carrier)
NTJOB_df[NTJOB_Shipowner] = NTJOB_df[NTJOB_Shipowner].apply(standardize_carrier)

# List of suffixes to keep uppercase
UPPER_SUFFIXES = ['SDN BHD', 'SDN. BHD.', 'Sdn Bhd', 'LTD', 'Ltd']

def clean_name(supplier_name):
    if pd.isna(supplier_name):
        return supplier_name
    
    supplier_name = str(supplier_name)

    # Remove prefix (like ABC-DEF-)
    name_part = re.sub(r'^[A-Z]+(?:-[A-Z]+)+-', '', supplier_name).strip()

    # Remove bracketed registration numbers
    name_part = re.sub(r'\(.*?\)', '', name_part).strip()

    # Remove dots (periods)
    name_part = name_part.replace('.', '')

    # Replace multiple spaces with a single space
    name_part = re.sub(r'\s+', ' ', name_part)

    words = name_part.split()
    cleaned_words = []
    i = 0

    while i < len(words):
        if i + 1 < len(words):
            two_word = f"{words[i]} {words[i+1]}"
            if two_word.upper() in [s.upper().replace('.', '') for s in UPPER_SUFFIXES]:
                cleaned_words.append(two_word.upper())
                i += 2
                continue

        word = words[i]
        if word.upper() in [s.upper().replace('.', '') for s in UPPER_SUFFIXES]:
            cleaned_words.append(word.upper())
        else:
            cleaned_words.append(word.capitalize())

        i += 1

    return ' '.join(cleaned_words).strip()

def names_similar(name1, name2):
    if pd.isna(name1) or pd.isna(name2):
        return False

    c1 = clean_name(name1).replace(' ', '').upper()
    c2 = clean_name(name2).replace(' ', '').upper()

    return c1 == c2

# After loading TJOB_df and NTJOB_df, apply clean_name to their Vendor (Supplier) columns:
TJOB_df[TJOB_Vendor] = TJOB_df[TJOB_Vendor].apply(clean_name)
NTJOB_df[NTJOB_Vendor] = NTJOB_df[NTJOB_Vendor].apply(clean_name)

# If you want to normalize CBS Vendor as well (optional):
CBS_df[CBS_Vendor] = CBS_df[CBS_Vendor].apply(clean_name)

def compare_rows(row):
    # Compare Shipowner vs Carrier (case-insensitive)
    shipowner_match = str(row[CBS_Shipowner]).strip().upper() == str(row[TJOB_Shipowner]).strip().upper()

    # Compare Vendor vs Supplier with improved similarity
    vendor_match = names_similar(row[CBS_Vendor], row[TJOB_Vendor])

    # Compare amounts with tolerance
    amt_diff = abs(float(row['Total_Amount']) - float(row['Total_Cost']))
    amount_match = amt_diff < 0.01

    if shipowner_match and vendor_match and amount_match:
        return "All Match"

    mismatch_fields = []
    if not shipowner_match:
        mismatch_fields.append("Shipowner≠Carrier")
    if not vendor_match:
        mismatch_fields.append("Vendor≠Supplier")
    if not amount_match:
        mismatch_fields.append("Amount≠Cost")

    return ", ".join(mismatch_fields)

CBS_df.rename(columns={CBS_Currency: "CBS Currency"}, inplace=True)

# Rename TJOB and NTJOB currency columns to IRIS4 Currency
TJOB_df.rename(columns={"Currency": "IRIS4 Currency"}, inplace=True)
NTJOB_df.rename(columns={"Currency": "IRIS4 Currency"}, inplace=True)

TJOB_df.rename(columns={TJOB_CreatedBy: "TJOB Created By"}, inplace=True)
NTJOB_df.rename(columns={NTJOB_CreatedBy: "NTJOB Created By"}, inplace=True)

# merge_tjob_df = pd.merge(
#     CBS_df[["_key", CBS_Shipowner,CBS_Vendor,"Total_Amount", "CBS Currency"]],
#     TJOB_df[["_key", TJOB_Shipowner, TJOB_Vendor, "Total_Cost", "IRIS4 Currency"]],
#     on="_key",
#     how="right"
# )

# # Merge the result with NTJOB
# merge_ntjob_df = pd.merge(
#     CBS_df[["_key", CBS_Shipowner,CBS_Vendor,"Total_Amount", "CBS Currency"]],
#     NTJOB_df[["_key", NTJOB_Shipowner, NTJOB_Vendor, "Total_Cost", "IRIS4 Currency"]],
#     on="_key",
#     how="left",
#     suffixes=("", "_NTJOB")
# )
combined_job_df = pd.concat([TJOB_df, NTJOB_df], ignore_index=True)

combined_job_df = (
    combined_job_df
    .groupby("_key", as_index=False)
    .agg({
        TJOB_Shipowner: combine_unique,
        TJOB_Vendor: "first",
        "TJOB Created By": combine_unique,   # ✅ add
        "NTJOB Created By": combine_unique,  # ✅ add
        "Total_Cost": "sum",
        "IRIS4 Currency": "first"
    })
)

combined_job_df["Created By"] = combined_job_df[
    ["TJOB Created By", "NTJOB Created By"]
].apply(lambda x: combine_unique(x), axis=1)

combined_job_df.drop(
    columns=["TJOB Created By", "NTJOB Created By"],
    inplace=True
)

# final_df = pd.concat([merge_tjob_df, merge_ntjob_df], ignore_index=True)
final_df = pd.merge(
    CBS_df[["_key", CBS_Shipowner, CBS_Vendor, "Total_Amount", CBS_LocalAmount, CBS_JOAmount,"CBS Currency"]],
    combined_job_df,
    on="_key",
    how="outer"
)

# Apply on final dataframe (make sure columns are named correctly)
final_df["Comparison Result"] = final_df.apply(compare_rows, axis=1)

# Optional: remove duplicates
final_df = final_df.drop_duplicates(subset=["_key"])

# Create index column (1, 2, 3, ...)
final_df = final_df.reset_index(drop=True)
final_df.insert(0, "No", final_df.index + 1)

final_df.rename(columns={"_key": "CBS Invoice No"}, inplace=True)

OUTPUT_FILE = r"C:\Payment Voucher\Output\IRIS4 And CBS Comparison Report.xlsx"

final_df.to_excel(OUTPUT_FILE, index=False)

with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
    final_df.to_excel(writer, index=False, sheet_name="Report")
    workbook  = writer.book
    worksheet = writer.sheets["Report"]

    amount_format = workbook.add_format({
        'num_format': '#,##0.00',
        'align': 'right'
    })

    date_left_format = workbook.add_format({
        'num_format': 'yyyy-mm-dd hh:mm:ss',
        'align': 'left'
    })

    center_format = workbook.add_format({'align': 'center'})
    
    # Set column width to fit header/data
    worksheet.set_column("A:A", 20)   # No
    worksheet.set_column("B:B", 18)  # Invoice Received Date
    worksheet.set_column("C:C", 18)  # Invoice Date
    worksheet.set_column("D:D", 20)  # Biz Reference Code
    worksheet.set_column("E:E", 20)  # Reference(Invoice No)
    worksheet.set_column("F:F", 10)  # Currency
    worksheet.set_column("G:G", 15)  # Invoice Amount
    worksheet.set_column("I:I", 25)  # CBS VIM Creation Date ✅
    worksheet.set_column("J:J", 10)
    worksheet.set_column("K:K", 15)     # Turnover date


wb = load_workbook(OUTPUT_FILE)
ws = wb.active

# center_align = Alignment(horizontal="center")

# # Find column index by header
# headers = {cell.value: idx + 1 for idx, cell in enumerate(ws[1])}
# turnover_col = headers["Turnover date"]

# # Apply alignment to data rows only
# for row in range(2, ws.max_row + 1):
#     ws.cell(row=row, column=turnover_col).alignment = center_align

thin = Side(style="thin")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

# Apply borders to all cells with data
for row in ws.iter_rows(
    min_row=1,
    max_row=ws.max_row,
    min_col=1,
    max_col=ws.max_column
):
    for cell in row:
        cell.border = border

for column_cells in ws.columns:
    max_length = 0
    column_letter = column_cells[0].column_letter

    for cell in column_cells:
        try:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        except:
            pass

    # Add padding so header doesn’t look cramped
    ws.column_dimensions[column_letter].width = max_length + 2

wb.save(OUTPUT_FILE)

