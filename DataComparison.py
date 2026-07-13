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


# ---------------------------
# CONFIG
# ---------------------------
EXCEL_FILE = r"C:\Payment Voucher\Monthly Report\2026.INVOICE.xlsx"          # Path to your Excel file
Excel_COLUMN_NAME = "Reference(Invoice No)"       # Column in Excel to match
Excel_Date = "invoice Received Date"
INVOICE_TABLE = "invoices"
CBS_Excel_File = r"C:\Payment Voucher\Monthly Report\CBS Reference.xlsx" 
CBS_Date = "Create Date"
CBS_COLUMN_NAME = "Invoice No."
Holiday_file = r"C:\Payment Voucher\holidays.xlsx"

holiday_df = pd.read_excel(Holiday_file)

# Ensure column name is correct (adjust if needed)
holiday_col = holiday_df.columns[0]   # or use specific column name

holiday_df[holiday_col] = pd.to_datetime(
    holiday_df[holiday_col],
    errors="coerce"
)

# Convert to numpy datetime64[D] array (required by busday_count)
holiday_list = holiday_df[holiday_col].dropna().dt.date.values
holiday_array = np.array(holiday_list, dtype='datetime64[D]')


# ---------------------------
# LOAD EXCEL DATA
# ---------------------------
excel_df = pd.read_excel(EXCEL_FILE, sheet_name='2606')
cbs_df = pd.read_excel(CBS_Excel_File)

excel_cols = [
    "invoice Received Date",
    "Invoice Date",
    "Biz Reference Code",
    "Reference(Invoice No)",
    "Currency",
    "Invoice Amount",
    "Vendor Name"
]

excel_df = excel_df[excel_cols]

def normalize_invoice(val):
    if pd.isna(val):
        return None

    val = str(val).strip()
    val = val.replace("\u00A0", "")   # remove non-breaking space
    val = val.replace(".0", "")       # Excel numeric artifact

    return val

excel_df["_key"] = excel_df["Reference(Invoice No)"].apply(normalize_invoice)

cbs_df["_key"] = cbs_df["Invoice No."].apply(normalize_invoice)

mergedCBS_df = pd.merge(
    cbs_df[["_key", "Create Date","Vendor","Creator"]],
    excel_df,
    on="_key",
    how="left"
)

# Create index column (1, 2, 3, ...)
mergedCBS_df = mergedCBS_df.reset_index(drop=True)
mergedCBS_df.insert(0, "No", mergedCBS_df.index + 1)

mergedCBS_df.rename(columns={"_key": "CBS Invoice No"}, inplace=True)
mergedCBS_df.rename(columns={"Create Date": "CBS Create Date"}, inplace=True)
mergedCBS_df.rename(columns={"Vendor": "CBS Vendor"}, inplace=True)
mergedCBS_df.rename(columns={"Creator": "CBS Creator"}, inplace=True)
mergedCBS_df.rename(columns={"invoice Received Date": "Invoice Received Date"}, inplace=True)

mergedCBS_df["Invoice Received Date"] = mergedCBS_df["Invoice Received Date"].dt.date
mergedCBS_df["Invoice Date"] = pd.to_datetime(
    mergedCBS_df["Invoice Date"],
    errors="coerce"
).dt.date

cols_to_fix = ["Biz Reference Code", "Reference(Invoice No)"]

for col in cols_to_fix:
    mergedCBS_df[col] = (
        mergedCBS_df[col]
        .fillna("")          # blank stays blank
        .astype(str)         # force string
        .str.strip()
    )

OUTPUT_FILE = r"C:\Payment Voucher\Output\CBS Comparison Report.xlsx"

mergedCBS_df.to_excel(OUTPUT_FILE, index=False)

cols_blank_if_nan = ["Biz Reference Code", "Reference(Invoice No)"]

mergedCBS_df[cols_blank_if_nan] = mergedCBS_df[cols_blank_if_nan].fillna("")

with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
    mergedCBS_df.to_excel(writer, index=False, sheet_name="Report")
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

    invoice_right_format = workbook.add_format({
        'align': 'left'
    })

    center_format = workbook.add_format({'align': 'center'})
    
    # Set column width to fit header/data
    worksheet.set_column("A:A", 5)   # No
    worksheet.set_column("B:B", 20, invoice_right_format)  # Invoice No
    worksheet.set_column("C:C", 20)  # Vendor Name
    worksheet.set_column("D:D", 18)  # Create Date
    worksheet.set_column("E:E", 10)  # Creator
    worksheet.set_column("F:F", 18)  # Invoice Received Date
    worksheet.set_column("G:G", 18)  # Invoice Date
    worksheet.set_column("H:H", 20)  # Biz Reference Code
    worksheet.set_column("I:I", 20)  # Reference(Invoice No)
    worksheet.set_column("J:J", 10)  # Currency
    worksheet.set_column("K:K", 15, amount_format)  # Invoice Amount
    worksheet.set_column("L:L", 25)  # Vendor Name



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

excel_df["invoice Received Date"] = pd.to_datetime(
    excel_df["invoice Received Date"], errors="coerce"
)

cbs_df["Create Date"] = pd.to_datetime(
    cbs_df["Create Date"], errors="coerce"
)

merged_df = pd.merge(
    excel_df,
    cbs_df[["_key", "Create Date","Creator", "Status"]],
    on="_key",
    how="left"
)

merged_df.rename(
    columns={"Create Date": "CBS VIM Creation Date"},
    inplace=True
)

# merged_df["Turnover date"] = np.nan

# mask = (
#     merged_df["CBS VIM Creation Date"].notna() &
#     merged_df["Confirm Date"].notna()
# )

# merged_df.loc[mask, "Turnover date"] = np.busday_count(
#     merged_df.loc[mask, "CBS VIM Creation Date"].values.astype("datetime64[D]"),
#     merged_df.loc[mask, "Confirm Date"].values.astype("datetime64[D]")
# )

def calc_turnover(row):
    if pd.isna(row["invoice Received Date"]) or pd.isna(row["CBS VIM Creation Date"]):
        return 0

    start = row["invoice Received Date"].date()
    end = (row["CBS VIM Creation Date"] + pd.Timedelta(days=1)).date()

    return np.busday_count(
        start,
        end,
        holidays=holiday_array
    )

merged_df["Turnover date"] = merged_df.apply(
    calc_turnover,
    axis=1
).astype("Int64")

merged_df["CBS Status Flag"] = np.where(
    merged_df["Status"].str.contains("Canceled", case=False, na=False),
    "Canceled",
    ""
)

merged_df.rename(
    columns={"CBS Status Flag": "CBS Status"},
    inplace=True
)

merged_df.drop(columns=["Status"], inplace=True)

# ---------------------------
# KPI DATA (exclude Cancelled)
# ---------------------------
kpi_df = merged_df[
    ~merged_df["Creator"].str.contains("Canceled", case=False, na=False)
]

# merged_df["Turnover date"] = merged_df.apply(
#     lambda r: np.busday_count(
#         r["invoice Received Date"].date(),
#         (r["CBS VIM Creation Date"] + pd.Timedelta(days=1)).date()
#     ),
#     axis=1
# ).astype("Int64")

merged_df = merged_df.reset_index(drop=True)
merged_df["No"] = merged_df.index + 1

merged_df.insert(0, "No", merged_df.pop("No"))

# --- drop temporary merge key ---
merged_df.drop(columns=["_key"], inplace=True)


# merged_df["failed"] = merged_df["Turnover date"] > 3

# creator_summary = (
#     merged_df
#     .groupby("Creator")
#     .agg(
#         total_invoices=("Turnover date", "count"),
#         failed_invoices=("failed", "sum")
#     )
# )

# creator_summary["failed_pct"] = (
#     creator_summary["failed_invoices"] / creator_summary["total_invoices"] * 100
# ).round(2)

# print(creator_summary)

# Ensure CBS VIM Creation Date is datetime
merged_df["CBS VIM Creation Date"] = pd.to_datetime(
    merged_df["CBS VIM Creation Date"],
    errors="coerce"
)

# If CBS VIM Creation Date is empty → set Creator = CN-Full
merged_df.loc[
    merged_df["CBS VIM Creation Date"].isna(),
    "Creator"
] = "CN-Full"

kpi_mask = ~merged_df["Creator"].str.contains("Canceled", case=False, na=False)

failed_mask = (merged_df["Turnover date"] > 3) & kpi_mask

creators = (
    merged_df.loc[
        kpi_mask & merged_df["Creator"].notna(),
        "Creator"
    ]
    .unique()
)

creator_stats = {}

total_failed_all = failed_mask.sum()

for creator in creators:
    creator_df = merged_df[
        (merged_df["Creator"] == creator) & kpi_mask
    ]

    total_inv = len(creator_df)
    failed_inv = (creator_df["Turnover date"] > 3).sum()

    failed_pct = (failed_inv / total_inv * 100) if total_inv else 0
    share_of_failures_pct = (
        failed_inv / total_failed_all * 100
        if total_failed_all else 0
    )

    creator_stats[creator] = {
        "total": total_inv,
        "failed": failed_inv,
        "failed_pct": round(failed_pct, 2),
        "share_pct": round(share_of_failures_pct, 2)
    }

creator_stats["KUC"]["failed_pct"]
creator_stats["PEN"]["failed"]
creator_stats["PKG"]["share_pct"]


OUTPUT_FILE = r"C:\Payment Voucher\OUTPUT\Invoices Evaluation Report.xlsx"

merged_df["invoice Received Date"] = merged_df["invoice Received Date"].dt.date
merged_df["Invoice Date"] = pd.to_datetime(
    merged_df["Invoice Date"],
    errors="coerce"
).dt.date

cols_to_fix = ["Biz Reference Code", "Reference(Invoice No)"]

for col in cols_to_fix:
    merged_df[col] = merged_df[col].astype(str)

date_cols = ["invoice Received Date", "Invoice Date"]

for col in date_cols:
    merged_df[col] = pd.to_datetime(merged_df[col], errors="coerce") \
                        .dt.strftime("%Y-%m-%d") \
                        .fillna("")
    
# Convert to float, coerce errors (invalid strings become NaN)
merged_df["Invoice Amount"] = pd.to_numeric(merged_df["Invoice Amount"], errors='coerce')

# Then format as string with 2 decimals
merged_df["Invoice Amount"] = merged_df["Invoice Amount"].apply(lambda x: f"{x:,.2f}" if pd.notna(x) else "")

with pd.ExcelWriter(OUTPUT_FILE, engine='xlsxwriter') as writer:
    merged_df.to_excel(writer, index=False, sheet_name="Report")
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
    worksheet.set_column("G:G", 15, amount_format)  # Invoice Amount
    worksheet.set_column("I:I", 25, date_left_format)  # CBS VIM Creation Date ✅
    worksheet.set_column("J:J", 10)
    worksheet.set_column("K:K", 15, center_format)     # Turnover date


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

date_cols = [
    "invoice Received Date",
    "Invoice Date",
    "CBS VIM Creation Date"
]

for col in date_cols:
    merged_df[col] = pd.to_datetime(merged_df[col], errors="coerce")

merged_df["Turnover date"] = merged_df["Turnover date"].astype("Int64")

merged_df = merged_df[
    ~merged_df["Creator"].str.contains("Canceled", case=False, na=False)
]

total_invoices = merged_df.loc[kpi_mask, "Turnover date"].notna().sum()

pct_over_3 = (
    (merged_df["Turnover date"] > 3).sum() / total_invoices
) * 100

pct_less_3 = 100 - pct_over_3

total_invoices = merged_df.loc[kpi_mask, "Turnover date"].notna().sum()
achieve_count = (merged_df["Turnover date"] <= 3).sum()

achieve_pct = (achieve_count / total_invoices) * 100 if total_invoices else 0

failed_count = (merged_df["Turnover date"] > 3).sum()

failed_pct = (failed_count / total_invoices) * 100 if total_invoices else 0

achieve_pct = round(achieve_pct, 2)
failed_pct = round(failed_pct, 2)


IndexNo = 1
email_body = f"""
    <p>Dear AP Team,</p>
    <p>Attached is the <b>CBS Upload Invoices Evaluation Report</b> for <b>June 2026</b>, summarizing all vendor invoice uploads, 
    key performance insights, and achievement percentages (<b>Achieve {pct_less_3:.2f}%</b>).</p>
    <p></p>
    <p>Please review and share any feedback as needed.</p>
    <p></p>   
    <table border="1" cellpadding="5" style="border-collapse: collapse;">
    <tr>
        <th style="background-color:#FFF8DC">Creator</th>
        <th style="background-color:#FFF8DC">Total Invoices</th>
        <th style="background-color:#FFF8DC">Invoices Failed</th>
        <th style="background-color:#FFF8DC">Failed Percentage</th>
    </tr>
"""

for creator, stats in creator_stats.items():
    color = "red" if stats["failed_pct"] > 10 else "black"
    email_body += f"""
    <tr>
        <td>{creator}</td>
        <td style="text-align:center;">{stats['total']}</td>
        <td style="text-align:center;color:red;">{stats['failed']}</td>
        <td style="text-align:center;color:{color};">
            {stats['failed_pct']}%
        </td>
    </tr>
    """

email_body += f"""
</table>
<p></p>
<p><b>Total Invoices Received </b> : {total_invoices}</p>
<p><b>Achieve Turnover (&lt;4 days)</b> : <span style="color: blue">{achieve_pct:.2f}% </span></p>
<p><b>Failed Turnover (&gt;3 days)</b> : <span style="color: red">{failed_pct:.2f}% </span></p>
<p>Best regards,<br/>
AP Automation</p>
"""

def send_email(subject, body, to_address, from_address, password, smtp_server, smtp_port, attachment_paths=None, cc_address=None):
    # Create the email object
    msg = MIMEMultipart()
    msg['From'] = from_address
    msg['To'] = ', '.join(to_address) if isinstance(to_address, list) else to_address
    if cc_address:
        if isinstance(cc_address, list):
            msg['Cc'] = ', '.join(cc_address)
            if isinstance(to_address, list):
                to_address += cc_address  # Include CC in final recipients
            else:
                to_address = [to_address] + cc_address
        else:
            msg['Cc'] = cc_address
            if isinstance(to_address, list):
                to_address.append(cc_address)
            else:
                to_address = [to_address, cc_address]

    msg['Subject'] = subject

    # Attach the HTML body
    msg.attach(MIMEText(body, 'html'))

    # Attach files
    if attachment_paths:
        if isinstance(attachment_paths, str):
            attachment_paths = [attachment_paths]
        for attachment_path in attachment_paths:
            if attachment_path:
                try:
                    with open(attachment_path, "rb") as attachment:
                        part = MIMEBase('application', 'octet-stream')
                        part.set_payload(attachment.read())
                        encoders.encode_base64(part)
                        part.add_header('Content-Disposition', f"attachment; filename= {os.path.basename(attachment_path)}")
                        msg.attach(part)
                except Exception as e:
                    print(f"Failed to attach file {attachment_path}. Error: {e}")

    # Send email via SMTP
    server = None
    try:
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()
        server.login(from_address, password)
        server.sendmail(from_address, to_address, msg.as_string())
        print(f"Email sent successfully to {to_address}")
    except Exception as e:
        print(f"Failed to send email. Error: {e}")
    finally:
        if server:
            server.quit()

# SMTP/email config
from_address = "mysnoreply@coscon.com"
password = "Malay#260525#"
smtp_server = "mail.coscon.com"
smtp_port = 587
to_address = ["lamml@coscon.com","seecl@coscon.com"]
# to_address = "ngyyang@coscon.com"
# to_address = "limsy@coscon.com"
cc_address = ["limsy@coscon.com","ngyyang@coscon.com"]
# cc_address = "ngyyang@coscon.com"
attachment_paths = []  # Optional

subject = f"CBS Invoice Upload Evaluation Summary Report  - June 2026"

attachment_paths = r"C:\Payment Voucher\OUTPUT\Invoices Evaluation Report.xlsx"

attachment_paths = [
    r"C:\Payment Voucher\OUTPUT\Invoices Evaluation Report.xlsx",
    r"C:\Payment Voucher\Output\CBS Data comparison.xlsx"
]

send_email(subject, email_body, to_address, from_address, password, smtp_server, smtp_port, attachment_paths, cc_address)


