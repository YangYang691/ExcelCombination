import pandas as pd
import sqlite3
from datetime import datetime, timedelta
import win32com.client as win32
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
import smtplib

# ---------------------------------
# CONFIG
# ---------------------------------
EXCEL_FILE = r"C:\Payment Voucher\RAW DATA\Assigned.xlsx"
WORKFLOW_COLUMN = "P.I.C"   # column in Excel that categorizes workflow
EXCEL_INVOICE_COLUMN = "Invoice No."  # Excel invoice column
INVOICE_TABLE = "invoices"
DB_FILE = r"R:\DJO_DATABASE\jo_tracker.2024.db"
DB_INVOICE_COLUMN = "invoice_no"      # Invoice column in DB
REMARK_FILE = r"C:\Payment Voucher\download.xlsx"
REMARK_INVOICE_COLUMN = "Invoice No."
REMARK_TEXT_COLUMN = "Invoice Remark"   # Column you want to import
Holiday_file = r"C:\Payment Voucher\holidays.xlsx"

holidays_df = pd.read_excel(Holiday_file)

holidays = pd.to_datetime(
    holidays_df.iloc[:, 0],   # first column in holidays.xlsx
    errors="coerce"
).dropna().values.astype("datetime64[D]")

# ---------------------------------
# Step 1: Load Excel and group by workflow
# ---------------------------------
# Load the additional Excel file
excel_df = pd.read_excel(EXCEL_FILE)
excel_df["invoice_no_original"] = excel_df[EXCEL_INVOICE_COLUMN]

excel_df["invoice_no_db"] = (
    excel_df[EXCEL_INVOICE_COLUMN]
    .astype(str)
    .str.replace("/", "-", regex=False)
)

remark_df = pd.read_excel(REMARK_FILE)

# Check required columns exist
if REMARK_INVOICE_COLUMN not in remark_df.columns:
    raise ValueError(f"Column '{REMARK_INVOICE_COLUMN}' not found in remark file.")

if REMARK_TEXT_COLUMN not in remark_df.columns:
    raise ValueError(f"Column '{REMARK_TEXT_COLUMN}' not found in remark file.")

# Convert Invoice No. to string for safe merging
# excel_df[EXCEL_INVOICE_COLUMN] = excel_df[EXCEL_INVOICE_COLUMN].astype(str)
remark_df[REMARK_INVOICE_COLUMN] = remark_df[REMARK_INVOICE_COLUMN].astype(str)

# Ensure workflow column exists
if WORKFLOW_COLUMN not in excel_df.columns:
    raise ValueError(f"Column '{WORKFLOW_COLUMN}' not found in Excel.")
if EXCEL_INVOICE_COLUMN not in excel_df.columns:
    raise ValueError(f"Excel must contain column '{EXCEL_INVOICE_COLUMN}'.")

# Exclude rows where JO Amount or Local Amount is not empty
if "JO Amount" not in excel_df.columns:
    raise ValueError("Column 'JO Amount' not found in Excel.")
if "Local Amount" not in excel_df.columns:
    raise ValueError("Column 'Local Amount' not found in Excel.")

# Keep only rows where both JO Amount AND Local Amount are empty
excel_df = excel_df[
    (excel_df["JO Amount"].isna()) | (excel_df["JO Amount"].astype(str).str.strip() == "")
]

excel_df = excel_df[
    (excel_df["Local Amount"].isna()) | (excel_df["Local Amount"].astype(str).str.strip() == "")
]

# Merge remark column into main Excel data (left-join)
excel_df = pd.merge(
    excel_df,
    remark_df[[REMARK_INVOICE_COLUMN, REMARK_TEXT_COLUMN]],
    left_on=EXCEL_INVOICE_COLUMN,
    right_on=REMARK_INVOICE_COLUMN,
    how="left"
)

# # Drop duplicate key column from remark file
# excel_df = excel_df.drop(columns=[REMARK_INVOICE_COLUMN])

# # Group by workflow values
# workflow_groups = df.groupby(WORKFLOW_COLUMN)

# ---------------------------------
# Step 2: Connect to SQLite and get matching invoice data
# ---------------------------------
conn = sqlite3.connect(DB_FILE)

# invoice_ids = excel_df[EXCEL_INVOICE_COLUMN].dropna().astype(str).tolist()
invoice_ids = excel_df["invoice_no_db"].dropna().tolist()

placeholders = ",".join("?" * len(invoice_ids))

results = []

# for workflow, group in workflow_groups:
#     invoice_ids = group[EXCEL_INVOICE_COLUMN].dropna().astype(str).tolist()
#     if not invoice_ids:
#         continue

#     # Build dynamic SQL placeholders (?, ?, ?, ...)
#     placeholders = ",".join("?" * len(invoice_ids))

query = f"""
    SELECT 
    work_end_date,
    work_start_date,
    invoice_no,
    received_date,
    created_at,
    invoice_date,
    currency,
    invoice_amount,
    charges_description,
    department,
    admin_remark
    FROM {INVOICE_TABLE}
    WHERE invoice_no IN ({placeholders})
"""

db_df = pd.read_sql_query(query, conn, params=invoice_ids)
conn.close()

# Create DB-safe invoice number FIRST
db_df["invoice_no_db"] = (
    db_df[DB_INVOICE_COLUMN]
    .astype(str)
    .str.replace("/", "-", regex=False)
)

for col in ["created_at"]:
    db_df[col] = pd.to_datetime(db_df[col], errors="coerce").dt.date

# Rename DB column to match Excel for merging
db_df = db_df.rename(columns={DB_INVOICE_COLUMN: EXCEL_INVOICE_COLUMN})

# Merge Excel workflow with DB data
# merged_df = pd.merge(excel_df, db_df, on=EXCEL_INVOICE_COLUMN, how="left")
merged_df = pd.merge(
    excel_df,
    db_df,
    on="invoice_no_db",
    how="left"
)

merged_df["invoice_date"] = pd.to_datetime(
    merged_df["invoice_date"],
    format="%Y%m%d",
    errors="coerce"
).dt.date

merged_df.to_excel(r"C:\Payment Voucher\exceeded_invoices_report_checking.xlsx", index=False)

merged_df["Create Date"] = pd.to_datetime(
    merged_df["Create Date"],
    errors="coerce"
)



# ---------------------------------
# Step 3: Calculate business-day difference
# ---------------------------------

def business_days_between(start_date, end_date, holidays):
    if pd.isna(start_date):
        return None
    day_count = 0
    current = start_date
    while current <= end_date:
        if current.weekday() < 5 and current not in holidays:
            day_count += 1
        current += timedelta(days=1)
    return day_count - 1

merged_df["work_start_date"] = pd.to_datetime(merged_df["work_start_date"], errors="coerce")
today = datetime.today().date()
# today = pd.Timestamp("2026-06-01").date()
print(merged_df["work_start_date"])
merged_df["days_active"] = merged_df["Create Date"].dt.date.apply(
    lambda d: business_days_between(d, today, holidays=holidays) if pd.notna(d) else None
)

for col in ["Create Date"]:
    merged_df[col] = pd.to_datetime(merged_df[col], errors="coerce").dt.date

# Filter only overdue invoices

print(merged_df["days_active"])

OUTPUT_FILE = r"C:\Payment Voucher\OUTPUT\Overdue_Invoices_Report.xlsx"

merged_df.to_excel(OUTPUT_FILE, index=False)

merged_df = merged_df[merged_df["days_active"] > 4]

merged_df["days_active"] = merged_df["days_active"].fillna(0).astype(int)

print(merged_df)

def clean_workflow(name):
    if pd.isna(name):
        return None

    name = str(name)

    if name.startswith("MY03_"):
        name = name[5:]

    if name.endswith("_MATCH"):
        name = name[:-6]

    if name in ["FAD_APPR_1", "FAD_APPR_2", "FAD_APPR_3", "seecl"]:
        return "FAD"

    if name == "sabri":
        return "KULIM"

    if name == "salehud":
        return "KULOP"

    return name

merged_df["clean_workflow"] = merged_df[WORKFLOW_COLUMN].apply(clean_workflow)

merged_df.to_excel(r"C:\Payment Voucher\WeeklyReport.xlsx", index=False)

# ----------------------------
# STEP 4 — Group by workflow
# ----------------------------
workflow_groups = merged_df.groupby("clean_workflow")

print(workflow_groups)

emails = {}

exclude_keywords = ["MAS"]

EMAIL_CONFIG = {
    "KULSM": {
        "to": ['Logistic@coscon.com','maylow1@coscon.com', 'eevon@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULEQ": {
        "to": ['cas@coscon.com','hamaina@coscon.com','lingsy@coscon.com','midfird@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_3": {
        "to": ['kattang@coscon.com','siuwyin@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULIM": {
        "to": ['sabri@coscon.com','teohls@coscon.com','mysimp@coscon.com', 'jesstan@coscon.com', 'chuael@coscon.com', 'carolng@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULOP": {
        "to": ['ops_admin@coscon.com', 'sahak@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULCS": {
        "to": ['leekf@coscon.com', 'yapwm@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },    
    "PENOP": {
        "to": ['penoperation@coscon.com', 'ngyy@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "PSGOP": {
        "to": ['pguoperation@coscon.com'],
        "cc": ['limsy@coscon.com','ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_1": {
        "to": ['seecl@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD": {
        "to": ['seecl@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_2": {
        "to": ['ngyy@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KUCOP": {
        "to": ['kattang@coscon.com','siuwyin@coscon.com','elchong@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "seecl": {
        "to": ['seecl@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "sabri": {
        "to": ['carolng@coscon.com','teohls@coscon.com','imp@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULEX": {
        "to": ['teohls@coscon.com','roslaini@coscon.com', 'jesstan@coscon.com', 'carolng@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "salehud": {
        "to": ['ops_admin@coscon.com', 'sahak@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    }
    # keep adding as needed…
}

for clean_workflow_name, group in workflow_groups:

    # Skip if workflow_name contains any exclude keyword
    if any(keyword in clean_workflow_name for keyword in exclude_keywords):
        print(f"Skipping workflow: {clean_workflow_name}")
        continue

    IndexNo = 1
    email_body = f"""
        <p><b>TO ({clean_workflow_name}) DEPARTMENT </b></p>
        <p>Dear JO PIC,</p>
        <p>Please find the attached report of Job Orders that were created <span style="color:red;">more than four (4) working days after the corresponding invoices were received.</span></p>
        <p></p>
        <p>This is a WEEKLY reminder to ensure timely Job Order creation and proper documentation of any processing delays.</p>
        <p></p>
        <p>For invoices that cannot be completed within the required timeline due to operational or issue-related reasons, please update the reason for the delay in the <b>"Invoice Remark"</b> column in the CBS system.</p>
        <p></p>
        <p>Please note that all invoices exceeding a total processing time of <span style="color:red;">45 working days</span> must have a valid reason for the delay recorded. Invoices without the required remarks will be considered non-compliant and may impact the department's monthly KPI.</p>
        <p></p>
        <p>Kindly review the attached report and update the necessary information at your earliest convenience to ensure compliance.</p>
        <p></p>
        <p>Thank you for your cooperation and continuous support.</p>
        <p></p>
        <table border="1" cellpadding="5" style="border-collapse: collapse;">
        <tr>
            <th style="background-color:#FFF8DC">No</th>
            <th style="width:85px;background-color:#FFF8DC">Invoice <br/> Received Date</th>
            <th style="width:85px;background-color:#FFF8DC">Invoice Date</th>
            <th style="background-color:#FFF8DC">Invoice No</th>
            <th style="background-color:#FFF8DC">Currency</th>
            <th style="background-color:#FFF8DC">Invoice Amount</th>
            <th style="color: red;background-color:#FFF8DC">Total <br/> Working Days</th>
            <th style="width:85px;background-color:#FFF8DC">CBS-VIM <br/> Creation Date</th>
            <th style="color: red;background-color:#FFF8DC">Invoice Remark</th>
        </tr>
    """

    def format_amount(val):
        if pd.isna(val) or str(val).strip() == "":
            return "0.00"
        try:
            val = float(str(val).replace(",", ""))
            if val < 0:
                return f"({abs(val):,.2f})"
            return f"{val:,.2f}"
        except ValueError:
            return str(val)
        
    # group = group.sort_values(by="days_active", ascending=False)

    group = group.sort_values(
        by=["days_active", "invoice_no_original"],
        ascending=[False, True]
    )

    for _, row in group.iterrows():
        remark = "" if pd.isna(row["Invoice Remark"]) else row["Invoice Remark"]
        if row["days_active"] > 44:
            row_style = ' style="background-color:#FFC7CE; color:#9C0006; font-weight:bold;"'
        else:
            row_style = ""

        email_body += f"""
            <tr{row_style}>
                <td style="text-align:center;">{IndexNo}</td>
                <td style="text-align:center;">{row['received_date']}</td>
                <td style="text-align:center;">{row['invoice_date']}</td>
                <td>{row["invoice_no_original"]}</td>
                <td style="text-align:center;">{row['currency']}</td>
                <td style="text-align:right;">{format_amount(row['invoice_amount'])}</td>
                <td style="color:red; text-align:center;">{row['days_active']}</td>
                <td style="text-align:center;">{row['Create Date']}</td>
                <td><span style="color: blue;">{remark}</span></td>
            </tr>
        """
        IndexNo += 1

    email_body += """
        </table>
        <br/>
        <p><b>Best Regards,</b></p>
        <p><b>RPA SYSTEM AUTO GENERATE REPORT</b></p>
        <p><b>**Any enquiry please refer to BPS**</b></p>
    """

    emails[clean_workflow_name] = email_body

    # emails dictionary contains HTML body per workflow
# emails = { "Workflow1": "<html body>", "Workflow2": "<html body>", ... }

# Optional: define recipients per workflow
# If same recipient for all, just use one email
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
# to_emails = "ngyyang@coscon.com"
# cc_emails = "ngyyang@coscon.com"
attachment_paths = []  # Optional

# exclude_keywords = ["KUCOP", "PENOP"]

for clean_workflow_name, email_body in emails.items():

    # Skip unwanted workflows
    if any(keyword in clean_workflow_name for keyword in exclude_keywords):
        print(f"Skipping workflow: {clean_workflow_name}")
        continue

    config = EMAIL_CONFIG.get(clean_workflow_name)

    subject = f"RPA Weekly Report_Overdue Invoices Exceeded Target - {clean_workflow_name}"

    if not email_body.strip():
        print(f"No data to send for workflow: {clean_workflow_name}")
        continue

    print(clean_workflow_name)

    to_emails = config["to"]
    cc_emails = config["cc"]

    send_email(subject, email_body, to_emails, from_address, password, smtp_server, smtp_port, attachment_paths, cc_emails)