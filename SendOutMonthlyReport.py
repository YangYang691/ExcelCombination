import pandas as pd
import sqlite3
from datetime import datetime, timedelta
import win32com.client as win32
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
import smtplib
import numpy as np
from datetime import date
from dateutil.relativedelta import relativedelta
import re

# ---------------------------------
# Allowed Remark Patterns
# ---------------------------------
ALLOWED_PREFIXES = [
    r"^REQ\s+(CN|REFUND)\b",
    r"^PENDING CONFIRMATION CHG",
    r"^\s*[-–—]?\s*PENDING\s+APPROVAL",
    r"^PROGRESSIVE BILLING$",
    r"^PENDING POL CONFIRMATION",
    r"^AWAITING COMPLETION OF BILLING",
    r"^AWAITING COMPLETION OF INFO",
    r"^PROBLEMATIC CASE",
    r"^PENDING VESSEL ETA",
    r"^PENDING SYSTEM UPDATE",
    r"^TPI",
]

def is_valid_remark(remark):
    if pd.isna(remark) or str(remark).strip() == "":
        return True  # Empty allowed

    remark = str(remark).strip().upper()

    for pattern in ALLOWED_PREFIXES:
        if re.match(pattern, remark, re.IGNORECASE):
            return True

    return False

result = (date.today() - relativedelta(months=1)).strftime("%B %Y")

# ---------------------------------
# CONFIG
# ---------------------------------
EXCEL_FILE = r"C:\Payment Voucher\Monthly Report\Assigned.xlsx"
CONFIRM_INVOICE_COLUMN = "Invoice No."
ISSUE_DATE_COLUMN = "Issue Date"
CONFIRM_TIME_COLUMN = "invoice confirmed time"
INVOICE_TABLE = "invoices"
DB_FILE = r"R:\DJO_DATABASE\jo_tracker.2024.db"
DB_INVOICE_COLUMN = "invoice_no"      # Invoice column in DB
REMARK_FILE = r"C:\Payment Voucher\Monthly Report\download.xlsx"
REMARK_INVOICE_COLUMN = "Invoice No."
REMARK_TEXT_COLUMN = "Invoice Remark"   # Column you want to import
WORKFLOW_COLUMN = "P.I.C"   # column in Excel that categorizes workflow
CONFIRM_FILE = r"C:\Payment Voucher\Monthly Report\PIC.xlsx"
STATUS_COLUMN = "Status"
output_file = r"C:\Payment Voucher\exceeded_invoices_report.xlsx"
Holiday_file = r"C:\Payment Voucher\holidays.xlsx"
Completed_Remark = r"C:\Payment Voucher\Monthly Report\Update Remark.xlsx"
COMPLETED_INVOICE_COLUMN = "Invoice No."
COMPLETED_REMARK_COLUMN = "Completed Remark"


# ---------------------------------
# Step 1: Load Excel and group by workflow
# ---------------------------------
# Load the additional Excel file
excel_df = pd.read_excel(EXCEL_FILE)

remark_df = pd.read_excel(REMARK_FILE)

confirm_df = pd.read_excel(CONFIRM_FILE)

holiday_df = pd.read_excel(Holiday_file)

UpdatedRemark = pd.read_excel(Completed_Remark)

UpdatedRemark = UpdatedRemark[
    [COMPLETED_INVOICE_COLUMN, COMPLETED_REMARK_COLUMN]
]

holidays = pd.to_datetime(
    holiday_df.iloc[:, 0],   # first column in holidays.xlsx
    errors="coerce"
).dropna().values.astype("datetime64[D]")


# -----------------------------
# Convert to datetime
# -----------------------------
excel_df[ISSUE_DATE_COLUMN] = pd.to_datetime(excel_df[ISSUE_DATE_COLUMN], errors="coerce")

excel_df[CONFIRM_TIME_COLUMN] = pd.to_datetime(
    excel_df[CONFIRM_TIME_COLUMN], errors="coerce"
)

# Convert confirmed time to DATE only
excel_df["confirm_date"] = excel_df[CONFIRM_TIME_COLUMN].dt.date
excel_df["issue_date"] = excel_df[ISSUE_DATE_COLUMN].dt.date

remark_df = remark_df[
    [REMARK_INVOICE_COLUMN, 
     REMARK_TEXT_COLUMN,
     ISSUE_DATE_COLUMN,
        ]
]

# -----------------------------
# Merge remarks into exceeded_df
# -----------------------------
exceeded_df = excel_df.merge(
    remark_df,
    how="left",
    left_on=CONFIRM_INVOICE_COLUMN,
    right_on=REMARK_INVOICE_COLUMN
)

exceeded_df[REMARK_TEXT_COLUMN] = (
    exceeded_df[REMARK_TEXT_COLUMN].fillna("")
)

exceeded_df.to_excel(r"C:\Payment Voucher\exceeded_invoices_report_checking.xlsx", index=False)


confirm_df = confirm_df[
    [REMARK_INVOICE_COLUMN, 
     STATUS_COLUMN,
     "P.I.C",
     "Workflow",
     "Create Date",
     "Disb. invoice"   # <-- ADD THIS
        ]
]

def resolve_workflow(row):
    if row[STATUS_COLUMN] == "Assigned":
        return row["P.I.C"]
    elif row[STATUS_COLUMN] == "Completed":
        return row["Workflow"]
    else:
        return None  # or row["P.I.C"] as fallback
    
confirm_df[WORKFLOW_COLUMN] = confirm_df.apply(resolve_workflow, axis=1)

exceeded_df = exceeded_df.merge(
    confirm_df,
    how="left",
    left_on=CONFIRM_INVOICE_COLUMN,
    right_on=REMARK_INVOICE_COLUMN
)

# exceeded_df.to_excel(r"C:\Payment Voucher\exceeded_invoices_report_confirmed.xlsx", index=False)
conn = sqlite3.connect(DB_FILE)
query = f"""
SELECT
    invoice_no,
    created_at,
    invoice_date,
    received_date,
    admin_remark
FROM {INVOICE_TABLE}
"""

db_df = pd.read_sql_query(query, conn)

conn.close()

def normalize_invoice(series):
    return (
        series
        .astype(str)          # force string
        .str.strip()          # remove spaces
        .str.replace(".0", "", regex=False)  # remove Excel float .0
    )

exceeded_df[CONFIRM_INVOICE_COLUMN] = normalize_invoice(
    exceeded_df[CONFIRM_INVOICE_COLUMN]
)

db_df[DB_INVOICE_COLUMN] = normalize_invoice(
    db_df[DB_INVOICE_COLUMN]
)

UpdatedRemark[COMPLETED_INVOICE_COLUMN] = normalize_invoice(
    UpdatedRemark[COMPLETED_INVOICE_COLUMN]
)

# ---------------------------------
# Optional: Convert DB date columns to datetime
# ---------------------------------
for col in ["created_at", "invoice_date", "received_date"]:
    db_df[col] = pd.to_datetime(db_df[col], errors="coerce").dt.date

exceeded_df["invoice_display"] = exceeded_df[CONFIRM_INVOICE_COLUMN]

exceeded_df[CONFIRM_INVOICE_COLUMN] = (
    exceeded_df[CONFIRM_INVOICE_COLUMN]
        .astype(str)
        .str.strip()
        .str.replace("/", "-", regex=False)
)

# ---------------------------------
# Merge DB data into exceeded_df
# ---------------------------------
exceeded_df = exceeded_df.merge(
    db_df,
    how="left",
    left_on=CONFIRM_INVOICE_COLUMN,   # Excel: Invoice No.
    right_on=DB_INVOICE_COLUMN,        # DB: invoice_no
    indicator=True  # helps debug
)

exceeded_df = exceeded_df.merge(
    UpdatedRemark,
    how="left",
    left_on=CONFIRM_INVOICE_COLUMN,
    right_on=COMPLETED_INVOICE_COLUMN
)

def resolve_final_remark(row):
    status = str(row[STATUS_COLUMN]).strip().lower()

    excel_remark = (
        "" if pd.isna(row[REMARK_TEXT_COLUMN])
        else str(row[REMARK_TEXT_COLUMN]).strip()
    )

    completed_remark = (
        "" if pd.isna(row[COMPLETED_REMARK_COLUMN])
        else str(row[COMPLETED_REMARK_COLUMN]).strip()
    )

    disb_type = str(row.get("Disb. invoice_y", "")).strip().upper()

    # 🔥 RULE 1: If LOC → auto TPI
    if disb_type.startswith("LOC"):
        return "TPI"

    if status == "draft":
        return excel_remark

    elif status == "completed":
        return completed_remark

    else:
        return excel_remark


exceeded_df["final_remark"] = exceeded_df.apply(resolve_final_remark, axis=1)

print(exceeded_df.columns.tolist())

# ===============================
# 🔥 DEBUG LOC → TPI ISSUE
# ===============================
problem_file = r"C:\Payment Voucher\debug_LOC_problem.xlsx"

problem_rows = exceeded_df[
    exceeded_df['Disb. invoice_x']
    .astype(str)
    .str.upper()
    .str.contains("LOC", na=False)
    &
    (exceeded_df["final_remark"] != "TPI")
]

problem_rows.to_excel(problem_file, index=False)

print(f"Problem file saved to: {problem_file}")
# ===============================

# Validate remarks
exceeded_df["remark_valid"] = exceeded_df["final_remark"].apply(is_valid_remark)

# Mark invalid remarks
exceeded_df["remark_status"] = np.where(
    exceeded_df["remark_valid"],
    "Accepted",
    "Unaccepted Format"
)


# exceeded_df.to_excel(r"C:\Payment Voucher\exceeded_invoices_report_db.xlsx", index=False)

# fallback to Excel issue date if DB date missing
exceeded_df["Create Date"] = exceeded_df["Create Date"].fillna(
    exceeded_df["Registration Date"]
)

exceeded_df["Create Date"] = pd.to_datetime(
    exceeded_df["Create Date"], errors="coerce"
).dt.date

# exceeded_df.to_excel(r"C:\Payment Voucher\exceeded_invoices_report_date.xlsx", index=False)

# # # ensure confirm_date is valid
# exceeded_df = exceeded_df.dropna(
#     subset=["created_at", "confirm_date"]
# )

today = pd.Timestamp.today().normalize()
# today = pd.Timestamp("2026-06-01")

exceeded_df["confirm_date"] = pd.to_datetime(
    exceeded_df["confirm_date"], errors="coerce"
).fillna(today)

exceeded_df["working_days"] = np.busday_count(
    exceeded_df["Create Date"].values.astype("datetime64[D]"),
    exceeded_df["confirm_date"].values.astype("datetime64[D]"),
    holidays=holidays
).astype(int)

exceeded_df["working_days"] = exceeded_df["working_days"].astype(int)

# Late invoices (strict SLA violation)
# exceeded_df["late_invoice"] = (exceeded_df["working_days"] > 4) & (exceeded_df["final_remark"].fillna("").str.strip() == "")
exceeded_df["is_tpi"] = (
    exceeded_df["final_remark"]
    .fillna("")
    .str.strip()
    .str.upper()
    == "TPI"
)

exceeded_df["late_invoice"] = (
    (exceeded_df["working_days"] > 4) &
    (exceeded_df["final_remark"].fillna("").str.strip() == "") &
    (~exceeded_df["is_tpi"])   # 🔥 EXCLUDE TPI
)

exceeded_df["over_4_days"] = exceeded_df["working_days"] > 4
exceeded_df["within_4_days"] = exceeded_df["working_days"] <= 4

print(exceeded_df)

# exceeded_df.to_excel(output_file, index=False)

print(f"Excel file saved to: {output_file}")

def clean_workflow(name):
    if pd.isna(name):
        return None

    name = str(name)

    if name.startswith("MY03_"):
        name = name[5:]

    if name.endswith("_MATCH"):
        name = name[:-6]

    if name in ["FAD_APPR_1", "seecl"]:
        return "FAD"

    if name == "sabri":
        return "KULIM"

    if name == "salehud":
        return "KULOP"

    if name == "FAD_APPR_3":
        return "KUCOP"
    
    if name == "FAD_APPR_2":
        return "PENOP"

    return name

exceeded_df["clean_workflow"] = exceeded_df[WORKFLOW_COLUMN].apply(clean_workflow)

# exceeded_df["exceeded_4_days"] = exceeded_df["working_days"] > 4

# exceeded_df["overdue_days"] = (
#     exceeded_df["working_days"] - 4
# ).clip(lower=0)

# exceeded_df = exceeded_df[exceeded_df["exceeded_4_days"]]

# Group by workflow values
workflow_groups = exceeded_df.groupby("clean_workflow")

print(exceeded_df.groupby(WORKFLOW_COLUMN))

stats_df = exceeded_df[~exceeded_df["is_tpi"]]

department_metrics = stats_df.groupby(WORKFLOW_COLUMN).agg(
    total_invoices_reviewed=("invoice_display", "count"),
    late_invoices=("late_invoice", "sum"),
    highest_delay=("working_days", "max"),
    average_delay=("working_days", "mean")
).reset_index()

department_metrics["average_delay"] = department_metrics["average_delay"].round(2)

# Show unmatched invoices
unmatched = exceeded_df[exceeded_df["_merge"] == "left_only"][
    CONFIRM_INVOICE_COLUMN
]

emails = {}

exclude_keywords = ["MAS"]

EMAIL_CONFIG = {
    "KULSM": {
        "to": ['Logistic@coscon.com','maylow1@coscon.com', 'eevon@coscon.com', 'fuxz@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULEQ": {
        "to": ['cas@coscon.com','hamaina@coscon.com','lingsy@coscon.com','midfird@coscon.com', 'catherin@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_3": {
        "to": ['kattang@coscon.com','siuwyin@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULIM": {
        "to": ['sabri@coscon.com','teohls@coscon.com', 'jesstan@coscon.com', 'chuael@coscon.com', 'carolng@coscon.com', 'jimooi@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULOP": {
        "to": ['ops_admin@coscon.com', 'sahak@coscon.com', 'jimooi@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULCS": {
        "to": ['leekf@coscon.com', 'yapwm@coscon.com', 'fuxz@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },    
    "PENOP": {
        "to": ['penoperation@coscon.com', 'ngyy@coscon.com', 'neohcp@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "PSGOP": {
        "to": ['pguoperation@coscon.com', 'vinchan@coscon.com'],
        "cc": ['limsy@coscon.com','ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_1": {
        "to": ['seecl@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD_APPR_2": {
        "to": ['ngyy@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KUCOP": {
        "to": ['kattang@coscon.com','siuwyin@coscon.com','elchong@coscon.com', 'jimooi@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "seecl": {
        "to": ['seecl@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','chiamkx@coscon.com']
    },
    "sabri": {
        "to": ['carolng@coscon.com','teohls@coscon.com','jesstan@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "KULEX": {
        "to": ['teohls@coscon.com', 'jesstan@coscon.com', 'carolng@coscon.com', 'jimooi@coscon.com','roslaini@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "salehud": {
        "to": ['ops_admin@coscon.com', 'sahak@coscon.com', 'jimooi@coscon.com'],
        "cc": ['limsy@coscon.com', 'ngyyang@coscon.com', 'zhangxi6@coscon.com', 'lamml@coscon.com','seecl@coscon.com','chiamkx@coscon.com']
    },
    "FAD": {
        "to": ['seecl@coscon.com'],
        "cc": ['ngyyang@coscon.com','limsy@coscon.com','lamml@coscon.com']
    }

    # keep adding as needed…
}


for clean_workflow_name, group in workflow_groups:

    # Skip if workflow_name contains any exclude keyword
    if any(keyword in clean_workflow_name for keyword in exclude_keywords):
        print(f"Skipping workflow: {clean_workflow_name}")
        continue

    group_no_tpi = group[~group["is_tpi"]]

    total_invoices = len(group)          # 🔥 include TPI
    normal_invoices = len(group_no_tpi)  # optional, if you still need it
    tpi_count = group["is_tpi"].sum()

    late_invoices = (
        (group_no_tpi["working_days"] > 4) &
        (group_no_tpi["final_remark"].fillna("").str.strip() == "")
    ).sum()

    total_with_remark = (
        group["final_remark"]
        .fillna("")
        .str.strip()
        .ne("")
        .sum()
    )

    highest_delay = (
        int(group_no_tpi["working_days"].max())
        if not group_no_tpi.empty else 0
    )
    invalid_remarks = (~group["remark_valid"]).sum()

    within_sla = (group["working_days"] <= 4).sum()
    sla_percentage = round(((late_invoices + invalid_remarks) / normal_invoices) * 100, 2) if total_invoices else 0


    IndexNo = 1
    email_body = f"""
        <p><b>TO ({clean_workflow_name}) DEPARTMENT </b></p>
        <p>Dear Management Team,</p>
        <p>Please find attached the <b>RPA Monthly Invoice Report for June 2026</b>, which provides an overview of invoice processing performance 
        and highlights invoices that exceeded the <span style="color: red"><b>4 working day SLA</b></span> (<b>measured from Received Date to Distribute Date</b>).</p>
        <p></p>   
        <p></p>
        <table border="1" cellpadding="5" style="border-collapse: collapse;">
        <tr>
            <th style="background-color:#FFF8DC">No</th>
            <th style="width:85px;background-color:#FFF8DC">Invoice Date</th>
            <th style="background-color:#FFF8DC">Invoice No</th>
            <th style="background-color:#FFF8DC">Currency</th>
            <th style="background-color:#FFF8DC">Invoice Amount</th>
            <th style="color: red;background-color:#FFF8DC">Total Working Days</th>
            <th style="width:85px;background-color:#FFF8DC">CBS-VIM Creation Date</th>
            <th style="width:85px;background-color:#FFF8DC">CBS-VIM Confirm Date</th>
            <th style="color: red;background-color:#FFF8DC">Invoice Remark</th>
        </tr>
    """

    group = group.sort_values(
        by=["working_days", "invoice_display"],
        ascending=[False, True]
    )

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


    for _, row in group.iterrows():
        working_days = int(row["working_days"])
        remark = "" if pd.isna(row["final_remark"]) else row["final_remark"]
        amount = row["Invoice Total Amount"]

        # print(amount)

        # print(row["created_at"])

        amount_display = (
            f"{amount:,.2f}"
            if pd.notna(amount)
            else "0.00"
        )

        create_date_display = (
            row["Create Date"].strftime("%Y-%m-%d")
            if pd.notna(row["Create Date"])
            else ""
        )

        confirm_date_display = (
            "Pending"
            if pd.isna(row[CONFIRM_TIME_COLUMN])
            else row[CONFIRM_TIME_COLUMN].strftime("%Y-%m-%d")
        )
        confirm_display = (
            "Pending"
            if pd.isna(row[CONFIRM_TIME_COLUMN])
            else row[CONFIRM_TIME_COLUMN]
        )

        # --- color logic ---
        remark_valid = row["remark_valid"]

        if not remark_valid:
            color = "orange"   # Invalid format
        elif working_days > 4 and remark.strip() == "":
            color = "red"      # Late without remark
        elif working_days <= 4:
            color = "black"
        else:
            color = "blue"
        remark = "" if pd.isna(row["final_remark"]) else row["final_remark"]
        email_body += f"""
            <tr>
                <td style="text-align:center;">{IndexNo}</td>
                <td style="text-align:center;">{row["issue_date"]}</td>
                <td>{row["invoice_display"]}</td>
                <td style="text-align:center;">{row['Invoice Curr.']}</td>
                <td style="text-align:right;">
                    {format_amount(row['Invoice Total Amount'])}
                </td>

                <td style="color:{color}; text-align:center;">
                   {working_days}
                </td>
                <td style="text-align:center;">{create_date_display}</td>
                <td style="text-align:center;">{confirm_date_display}</td>
                <td>
                    <span style="color: {'orange' if not remark_valid else 'blue'};">
                        {remark if remark_valid else remark + " (UNACCEPTED FORMAT)"}
                    </span>
                </td>
            </tr>
        """
        IndexNo += 1

    email_body += f"""
        </table>
        <br/>
        <p><b>Total Invoices: {total_invoices} (Including TPI LOC invoices)</b></p>
        <p><b>Total TPI (LOC) Invoices: <span style="color:gray;">{tpi_count}</span></b></p>
        <p><b>Total Invoices Reviewed: {normal_invoices}</b></p>
        <p><b>Invoices with Remark: <span style="color:blue;">{total_with_remark}</span></b></p>
        <p><b>Invalid Remark Format: <span style="color:orange;">{invalid_remarks}</span></b></p>
        <p><b>Late Invoices (>4 days): <span style="color:red;">{late_invoices}</span></b></p>
        <p><b>Highest Delay: <span style="color:green;">{highest_delay} days</span></b></p>
        <p><b>Failed Percentage: <span style="color:purple;">{sla_percentage}% (formula: (Late Invoices + Invalid Remark Format)/ Total Invoices Reviewed * 100)</span></b></p>
        <p><b><span style="color:red;">Please take note that any invoices with an invalid remark format will be considered failed. Kindly follow the given format as stated in the email.</span></b></p>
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
# to_emails = ["lamml@coscon.com","seecl@coscon.com","limsy@coscon.com"]
# to_emails = "ngyyang@coscon.com"
# cc_emails = "ngyyang@coscon.com"
attachment_paths = []  # Optional

for clean_workflow_name, email_body in emails.items():


    config = EMAIL_CONFIG.get(clean_workflow_name)


    subject = f"RPA Monthly Invoice Report - June 2026 {clean_workflow_name}"

    if not email_body.strip():
        print(f"No data to send for workflow: {clean_workflow_name}")
        continue

    # print(clean_workflow_name)
    print(clean_workflow_name)

    to_emails = config["to"]
    cc_emails = config["cc"]

    # if clean_workflow_name != "FAD":

    send_email(subject, email_body, to_emails, from_address, password, smtp_server, smtp_port, attachment_paths, cc_emails)

