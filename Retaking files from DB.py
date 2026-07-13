import os
import shutil
import sqlite3
import zipfile
from datetime import datetime
import smtplib
from email.message import EmailMessage
import math

# === CONFIG ===
base_folder = r"X:\RPA_DJO\1.TODO"
output_folder = r"C:\Testing"
db_path = r"R:\DJO_DATABASE\jo_tracker.2024.db"

# departments = ["KULEQ", "KULIM", "PENOP", "KUCOP", "KULCS", "KULEX", "KULIM", "KULOP", "KULSM", "PSGOP"]
departments = ["KULEQ", "KULIM", "KULCS", "KULEX", "KULIM", "KULOP", "KULSM", "PSGOP"]

MAX_ZIP_SIZE_MB = 25  # limit per zip file
MAX_ZIP_SIZE_BYTES = MAX_ZIP_SIZE_MB * 1024 * 1024

# Email settings
MAX_EMAIL_SIZE_MB = 20  # Gmail/Outlook limit
SMTP_SERVER = "mail.coscon.com"   # e.g., Outlook / Office 365
SMTP_PORT = 587
SENDER_EMAIL = "mysnoreply@coscon.com"
SENDER_PASSWORD = "RPA#250825#"    # ⚠️ Use app password or environment variable instead
RECIPIENT_EMAIL = "recipient@company.com"

# Whether to zip all copied files
create_zip = True  
send_email = True

def safe_folder_name(name):
    return str(name).strip().replace("..", "").replace("/", "_").replace("\\", "_")

def build_todo_path(vendor, folder_str):
    """Convert 2025_202504_20250426 → X:\RPA_DJO\1.TODO\Vendor\2025\202504\20250426"""
    parts = folder_str.split("_")
    return os.path.join(base_folder, safe_folder_name(vendor), *parts)

def send_email_with_attachment(subject, body, attachment_path, recipient):
    """Send an email with attachment."""

    # recipient= "ocr.MY03.prod@coscon.com"
    recipient= "ocr.MY03.prod@coscon.com"

    msg = EmailMessage()
    msg["From"] = SENDER_EMAIL
    msg["To"] = recipient
    msg["Subject"] = subject
    msg.set_content(body)

    # Attach the file
    with open(attachment_path, "rb") as f:
        file_data = f.read()
        file_name = os.path.basename(attachment_path)
    msg.add_attachment(file_data, maintype="application", subtype="zip", filename=file_name)

    # Send via SMTP
    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as smtp:
        smtp.starttls()
        smtp.login(SENDER_EMAIL, SENDER_PASSWORD)
        smtp.send_message(msg)
        print(f"📧 Email sent to {recipient} with {file_name}")

def create_split_zips(files, base_name, output_folder, max_size_mb=20):
    """
    Create multiple ZIP files, each under `max_size_mb` MB.
    Returns a list of ZIP file paths.
    """
    zip_paths = []
    current_zip_index = 1
    current_zip_path = os.path.join(output_folder, f"{base_name}_part{current_zip_index}.zip")
    zipf = zipfile.ZipFile(current_zip_path, 'w', zipfile.ZIP_DEFLATED)
    current_size = 0

    for file in files:
        file_size_mb = os.path.getsize(file) / (1024 * 1024)
        
        # If adding this file exceeds the max limit → start a new ZIP
        if current_size + file_size_mb > max_size_mb:
            zipf.close()
            zip_paths.append(current_zip_path)
            current_zip_index += 1
            current_zip_path = os.path.join(output_folder, f"{base_name}_part{current_zip_index}.zip")
            zipf = zipfile.ZipFile(current_zip_path, 'w', zipfile.ZIP_DEFLATED)
            current_size = 0

        zipf.write(file, os.path.basename(file))
        current_size += file_size_mb

    # finalize the last zip
    zipf.close()
    zip_paths.append(current_zip_path)
    
    for z in zip_paths:
        print(f"📦 Created {z} ({os.path.getsize(z) / (1024*1024):.2f} MB)")
    
    return zip_paths

def send_pdfs_in_batches(pdf_files, dept):
    """
    Sends PDFs directly as email attachments, splitting into multiple emails
    if total attachment size exceeds MAX_EMAIL_SIZE_MB.
    """
    batch = []
    batch_size = 0
    email_part = 1
    sent_count = 0

    for pdf in pdf_files:
        file_size_mb = os.path.getsize(pdf) / (1024 * 1024)

        # If adding this file exceeds the max email size, send current batch
        if batch and (batch_size + file_size_mb > MAX_EMAIL_SIZE_MB):
            send_email_with_pdfs(batch, dept, email_part)
            sent_count += 1
            batch = []
            batch_size = 0
            email_part += 1

        batch.append(pdf)
        batch_size += file_size_mb

    # Send the last batch
    if batch:
        send_email_with_pdfs(batch, dept, email_part)
        sent_count += 1

    print(f"\n📨 Sent {sent_count} email(s) for department {dept}.\n")


def send_email_with_pdfs(pdf_files, dept, part_no):
    """
    Builds and sends a single email with PDF attachments.
    """

    RECIPIENT_EMAIL= 'ocr.MY03.prod@coscon.com'

    msg = EmailMessage()
    msg["From"] = SENDER_EMAIL
    msg["To"] = RECIPIENT_EMAIL
    msg["Subject"] = f"[AUTO] {dept} Pending Invoices (Part {part_no}) - {datetime.now().strftime('%Y-%m-%d')}"
    
    msg.set_content(
        f"Dear Team,\n\n"
        f"Please find attached Part {part_no} of the pending invoices for department {dept}.\n"
        f"Total attachments: {len(pdf_files)}.\n\n"
        f"Best regards,\nRPA Bot"
    )

    for pdf_path in pdf_files:
        with open(pdf_path, "rb") as f:
            pdf_data = f.read()
        msg.add_attachment(pdf_data, maintype="application", subtype="pdf", filename=os.path.basename(pdf_path))

    total_size = sum(os.path.getsize(f) for f in pdf_files) / (1024 * 1024)
    print(f"📧 Sending {len(pdf_files)} file(s), total {total_size:.2f} MB for {dept} (Part {part_no})...")

    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as smtp:
            smtp.starttls()
            smtp.login(SENDER_EMAIL, SENDER_PASSWORD)
            smtp.send_message(msg)
        print(f"✅ Email sent successfully for {dept} (Part {part_no})")
    except Exception as e:
        print(f"⚠️ Failed to send email for {dept} (Part {part_no}): {e}")

# === DB CONNECTION ===
conn = sqlite3.connect(db_path)
cursor = conn.cursor()

# === LOOP THROUGH EACH DEPARTMENT ===
for dept in departments:
    print(f"\n🔹 Processing department: {dept}")

    cursor.execute("""
        SELECT vendor, folder_path, invoice_no, invoice_date, invoice_amount 
        FROM invoices 
        WHERE work_status='pending' AND department=?
    """, (dept,))
    rows = cursor.fetchall()

    if not rows:
        print(f"⚠️ No pending records for {dept}.")
        continue

    # === CREATE OUTPUT FOLDER (per department + date) ===
    dept_folder = os.path.join(output_folder, f"{dept}_{datetime.now().strftime('%Y%m%d')}")
    os.makedirs(dept_folder, exist_ok=True)

    copied_files = []

    # === MAIN LOOP ===
    for vendor, file_path_db, invoice_no, invoice_date, invoice_amt in rows:
        if not file_path_db:
            print(f"⚠️ Skipping missing path for {invoice_no}")
            continue

        folder_path = build_todo_path(vendor, file_path_db)
        if not os.path.isdir(folder_path):
            print(f"⚠️ Folder not found: {folder_path}")
            continue

        # 🧩 Build expected PDF prefix
        invoice_date_str = str(invoice_date).replace("-", "")

        # Ensure invoice amount has exactly 2 decimal places
        try:
            amt_value = float(invoice_amt)
            invoice_amt_str = f"{amt_value:.2f}"  # e.g. 320.0 → "320.00"
        except:
            invoice_amt_str = str(invoice_amt).strip()

        expected_prefix = f"{invoice_no}~{invoice_date_str}~MYR{invoice_amt_str}"
        expected_prefix_lower = expected_prefix.lower()

        found = False
        for root, _, files in os.walk(folder_path):
            for f in files:
                if f.lower().endswith(".pdf") and f.lower().startswith(expected_prefix_lower):
                    src = os.path.join(root, f)
                    dest = os.path.join(dept_folder, f)

                    # ✅ Skip if already copied (avoid duplicates like _1, _2)
                    if any(os.path.basename(copied).lower() == f.lower() for copied in copied_files):
                        print(f"⚠️ Skipped duplicate file: {f}")
                        continue

                    # ✅ Skip if file already exists in folder
                    if os.path.exists(dest):
                        print(f"⚠️ File already exists, skipping: {dest}")
                        continue

                    shutil.copy2(src, dest)
                    copied_files.append(dest)
                    print(f"✅ Copied: {src} → {dest}")
                    found = True
                    break
            if found:
                break

        if not found:
            print(f"❌ Not found: {expected_prefix}")

    # === ZIP FILES (per department) ===
    # if create_zip and copied_files:
    #     zip_base = f"{dept}_{datetime.now().strftime('%Y%m%d')}"
    #     zip_parts = create_split_zips(copied_files, zip_base, output_folder)

    #     # === Send each part separately ===
    #     for i, zip_path in enumerate(zip_parts, start=1):
    #         subject = f"[AUTO] {dept} Pending Invoices (Part {i}) - {datetime.now().strftime('%Y-%m-%d')}"
    #         body = (
    #             f"Dear Team,\n\n"
    #             f"Please find attached Part {i} of the pending invoices for department {dept}.\n\n"
    #             f"Total ZIPs created: {len(zip_parts)}\n\n"
    #             f"Best regards,\nRPA Bot"
    #         )

    #         try:
    #             send_email_with_attachment(subject, body, zip_path, RECIPIENT_EMAIL)
    #             print(f"📧 Email sent successfully for {zip_path}")
    #         except Exception as e:
    #             print(f"⚠️ Failed to send email for {zip_path}: {e}")
    # else:
    #     print(f"ℹ️ No files copied or zipping disabled for {dept}.")
    if copied_files:
        send_pdfs_in_batches(copied_files, dept)
        # print("Completed")
    else:
        print(f"ℹ️ No files found for department {dept}.")

# === CLEANUP ===
conn.close()
print("\n✅ All departments processed.")