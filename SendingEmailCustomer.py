import os
import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.base import MIMEBase
from email import encoders
import smtplib
import time
from datetime import datetime

# SENT_RECIPIENTS_FILE = f"C:\\Your\\Preferred\\Directory\\sent_recipients_{datetime.now().strftime('%Y-%m-%d')}.txt"
SENT_RECIPIENTS_FILE = f"sent_recipients.txt"
# File path for the local image
local_image_path = "C:\\Users\\ngyyang\\Desktop\\ExcelCombination\\Email Pic\\img1.png"
local_image_path2 = "C:\\Users\\ngyyang\\Desktop\\ExcelCombination\\Email Pic\\img2.png"

# Load the email list from an Excel file
def load_email_list(file_path_1, file_path_2):
    df1_sheets = pd.read_excel(file_path_1, sheet_name=None)
    sap_ids_combined = pd.concat(df1_sheets.values(), ignore_index=True)
    df2 = pd.read_excel(file_path_2)

    # Convert IDs to string for merging
    sap_ids_combined['SAP ID'] = sap_ids_combined['SAP ID'].astype(str)
    df2['SAP_ID'] = df2['CUST_CDE'].astype(str)

    # Merge the combined SAP IDs with the email DataFrame based on SAP ID
    merged_df = pd.merge(sap_ids_combined, df2, left_on='SAP ID', right_on='SAP_ID')

    # Extract and flatten email list
    email_list = merged_df['CONTACT_EMAIL'].dropna().tolist()  # Drop NaN and convert to list
    print(email_list)
    return [email for emails in email_list for email in emails.split(';')]  # Split and flatten

def get_sent_recipients(filename=SENT_RECIPIENTS_FILE):
    """Read the file that contains email addresses of recipients who already received the email."""
    if os.path.exists(filename):
        with open(filename, 'r') as f:
            sent_recipients = set(f.read().splitlines())
    else:
        sent_recipients = set()
    return sent_recipients

def mark_as_sent(recipient, filename='sent_recipients.txt'):
    """Mark the recipient as sent by appending their email to the file."""
    with open(filename, 'a') as f:
        f.write(f"{recipient}\n")

# Send emails in batches
def send_emails(email_list, sender_email, sender_password, smtp_server='mail.coscon.com', smtp_port=587, batch_size=50):
    email_body = """
    <p>Dear Valued Customer,</p>
    <p>Greetings from COSCO SHIPPING LINES MALAYSIA!</p>
    <p>We’re thrilled to announce the launch of OCEAN Alliance DAY9 Products in 2025.</p>
    <p>This new iteration represents our unwavering commitment to delivering enhanced value and support for our customers.</p>
    <p><img src="cid:embedded_image" alt="Embedded Image"></p>
    <p>Key highlights include:</p>
    <p>✅Enhanced Frequency and Expanded Reach across 8 trades, 41 loops, and 520+ direct port pairs </p>
    <p>✅Leveraging Iterative Product Development </p>
    <p>✅Delivering Unwavering Customer Trust and Support </p>
    <p>✅Ensuring Stable Global Supply Chain </p>
    <p>✅Driving Prosperity in Global Trade</p>
    <p>As a leading global shipping and logistics provider, we remain steadfast in our mission to grow alongside our customers. We're excited to embark on this new chapter with you!</p>
    <p>Please reach out to your COSCO representative to learn more. We look forward to continuing to serve you and contributing to your business success!</p>
    <p>Scan the QR to download the full PDF file of OCEAN Alliance DAY9 Products.</p>
    <p><img src="cid:embedded_image2" alt="Embedded Image 2"></p>
    <p></p>
    <p>This is an automatically generated email. Please do not reply to this email.</p>
    """

    # Get the list of recipients who have already received the email
    sent_recipients = get_sent_recipients()

    # Set up the SMTP server
    server = smtplib.SMTP(smtp_server, smtp_port)  # Update with your SMTP server
    server.starttls()
    server.login(sender_email, sender_password)

    # Process emails in batches
    for i in range(0, len(email_list), batch_size):
        batch = email_list[i:i + batch_size]
        for recipient in batch:
            # Skip 'nan' values or any empty values
            if pd.isna(recipient) or recipient.strip() == '':
                continue

            if recipient in sent_recipients:
                print(f"Skipping {recipient}, already sent the email.")
                continue  # Skip if the recipient has already received the email

            # Split emails separated by semicolon into a list
            recipients = recipient.split(';')  # split by semicolon

            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = ', '.join(recipients)  # Join all recipients with a comma
            msg['Subject'] = '[DO NOT REPLY] Weekly Update: COSCO Space Availability – Book Your Shipments Today!'

            # Add body to email
            msg.attach(MIMEText(email_body, 'html'))

            # Attach the image
            with open(local_image_path, 'rb') as img:
                mime_img = MIMEImage(img.read())
                mime_img.add_header('Content-ID', '<embedded_image>')
                mime_img.add_header('Content-Disposition', 'inline', filename="image.jpg")
                msg.attach(mime_img)

            # Attach the second image
            with open(local_image_path2, 'rb') as img2:
                mime_img2 = MIMEImage(img2.read())
                mime_img2.add_header('Content-ID', '<embedded_image2>')
                mime_img2.add_header('Content-Disposition', 'inline', filename="image2.jpg")
                msg.attach(mime_img2)

            # # Attach files from the specified directory
            # attachment_directory = r'X:\KUL\Sales & Marketing Department\MYS_ADS\Space Forecast File'
            # attachment_paths = [os.path.join(attachment_directory, f) for f in os.listdir(attachment_directory) if f.endswith('.pdf')]
            # for attachment_path in attachment_paths:
            #     if attachment_path:
            #         try:
            #             with open(attachment_path, "rb") as attachment:
            #                 part = MIMEBase('application', 'octet-stream')
            #                 part.set_payload(attachment.read())
            #                 encoders.encode_base64(part)
            #                 part.add_header('Content-Disposition', f"attachment; filename={os.path.basename(attachment_path)}")
            #                 msg.attach(part)
            #         except Exception as e:
            #             print(f"Failed to attach file {attachment_path}. Error: {e}")

            try:
                server.send_message(msg)
                print(f'Email sent to {recipient.strip()}')
                mark_as_sent(recipient)  # Mark recipient as sent
            except Exception as e:
                print(f'Failed to send email to {recipient.strip()}: {e}')
                # Stop the whole process if sending fails
                # server.quit()  # Quit the current session
                print("Attempting to reconnect...")
                time.sleep(5)  # Wait before reconnecting
                try:
                    server = smtplib.SMTP(smtp_server, smtp_port)  # Example: reconnect to your SMTP server
                    server.starttls()  # Re-login
                    server.login(sender_email, sender_password) 
                except Exception as reconnect_error:
                    print(f"Failed to reconnect to the server: {reconnect_error}")
                    break  # If reconnecting fails, break the loop

                continue  # Continue with the next recipient after reconnecting

    server.quit()

# Main function
if __name__ == '__main__':
    file_path_1 = r'X:\KUL\Sales & Marketing Department\MYS_ADS\Customer List\MYS Customer List - Combine.xlsx'  # Path to the Excel file with multiple sheets
    file_path_2 = r'X:\KUL\Sales & Marketing Department\MYS_ADS\Customer List\MY03cust_email.xlsx'                     # Path to the Excel file with SAP IDs and Emails
    sender_email = 'mys_ads@coscon.com'
    sender_password = 'Malay20250113#'

    email_list = load_email_list(file_path_1, file_path_2)
    send_emails(email_list, sender_email, sender_password)
