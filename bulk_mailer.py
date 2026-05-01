import os
import smtplib
import pandas as pd
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from dotenv import load_dotenv

# Load credentials from .env file
load_dotenv()
EMAIL_USER = os.getenv('GMAIL_USER')
EMAIL_PASS = os.getenv('GMAIL_PASS')

def send_bulk_emails(excel_file):
    if not EMAIL_USER or not EMAIL_PASS:
        print("Error: GMAIL_USER or GMAIL_PASS not found in .env file.")
        return

    try:
        df = pd.read_excel(excel_file)
        # Ensure 'Status' column exists and is of object/string type to avoid dtype errors
        if 'Status' not in df.columns:
            df['Status'] = ""
        df['Status'] = df['Status'].astype(object)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    # Check if necessary columns exist
    required_columns = ['Email', 'Name', 'Amount', 'Due Date']
    if not all(col in df.columns for col in required_columns):
        print(f"Error: Excel file must contain columns: {required_columns}")
        return

    # Initialize SMTP server
    try:
        server = smtplib.SMTP_SSL('smtp.gmail.com', 465)
        server.login(EMAIL_USER, EMAIL_PASS)
    except Exception as e:
        print(f"Failed to connect to Gmail SMTP: {e}")
        return

    # Load email template
    try:
        with open('email_template.txt', 'r') as f:
            template_content = f.read()
    except Exception as e:
        print(f"Error reading email_template.txt: {e}")
        return

    for index, row in df.iterrows():
        # Skip if already sent
        if row.get('Status') == 'Sent':
            continue

        recipient_email = row['Email']
        
        # Prepare data for formatting (handle potential NaN/missing values)
        data = {
            'Name': str(row['Name']),
            'Amount': str(row['Amount']),
            'Due Date': str(row['Due Date'])
        }

        # Format the template with row data
        try:
            personalized_content = template_content.format(**data)
        except KeyError as e:
            print(f"Error: Missing placeholder {e} in email_template.txt")
            continue

        # Separate Subject from Body
        if personalized_content.startswith("Subject:"):
            subject, body = personalized_content.split("\n", 1)
            subject = subject.replace("Subject:", "").strip()
        else:
            subject = f"Payment Reminder for {data['Name']}"
            body = personalized_content

        msg = MIMEMultipart()
        msg['From'] = EMAIL_USER
        msg['To'] = recipient_email
        msg['Subject'] = subject
        msg.attach(MIMEText(body.strip(), 'plain'))

        try:
            server.send_message(msg)
            print(f"Successfully sent email to {recipient_email}")
            df.at[index, 'Status'] = 'Sent'
        except Exception as e:
            print(f"Failed to send email to {recipient_email}: {e}")

    # Close SMTP server
    server.quit()

    # Save progress back to Excel
    df.to_excel(excel_file, index=False)
    print("Excel file updated with 'Sent' status.")

if __name__ == "__main__":
    send_bulk_emails('bulk_email_data.xlsx')
