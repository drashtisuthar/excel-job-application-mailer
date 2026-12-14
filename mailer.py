import os
import re
import ssl
import time
import smtplib
from email.message import EmailMessage
from openpyxl import load_workbook


# ==========================================
# CONFIGURATION
# ==========================================

EXCEL_FILE = os.getenv("EXCEL_FILE", "jobs.xlsx")
SHEET_NAME = None  # None = Active worksheet

# Excel header names (matched case-insensitively)
COMPANY_HEADER = "company name"
EMAIL_HEADER = "email-id"
REMARKS_HEADER = "remarks"
STATUS_HEADER = "apply status"

# Gmail details (set via environment variables)
SENDER_EMAIL = os.getenv("GMAIL_USER", "")
SENDER_PASSWORD = os.getenv("GMAIL_APP_PASSWORD", "")

SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 465

# Resume file
RESUME_PATH = os.getenv("RESUME_PATH", "resume.pdf")

# Safety & execution settings
DRY_RUN = True  # Set to False when ready to send real emails
SKIP_NO_JOB_REMARKS = False
EMAIL_DELAY = 5


# ==========================================
# EMAIL CONTENT
# ==========================================

SUBJECT = "Application for Python Developer Position - Your Name"

EMAIL_BODY = """Dear Hiring Team,

I hope you are doing well.

I am writing to express my interest in Python Developer opportunities at your organization.

I have 3+ years of professional experience in Python development, with a strong focus on web scraping, data extraction, data processing, and automation. My experience includes working with web data, handling data pipelines, and transforming raw data into structured and meaningful information.

I am looking for an opportunity to apply my technical skills, contribute to data-driven projects, and further enhance my expertise in Python and data technologies.

Please find my resume attached for your consideration. I would appreciate the opportunity to discuss any suitable openings at your organization.

Thank you for your time and consideration.

Thanks & Best regards,
Your Name
"""


# ==========================================
# LOAD EXCEL FILE
# ==========================================

def connect_excel():
    if not os.path.isfile(EXCEL_FILE):
        raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")

    workbook = load_workbook(EXCEL_FILE)

    if SHEET_NAME:
        if SHEET_NAME not in workbook.sheetnames:
            raise ValueError(f"Worksheet not found: {SHEET_NAME}")
        worksheet = workbook[SHEET_NAME]
    else:
        worksheet = workbook.active

    return workbook, worksheet


# ==========================================
# EMAIL VALIDATION
# ==========================================

def extract_emails(email_text):
    if not email_text:
        return []

    emails = re.findall(
        r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}",
        str(email_text),
    )
    return list(dict.fromkeys(emails))


# ==========================================
# SEND APPLICATION EMAIL
# ==========================================

def send_application_email(receiver_email, company_name):
    message = EmailMessage()
    message["Subject"] = SUBJECT
    message["From"] = SENDER_EMAIL
    message["To"] = receiver_email
    message.set_content(EMAIL_BODY)

    if not os.path.isfile(RESUME_PATH):
        raise FileNotFoundError(f"Resume not found: {RESUME_PATH}")

    with open(RESUME_PATH, "rb") as file:
        message.add_attachment(
            file.read(),
            maintype="application",
            subtype="pdf",
            filename=os.path.basename(RESUME_PATH),
        )

    if DRY_RUN:
        print(f"[TEST MODE] Would send email to: {receiver_email}")
        return True

    if not SENDER_EMAIL or not SENDER_PASSWORD:
        raise ValueError(
            "Missing GMAIL_USER or GMAIL_APP_PASSWORD environment variables."
        )

    max_retries = 3

    for attempt in range(1, max_retries + 1):
        try:
            print(f"Connecting to Gmail (Attempt {attempt}/{max_retries})...")
            context = ssl.create_default_context()

            with smtplib.SMTP_SSL(
                SMTP_SERVER, SMTP_PORT, context=context, timeout=30
            ) as server:
                server.ehlo()
                server.login(SENDER_EMAIL, SENDER_PASSWORD)
                server.send_message(message)

            print(f"Email sent successfully to: {receiver_email}")
            return True

        except (smtplib.SMTPException, OSError, ssl.SSLError) as error:
            print(f"Attempt {attempt} failed: {error}")
            if attempt < max_retries:
                time.sleep(5 * attempt)
            else:
                raise ConnectionError(
                    f"Unable to send email to {receiver_email} after "
                    f"{max_retries} attempts: {error}"
                ) from error


# ==========================================
# UPDATE EXCEL APPLY STATUS
# ==========================================

def update_apply_status(workbook, worksheet, row_number, status_column):
    worksheet.cell(row=row_number, column=status_column).value = "Done"
    workbook.save(EXCEL_FILE)
    print(f"Apply Status updated to Done (Row: {row_number})")


# ==========================================
# MAIN AUTOMATION
# ==========================================

def main():
    print("\nConnecting to Excel file...")
    workbook, worksheet = connect_excel()
    print("Excel connected successfully!")

    headers = [
        str(cell.value).strip().lower() if cell.value is not None else ""
        for cell in worksheet[1]
    ]

    required_columns = [
        COMPANY_HEADER,
        EMAIL_HEADER,
        REMARKS_HEADER,
        STATUS_HEADER,
    ]

    for column in required_columns:
        if column not in headers:
            raise ValueError(f"Missing required column: {column}")

    company_col = headers.index(COMPANY_HEADER) + 1
    email_col = headers.index(EMAIL_HEADER) + 1
    remarks_col = headers.index(REMARKS_HEADER) + 1
    status_col = headers.index(STATUS_HEADER) + 1

    print(f"Total records: {worksheet.max_row - 1}")

    total_sent = 0
    total_skipped = 0
    total_failed = 0
    total_status_failed = 0

    for row_number in range(2, worksheet.max_row + 1):
        company_name = str(worksheet.cell(row_number, company_col).value or "").strip()
        email_text = str(worksheet.cell(row_number, email_col).value or "").strip()
        remarks = str(worksheet.cell(row_number, remarks_col).value or "").strip()
        apply_status = str(worksheet.cell(row_number, status_col).value or "").strip()

        if not email_text:
            print(f"Skipping {company_name}: No email ID")
            total_skipped += 1
            continue

        if apply_status:
            print(f"Skipping {company_name}: Already processed ({apply_status})")
            total_skipped += 1
            continue

        if SKIP_NO_JOB_REMARKS and "no job available" in remarks.lower():
            print(f"Skipping {company_name}: No job available")
            total_skipped += 1
            continue

        receiver_emails = extract_emails(email_text)
        if not receiver_emails:
            print(f"Skipping {company_name}: Invalid email address")
            total_skipped += 1
            continue

        print("\n" + "=" * 50)
        print(f"Row Number: {row_number}")
        print(f"Company: {company_name}")
        print(f"Recipients: {receiver_emails}")
        print(f"Remarks: {remarks}")
        print("=" * 50)

        all_successful = True

        for receiver in receiver_emails:
            try:
                send_application_email(receiver, company_name)
                time.sleep(EMAIL_DELAY)
            except Exception as error:
                print(f"Failed to send email to {receiver}: {error}")
                all_successful = False
                total_failed += 1

        if all_successful:
            if not DRY_RUN:
                try:
                    update_apply_status(workbook, worksheet, row_number, status_col)
                    total_sent += 1
                except Exception as error:
                    print(
                        f"Email sent but status update failed for "
                        f"{company_name}: {error}"
                    )
                    total_status_failed += 1
            else:
                print(f"[TEST MODE] Would update row {row_number} to Done")
                total_sent += 1

        print("\nWaiting before next company...")
        time.sleep(EMAIL_DELAY)

    print("\n" + "=" * 50)
    print("FINAL AUTOMATION SUMMARY")
    print("=" * 50)
    print(f"Successfully processed: {total_sent}")
    print(f"Skipped companies: {total_skipped}")
    print(f"Failed email deliveries: {total_failed}")
    print(f"Failed status updates: {total_status_failed}")

    if DRY_RUN:
        print("\nTEST MODE ENABLED — No emails sent or spreadsheet rows modified.")

    print("\nAutomation completed successfully!")
    workbook.close()


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print(f"\nAutomation error: {error}")