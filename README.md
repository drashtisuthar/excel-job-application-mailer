# Excel Job Application Mailer

A Python automation script that reads target companies and contact emails from an Excel spreadsheet, sends job application emails with a PDF resume attached via Gmail SMTP over SSL, and updates the application status back in the workbook.

## Features

- **Excel-Driven Outreach:** Reads company names, email addresses, remarks, and apply status from an `.xlsx` file using `openpyxl`.
- **Email Extraction & Deduplication:** Extracts valid email addresses from cells using regular expressions while preserving order and removing duplicates.
- **Resume Attachment:** Attaches a PDF resume automatically to outgoing application emails.
- **Safe Testing (`DRY_RUN`):** Simulates email sending and spreadsheet updates without dispatching emails or modifying rows.
- **Retry & Rate-Limit Handling:** Retries transient SMTP/network/SSL errors with backoff and pauses between recipients and companies.
- **Status Tracking & Resume-Friendly Skips:** Marks processed rows as `Done` in Excel and skips rows that already have a status, lack an email ID, or match optional remarks filters.

## Project Structure

```text
excel-job-application-mailer/
├── mailer.py          # Main automation script
├── .gitignore         # Excludes credentials, spreadsheets, and PDFs
└── README.md          # Project documentation
```

## Prerequisites

- **Python 3.9+**
- **`openpyxl`** (`pip install openpyxl`)
- A **Gmail account** with **2-Step Verification** enabled and a **16-character Gmail App Password**

## Excel Workbook Format

Row 1 must contain the following column headers (matched case-insensitively):

| `company name` | `email-id` | `remarks` | `apply status` |
| :--- | :--- | :--- | :--- |
| Example Tech | `careers@example.com, hr@example.com` | Python backend | |
| Another Corp | `jobs@another.io` | No job available | Done |

- **`company name`**: Target company name logged during execution.
- **`email-id`**: One or more recipient email addresses (separated by commas, spaces, or newlines).
- **`remarks`**: Optional notes; rows containing `"no job available"` are skipped when `SKIP_NO_JOB_REMARKS = True`.
- **`apply status`**: Leave blank for rows to process. Updated to `Done` once all recipient emails for that row succeed and `DRY_RUN` is `False`.

## Setup & Usage

1. **Clone the repository and install dependencies:**
   ```bash
   git clone [https://github.com/](https://github.com/)<your-username>/excel-job-application-mailer.git
   cd excel-job-application-mailer
   pip install openpyxl
   ```

2. **Add your local files:**
   Place your Excel tracker (default: `jobs.xlsx`) and resume PDF (default: `resume.pdf`) in the project directory (both are ignored by `.gitignore`).

3. **Set environment variables:**
   - **Linux/macOS:**
     ```bash
     export GMAIL_USER="your_email@gmail.com"
     export GMAIL_APP_PASSWORD="your_16_char_app_password"
     export EXCEL_FILE="jobs.xlsx"
     export RESUME_PATH="resume.pdf"
     ```
   - **Windows (PowerShell):**
     ```powershell
     $env:GMAIL_USER="your_email@gmail.com"
     $env:GMAIL_APP_PASSWORD="your_16_char_app_password"
     $env:EXCEL_FILE="jobs.xlsx"
     $env:RESUME_PATH="resume.pdf"
     ```

4. **Customize email copy & run a dry test:**
   Update `SUBJECT` and `EMAIL_BODY` in `mailer.py`, keep `DRY_RUN = True` for an initial check, then set `DRY_RUN = False` to send:
   ```bash
   python mailer.py
   ```
