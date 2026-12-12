# Email Automation Starter

This workspace contains a simple Python script and an Excel-driven sender for personalized email automation.

## Excel-driven workflow

Use `send_email_excel.py` when you want to:

- provide contact information in an Excel workbook
- supply 3-5 sample message bodies in the workbook
- supply 3-5 sample subjects in the workbook
- choose one subject and one message per recipient
- personalize each email using contact fields
- optionally resend at a fixed interval

### Recommended Excel format

Option 1: single worksheet with contact and template columns

- `Gmail` - recipient email address
- optional personalization columns such as `FirstName`, `LastName`, `Company`, etc.
- `Subject1`, `Subject2`, `Subject3` ...
- `Message1`, `Message2`, `Message3` ...

Example:

| Email | FirstName | Subject1 | Subject2 | Message1 | Message2 |
|---|---|---|---|---|---|
| user@example.com | John | Hi {FirstName} | Hello {FirstName} | Hi {FirstName}, I saw your profile... | Hello {FirstName}, I wanted to share... |

Option 2: separate sheets

- `Contacts` sheet with `Gmail`, personalization columns, and optionally subject/body columns
- `Subjects` sheet with a `Subject` column
- `Messages` sheet with a `Body` or `Message` column

### Personalization

The script replaces placeholders like `{FirstName}` and `{Company}` inside subject and body templates.

## Requirements

Install dependencies:

```powershell
pip install pandas openpyxl gspread
```

## How to run

Set SMTP environment variables and pass the Excel file path.

```powershell
$env:SMTP_SERVER = "smtp.gmail.com"
$env:SMTP_PORT = "587"
$env:SMTP_USERNAME = "you@example.com"
$env:SMTP_PASSWORD = "yourpassword"
$env:EMAIL_FROM = "you@example.com"
python send_email_excel.py "contacts.xlsx" --contacts-sheet "Upwork account" --subjects-sheet "subject2" --messages-sheet "content4"
```

### Google Sheets mode

To use Google Sheets instead of a local Excel file, install `gspread` and provide the sheet URL/ID plus service account credentials.

```powershell
pip install gspread
python send_email_excel.py --gsheet-id "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID" --gsheet-creds "service-account.json" --contacts-sheet "Contacts" --messages-sheet "Messages"
```

If you also want to use subject templates from a separate sheet:

```powershell
python send_email_excel.py --gsheet-id "https://docs.google.com/spreadsheets/d/YOUR_SHEET_ID" --gsheet-creds "service-account.json" --contacts-sheet "Contacts" --subjects-sheet "Subjects" --messages-sheet "Messages"
```

The service account JSON file must be granted access to the Google Sheet.

To send only specific `No` values from the worksheet:

```powershell
python send_email_excel.py "contacts.xlsx" --nos 86,88,90
```
`--nos` also supports ranges, for example:

```powershell
python send_email_excel.py "contacts.xlsx" --nos 52-58,63-65,68,75,25,12-15
```

## GUI usage

Launch the graphical version with:

```powershell
python send_email_gui.py
```

Use the form to select the workbook, sheet names, `No` values, and SMTP settings.

The GUI also supports Google Sheets: leave the Excel file blank and provide `Google Sheet ID/URL` plus the service account JSON credentials.

To run repeatedly every 60 minutes:

```powershell
python send_email_excel.py "contacts.xlsx" --interval 60 --skip-sent
```

To preview without sending:

```powershell
python send_email_excel.py "contacts.xlsx" --dry-run --nos 86,88
```

The script adds or uses a `SentTimestamp` column and writes a UTC timestamp when a message is actually sent.

Resend behavior:

- To re-send to a contact, remove the `SentTimestamp` value for that row; the script will treat it as not sent and will send again when selected.
- Use `--resend-only` to send only rows that already have a `SentTimestamp` (useful if you want to reprocess previously sent rows without touching unsent rows).
- Use `--force` (or the GUI "Force send" checkbox) to ignore `SentTimestamp` entirely and send regardless of whether the row was previously stamped.

Tracking

- The project includes a lightweight self-hosted tracking server `tracking_server.py` (Flask) that serves a 1×1 GIF and logs opens to `tracking_log.csv`.
- To enable tracking from the CLI, add `--track` and optionally `--track-base-url` if your server is not `http://localhost:5000`.
- Example CLI with tracking enabled:

```powershell
python send_email_excel.py "contacts.xlsx" --contacts-sheet "sheet1" --track --track-base-url "http://your-server.com"
```

- When tracking is enabled the script appends a unique pixel URL to each message and writes a mapping line to `tracking_map.csv` so you can correlate `uid` values in `tracking_log.csv` back to recipients and rows.
- Legal: always comply with applicable privacy laws and inform recipients as required.

## Existing simple sender

Use `send_email.py` when you want a basic single-message sender with environment variables for recipients, subject, and body.

## Notes

- For Gmail, use an app password if your account requires it.
- Keep credentials private and do not commit them to source control.
