import argparse
import os
import random
import re
import smtplib
import time
import uuid
import html as _html
from dataclasses import dataclass
from datetime import datetime
from email.message import EmailMessage

try:
    import gspread
except ImportError:
    gspread = None

from openpyxl import load_workbook
import pandas as pd


class SafeDict(dict):
    def __missing__(self, key):
        return "{" + key + "}"


def safe_format(template: str, data: dict) -> str:
    try:
        return template.format_map(SafeDict(data))
    except Exception:
        return template


@dataclass
class SmtpConfig:
    host: str
    port: int
    username: str
    password: str
    sender: str | None = None
    use_tls: bool = True


def normalize_sheet_name(sheet_names: list[str], requested: str | None) -> str | None:
    if not requested:
        return None
    for name in sheet_names:
        if name.lower() == requested.lower():
            return name
    return None


def extract_google_sheet_id(value: str | None) -> str | None:
    if not value:
        return None
    if "docs.google.com/spreadsheets" in value:
        match = re.search(r"/d/([a-zA-Z0-9-_]+)", value)
        if match:
            return match.group(1)
    return value


def load_gsheet_templates(
    google_sheet_id: str,
    google_credentials: str,
    contacts_sheet: str | None = None,
    subject_sheet: str | None = None,
    message_sheet: str | None = None,
) -> tuple[pd.DataFrame, list[str], list[str], str, object]:
    if gspread is None:
        raise ImportError("gspread is required for Google Sheets support. Install with 'pip install gspread'.")

    key = extract_google_sheet_id(google_sheet_id)
    client = gspread.service_account(filename=google_credentials)
    spreadsheet = client.open_by_key(key)
    sheet_names = [ws.title for ws in spreadsheet.worksheets()]

    contacts_sheet_name = normalize_sheet_name(sheet_names, contacts_sheet)
    if contacts_sheet_name:
        contacts_ws = spreadsheet.worksheet(contacts_sheet_name)
    else:
        lower_names = [name.lower() for name in sheet_names]
        if "contacts" in lower_names:
            contacts_sheet_name = next(name for name in sheet_names if name.lower() == "contacts")
            contacts_ws = spreadsheet.worksheet(contacts_sheet_name)
        else:
            contacts_sheet_name = sheet_names[0]
            contacts_ws = spreadsheet.worksheet(contacts_sheet_name)

    all_values = contacts_ws.get_all_values()
    if not all_values:
        contacts_df = pd.DataFrame()
    else:
        header = [str(v).strip() for v in all_values[0]]
        rows = [[str(v) for v in row] for row in all_values[1:]]
        contacts_df = pd.DataFrame(rows, columns=header)

    contacts_df = contacts_df.reset_index(drop=True)
    contacts_df["_gsheet_row"] = contacts_df.index + 2

    subject_templates = []
    body_templates = []

    subject_sheet_name = normalize_sheet_name(sheet_names, subject_sheet)
    if subject_sheet_name:
        subject_ws = spreadsheet.worksheet(subject_sheet_name)
        subject_values = subject_ws.get_all_values()
        if subject_values:
            header = [str(v).strip() for v in subject_values[0]]
            rows = subject_values[1:]
            subject_df = pd.DataFrame([[str(v) for v in row] for row in rows], columns=header)
            subject_columns = [c for c in subject_df.columns if c.lower() in {"subject", "subjects"}]
            if subject_columns:
                for value in subject_df[subject_columns[0]].astype(str).dropna():
                    subject_templates.append(value.strip())
            else:
                for col in subject_df.columns:
                    subject_templates.extend([str(v).strip() for v in subject_df[col].dropna()])
    elif "subjects" in [name.lower() for name in sheet_names]:
        subject_ws = spreadsheet.worksheet(next(name for name in sheet_names if name.lower() == "subjects"))
        subject_values = subject_ws.get_all_values()
        if subject_values:
            header = [str(v).strip() for v in subject_values[0]]
            rows = subject_values[1:]
            subject_df = pd.DataFrame([[str(v) for v in row] for row in rows], columns=header)
            subject_columns = [c for c in subject_df.columns if c.lower() in {"subject", "subjects"}]
            if subject_columns:
                for value in subject_df[subject_columns[0]].astype(str).dropna():
                    subject_templates.append(value.strip())
            else:
                for col in subject_df.columns:
                    subject_templates.extend([str(v).strip() for v in subject_df[col].dropna()])

    message_sheet_name = normalize_sheet_name(sheet_names, message_sheet)
    if message_sheet_name:
        message_ws = spreadsheet.worksheet(message_sheet_name)
        message_values = message_ws.get_all_values()
        if message_values:
            header = [str(v).strip() for v in message_values[0]]
            rows = message_values[1:]
            message_df = pd.DataFrame([[str(v) for v in row] for row in rows], columns=header)
            message_columns = [c for c in message_df.columns if c.lower() in {"body", "message", "messages", "template"}]
            if message_columns:
                for value in message_df[message_columns[0]].astype(str).dropna():
                    body_templates.append(value.strip())
            else:
                for col in message_df.columns:
                    body_templates.extend([str(v).strip() for v in message_df[col].dropna()])
    elif "messages" in [name.lower() for name in sheet_names]:
        message_ws = spreadsheet.worksheet(next(name for name in sheet_names if name.lower() == "messages"))
        message_values = message_ws.get_all_values()
        if message_values:
            header = [str(v).strip() for v in message_values[0]]
            rows = message_values[1:]
            message_df = pd.DataFrame([[str(v) for v in row] for row in rows], columns=header)
            message_columns = [c for c in message_df.columns if c.lower() in {"body", "message", "messages", "template"}]
            if message_columns:
                for value in message_df[message_columns[0]].astype(str).dropna():
                    body_templates.append(value.strip())
            else:
                for col in message_df.columns:
                    body_templates.extend([str(v).strip() for v in message_df[col].dropna()])

    for col in contacts_df.columns:
        name = str(col).strip().lower()
        if name.startswith("subject") or name.startswith("subj"):
            subject_templates.extend([str(v).strip() for v in contacts_df[col].dropna()])
        if name.startswith("message") or name.startswith("body") or name.startswith("template"):
            body_templates.extend([str(v).strip() for v in contacts_df[col].dropna()])

    return contacts_df, subject_templates, body_templates, contacts_sheet_name, contacts_ws


def load_excel_templates(
    excel_file: str,
    contacts_sheet: str | None = None,
    subject_sheet: str | None = None,
    message_sheet: str | None = None,
) -> tuple[pd.DataFrame, list[str], list[str], str]:
    xls = pd.ExcelFile(excel_file)
    sheet_names = xls.sheet_names

    contacts_sheet_name = normalize_sheet_name(sheet_names, contacts_sheet)
    if contacts_sheet_name:
        contacts_df = pd.read_excel(xls, contacts_sheet_name, dtype=str)
    else:
        lower_names = [name.lower() for name in sheet_names]
        if "contacts" in lower_names:
            contacts_sheet_name = next(name for name in sheet_names if name.lower() == "contacts")
            contacts_df = pd.read_excel(xls, contacts_sheet_name, dtype=str)
        else:
            contacts_sheet_name = sheet_names[0]
            contacts_df = pd.read_excel(xls, contacts_sheet_name, dtype=str)

    contacts_df = contacts_df.reset_index(drop=True)
    contacts_df["_excel_row"] = contacts_df.index + 2

    subject_templates = []
    body_templates = []

    subject_sheet_name = normalize_sheet_name(sheet_names, subject_sheet)
    if subject_sheet_name:
        subject_df = pd.read_excel(xls, subject_sheet_name, dtype=str)
        subject_columns = [c for c in subject_df.columns if c.lower() in {"subject", "subjects"}]
        if subject_columns:
            for value in subject_df[subject_columns[0]].astype(str).dropna():
                subject_templates.append(value.strip())
        else:
            for col in subject_df.columns:
                subject_templates.extend([str(v).strip() for v in subject_df[col].dropna()])
    elif "subjects" in [name.lower() for name in sheet_names]:
        subject_df = pd.read_excel(xls, next(name for name in sheet_names if name.lower() == "subjects"), dtype=str)
        subject_columns = [c for c in subject_df.columns if c.lower() in {"subject", "subjects"}]
        if subject_columns:
            for value in subject_df[subject_columns[0]].astype(str).dropna():
                subject_templates.append(value.strip())
        else:
            for col in subject_df.columns:
                subject_templates.extend([str(v).strip() for v in subject_df[col].dropna()])

    message_sheet_name = normalize_sheet_name(sheet_names, message_sheet)
    if message_sheet_name:
        message_df = pd.read_excel(xls, message_sheet_name, dtype=str)
        message_columns = [c for c in message_df.columns if c.lower() in {"body", "message", "messages", "template"}]
        if message_columns:
            for value in message_df[message_columns[0]].astype(str).dropna():
                body_templates.append(value.strip())
        else:
            for col in message_df.columns:
                body_templates.extend([str(v).strip() for v in message_df[col].dropna()])
    elif "messages" in [name.lower() for name in sheet_names]:
        message_df = pd.read_excel(xls, next(name for name in sheet_names if name.lower() == "messages"), dtype=str)
        message_columns = [c for c in message_df.columns if c.lower() in {"body", "message", "messages", "template"}]
        if message_columns:
            for value in message_df[message_columns[0]].astype(str).dropna():
                body_templates.append(value.strip())
        else:
            for col in message_df.columns:
                body_templates.extend([str(v).strip() for v in message_df[col].dropna()])

    for col in contacts_df.columns:
        name = str(col).strip().lower()
        if name.startswith("subject") or name.startswith("subj"):
            subject_templates.extend([str(v).strip() for v in contacts_df[col].dropna()])
        if name.startswith("message") or name.startswith("body") or name.startswith("template"):
            body_templates.extend([str(v).strip() for v in contacts_df[col].dropna()])

    subject_templates = [s for s in subject_templates if s]
    body_templates = [b for b in body_templates if b]

    if not body_templates:
        raise ValueError(
            "No body templates found. Add sample messages in a 'Messages' sheet or columns like Message1, Message2, ... in the contacts sheet."
        )

    return contacts_df, subject_templates, body_templates, contacts_sheet_name


def parse_recipients(value: str) -> list[str]:
    if not value:
        return []
    candidates = [part.strip() for part in str(value).replace(";", ",").split(",")]
    return [addr for addr in candidates if addr]


def find_email_value(row_data: dict) -> str | None:
    for key, value in row_data.items():
        if key.lower() == "gmail" and value:
            candidate = str(value).strip()
            if candidate:
                return candidate
    return None


def parse_nos(value: str | None) -> list[str]:
    if not value:
        return []

    result: set[str] = set()
    parts = [part.strip() for part in str(value).replace(";", ",").split(",") if part.strip()]

    for part in parts:
        if "-" in part:
            bounds = [bound.strip() for bound in part.split("-") if bound.strip()]
            if len(bounds) != 2:
                continue
            try:
                start = int(bounds[0])
                end = int(bounds[1])
            except ValueError:
                continue
            if start <= end:
                for i in range(start, end + 1):
                    result.add(str(i))
            else:
                for i in range(end, start + 1):
                    result.add(str(i))
        else:
            try:
                result.add(str(int(part)))
            except ValueError:
                result.add(part)

    return sorted(result, key=lambda x: int(x) if x.isdigit() else x)


def build_message(
    subject: str,
    body: str,
    recipient: str,
    sender: str,
) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = recipient
    msg.set_content(body)
    return msg


def send_email(smtp: SmtpConfig, subject: str, body: str, recipient: str, html_body: str | None = None) -> None:
    if not smtp.sender:
        smtp.sender = smtp.username
    msg = build_message(subject, body, recipient, smtp.sender)
    if html_body:
        msg.add_alternative(html_body, subtype="html")
    with smtplib.SMTP(smtp.host, smtp.port, timeout=30) as connection:
        if smtp.use_tls:
            connection.starttls()
        connection.login(smtp.username, smtp.password)
        connection.send_message(msg)


def build_personalization(row: pd.Series) -> dict:
    result: dict[str, str] = {}
    for key, value in row.items():
        if pd.isna(value) or key in {"_excel_row", "_gsheet_row"}:
            continue
        result[str(key).strip()] = str(value)

    keys_lower = {k.lower(): k for k in result}
    if "firstname" not in keys_lower:
        name_key = keys_lower.get("name")
        if name_key:
            name = result.get(name_key)
            if name:
                parts = str(name).strip().split()
                if parts:
                    result["FirstName"] = parts[0]
                    if len(parts) > 1:
                        result["LastName"] = parts[-1]
    return result


def apply_greeting_and_closing(row_data: dict[str, str], sender_name: str | None) -> dict[str, str]:
    data = row_data.copy()
    keys_lower = {k.lower(): k for k in data}
    sender_name = sender_name or ""

    if "greeting" not in keys_lower:
        if "firstname" in keys_lower:
            data["Greeting"] = f"Hi {data[keys_lower['firstname']]}"
        elif "name" in keys_lower:
            data["Greeting"] = f"Hi {data[keys_lower['name']]}"
        else:
            data["Greeting"] = "Hello"

    if "sendername" not in keys_lower:
        data["SenderName"] = sender_name

    if "bye" not in keys_lower:
        data["Bye"] = f"Best regards,\n{sender_name}".strip()

    return data


def has_existing_greeting(template: str) -> bool:
    normalized = template.strip().lower()
    greetings = (
        "{greeting}",
        "hi ",
        "hello ",
        "dear ",
        "greetings",
        "good morning",
        "good afternoon",
        "good evening",
    )
    return any(normalized.startswith(phrase) for phrase in greetings)


def has_existing_closing(text: str) -> bool:
    normalized = text.strip().lower()
    closings = (
        "best regards",
        "kind regards",
        "regards",
        "sincerely",
        "thank you",
        "thanks",
        "warm regards",
        "cheers",
    )
    tail = normalized[-180:]
    return any(closing in tail for closing in closings)


def ensure_timestamp_column_in_excel(sheet):
    timestamp_col = 15
    header_value = sheet.cell(row=1, column=timestamp_col).value
    if not header_value or str(header_value).strip() == "":
        sheet.cell(row=1, column=timestamp_col, value="SentTimestamp")
    return timestamp_col


def ensure_timestamp_column_in_gsheet(ws):
    timestamp_col = 15
    header_value = ws.cell(1, timestamp_col).value
    if not header_value or str(header_value).strip() == "":
        ws.update_cell(1, timestamp_col, "SentTimestamp")
    return timestamp_col


def send_from_gsheet(
    smtp: SmtpConfig,
    google_sheet_id: str,
    google_credentials: str,
    contacts_sheet: str | None,
    subject_sheet: str | None,
    message_sheet: str | None,
    interval_minutes: int | None,
    dry_run: bool = False,
    nos: list[str] | None = None,
    skip_sent: bool = False,
    resend_only: bool = False,
    force: bool = False,
    track: bool = False,
    track_base_url: str | None = None,
    sender_name: str | None = None,
) -> None:
    contacts_df, subject_templates, body_templates, contacts_sheet_name, contacts_ws = load_gsheet_templates(
        google_sheet_id=google_sheet_id,
        google_credentials=google_credentials,
        contacts_sheet=contacts_sheet,
        subject_sheet=subject_sheet,
        message_sheet=message_sheet,
    )

    if contacts_df.empty:
        raise ValueError("Contact sheet is empty. Add at least one row with an Email column.")

    if nos:
        no_set = {str(item).strip() for item in nos if str(item).strip()}
        if "No" not in contacts_df.columns and "no" not in [c.lower() for c in contacts_df.columns]:
            print("Warning: No column not found. Ignoring --nos filter.")
        else:
            lc_cols = {c.lower(): c for c in contacts_df.columns}
            no_col = lc_cols.get("no", lc_cols.get("No", "No"))
            contacts_df = contacts_df[contacts_df[no_col].astype(str).str.strip().isin(no_set)]

    timestamp_col = ensure_timestamp_column_in_gsheet(contacts_ws)

    for _, row in contacts_df.iterrows():
        row_data = build_personalization(row)
        recipients = parse_recipients(find_email_value(row_data) or "")
        if not recipients:
            print("Skipping row with missing email address.")
            continue

        gsheet_row = int(row.get("_gsheet_row", 0))
        if gsheet_row <= 1:
            gsheet_row = row.name + 2

        current_timestamp = contacts_ws.cell(gsheet_row, timestamp_col).value
        if force:
            pass
        else:
            if resend_only:
                if not current_timestamp:
                    print(f"Skipping row {gsheet_row} because it has not been sent yet.")
                    continue
            elif skip_sent and current_timestamp:
                print(f"Skipping already-sent row {gsheet_row}.")
                continue

        derived_sender_name = sender_name or smtp.sender or smtp.username
        if derived_sender_name and "@" in derived_sender_name:
            derived_sender_name = derived_sender_name.split("@")[0].replace('.', ' ').title()

        body_template = random.choice(body_templates)
        row_data_with_defaults = apply_greeting_and_closing(row_data, derived_sender_name)
        if subject_templates:
            subject_template = random.choice(subject_templates)
            subject = safe_format(subject_template, row_data_with_defaults)
        else:
            first_name = row_data_with_defaults.get("FirstName") or row_data_with_defaults.get("Name") or "there"
            subject = f"Hi {first_name}, I'd like to collaborate with you!"
        body = safe_format(body_template, row_data_with_defaults)
        if not has_existing_greeting(body_template):
            body = f"{row_data_with_defaults['Greeting']}\n\n{body}"
        if not has_existing_closing(body_template) and not has_existing_closing(body):
            body = f"{body}\n\n{row_data_with_defaults['Bye']}"
        if track and not track_base_url:
            track_base_url = "http://localhost:5000"

        sent_any = False
        for recipient in recipients:
            html_body = None
            if track:
                try:
                    track_uid = uuid.uuid4().hex
                    map_line = f"{track_uid},{recipient},{gsheet_row},{datetime.utcnow().isoformat()},{subject.replace(',', ' ')}\n"
                    with open("tracking_map.csv", "a", encoding="utf-8") as mf:
                        mf.write(map_line)
                except Exception:
                    track_uid = None
                if "<" in body and ">" in body and any(tag in body.lower() for tag in ("<p", "<br", "<div", "<html", "<body")):
                    html_content = body
                else:
                    html_content = "<html><body>" + _html.escape(body).replace("\n", "<br>") + "</body></html>"
                if track_uid:
                    pixel_url = track_base_url.rstrip("/") + f"/track?uid={track_uid}"
                    html_body = html_content + f'<img src="{pixel_url}" width="1" height="1" style="display:none" alt=""/>'

            print(f"Sending to {recipient} with subject: {subject}")
            if dry_run:
                sent_any = True
                continue
            send_email(smtp, subject, body, recipient, html_body=html_body)
            sent_any = True

        if sent_any and not dry_run:
            timestamp = datetime.utcnow().isoformat()
            contacts_ws.update_cell(gsheet_row, timestamp_col, timestamp)

        if interval_minutes is not None and sent_any:
            print(f"Waiting {interval_minutes} minute(s) before next message...")
            time.sleep(interval_minutes * 60)


def send_from_excel(
    smtp: SmtpConfig,
    excel_file: str,
    contacts_sheet: str | None,
    subject_sheet: str | None,
    message_sheet: str | None,
    interval_minutes: int | None,
    dry_run: bool = False,
    nos: list[str] | None = None,
    skip_sent: bool = False,
    resend_only: bool = False,
    force: bool = False,
    track: bool = False,
    track_base_url: str | None = None,
    sender_name: str | None = None,
) -> None:
    contacts_df, subject_templates, body_templates, contacts_sheet_name = load_excel_templates(
        excel_file,
        contacts_sheet=contacts_sheet,
        subject_sheet=subject_sheet,
        message_sheet=message_sheet,
    )

    if contacts_df.empty:
        raise ValueError("Contact sheet is empty. Add at least one row with an Email column.")

    if nos:
        no_set = {str(item).strip() for item in nos if str(item).strip()}
        if "No" not in contacts_df.columns and "no" not in [c.lower() for c in contacts_df.columns]:
            print("Warning: No column not found. Ignoring --nos filter.")
        else:
            lc_cols = {c.lower(): c for c in contacts_df.columns}
            no_col = lc_cols.get("no", lc_cols.get("No", "No"))
            contacts_df = contacts_df[contacts_df[no_col].astype(str).str.strip().isin(no_set)]

    wb = load_workbook(excel_file)
    if contacts_sheet_name not in wb.sheetnames:
        contacts_sheet_name = next((name for name in wb.sheetnames if name.lower() == contacts_sheet_name.lower()), wb.sheetnames[0])
    sheet = wb[contacts_sheet_name]
    timestamp_col = ensure_timestamp_column_in_excel(sheet)

    for _, row in contacts_df.iterrows():
        row_data = build_personalization(row)
        recipients = parse_recipients(find_email_value(row_data) or "")
        if not recipients:
            print("Skipping row with missing email address.")
            continue

        excel_row = int(row.get("_excel_row", 0))
        if excel_row <= 1:
            excel_row = row.name + 2

        current_timestamp = sheet.cell(row=excel_row, column=timestamp_col).value
        if force:
            # force send regardless of timestamp
            pass
        else:
            if resend_only:
                if not current_timestamp:
                    print(f"Skipping row {excel_row} because it has not been sent yet.")
                    continue
            elif skip_sent and current_timestamp:
                print(f"Skipping already-sent row {excel_row}.")
                continue

        derived_sender_name = sender_name or smtp.sender or smtp.username
        if derived_sender_name and "@" in derived_sender_name:
            derived_sender_name = derived_sender_name.split("@")[0].replace('.', ' ').title()

        body_template = random.choice(body_templates)
        row_data_with_defaults = apply_greeting_and_closing(row_data, derived_sender_name)
        if subject_templates:
            subject_template = random.choice(subject_templates)
            subject = safe_format(subject_template, row_data_with_defaults)
        else:
            first_name = row_data_with_defaults.get("FirstName") or row_data_with_defaults.get("Name") or "there"
            subject = f"Hi {first_name}, I'd like to collaborate with you!"
        body = safe_format(body_template, row_data_with_defaults)
        if not has_existing_greeting(body_template):
            body = f"{row_data_with_defaults['Greeting']}\n\n{body}"
        if not has_existing_closing(body_template) and not has_existing_closing(body):
            body = f"{body}\n\n{row_data_with_defaults['Bye']}"
        # prepare defaults for tracking
        if track and not track_base_url:
            track_base_url = "http://localhost:5000"

        sent_any = False
        for recipient in recipients:
            html_body = None
            if track:
                try:
                    track_uid = uuid.uuid4().hex
                    # Save mapping for tracking lookups
                    map_line = f"{track_uid},{recipient},{excel_row},{datetime.utcnow().isoformat()},{subject.replace(',', ' ')}\n"
                    with open("tracking_map.csv", "a", encoding="utf-8") as mf:
                        mf.write(map_line)
                except Exception:
                    track_uid = None
                # Build HTML variant: if body looks like HTML, reuse it; else convert plain text
                if "<" in body and ">" in body and any(tag in body.lower() for tag in ("<p", "<br", "<div", "<html", "<body")):
                    html_content = body
                else:
                    html_content = "<html><body>" + _html.escape(body).replace("\n", "<br>") + "</body></html>"
                if track_uid:
                    pixel_url = track_base_url.rstrip("/") + f"/track?uid={track_uid}"
                    html_body = html_content + f'<img src="{pixel_url}" width="1" height="1" style="display:none" alt=""/>'

            print(f"Sending to {recipient} with subject: {subject}")
            if dry_run:
                sent_any = True
                continue
            send_email(smtp, subject, body, recipient, html_body=html_body)
            sent_any = True

        if sent_any and not dry_run:
            timestamp = datetime.utcnow().isoformat()
            sheet.cell(row=excel_row, column=timestamp_col, value=timestamp)
            wb.save(excel_file)

        if interval_minutes is not None and sent_any:
            print(f"Waiting {interval_minutes} minute(s) before next message...")
            time.sleep(interval_minutes * 60)


def main() -> None:
    parser = argparse.ArgumentParser(description="Send personalized emails from an Excel workbook or Google Sheet.")
    parser.add_argument("excel_file", nargs="?", help="Path to the Excel workbook containing contacts and templates")
    parser.add_argument("--sheet", dest="contacts_sheet", help="Name of the contacts sheet", default=None)
    parser.add_argument("--contacts-sheet", dest="contacts_sheet", help="Name of the contacts sheet", default=None)
    parser.add_argument("--subjects-sheet", help="Name of the subject templates sheet", default=None)
    parser.add_argument("--messages-sheet", help="Name of the message templates sheet", default=None)
    parser.add_argument("--interval", type=int, help="Minutes between repeated sends", default=None)
    parser.add_argument("--dry-run", action="store_true", help="Only show the emails that would be sent")
    parser.add_argument("--nos", help="Comma-separated No values or ranges to send to", default=None)
    parser.add_argument("--skip-sent", action="store_true", help="Skip rows that already have a sent timestamp")
    parser.add_argument("--resend-only", action="store_true", help="Only resend rows that already have a sent timestamp")
    parser.add_argument("--force", action="store_true", help="Force send regardless of SentTimestamp")
    parser.add_argument("--track", action="store_true", help="Embed tracking pixel and record mapping to tracking_map.csv")
    parser.add_argument("--track-base-url", help="Base URL of tracking server (default: http://localhost:5000)", default=None)
    parser.add_argument("--sender-name", help="Sender first name used for personalization", default=None)
    parser.add_argument("--gsheet-id", help="Google Sheet ID or URL for Google Sheets backend", default=None)
    parser.add_argument("--gsheet-creds", help="Path to Google service account JSON credentials", default=None)
    args = parser.parse_args()

    smtp_host = os.environ.get("SMTP_SERVER")
    smtp_port = int(os.environ.get("SMTP_PORT", "587"))
    smtp_username = os.environ.get("SMTP_USERNAME")
    smtp_password = os.environ.get("SMTP_PASSWORD")
    smtp_sender = os.environ.get("EMAIL_FROM")

    if not smtp_host or not smtp_username:
        raise SystemExit("Set SMTP_SERVER, SMTP_USERNAME, and SMTP_PASSWORD environment variables.")
    if not smtp_password:
        smtp_password = os.environ.get("SMTP_PASSWORD")
    if not smtp_password:
        raise SystemExit("Set SMTP_PASSWORD environment variable or use a secure prompt to define it before running.")

    smtp = SmtpConfig(
        host=smtp_host,
        port=smtp_port,
        username=smtp_username,
        password=smtp_password,
        sender=smtp_sender,
    )

    nos = parse_nos(args.nos)
    if args.gsheet_id:
        if not args.gsheet_creds:
            raise SystemExit("When using --gsheet-id, set --gsheet-creds to the service account JSON file path.")
        send_from_gsheet(
            smtp=smtp,
            google_sheet_id=args.gsheet_id,
            google_credentials=args.gsheet_creds,
            contacts_sheet=args.contacts_sheet,
            subject_sheet=args.subjects_sheet,
            message_sheet=args.messages_sheet,
            interval_minutes=args.interval,
            dry_run=args.dry_run,
            nos=nos,
            skip_sent=args.skip_sent,
            resend_only=args.resend_only,
            force=args.force,
            track=args.track,
            track_base_url=args.track_base_url,
            sender_name=args.sender_name,
        )
    else:
        if not args.excel_file:
            raise SystemExit("Provide an Excel file path or use --gsheet-id with Google Sheets.")
        send_from_excel(
            smtp=smtp,
            excel_file=args.excel_file,
            contacts_sheet=args.contacts_sheet,
            subject_sheet=args.subjects_sheet,
            message_sheet=args.messages_sheet,
            interval_minutes=args.interval,
            dry_run=args.dry_run,
            nos=nos,
            skip_sent=args.skip_sent,
            resend_only=args.resend_only,
            force=args.force,
            track=args.track,
            track_base_url=args.track_base_url,
            sender_name=args.sender_name,
        )


if __name__ == "__main__":
    main()
