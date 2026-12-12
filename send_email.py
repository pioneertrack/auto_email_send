import os
import smtplib
import time
from email.message import EmailMessage


def send_email(
    smtp_server: str,
    smtp_port: int,
    username: str,
    password: str,
    subject: str,
    body: str,
    recipients: list[str],
    sender: str | None = None,
    use_tls: bool = True,
) -> None:
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender or username
    msg["To"] = ", ".join(recipients)
    msg.set_content(body)

    with smtplib.SMTP(smtp_server, smtp_port, timeout=30) as smtp:
        if use_tls:
            smtp.starttls()
        smtp.login(username, password)
        smtp.send_message(msg)


if __name__ == "__main__":
    smtp_server = os.environ.get("SMTP_SERVER")
    smtp_port = int(os.environ.get("SMTP_PORT", "587"))
    smtp_username = os.environ.get("SMTP_USERNAME")
    smtp_password = os.environ.get("SMTP_PASSWORD")
    recipient_list = os.environ.get("EMAIL_RECIPIENTS")
    email_subject = os.environ.get("EMAIL_SUBJECT", "Automated email")
    email_body = os.environ.get("EMAIL_BODY", "Hello from automated email sender.")
    email_from = os.environ.get("EMAIL_FROM")
    send_interval = os.environ.get("SEND_INTERVAL_MINUTES")

    if not smtp_server or not smtp_username or not smtp_password or not recipient_list:
        raise SystemExit(
            "Missing required environment variables. Please set SMTP_SERVER, SMTP_USERNAME, SMTP_PASSWORD, and EMAIL_RECIPIENTS."
        )

    recipients = [address.strip() for address in recipient_list.split(",") if address.strip()]
    if not recipients:
        raise SystemExit("EMAIL_RECIPIENTS must contain at least one recipient email address.")

    if send_interval:
        interval_minutes = int(send_interval)
        print(f"Starting automated send every {interval_minutes} minute(s). Press Ctrl+C to stop.")
        while True:
            send_email(
                smtp_server,
                smtp_port,
                smtp_username,
                smtp_password,
                email_subject,
                email_body,
                recipients,
                sender=email_from,
            )
            print("Email sent.")
            time.sleep(interval_minutes * 60)
    else:
        send_email(
            smtp_server,
            smtp_port,
            smtp_username,
            smtp_password,
            email_subject,
            email_body,
            recipients,
            sender=email_from,
        )
        print("Email sent once.")
