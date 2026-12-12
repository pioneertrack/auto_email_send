import json
import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import send_email_excel


class EmailSenderGui(tk.Tk):
    SETTINGS_FILE = os.path.join(os.path.dirname(__file__), "send_email_gui_settings.json")

    def __init__(self):
        super().__init__()
        self.title("Email Sender")
        self.geometry("700x640")
        self.resizable(True, True)
        self.settings = self.load_settings()
        self.create_widgets()

    def load_settings(self):
        if not os.path.exists(self.SETTINGS_FILE):
            return {}
        try:
            with open(self.SETTINGS_FILE, "r", encoding="utf-8") as handle:
                settings = json.load(handle)
            return settings if isinstance(settings, dict) else {}
        except Exception:
            return {}

    def save_settings(self, config: dict):
        settings = {
            "excel_file": config.get("excel_file", ""),
            "contacts_sheet": config.get("contacts_sheet", ""),
            "subjects_sheet": config.get("subjects_sheet", ""),
            "messages_sheet": config.get("messages_sheet", ""),
            "gsheet_id": config.get("gsheet_id", ""),
            "gsheet_creds": config.get("gsheet_creds", ""),
            "nos": config.get("nos", ""),
            "interval": config.get("interval", ""),
            "smtp_server": config.get("smtp_server", "smtp.gmail.com"),
            "smtp_port": str(config.get("smtp_port", "587")),
            "smtp_username": config.get("smtp_username", ""),
            "email_from": config.get("email_from", ""),
            "sender_name": config.get("sender_name", ""),
            "use_tls": config.get("use_tls", True),
            "skip_sent": config.get("skip_sent", True),
            "resend_only": config.get("resend_only", False),
            "force": config.get("force", False),
        }
        try:
            with open(self.SETTINGS_FILE, "w", encoding="utf-8") as handle:
                json.dump(settings, handle, indent=2)
        except Exception:
            pass

    def create_widgets(self):
        # Create a scrollable frame so all controls are reachable on small screens
        container = ttk.Frame(self)
        container.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(container)
        vscroll = ttk.Scrollbar(container, orient=tk.VERTICAL, command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)

        vscroll.pack(side=tk.RIGHT, fill=tk.Y)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        frame = ttk.Frame(canvas, padding=12)
        # place the frame inside the canvas
        canvas.create_window((0, 0), window=frame, anchor="nw")

        def _on_frame_config(event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        frame.bind("<Configure>", _on_frame_config)

        # enable mousewheel scrolling on the canvas
        def _on_mousewheel(event):
            # For Windows / Mac / Linux compatibility
            delta = 0
            if event.num == 5 or event.delta < 0:
                delta = 1
            elif event.num == 4 or event.delta > 0:
                delta = -1
            canvas.yview_scroll(delta, "units")

        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        canvas.bind_all("<Button-4>", _on_mousewheel)
        canvas.bind_all("<Button-5>", _on_mousewheel)

        row = 0
        ttk.Label(frame, text="Excel file:").grid(row=row, column=0, sticky=tk.W)
        self.file_entry = ttk.Entry(frame, width=55)
        self.file_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0))
        self.file_entry.insert(0, self.settings.get("excel_file") or "")
        ttk.Button(frame, text="Browse...", command=self.browse_file).grid(row=row, column=2, padx=4)

        row += 1
        ttk.Label(frame, text="Contacts sheet:").grid(row=row, column=0, sticky=tk.W, pady=(10, 0))
        self.contacts_sheet_entry = ttk.Entry(frame, width=30)
        self.contacts_sheet_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(10, 0))
        self.contacts_sheet_entry.insert(0, self.settings.get("contacts_sheet") or "")

        row += 1
        ttk.Label(frame, text="Subjects sheet:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.subjects_sheet_entry = ttk.Entry(frame, width=30)
        self.subjects_sheet_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.subjects_sheet_entry.insert(0, self.settings.get("subjects_sheet") or "")

        row += 1
        ttk.Label(frame, text="Messages sheet:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.messages_sheet_entry = ttk.Entry(frame, width=30)
        self.messages_sheet_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.messages_sheet_entry.insert(0, self.settings.get("messages_sheet") or "")

        row += 1
        ttk.Label(frame, text="Google Sheet ID/URL:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.gsheet_id_entry = ttk.Entry(frame, width=55)
        self.gsheet_id_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0), columnspan=2)
        self.gsheet_id_entry.insert(0, self.settings.get("gsheet_id") or "")

        row += 1
        ttk.Label(frame, text="GSheet creds JSON:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.gsheet_creds_entry = ttk.Entry(frame, width=40)
        self.gsheet_creds_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.gsheet_creds_entry.insert(0, self.settings.get("gsheet_creds") or "")
        ttk.Button(frame, text="Browse...", command=self.browse_gsheet_creds).grid(row=row, column=2, padx=4)

        row += 1
        ttk.Label(frame, text="No values:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.nos_entry = ttk.Entry(frame, width=40)
        self.nos_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.nos_entry.insert(0, self.settings.get("nos") or "")
        ttk.Label(frame, text="e.g. 52-58,63-65,68").grid(row=row, column=2, sticky=tk.W)

        row += 1
        ttk.Label(frame, text="Interval (minutes):").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.interval_entry = ttk.Entry(frame, width=10)
        self.interval_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.interval_entry.insert(0, self.settings.get("interval") or "")
        ttk.Label(frame, text="Leave empty to send once").grid(row=row, column=2, sticky=tk.W)

        row += 1
        self.dry_run_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(frame, text="Dry run (do not send)", variable=self.dry_run_var).grid(row=row, column=1, sticky=tk.W, pady=(8, 0))

        row += 1
        self.skip_sent_var = tk.BooleanVar(value=self.settings.get("skip_sent", True))
        ttk.Checkbutton(frame, text="Skip rows with SentTimestamp", variable=self.skip_sent_var).grid(row=row, column=1, sticky=tk.W, pady=(8, 0))

        row += 1
        self.resend_only_var = tk.BooleanVar(value=self.settings.get("resend_only", False))
        ttk.Checkbutton(frame, text="Resend only previously sent rows", variable=self.resend_only_var).grid(row=row, column=1, sticky=tk.W, pady=(8, 0))

        row += 1
        self.force_var = tk.BooleanVar(value=self.settings.get("force", False))
        ttk.Checkbutton(frame, text="Force send (ignore SentTimestamp)", variable=self.force_var).grid(row=row, column=1, sticky=tk.W, pady=(8, 0))

        row += 1
        ttk.Separator(frame, orient=tk.HORIZONTAL).grid(row=row, column=0, columnspan=3, sticky="ew", pady=12)

        row += 1
        ttk.Label(frame, text="SMTP server:").grid(row=row, column=0, sticky=tk.W)
        self.smtp_server_entry = ttk.Entry(frame, width=30)
        self.smtp_server_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0))
        self.smtp_server_entry.insert(0, self.settings.get("smtp_server") or "smtp.gmail.com")

        row += 1
        ttk.Label(frame, text="SMTP port:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.smtp_port_entry = ttk.Entry(frame, width=10)
        self.smtp_port_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.smtp_port_entry.insert(0, self.settings.get("smtp_port") or "587")

        row += 1
        ttk.Label(frame, text="SMTP username:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.smtp_username_entry = ttk.Entry(frame, width=30)
        self.smtp_username_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.smtp_username_entry.insert(0, self.settings.get("smtp_username") or "")

        row += 1
        ttk.Label(frame, text="SMTP password:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.smtp_password_entry = ttk.Entry(frame, width=30, show="*")
        self.smtp_password_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))

        row += 1
        ttk.Label(frame, text="From address:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.email_from_entry = ttk.Entry(frame, width=30)
        self.email_from_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.email_from_entry.insert(0, self.settings.get("email_from") or "")

        row += 1
        ttk.Label(frame, text="Sender first name:").grid(row=row, column=0, sticky=tk.W, pady=(8, 0))
        self.sender_name_entry = ttk.Entry(frame, width=30)
        self.sender_name_entry.grid(row=row, column=1, sticky=tk.W, padx=(4, 0), pady=(8, 0))
        self.sender_name_entry.insert(0, self.settings.get("sender_name") or "")

        row += 1
        self.use_tls_var = tk.BooleanVar(value=self.settings.get("use_tls", True))
        ttk.Checkbutton(frame, text="Use TLS", variable=self.use_tls_var).grid(row=row, column=1, sticky=tk.W, pady=(8, 0))

        row += 1
        button_frame = ttk.Frame(frame)
        button_frame.grid(row=row, column=0, columnspan=3, pady=14)
        self.run_button = ttk.Button(button_frame, text="Run send", command=self.start_send)
        self.run_button.grid(row=0, column=0, padx=6)
        self.dry_run_button = ttk.Button(button_frame, text="Dry run", command=self.start_dry_run)
        self.dry_run_button.grid(row=0, column=1, padx=6)
        self.save_button = ttk.Button(button_frame, text="Save settings", command=self.save_current_settings)
        self.save_button.grid(row=0, column=2, padx=6)

        row += 1
        self.status_text = tk.StringVar(value="Ready")
        ttk.Label(frame, textvariable=self.status_text, foreground="#006400").grid(row=row, column=0, columnspan=3, sticky=tk.W)

    def browse_file(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx;*.xlsm;*.xls"), ("All files", "*")],
            title="Select Excel workbook",
        )
        if file_path:
            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, file_path)

    def browse_gsheet_creds(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("JSON files", "*.json"), ("All files", "*")],
            title="Select Google service account JSON credentials",
        )
        if file_path:
            self.gsheet_creds_entry.delete(0, tk.END)
            self.gsheet_creds_entry.insert(0, file_path)

    def validate_inputs(self):
        excel_file = self.file_entry.get().strip()
        nos_text = self.nos_entry.get().strip()
        contacts_sheet = self.contacts_sheet_entry.get().strip() or None
        subjects_sheet = self.subjects_sheet_entry.get().strip() or None
        messages_sheet = self.messages_sheet_entry.get().strip() or None
        interval_text = self.interval_entry.get().strip()

        smtp_server = self.smtp_server_entry.get().strip() or os.environ.get("SMTP_SERVER")
        smtp_port = self.smtp_port_entry.get().strip() or os.environ.get("SMTP_PORT", "587")
        smtp_username = self.smtp_username_entry.get().strip() or os.environ.get("SMTP_USERNAME")
        smtp_password = self.smtp_password_entry.get().strip() or os.environ.get("SMTP_PASSWORD")
        email_from = self.email_from_entry.get().strip() or os.environ.get("EMAIL_FROM")

        gsheet_id = self.gsheet_id_entry.get().strip() or None
        gsheet_creds = self.gsheet_creds_entry.get().strip() or None

        if not smtp_server or not smtp_username or not smtp_password:
            raise ValueError("SMTP server, username, and password must be provided.")

        if not excel_file and not gsheet_id:
            raise ValueError("Choose an Excel file or enter a Google Sheet ID/URL.")
        if gsheet_id and not gsheet_creds:
            raise ValueError("Provide a Google service account JSON file when using Google Sheets.")

        try:
            smtp_port = int(smtp_port)
        except ValueError:
            raise ValueError("SMTP port must be a valid number.")

        interval = None
        if interval_text:
            try:
                interval = int(interval_text)
            except ValueError:
                raise ValueError("Interval must be a whole number of minutes.")

        return {
            "excel_file": excel_file,
            "contacts_sheet": contacts_sheet,
            "subjects_sheet": subjects_sheet,
            "messages_sheet": messages_sheet,
            "gsheet_id": gsheet_id,
            "gsheet_creds": gsheet_creds,
            "nos": nos_text,
            "interval": interval,
            "smtp_server": smtp_server,
            "smtp_port": smtp_port,
            "smtp_username": smtp_username,
            "smtp_password": smtp_password,
            "email_from": email_from,
            "sender_name": self.sender_name_entry.get().strip() or None,
            "use_tls": self.use_tls_var.get(),
            "skip_sent": self.skip_sent_var.get(),
            "resend_only": self.resend_only_var.get(),
            "force": self.force_var.get(),
        }

    def start_send(self):
        self.run_task(dry_run=False)

    def start_dry_run(self):
        self.run_task(dry_run=True)

    def save_current_settings(self):
        try:
            config = self.validate_inputs()
        except ValueError as exc:
            messagebox.showerror("Input error", str(exc))
            return
        self.save_settings(config)
        messagebox.showinfo("Saved", "Settings saved successfully.")

    def run_task(self, dry_run: bool):
        try:
            config = self.validate_inputs()
        except ValueError as exc:
            messagebox.showerror("Input error", str(exc))
            return

        self.save_settings(config)

        self.run_button.config(state=tk.DISABLED)
        self.dry_run_button.config(state=tk.DISABLED)
        self.status_text.set("Running...")

        thread = threading.Thread(target=self.execute_send, args=(config, dry_run), daemon=True)
        thread.start()

    def execute_send(self, config: dict, dry_run: bool):
        try:
            smtp = send_email_excel.SmtpConfig(
                host=config["smtp_server"],
                port=config["smtp_port"],
                username=config["smtp_username"],
                password=config["smtp_password"],
                sender=config["email_from"] or config["smtp_username"],
                use_tls=config["use_tls"],
            )
            if config.get("gsheet_id"):
                send_email_excel.send_from_gsheet(
                    smtp=smtp,
                    google_sheet_id=config["gsheet_id"],
                    google_credentials=config["gsheet_creds"],
                    contacts_sheet=config["contacts_sheet"],
                    subject_sheet=config["subjects_sheet"],
                    message_sheet=config["messages_sheet"],
                    interval_minutes=config["interval"],
                    dry_run=dry_run,
                    nos=send_email_excel.parse_nos(config["nos"]),
                    skip_sent=self.skip_sent_var.get(),
                    resend_only=self.resend_only_var.get(),
                    force=self.force_var.get(),
                    sender_name=config.get("sender_name"),
                )
            else:
                send_email_excel.send_from_excel(
                    smtp=smtp,
                    excel_file=config["excel_file"],
                    contacts_sheet=config["contacts_sheet"],
                    subject_sheet=config["subjects_sheet"],
                    message_sheet=config["messages_sheet"],
                    interval_minutes=config["interval"],
                    dry_run=dry_run,
                    nos=send_email_excel.parse_nos(config["nos"]),
                    skip_sent=self.skip_sent_var.get(),
                    resend_only=self.resend_only_var.get(),
                    force=self.force_var.get(),
                    sender_name=config.get("sender_name"),
                )
            self.status_text.set("Completed successfully.")
            messagebox.showinfo("Done", "Email task completed successfully.")
        except Exception as exc:
            self.status_text.set("Failed.")
            messagebox.showerror("Error", str(exc))
        finally:
            self.run_button.config(state=tk.NORMAL)
            self.dry_run_button.config(state=tk.NORMAL)


if __name__ == "__main__":
    app = EmailSenderGui()
    app.mainloop()
