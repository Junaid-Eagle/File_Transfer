import datetime
import json
import os
import smtplib
import ssl
import threading
import tkinter as tk
import sys
from email.message import EmailMessage
from tkinter import filedialog, messagebox, ttk


def get_config_path() -> str:
    app_data = os.environ.get("APPDATA")
    if app_data:
        config_dir = os.path.join(app_data, "PDFEmailSender")
        os.makedirs(config_dir, exist_ok=True)
        config_path = os.path.join(config_dir, "config.json")
        if not os.path.isfile(config_path):
            template_path = os.path.join(
                getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))),
                "config.json",
            )
            if os.path.isfile(template_path):
                try:
                    with open(template_path, "r", encoding="utf-8") as source:
                        template = json.load(source)
                    with open(config_path, "w", encoding="utf-8") as destination:
                        json.dump(template, destination, indent=4)
                except (OSError, json.JSONDecodeError):
                    pass
        return config_path
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")


CONFIG_PATH = get_config_path()


class PDFEmailApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("PDF Email Sender")
        self.geometry("920x720")
        self.minsize(820, 650)

        self.config_path = CONFIG_PATH
        self.config = self.load_config()

        today = datetime.datetime.now()
        self.folder_var = tk.StringVar(value=self.config.get("default_path", "D:\\"))
        self.recursive_var = tk.BooleanVar(value=True)

        recipients = self.config.get("recipient_emails", [])
        self.recipients_var = tk.StringVar(value=", ".join(recipients))
        self.recipient_choices = recipients
        self.subject_var = tk.StringVar(value=f"PDF files - {today.strftime('%Y-%m-%d')}")
        self.sender_accounts = self.config.get("sender_accounts", [])
        default_sender = self.config.get("sender_email", "")
        if self.sender_accounts:
            default_sender = self.sender_accounts[0]
        self.sender_var = tk.StringVar(value=default_sender)
        self.password_var = tk.StringVar(value=self.config.get("sender_password", ""))
        self.smtp_host_var = tk.StringVar(value=self.config.get("smtp_host", "smtp.gmail.com"))
        self.smtp_port_var = tk.StringVar(value=str(self.config.get("smtp_port", 587)))
        self.security_var = tk.StringVar(value=self.config.get("security", "TLS"))
        self.smtp_ports = [str(port) for port in self.config.get(
            "smtp_ports", [25, 465, 587, 2525]
        )]

        self.pdf_paths: list[str] = []
        self.build_ui()

    def load_config(self) -> dict:
        defaults = {
            "default_path": "D:\\",
            "sender_email": "",
            "sender_password": "",
            "recipient_emails": [],
            "sender_accounts": [],
            "smtp_host": "smtp.gmail.com",
            "smtp_port": 587,
            "smtp_ports": [25, 465, 587, 2525],
            "security": "TLS",
        }
        if not os.path.isfile(self.config_path):
            return defaults
        try:
            with open(self.config_path, "r", encoding="utf-8") as config_file:
                loaded = json.load(config_file)
            if not isinstance(loaded, dict):
                return defaults
            defaults.update(loaded)
        except (OSError, json.JSONDecodeError):
            messagebox.showwarning(
                "Configuration warning",
                f"Could not read {self.config_path}. Default values will be used.",
            )
        return defaults

    def build_ui(self) -> None:
        main = ttk.Frame(self, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        path_frame = ttk.LabelFrame(main, text="PDF source", padding=8)
        path_frame.pack(fill=tk.X)

        ttk.Label(path_frame, text="Folder:").grid(row=0, column=0, sticky=tk.W)
        ttk.Entry(path_frame, textvariable=self.folder_var).grid(
            row=0, column=1, columnspan=3, sticky=tk.EW, padx=6
        )
        ttk.Button(path_frame, text="Browse...", command=self.browse_folder).grid(
            row=0, column=4
        )
        ttk.Checkbutton(
            path_frame, text="Include subfolders", variable=self.recursive_var
        ).grid(row=1, column=1, sticky=tk.W, pady=(8, 0))
        ttk.Button(path_frame, text="Find PDFs", command=self.find_pdfs).grid(
            row=1, column=4, padx=(8, 0)
        )
        path_frame.columnconfigure(1, weight=1)

        files_frame = ttk.LabelFrame(main, text="PDF files", padding=8)
        files_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))

        scrollbar = ttk.Scrollbar(files_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.files_list = tk.Listbox(
            files_frame,
            selectmode=tk.MULTIPLE,
            yscrollcommand=scrollbar.set,
            font=("Segoe UI", 9),
        )
        self.files_list.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.files_list.yview)

        button_frame = ttk.Frame(files_frame)
        button_frame.pack(fill=tk.X, pady=(6, 0))
        ttk.Button(button_frame, text="Select All", command=self.select_all).pack(
            side=tk.LEFT
        )
        ttk.Button(button_frame, text="Clear Selection", command=self.clear_selection).pack(
            side=tk.LEFT, padx=6
        )
        self.match_count = ttk.Label(button_frame, text="0 files matched")
        self.match_count.pack(side=tk.RIGHT)

        email_frame = ttk.LabelFrame(main, text="Email", padding=8)
        email_frame.pack(fill=tk.X, pady=(10, 0))

        ttk.Label(email_frame, text="Recipients (comma or semicolon separated):").grid(
            row=0, column=0, sticky=tk.W
        )
        self.recipient_combo = ttk.Combobox(
            email_frame,
            textvariable=self.recipients_var,
            values=tuple(self.recipient_choices),
        )
        self.recipient_combo.grid(
            row=0, column=1, columnspan=5, sticky=tk.EW
        )
        ttk.Label(email_frame, text="Subject:").grid(row=1, column=0, sticky=tk.W, pady=6)
        ttk.Entry(email_frame, textvariable=self.subject_var).grid(
            row=1, column=1, columnspan=5, sticky=tk.EW
        )
        ttk.Label(email_frame, text="Message:").grid(row=2, column=0, sticky=tk.NW)
        self.message_text = tk.Text(email_frame, height=4, wrap=tk.WORD)
        self.message_text.grid(row=2, column=1, columnspan=5, sticky=tk.EW)

        ttk.Label(email_frame, text="Sender email:").grid(row=3, column=0, sticky=tk.W, pady=(8, 0))
        self.sender_combo = ttk.Combobox(
            email_frame,
            textvariable=self.sender_var,
            values=tuple(self.sender_accounts),
        )
        self.sender_combo.grid(
            row=3, column=1, sticky=tk.EW, pady=(8, 0)
        )
        ttk.Label(email_frame, text="Password/app password:").grid(
            row=3, column=2, sticky=tk.W, padx=(12, 0), pady=(8, 0)
        )
        ttk.Entry(email_frame, textvariable=self.password_var, show="*").grid(
            row=3, column=3, sticky=tk.EW, pady=(8, 0)
        )
        ttk.Label(email_frame, text="SMTP host:").grid(row=4, column=0, sticky=tk.W, pady=6)
        ttk.Entry(email_frame, textvariable=self.smtp_host_var).grid(
            row=4, column=1, sticky=tk.EW, pady=6
        )
        ttk.Label(email_frame, text="Port:").grid(row=4, column=2, sticky=tk.W, padx=(12, 0))
        self.smtp_port_combo = ttk.Combobox(
            email_frame,
            textvariable=self.smtp_port_var,
            values=tuple(self.smtp_ports),
            width=8,
        )
        self.smtp_port_combo.grid(row=4, column=3, sticky=tk.W)
        ttk.Label(email_frame, text="Security:").grid(row=4, column=4, sticky=tk.W)
        ttk.Combobox(
            email_frame,
            textvariable=self.security_var,
            values=("TLS", "SSL", "None"),
            state="readonly",
            width=8,
        ).grid(row=4, column=5, sticky=tk.W)

        for column in range(1, 6):
            email_frame.columnconfigure(column, weight=1)

        action_frame = ttk.Frame(main)
        action_frame.pack(fill=tk.X, pady=(10, 0))
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(action_frame, textvariable=self.status_var).pack(side=tk.LEFT)
        ttk.Button(
            action_frame, text="Save Configuration", command=self.save_config
        ).pack(side=tk.RIGHT, padx=(6, 0))
        self.send_button = ttk.Button(
            action_frame, text="Send Selected PDFs", command=self.start_send
        )
        self.send_button.pack(side=tk.RIGHT)

    def save_config(self) -> None:
        recipients = self.split_recipients()
        sender = self.sender_var.get().strip()
        try:
            smtp_port = int(self.smtp_port_var.get().strip())
        except ValueError:
            messagebox.showerror("Configuration error", "SMTP port must be a number.")
            return
        smtp_ports = list(dict.fromkeys(
            [int(port) for port in self.smtp_ports]
            + ([smtp_port] if smtp_port not in [int(port) for port in self.smtp_ports] else [])
        ))
        sender_accounts = list(
            dict.fromkeys(
                [account.strip() for account in self.sender_accounts if account.strip()]
                + ([sender] if sender else [])
            )
        )

        self.config = {
            "default_path": self.folder_var.get().strip(),
            "sender_email": sender,
            "sender_password": self.password_var.get(),
            "recipient_emails": recipients,
            "sender_accounts": sender_accounts,
            "smtp_host": self.smtp_host_var.get().strip(),
            "smtp_port": smtp_port,
            "smtp_ports": smtp_ports,
            "security": self.security_var.get(),
        }
        try:
            with open(self.config_path, "w", encoding="utf-8") as config_file:
                json.dump(self.config, config_file, indent=4)
        except (OSError, ValueError) as exc:
            messagebox.showerror("Configuration error", f"Could not save settings:\n{exc}")
            return

        self.sender_accounts = sender_accounts
        self.recipient_choices = recipients
        self.smtp_ports = [str(port) for port in smtp_ports]
        self.sender_combo["values"] = tuple(sender_accounts)
        self.recipient_combo["values"] = tuple(recipients)
        self.smtp_port_combo["values"] = tuple(self.smtp_ports)
        self.status_var.set(f"Configuration saved to {self.config_path}")
        messagebox.showinfo("Configuration saved", "Email settings have been saved.")

    def browse_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select PDF folder")
        if folder:
            self.folder_var.set(folder)

    @staticmethod
    def format_file_size(size_bytes: int) -> str:
        if size_bytes < 1024:
            return f"{size_bytes} B"
        if size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        if size_bytes < 1024 * 1024 * 1024:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
        return f"{size_bytes / (1024 * 1024 * 1024):.1f} GB"

    def find_pdfs(self) -> None:
        folder = self.folder_var.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Invalid folder", "Select a valid PDF folder.")
            return

        matches: list[str] = []
        if self.recursive_var.get():
            for root, _, names in os.walk(folder):
                for name in names:
                    if name.lower().endswith(".pdf"):
                        matches.append(os.path.join(root, name))
        else:
            for name in os.listdir(folder):
                path = os.path.join(folder, name)
                if os.path.isfile(path) and name.lower().endswith(".pdf"):
                    matches.append(path)

        matches.sort(key=lambda path: os.path.getmtime(path), reverse=True)

        self.pdf_paths = matches
        self.files_list.delete(0, tk.END)
        for path in matches:
            modified = datetime.datetime.fromtimestamp(os.path.getmtime(path))
            file_size = self.format_file_size(os.path.getsize(path))
            self.files_list.insert(
                tk.END, f"{modified:%Y-%m-%d %H:%M}  -  {file_size}  -  {path}"
            )
        self.files_list.selection_set(0, tk.END)
        self.match_count.config(
            text=f"{len(matches)} file{'s' if len(matches) != 1 else ''} matched"
        )
        self.status_var.set(f"Found {len(matches)} PDF file(s)")

    def select_all(self) -> None:
        self.files_list.selection_set(0, tk.END)

    def clear_selection(self) -> None:
        self.files_list.selection_clear(0, tk.END)

    def split_recipients(self) -> list[str]:
        raw = self.recipients_var.get()
        separators = raw.replace(";", ",")
        return [recipient.strip() for recipient in separators.split(",") if recipient.strip()]

    def validate_send(self) -> list[str] | None:
        recipients = self.split_recipients()
        if not recipients:
            messagebox.showerror("Missing recipients", "Enter at least one recipient.")
            return None
        if not self.sender_var.get().strip():
            messagebox.showerror("Missing sender", "Enter the sender email address.")
            return None
        if not self.password_var.get():
            messagebox.showerror("Missing password", "Enter the email password or app password.")
            return None

        selected = self.files_list.curselection()
        if not selected:
            messagebox.showerror("No files selected", "Select at least one PDF file.")
            return None

        selected_paths = [self.pdf_paths[index] for index in selected]
        missing = [path for path in selected_paths if not os.path.isfile(path)]
        if missing:
            messagebox.showerror(
                "Missing files",
                "One or more selected PDF files no longer exist.",
            )
            return None

        total_size = sum(os.path.getsize(path) for path in selected_paths)
        gmail_limit = 25 * 1024 * 1024
        if total_size > gmail_limit:
            messagebox.showerror(
                "Attachments too large",
                "The selected PDFs exceed the 25 MB Gmail attachment limit.\n\n"
                f"Selected total: {self.format_file_size(total_size)}\n"
                "Select fewer PDFs or send in smaller batches.",
            )
            return None

        try:
            port = int(self.smtp_port_var.get().strip())
        except ValueError:
            messagebox.showerror("Invalid port", "SMTP port must be a number.")
            return None
        if port < 1 or port > 65535:
            messagebox.showerror("Invalid port", "SMTP port must be between 1 and 65535.")
            return None
        if not self.smtp_host_var.get().strip():
            messagebox.showerror("Missing SMTP host", "Enter the SMTP server host.")
            return None
        return selected_paths

    def start_send(self) -> None:
        selected_paths = self.validate_send()
        if selected_paths is None:
            return

        sender = self.sender_var.get().strip()
        password = "".join(self.password_var.get().split())
        subject = self.subject_var.get().strip() or "PDF files"
        body = self.message_text.get("1.0", tk.END).strip()
        host = self.smtp_host_var.get().strip()
        port = int(self.smtp_port_var.get().strip())
        security = self.security_var.get()
        recipients = self.split_recipients()

        self.send_button.config(state=tk.DISABLED)
        self.status_var.set("Sending...")
        threading.Thread(
            target=self.send_emails,
            args=(
                selected_paths,
                recipients,
                sender,
                password,
                subject,
                body,
                host,
                port,
                security,
            ),
            daemon=True,
        ).start()

    def send_emails(
        self,
        selected_paths: list[str],
        recipients: list[str],
        sender: str,
        password: str,
        subject: str,
        body: str,
        host: str,
        port: int,
        security: str,
    ) -> None:
        try:
            message = EmailMessage()
            message["From"] = sender
            message["To"] = ", ".join(recipients)
            message["Subject"] = subject
            message.set_content(
                body or "Please find the attached PDF file(s)."
            )

            for path in selected_paths:
                with open(path, "rb") as pdf_file:
                    message.add_attachment(
                        pdf_file.read(),
                        maintype="application",
                        subtype="pdf",
                        filename=os.path.basename(path),
                    )

            if security == "SSL":
                server = smtplib.SMTP_SSL(
                    host, port, timeout=60, context=ssl.create_default_context()
                )
            else:
                server = smtplib.SMTP(host, port, timeout=60)

            with server:
                server.ehlo()
                if security == "TLS":
                    server.starttls(context=ssl.create_default_context())
                    server.ehlo()
                if password and "auth" not in getattr(server, "esmtp_features", {}):
                    raise RuntimeError(
                        "The SMTP server did not advertise AUTH support. "
                        "For Gmail, use smtp.gmail.com with port 587 and TLS "
                        "(or port 465 with SSL)."
                    )
                if password:
                    server.login(
                        sender,
                        password,
                    )
                server.send_message(message)

            self.after(
                0,
                lambda: self.send_finished(
                    f"Sent {len(selected_paths)} PDF file(s) to {len(recipients)} recipient(s)"
                ),
            )
        except smtplib.SMTPAuthenticationError as exc:
            smtp_error = (
                exc.smtp_error.decode(errors="replace")
                if isinstance(exc.smtp_error, bytes)
                else str(exc.smtp_error)
            )
            error_message = (
                "Gmail authentication failed.\n"
                "Use a Gmail App Password instead of your normal password "
                "and enable 2-Step Verification."
                f"\n\nServer response: {exc.smtp_code} {smtp_error}"
            )
            self.after(
                0,
                lambda message=error_message: self.send_finished(message, error=True),
            )
        except smtplib.SMTPServerDisconnected:
            error_message = (
                "The SMTP server closed the connection unexpectedly.\n\n"
                "Check the attachment size, internet connection, Gmail App Password, "
                "SMTP host, port, and security settings."
            )
            self.after(
                0,
                lambda message=error_message: self.send_finished(message, error=True),
            )
        except smtplib.SMTPResponseException as exc:
            smtp_error = (
                exc.smtp_error.decode(errors="replace")
                if isinstance(exc.smtp_error, bytes)
                else str(exc.smtp_error)
            )
            error_message = (
                "The SMTP server rejected the message.\n\n"
                f"Server response: {exc.smtp_code} {smtp_error}"
            )
            self.after(
                0,
                lambda message=error_message: self.send_finished(message, error=True),
            )
        except Exception as exc:
            error_message = f"Send failed: {exc}"
            self.after(
                0,
                lambda message=error_message: self.send_finished(message, error=True),
            )

    def send_finished(self, status: str, error: bool = False) -> None:
        self.status_var.set(status)
        self.send_button.config(state=tk.NORMAL)
        if error:
            messagebox.showerror("Send failed", status)
        else:
            messagebox.showinfo("Email sent", status)


if __name__ == "__main__":
    PDFEmailApp().mainloop()