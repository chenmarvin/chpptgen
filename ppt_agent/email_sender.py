"""
Send the generated PPT via SMTP email.

Configuration is read from environment variables (loaded from .env by gui.py):
  EMAIL_SMTP_HOST     — e.g. smtp.gmail.com
  EMAIL_SMTP_PORT     — e.g. 587
  EMAIL_SENDER        — sender address
  EMAIL_PASSWORD      — SMTP password / app-password
  EMAIL_RECIPIENTS    — comma-separated list of recipient addresses
"""

import os
import smtplib
import ssl
from email.message import EmailMessage


def send_ppt_email(
    ppt_path: str,
    sunday_str: str,
    log_cb=None,
) -> None:
    """
    Send *ppt_path* as an attachment to all configured recipients.

    Raises on any error so callers can show a useful message.
    *log_cb* is an optional callable(str) for progress messages.
    """

    def _log(msg):
        if log_cb:
            log_cb(msg)

    # ── Read config from environment ────────────────────────────────────────
    smtp_host = os.environ.get("EMAIL_SMTP_HOST", "").strip()
    smtp_port = int(os.environ.get("EMAIL_SMTP_PORT", "587").strip())
    sender = os.environ.get("EMAIL_SENDER", "").strip()
    password = os.environ.get("EMAIL_PASSWORD", "").strip()
    recipients_raw = os.environ.get("EMAIL_RECIPIENTS", "").strip()

    if not smtp_host:
        raise ValueError("尚未設定 SMTP 伺服器 (EMAIL_SMTP_HOST)")
    if not sender:
        raise ValueError("尚未設定寄件人信箱 (EMAIL_SENDER)")
    if not password:
        raise ValueError("尚未設定 SMTP 密碼 (EMAIL_PASSWORD)")
    if not recipients_raw:
        raise ValueError("尚未設定收件人 (EMAIL_RECIPIENTS)")

    recipients = [r.strip() for r in recipients_raw.split(",") if r.strip()]
    if not recipients:
        raise ValueError("收件人清單為空")

    filename = os.path.basename(ppt_path)

    # ── Build message ────────────────────────────────────────────────────────
    msg = EmailMessage()
    msg["Subject"] = f"客語堂敬拜PPT — {sunday_str}"
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    msg.set_content(
        f"各位好，\n\n附件是 {sunday_str} 主日客語堂敬拜投影片，請查收。\n\n願主賜福！"
    )

    with open(ppt_path, "rb") as f:
        data = f.read()

    msg.add_attachment(
        data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.presentationml.presentation",
        filename=filename,
    )

    # ── Connect and send ─────────────────────────────────────────────────────
    _log(f"連線至 {smtp_host}:{smtp_port} ...")
    context = ssl.create_default_context()

    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.ehlo()
        server.starttls(context=context)
        server.ehlo()
        _log("登入中...")
        server.login(sender, password)
        _log(f"寄送至: {', '.join(recipients)}")
        server.send_message(msg)

    _log(f"✓ 郵件已寄出 ({filename})")
