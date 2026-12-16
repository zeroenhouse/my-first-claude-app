"""メール送信。送信サービスはまだ決めていないので、送り方を差し替えられるようにしておく。

ANYLINK_MAIL_BACKEND
  outbox（初期値）: 送らずに ANYLINK_MAIL_OUTBOX（初期値 ./outbox）へ .eml として保存する。開発・確認用
  smtp           : ANYLINK_SMTP_HOST / PORT / USER / PASSWORD / ANYLINK_MAIL_FROM で SMTP（STARTTLS）送信する
  memory         : テスト用。送った内容を一覧に残すだけ
"""

from __future__ import annotations

import os
import smtplib
import time
from email.message import EmailMessage
from pathlib import Path


def _message(sender: str, to: str, subject: str, body: str) -> EmailMessage:
    msg = EmailMessage()
    msg["From"], msg["To"], msg["Subject"] = sender, to, subject
    msg.set_content(body)
    return msg


class MemoryMailer:
    def __init__(self):
        self.sent: list[EmailMessage] = []

    def send(self, to: str, subject: str, body: str) -> None:
        self.sent.append(_message("noreply@anylink.invalid", to, subject, body))


class OutboxMailer:
    """送信せずにファイルへ保存する。"""

    def __init__(self, directory: str):
        self.dir = Path(directory)

    def send(self, to: str, subject: str, body: str) -> None:
        self.dir.mkdir(parents=True, exist_ok=True)
        path = self.dir / f"{time.strftime('%Y%m%d-%H%M%S')}-{time.time_ns() % 10**9}.eml"
        path.write_bytes(bytes(_message("noreply@anylink.invalid", to, subject, body)))


class SmtpMailer:
    def __init__(self, host: str, port: int, user: str, password: str, sender: str):
        self.host, self.port, self.user, self.password, self.sender = host, port, user, password, sender

    def send(self, to: str, subject: str, body: str) -> None:
        with smtplib.SMTP(self.host, self.port, timeout=15) as s:
            s.starttls()
            if self.user:
                s.login(self.user, self.password)
            s.send_message(_message(self.sender, to, subject, body))


def mailer_from_env():
    backend = os.environ.get("ANYLINK_MAIL_BACKEND", "outbox")
    if backend == "smtp":
        sender = os.environ.get("ANYLINK_MAIL_FROM", "")
        host = os.environ.get("ANYLINK_SMTP_HOST", "")
        if not sender or not host:
            raise RuntimeError("SMTP送信には ANYLINK_SMTP_HOST と ANYLINK_MAIL_FROM が要ります")
        return SmtpMailer(host, int(os.environ.get("ANYLINK_SMTP_PORT", "587")),
                          os.environ.get("ANYLINK_SMTP_USER", ""), os.environ.get("ANYLINK_SMTP_PASSWORD", ""), sender)
    if backend == "memory":
        return MemoryMailer()
    return OutboxMailer(os.environ.get("ANYLINK_MAIL_OUTBOX", "outbox"))
