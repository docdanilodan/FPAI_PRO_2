from __future__ import annotations

from pathlib import Path
import imaplib
import email
from email.header import decode_header
from datetime import datetime
import re
from typing import Iterable

from .utils import safe_filename, unique_path
from .config import DEFAULT_ALLOWED_SENDERS

def decode_mime(value: str | None) -> str:
    if not value:
        return ""
    parts = decode_header(value)
    out = ""
    for text, enc in parts:
        if isinstance(text, bytes):
            out += text.decode(enc or "utf-8", errors="ignore")
        else:
            out += text
    return out

def sender_allowed(sender: str, allowed: Iterable[str]) -> bool:
    allowed = [a.lower().strip() for a in allowed if a.strip()]
    if not allowed:
        return True
    s = (sender or "").lower()
    return any(a in s for a in allowed)

def download_attachments(
    host: str,
    port: int,
    username: str,
    password: str,
    imap_folder: str,
    output_dir: str | Path,
    allowed_senders: list[str] | None = None,
    limit: int = 30,
    delete_after_download: bool = False,
    save_eml: bool = True,
) -> list[dict]:
    allowed_senders = allowed_senders if allowed_senders is not None else DEFAULT_ALLOWED_SENDERS
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    results: list[dict] = []

    mail = imaplib.IMAP4_SSL(host, int(port))
    try:
        mail.login(username, password)
        mail.select(imap_folder or "INBOX")
        status, data = mail.search(None, "ALL")
        if status != "OK":
            return [{"ok": False, "message": "Ricerca IMAP non riuscita."}]
        ids = data[0].split()[-int(limit):]
        for msg_id in reversed(ids):
            status, msg_data = mail.fetch(msg_id, "(RFC822)")
            if status != "OK" or not msg_data:
                continue
            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)
            sender = decode_mime(msg.get("From"))
            subject = decode_mime(msg.get("Subject")) or "senza_oggetto"
            date_hdr = msg.get("Date") or ""
            if not sender_allowed(sender, allowed_senders):
                continue
            mail_dir = out / safe_filename(sender, 80) / datetime.now().strftime("%m-%Y")
            mail_dir.mkdir(parents=True, exist_ok=True)
            saved_files = []
            if save_eml:
                eml_path = unique_path(mail_dir / f"{safe_filename(subject, 100)}.eml")
                eml_path.write_bytes(raw)
                saved_files.append(str(eml_path))
            for part in msg.walk():
                if part.get_content_maintype() == "multipart":
                    continue
                filename = decode_mime(part.get_filename())
                if not filename:
                    continue
                ext = Path(filename).suffix.lower()
                # Evita immagini automatiche/firme/loghi.
                if ext in {".png", ".jpg", ".jpeg", ".gif", ".webp"} and "image" in (part.get_content_type() or ""):
                    if (part.get("Content-ID") or "") or int(part.get("Content-Length") or 0) < 50000:
                        continue
                payload = part.get_payload(decode=True)
                if not payload:
                    continue
                file_path = unique_path(mail_dir / safe_filename(filename, 150))
                file_path.write_bytes(payload)
                saved_files.append(str(file_path))
            if saved_files:
                results.append({"ok": True, "sender": sender, "subject": subject, "files": saved_files})
                if delete_after_download:
                    mail.store(msg_id, "+FLAGS", "\\Deleted")
        if delete_after_download:
            mail.expunge()
        return results
    finally:
        try:
            mail.logout()
        except Exception:
            pass
