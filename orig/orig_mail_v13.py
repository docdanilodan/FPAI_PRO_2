# -*- coding: utf-8 -*-
"""
FinancePlus - Scarica allegati/email da piu account IMAP

Versione v13 SUPER UNICO - archivio intelligente, dashboard, indice HTML, export ZIP, database, ricerca, clienti, da verificare
- Configurazione fino a 3 caselle email da cui scaricare allegati:
  1) Account principale
  2) pratiche@financeplus.tech
  3) d.dangelo@financeplus.tech
- Ogni account ha email, password app/IMAP, host, porta, cartella IMAP e SSL.
- Salvataggio configurazione locale per non reinserire i dati ogni volta.
- Lista multipla di mittenti da monitorare, modificabile dalla finestra.
- Password app Gmail normalizzata automaticamente togliendo gli spazi.
- Pulsante TEST CONNESSIONI per verificare tutti gli account attivi.
- Download allegati e, opzionalmente, salvataggio della mail completa in .eml.
- Percorsi Windows accorciati automaticamente per evitare errore [Errno 2] / path troppo lungo.
- Casella Mostra password per vedere o nascondere le password app/IMAP mentre vengono digitate.
- Archivio nuovo: cartella mittente / mese anno, senza sottocartella azienda.
- Report PDF automatici per scarico e pulsante REPORT PDF.
- Pulsante DOCUMENTI con navigazione cartelle e anteprima file con scrollbar verticale/orizzontale.
- Data nei nomi file e nei report in formato giorno-mese-anno / giorno/mese/anno.
- Campi Data inizio e Data fine con pulsante Calendario, senza dover scrivere la data a mano.

REQUISITI:
- Python 3.9+
- Per Gmail/Google Workspace: usare Password per le app, non la password normale.
- Gmail/Google Workspace IMAP: imap.gmail.com porta 993.
"""

import os
import sys
import re
import ssl
import subprocess
import textwrap
import json
import calendar
import sqlite3
import shutil
import io
import zipfile
import xml.etree.ElementTree as ET
import base64
import ctypes
from ctypes import wintypes
import imaplib
import hashlib
import email
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from email.header import decode_header
from email.utils import parsedate_to_datetime
from datetime import datetime, timedelta
from pathlib import Path

APP_NAME = "FinancePlus Mail Downloader"
CONFIG_PATH = Path.home() / ".financeplus_mail_downloader_config.json"
MAX_ACCOUNTS = 6
MAX_WINDOWS_PATH = 235
MAX_FOLDER_COMPONENT = 50
MAX_ATTACHMENT_NAME = 95
MAX_EML_NAME = 95
REPORT_FOLDER_NAME = "_REPORT_PDF"
CLIENTS_FOLDER_NAME = "_CLIENTI"
VERIFY_FOLDER_NAME = "_DA_VERIFICARE"
BACKUP_FOLDER_NAME = "_BACKUP"
LOG_FOLDER_NAME = "_LOG"
INDEX_HTML_NAME = "INDICE_ARCHIVIO_FINANCEPLUS.html"
DB_FILE_NAME = "financeplus_mail_archive.db"
DEFAULT_GMAIL_LABEL = "Scaricata FinancePlus"
PREVIEW_MAX_CHARS = 180000
IMAGE_EXTENSIONS_SKIP = {
    ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff",
    ".webp", ".heic", ".heif", ".svg", ".ico"
}

DOCUMENT_KEYWORDS = {
    "Visura Camerale": ["registro imprese", "camera di commercio", "rea", "visura", "cciaa"],
    "Bilancio": ["stato patrimoniale", "conto economico", "nota integrativa", "bilancio", "rendiconto finanziario"],
    "Centrale Rischi": ["centrale dei rischi", "banca d'italia", "accordato", "utilizzato", "sconfinamento", "garanzie ricevute"],
    "Estratto Conto": ["estratto conto", "saldo iniziale", "saldo finale", "movimenti", "valuta", "contabile"],
    "Contratto": ["contratto", "accordo", "fornitura", "mandato", "scrittura privata", "condizioni generali"],
    "Fattura": ["fattura", "imponibile", "iva", "totale documento", "fattura elettronica"],
    "Documento Identita": ["carta d'identita", "carta di identita", "passaporto", "patente", "codice fiscale"],
    "PEC-Mail": ["posta elettronica certificata", "ricevuta di accettazione", "ricevuta di avvenuta consegna"],
}

MESI_IT = {
    1: "gennaio", 2: "febbraio", 3: "marzo", 4: "aprile",
    5: "maggio", 6: "giugno", 7: "luglio", 8: "agosto",
    9: "settembre", 10: "ottobre", 11: "novembre", 12: "dicembre",
}

MITTENTI_DEFAULT = [
    "elibetty731@gmail.com",
    "Valentinaboratto82@gmail.com",
    "stefano.faraone@eurofintechsrl.it",
    "praticheBS@proton.me",
    "sergio.pedolazzi@katudi.it",
    "paolo.baldinelli@katudi.it",
    "pratiche@katudi.it",
    "niccolo.sovico@ener2crowd.com",
]

ACCOUNT_DEFAULTS = [
    {
        "label": "Account 1",
        "enabled": True,
        "email": "",
        "password": "",
        "host": "imap.gmail.com",
        "port": "993",
        "mailbox": "INBOX",
        "ignore_ssl": True,
    },
    {
        "label": "FinancePlus pratiche",
        "enabled": False,
        "email": "pratiche@financeplus.tech",
        "password": "",
        "host": "imap.gmail.com",
        "port": "993",
        "mailbox": "INBOX",
        "ignore_ssl": True,
    },
    {
        "label": "FinancePlus d.dangelo",
        "enabled": False,
        "email": "d.dangelo@financeplus.tech",
        "password": "",
        "host": "imap.gmail.com",
        "port": "993",
        "mailbox": "INBOX",
        "ignore_ssl": True,
    },
]

PAROLE_DA_ESCLUDERE_AZIENDA = {
    "richiesta", "finanziamento", "documentazione", "documenti", "integrazione",
    "fattura", "fatture", "contratto", "contratti", "firma", "firmato", "kyc",
    "delibera", "pagamento", "urgente", "pratica", "pratiche", "invio", "fw",
    "fwd", "re", "i", "r", "mail", "allegati", "allegato"
}


def desktop_path() -> Path:
    d = Path.home() / "Desktop"
    return d if d.exists() else Path.home()


def mese_anno(dt=None) -> str:
    """Restituisce il nome cartella del mese corrente/scarico, es. 'luglio 2026'."""
    dt = dt or datetime.now()
    return f"{MESI_IT.get(dt.month, str(dt.month))} {dt.year}"



def data_nome_file(dt=None) -> str:
    """Data per nomi file: giorno-mese-anno, es. 07-05-2026."""
    dt = dt or datetime.now()
    return dt.strftime("%d-%m-%Y")


def data_report(dt=None) -> str:
    """Data per report CSV/PDF: giorno/mese/anno, es. 07/05/2026."""
    dt = dt or datetime.now()
    return dt.strftime("%d/%m/%Y")

def current_month_range():
    now = datetime.now()
    start = now.replace(day=1).strftime("%Y-%m-%d")
    # data fine prudente: ultimo giorno del mese corrente
    if now.month == 12:
        next_month = now.replace(year=now.year + 1, month=1, day=1)
    else:
        next_month = now.replace(month=now.month + 1, day=1)
    end_dt = next_month - timedelta(days=1)
    return start, end_dt.strftime("%Y-%m-%d")


def open_path(path):
    """Apre file o cartella con il programma predefinito del sistema operativo."""
    path = str(path)
    try:
        if os.name == "nt":
            os.startfile(path)  # noqa: S606 - azione richiesta dall'utente
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Errore apertura", f"Non riesco ad aprire:\n{path}\n\n{e}")


def copy_default_accounts():
    return [dict(x) for x in ACCOUNT_DEFAULTS]


def default_config():
    start_default, end_default = current_month_range()
    return {
        "version": 13,
        "save_password": False,
        "save_eml": True,
        "skip_images": True,
        "use_verify_folder": True,
        "read_document_content": True,
        "create_client_archive": True,
        "use_sqlite": True,
        "apply_gmail_label": False,
        "gmail_label": DEFAULT_GMAIL_LABEL,
        "backup_folder": "",
        "data_inizio": start_default,
        "data_fine": end_default,
        "cartella": str(desktop_path() / "Mail scaricate allegati"),
        "mittenti": MITTENTI_DEFAULT,
        "accounts": copy_default_accounts(),
    }


def _dpapi_cryptprotect(data: bytes) -> bytes:
    """Protegge dati con Windows DPAPI. Su altri sistemi solleva eccezione."""
    if os.name != "nt":
        raise OSError("DPAPI disponibile solo su Windows")

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    in_buffer = ctypes.create_string_buffer(data)
    blob_in = DATA_BLOB(len(data), ctypes.cast(in_buffer, ctypes.POINTER(ctypes.c_char)))
    blob_out = DATA_BLOB()
    if not ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out)
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)


def _dpapi_cryptunprotect(data: bytes) -> bytes:
    if os.name != "nt":
        raise OSError("DPAPI disponibile solo su Windows")

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    in_buffer = ctypes.create_string_buffer(data)
    blob_in = DATA_BLOB(len(data), ctypes.cast(in_buffer, ctypes.POINTER(ctypes.c_char)))
    blob_out = DATA_BLOB()
    if not ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out)
    ):
        raise ctypes.WinError()
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)


def protect_secret(value: str):
    value = value or ""
    if not value:
        return ""
    if os.name == "nt":
        try:
            blob = _dpapi_cryptprotect(value.encode("utf-8"))
            return {"scheme": "windows-dpapi", "value": base64.b64encode(blob).decode("ascii")}
        except Exception:
            pass
    return {"scheme": "plain", "value": value}


def unprotect_secret(value):
    if isinstance(value, dict):
        scheme = value.get("scheme")
        data = value.get("value", "")
        if scheme == "windows-dpapi":
            try:
                raw = base64.b64decode(data.encode("ascii"))
                return _dpapi_cryptunprotect(raw).decode("utf-8", errors="replace")
            except Exception:
                return ""
        if scheme == "plain":
            return str(data or "")
        return ""
    return str(value or "")


def merge_account(default_account, loaded_account):
    out = dict(default_account)
    if isinstance(loaded_account, dict):
        out.update(loaded_account)
    out["email"] = normalize_email(out.get("email", ""))
    out["password"] = normalize_app_password(unprotect_secret(out.get("password", "")))
    out["host"] = (out.get("host") or "imap.gmail.com").strip()
    out["port"] = (str(out.get("port") or "993")).strip()
    out["mailbox"] = (out.get("mailbox") or "INBOX").strip()
    out["enabled"] = bool(out.get("enabled", False))
    out["ignore_ssl"] = bool(out.get("ignore_ssl", True))
    return out


def normalize_accounts(accounts):
    defaults = copy_default_accounts()
    clean = []
    if isinstance(accounts, list):
        for i in range(max(len(defaults), len(accounts))):
            default_acc = defaults[i] if i < len(defaults) else {
                "label": f"Account {i + 1}",
                "enabled": False,
                "email": "",
                "password": "",
                "host": "imap.gmail.com",
                "port": "993",
                "mailbox": "INBOX",
                "ignore_ssl": True,
            }
            loaded_acc = accounts[i] if i < len(accounts) else {}
            clean.append(merge_account(default_acc, loaded_acc))
    else:
        clean = defaults
        while len(clean) < MAX_ACCOUNTS:
            i = len(clean)
            clean.append({
                "label": f"Account {i + 1}",
                "enabled": False,
                "email": "",
                "password": "",
                "host": "imap.gmail.com",
                "port": "993",
                "mailbox": "INBOX",
                "ignore_ssl": True,
            })
    return clean[:MAX_ACCOUNTS]


def load_config_file():
    cfg = default_config()
    if CONFIG_PATH.exists():
        try:
            loaded = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                cfg.update(loaded)
        except Exception:
            pass

    # Migrazione automatica dalla versione precedente con un solo account.
    if "accounts" not in cfg or not isinstance(cfg.get("accounts"), list):
        accounts = copy_default_accounts()
        accounts[0]["email"] = normalize_email(cfg.get("username", ""))
        accounts[0]["password"] = normalize_app_password(cfg.get("password", ""))
        accounts[0]["host"] = (cfg.get("host") or "imap.gmail.com").strip()
        accounts[0]["port"] = (str(cfg.get("port") or "993")).strip()
        accounts[0]["mailbox"] = (cfg.get("mailbox") or "INBOX").strip()
        accounts[0]["ignore_ssl"] = bool(cfg.get("ignore_ssl", True))
        accounts[0]["enabled"] = bool(accounts[0]["email"])
        cfg["accounts"] = accounts

    cfg["accounts"] = normalize_accounts(cfg.get("accounts"))

    if not isinstance(cfg.get("mittenti"), list):
        cfg["mittenti"] = MITTENTI_DEFAULT

    cfg.setdefault("save_password", False)
    cfg.setdefault("save_eml", True)
    cfg.setdefault("skip_images", True)
    cfg.setdefault("use_verify_folder", True)
    cfg.setdefault("read_document_content", True)
    cfg.setdefault("create_client_archive", True)
    cfg.setdefault("use_sqlite", True)
    cfg.setdefault("apply_gmail_label", False)
    cfg.setdefault("gmail_label", DEFAULT_GMAIL_LABEL)
    cfg.setdefault("backup_folder", "")
    start_default, end_default = current_month_range()
    cfg.setdefault("data_inizio", start_default)
    cfg.setdefault("data_fine", end_default)
    cfg.setdefault("cartella", str(desktop_path() / "Mail scaricate allegati"))
    return cfg


def save_config_file(cfg: dict):
    CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def normalize_app_password(value: str) -> str:
    return re.sub(r"\s+", "", value or "")


def normalize_email(value: str) -> str:
    return (value or "").strip().strip(",;").lower()


def normalize_mittenti(lines):
    clean = []
    seen = set()
    for x in lines:
        m = normalize_email(x)
        if not m:
            continue
        key = m.lower()
        if key not in seen:
            seen.add(key)
            clean.append(m)
    return clean


def is_image_attachment(filename: str, part=None) -> bool:
    """Riconosce allegati immagine da estensione o MIME type."""
    suffix = Path(filename or "").suffix.lower()
    if suffix in IMAGE_EXTENSIONS_SKIP:
        return True
    try:
        content_type = (part.get_content_type() or "").lower()
        if content_type.startswith("image/"):
            return True
    except Exception:
        pass
    return False


def clean_filename(value: str, max_len: int = 120) -> str:
    value = value or "SENZA_NOME"
    value = decode_mime_words(value)
    value = value.replace("\n", " ").replace("\r", " ")
    value = re.sub(r'[<>:"/\\|?*]+', "_", value)
    value = re.sub(r"\s+", " ", value).strip(" ._")
    return (value[:max_len].strip(" ._") or "SENZA_NOME")


def short_hash(value: str, length: int = 8) -> str:
    return hashlib.md5((value or "").encode("utf-8", errors="ignore")).hexdigest()[:length]


def shorten_text(value: str, max_len: int, suffix_hash: bool = True) -> str:
    """Accorcia un testo mantenendolo leggibile e stabile per Windows."""
    value = clean_filename(value, max_len=max(max_len, 10))
    if len(value) <= max_len:
        return value
    if not suffix_hash or max_len <= 12:
        return value[:max_len].strip(" ._") or "SENZA_NOME"
    h = short_hash(value, 8)
    keep = max_len - len(h) - 1
    return f"{value[:keep].strip(' ._')}_{h}"


def shorten_keep_extension(filename: str, max_len: int) -> str:
    filename = clean_filename(filename, max_len=240)
    suffix = Path(filename).suffix
    stem = Path(filename).stem or "file"
    if len(filename) <= max_len:
        return filename
    if len(suffix) > 12:
        suffix = ""
    max_stem = max_len - len(suffix)
    return shorten_text(stem, max_stem, suffix_hash=True) + suffix


def safe_folder(value: str) -> str:
    return shorten_text(value, MAX_FOLDER_COMPONENT, suffix_hash=True)


def make_attachment_filename(date_str: str, azienda: str, original_filename: str) -> str:
    """Nome allegato: AZIENDA_nomefile_GG-MM-AAAA.estensione, con protezione path lungo."""
    original_filename = clean_filename(original_filename, 160)
    suffix = Path(original_filename).suffix
    original_stem = Path(original_filename).stem or "allegato"
    azienda_short = shorten_text(azienda, 34, suffix_hash=True)
    stem_short = shorten_text(original_stem, 42, suffix_hash=True)
    candidate = f"{azienda_short}_{stem_short}_{date_str}{suffix}"
    return shorten_keep_extension(candidate, MAX_ATTACHMENT_NAME)


def make_eml_filename(date_str: str, azienda: str, subject: str) -> str:
    azienda_short = shorten_text(azienda, 30, suffix_hash=True)
    subject_short = shorten_text(subject or "email", 44, suffix_hash=True)
    candidate = f"{azienda_short}_{subject_short}_{date_str}.eml"
    return shorten_keep_extension(candidate, MAX_EML_NAME)


def add_windows_long_path_prefix(path: Path) -> str:
    """Permette a Windows di scrivere anche se il percorso supera il limite storico."""
    raw = str(path)
    if not raw:
        return raw
    if raw.startswith("\\\\?\\"):
        return raw
    if re.match(r"^[A-Za-z]:\\", raw):
        return "\\\\?\\" + raw
    if raw.startswith("\\\\"):
        return "\\\\?\\UNC\\" + raw.lstrip("\\")
    return raw


def path_too_long(path: Path) -> bool:
    # Su Windows il limite tradizionale e circa 260 caratteri; teniamo margine.
    return len(str(path)) > MAX_WINDOWS_PATH


def compact_path_if_needed(path: Path) -> Path:
    """Ultima difesa: se il percorso e ancora troppo lungo, accorcia il nome file."""
    if not path_too_long(path):
        return path
    suffix = path.suffix
    parent = path.parent
    base_name = shorten_text(path.stem, 55, suffix_hash=True) + suffix
    compact = parent / base_name
    if not path_too_long(compact):
        return compact

    # Se anche cosi e troppo lungo, accorcia anche l'ultima cartella azienda.
    parts = list(parent.parts)
    if len(parts) >= 4:
        parts[-3] = safe_folder(parts[-3])
        parent2 = Path(*parts)
        compact = parent2 / base_name
    return compact


def decode_mime_words(s: str) -> str:
    if not s:
        return ""
    parts = decode_header(s)
    out = []
    for text, enc in parts:
        if isinstance(text, bytes):
            try:
                out.append(text.decode(enc or "utf-8", errors="replace"))
            except Exception:
                out.append(text.decode("utf-8", errors="replace"))
        else:
            out.append(text)
    return "".join(out)


def message_text(msg) -> str:
    chunks = []
    for part in msg.walk():
        ctype = part.get_content_type()
        disp = str(part.get("Content-Disposition", "")).lower()
        if ctype in ("text/plain", "text/html") and "attachment" not in disp:
            try:
                payload = part.get_payload(decode=True)
                if payload:
                    charset = part.get_content_charset() or "utf-8"
                    txt = payload.decode(charset, errors="replace")
                    if ctype == "text/html":
                        txt = re.sub(r"<[^>]+>", " ", txt)
                    chunks.append(txt)
            except Exception:
                pass
    return "\n".join(chunks)


def normalizza_societa(name: str) -> str:
    name = re.sub(r"\b[\w.-]+\.(?:pdf|docx?|xlsx?|csv|xml|zip|rar|p7m)\b", " ", name or "", flags=re.IGNORECASE)
    name = re.sub(r"(?i)\b(visura|camerale|bilancio|centrale|rischi|fattura|integrazioni|richieste|pratica|registro|imprese|camera|commercio|documento|allegato|mail|pec)\b", " ", name)
    name = re.sub(r"\s+", " ", name).strip(" ._-")

    # Se la regex ha catturato troppo contesto, conserva l'ultima ragione sociale plausibile.
    forms = r"(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|S\.?A\.?S\.?|SAS|S\.?N\.?C\.?|SNC|COOPERATIVA)"
    matches = list(re.finditer(rf"((?:[A-Z0-9&'À-ÿ\.]+\s+){{0,6}}?{forms})\b", name, flags=re.IGNORECASE))
    if matches:
        name = matches[-1].group(1)

    name = re.sub(r"\bS\.?R\.?L\.?", "S.R.L.", name, flags=re.IGNORECASE)
    name = re.sub(r"\bS\.?P\.?A\.?", "S.P.A.", name, flags=re.IGNORECASE)
    name = re.sub(r"\bS\.?A\.?S\.?", "S.A.S.", name, flags=re.IGNORECASE)
    name = re.sub(r"\bS\.?N\.?C\.?", "S.N.C.", name, flags=re.IGNORECASE)
    name = re.sub(r"\s+", " ", name).strip(" ._-")
    # ripristina il punto finale della forma sociale se lo strip lo ha tolto
    for suffix in ("S.R.L", "S.P.A", "S.A.S", "S.N.C"):
        if name.upper().endswith(suffix):
            name += "."
            break
    return name.upper() or "AZIENDA_NON_RICONOSCIUTA"


def identifica_azienda(subject: str, body: str, attachment_name: str = "") -> str:
    testo = " ".join([subject or "", attachment_name or "", body or ""])
    testo = decode_mime_words(testo)
    testo = re.sub(r"[_\-]+", " ", testo)

    patterns = [
        r"\b([A-Z0-9][A-Z0-9&' .]{2,80}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|S\.?A\.?S\.?|SAS|S\.?N\.?C\.?|SNC))\b",
        r"\b((?:[A-Z][A-Za-z0-9&'\.]+\s+){1,5}(?:Srl|SRL|S\.R\.L\.|Spa|SPA|S\.P\.A\.))\b",
    ]
    for p in patterns:
        m = re.search(p, testo, flags=re.IGNORECASE)
        if m:
            return clean_filename(normalizza_societa(m.group(1)), 80)

    m = re.search(r"(?:P\.?\s*IVA|Partita\s+IVA|C\.?F\.?)\s*[:\-]?\s*([0-9]{11})", testo, flags=re.IGNORECASE)
    if m:
        return clean_filename("AZIENDA_PIVA_" + m.group(1), 80)

    subj = re.sub(r"(?i)\b(fw|fwd|re|i|r)\s*[:\-]", " ", subject or "")
    tokens = re.findall(r"[A-Za-zÀ-ÿ0-9]{3,}", subj)
    utili = [t for t in tokens if t.lower() not in PAROLE_DA_ESCLUDERE_AZIENDA]
    if utili:
        return clean_filename(" ".join(utili[:5]).upper(), 80)

    return "AZIENDA_NON_RICONOSCIUTA"


def file_hash(data: bytes) -> str:
    return hashlib.md5(data).hexdigest()


def write_bytes_robust(path: Path, data: bytes):
    """Scrittura robusta per Windows: tenta normale, poi con prefisso long-path."""
    try:
        path.write_bytes(data)
        return
    except (FileNotFoundError, OSError):
        # Alcuni Windows restituiscono Errno 2 quando il percorso e troppo lungo.
        with open(add_windows_long_path_prefix(path), "wb") as f:
            f.write(data)


def read_bytes_robust(path: Path) -> bytes:
    try:
        return path.read_bytes()
    except (FileNotFoundError, OSError):
        with open(add_windows_long_path_prefix(path), "rb") as f:
            return f.read()


def exists_robust(path: Path) -> bool:
    try:
        return path.exists()
    except OSError:
        return Path(add_windows_long_path_prefix(path)).exists()


def safe_write_unique(path: Path, data: bytes) -> Path:
    path = compact_path_if_needed(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    if not exists_robust(path):
        write_bytes_robust(path, data)
        return path

    new_hash = file_hash(data)
    try:
        if file_hash(read_bytes_robust(path)) == new_hash:
            return path
    except Exception:
        pass

    stem, suffix = path.stem, path.suffix
    i = 2
    while True:
        candidate = compact_path_if_needed(path.with_name(f"{stem}_{i}{suffix}"))
        if not exists_robust(candidate):
            write_bytes_robust(candidate, data)
            return candidate
        try:
            if file_hash(read_bytes_robust(candidate)) == new_hash:
                return candidate
        except Exception:
            pass
        i += 1


def imap_date(d: datetime) -> str:
    return d.strftime("%d-%b-%Y")


def make_ssl_context(ignora_ssl=False):
    if ignora_ssl:
        return ssl._create_unverified_context()
    return ssl.create_default_context()


def login_imap(host, port, username, password, ignora_ssl=False, mailbox="INBOX"):
    context = make_ssl_context(ignora_ssl)
    mail = imaplib.IMAP4_SSL(host, int(port), ssl_context=context)
    password_clean = normalize_app_password(password)
    mail.login(username.strip(), password_clean)

    box = (mailbox or "INBOX").strip() or "INBOX"
    status, _ = mail.select(box)
    if status != "OK":
        try:
            mail.logout()
        except Exception:
            pass
        raise RuntimeError(f"Cartella IMAP non trovata o non accessibile: {box}")
    return mail


def test_connessione_account(account: dict):
    mail = login_imap(
        account.get("host", "imap.gmail.com"),
        account.get("port", "993"),
        account.get("email", ""),
        account.get("password", ""),
        bool(account.get("ignore_ssl", True)),
        account.get("mailbox", "INBOX"),
    )
    try:
        mail.logout()
    except Exception:
        pass
    return True


def db_path(base: Path) -> Path:
    return Path(base) / DB_FILE_NAME


def init_database(base: Path):
    base = Path(base)
    base.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db_path(base)))
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            started_at TEXT NOT NULL,
            data_inizio TEXT,
            data_fine TEXT,
            status TEXT,
            note TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS attachments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            run_id INTEGER,
            account TEXT,
            data_email TEXT,
            mittente TEXT,
            azienda TEXT,
            tipo_documento TEXT,
            stato TEXT,
            confidenza INTEGER,
            oggetto TEXT,
            nome_originale TEXT,
            percorso_salvato TEXT,
            percorso_cliente TEXT,
            file_hash TEXT,
            note TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_attachments_hash ON attachments(file_hash)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_attachments_azienda ON attachments(azienda)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_attachments_mittente ON attachments(mittente)")
    cur.execute("""
        CREATE TABLE IF NOT EXISTS errors (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            run_id INTEGER,
            account TEXT,
            mittente TEXT,
            messaggio TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()
    return conn


def db_start_run(conn, data_inizio, data_fine):
    cur = conn.cursor()
    cur.execute(
        "INSERT INTO runs(started_at, data_inizio, data_fine, status, note) VALUES (?, ?, ?, ?, ?)",
        (datetime.now().isoformat(timespec="seconds"), data_inizio, data_fine, "IN_CORSO", "")
    )
    conn.commit()
    return cur.lastrowid


def db_finish_run(conn, run_id, status="COMPLETATO", note=""):
    conn.execute("UPDATE runs SET status=?, note=? WHERE id=?", (status, note, run_id))
    conn.commit()


def db_attachment_hash_exists(conn, h: str) -> str:
    if not conn or not h:
        return ""
    cur = conn.cursor()
    cur.execute(
        "SELECT percorso_salvato FROM attachments WHERE file_hash=? AND stato IN ('SALVATO', 'COPIA_CLIENTE') ORDER BY id DESC LIMIT 1",
        (h,)
    )
    row = cur.fetchone()
    return row[0] if row else ""


def db_insert_attachment(conn, run_id, row):
    if not conn:
        return
    conn.execute(
        """INSERT INTO attachments(
            run_id, account, data_email, mittente, azienda, tipo_documento, stato, confidenza,
            oggetto, nome_originale, percorso_salvato, percorso_cliente, file_hash, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            run_id, row.get("account", ""), row.get("data", ""), row.get("mittente", ""),
            row.get("azienda", ""), row.get("tipo_documento", ""), row.get("stato", ""),
            int(row.get("confidenza") or 0), row.get("oggetto", ""), row.get("nome_originale", ""),
            row.get("percorso_salvato", ""), row.get("percorso_cliente", ""), row.get("file_hash", ""), row.get("note", ""),
        )
    )
    conn.commit()


def db_insert_error(conn, run_id, account, mittente, message):
    if not conn:
        return
    conn.execute(
        "INSERT INTO errors(run_id, account, mittente, messaggio) VALUES (?, ?, ?, ?)",
        (run_id, account, mittente, str(message))
    )
    conn.commit()


def extract_text_from_attachment(filename: str, payload: bytes, max_chars: int = 25000) -> str:
    """Estrae testo da PDF/DOCX/TXT/XML/CSV quando possibile, senza bloccare lo scarico."""
    suffix = Path(filename or "").suffix.lower()
    if not payload:
        return ""
    try:
        if suffix == ".pdf":
            try:
                from PyPDF2 import PdfReader  # opzionale
                reader = PdfReader(io.BytesIO(payload))
                texts = []
                for page in reader.pages[:8]:
                    try:
                        texts.append(page.extract_text() or "")
                    except Exception:
                        pass
                return "\n".join(texts)[:max_chars]
            except Exception:
                return ""
        if suffix == ".docx":
            with zipfile.ZipFile(io.BytesIO(payload)) as z:
                xml_data = z.read("word/document.xml")
            root = ET.fromstring(xml_data)
            parts = []
            for node in root.iter():
                if node.tag.endswith("}t") and node.text:
                    parts.append(node.text)
            return " ".join(parts)[:max_chars]
        if suffix in {".txt", ".csv", ".xml", ".html", ".htm", ".json", ".eml"}:
            for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
                try:
                    return payload.decode(enc, errors="replace")[:max_chars]
                except Exception:
                    continue
    except Exception:
        return ""
    return ""


def identifica_azienda_con_confidenza(subject: str, body: str, attachment_name: str = "", doc_text: str = ""):
    testo = " ".join([subject or "", attachment_name or "", body or "", doc_text or ""])
    testo = decode_mime_words(testo)
    testo = re.sub(r"[_\-]+", " ", testo)

    patterns = [
        r"\b([A-Z0-9][A-Z0-9&' .]{2,90}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|S\.?A\.?S\.?|SAS|S\.?N\.?C\.?|SNC|SOCIETA'\s+COOPERATIVA|COOPERATIVA))\b",
        r"\b((?:[A-Z][A-Za-z0-9&'\.]+\s+){1,6}(?:Srl|SRL|S\.R\.L\.|Spa|SPA|S\.P\.A\.))\b",
    ]
    for p in patterns:
        m = re.search(p, testo, flags=re.IGNORECASE)
        if m:
            return clean_filename(normalizza_societa(m.group(1)), 80), 95, "ragione sociale trovata nel contenuto"

    m = re.search(r"(?:P\.?\s*IVA|Partita\s+IVA|C\.?F\.?|Codice\s+Fiscale)\s*[:\-]?\s*([0-9]{11})", testo, flags=re.IGNORECASE)
    if m:
        return clean_filename("AZIENDA_PIVA_" + m.group(1), 80), 75, "partita IVA/codice fiscale trovato"

    # fallback ragionato da oggetto/nome file: utile ma da verificare.
    subj = re.sub(r"(?i)\b(fw|fwd|re|i|r)\s*[:\-]", " ", " ".join([subject or "", attachment_name or ""]))
    tokens = re.findall(r"[A-Za-zÀ-ÿ0-9]{3,}", subj)
    utili = [t for t in tokens if t.lower() not in PAROLE_DA_ESCLUDERE_AZIENDA]
    if utili:
        return clean_filename(" ".join(utili[:5]).upper(), 80), 45, "dedotta da oggetto/nome file"

    return "AZIENDA_NON_RICONOSCIUTA", 0, "non riconosciuta"


def classifica_documento(filename: str, subject: str, body: str, doc_text: str = "") -> str:
    testo = " ".join([filename or "", subject or "", body or "", doc_text or ""]).lower()
    testo = re.sub(r"\s+", " ", testo)
    best_label = "Altro"
    best_score = 0
    for label, keys in DOCUMENT_KEYWORDS.items():
        score = sum(1 for k in keys if k.lower() in testo)
        if score > best_score:
            best_score = score
            best_label = label
    if best_score == 0:
        suffix = Path(filename or "").suffix.lower()
        if suffix in {".zip", ".rar", ".7z"}:
            return "Archivio Compresso"
        if suffix in {".xls", ".xlsx", ".csv"}:
            return "Foglio Excel/CSV"
        if suffix in {".pdf"}:
            return "PDF non classificato"
    return best_label


def is_company_uncertain(azienda: str, confidence: int) -> bool:
    return confidence < 70 or not azienda or azienda.startswith("AZIENDA_NON_RICONOSCIUTA")


def category_folder(tipo_documento: str) -> str:
    return safe_folder(tipo_documento or "Altro")


def copy_to_client_archive(base: Path, azienda: str, tipo_documento: str, source_path: Path) -> str:
    if not source_path or not source_path.exists() or not azienda or azienda.startswith("AZIENDA_NON_RICONOSCIUTA"):
        return ""
    dest_dir = Path(base) / CLIENTS_FOLDER_NAME / safe_folder(azienda) / category_folder(tipo_documento)
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / source_path.name
    if dest.exists():
        try:
            if file_hash(dest.read_bytes()) == file_hash(source_path.read_bytes()):
                return str(dest)
        except Exception:
            pass
    shutil.copy2(str(source_path), str(dest))
    return str(dest)


def apply_gmail_label(mail, msg_id, label: str):
    label = (label or DEFAULT_GMAIL_LABEL).replace('"', "'")
    # Funziona con Gmail/Google Workspace. Su provider non Gmail viene ignorato con errore gestito dal chiamante.
    return mail.store(msg_id, '+X-GM-LABELS', f'("{label}")')


def make_row(account, data, mittente, azienda, tipo_documento, stato, confidenza, oggetto, nome_originale, percorso_salvato, percorso_cliente="", file_hash_value="", note=""):
    return {
        "account": account,
        "data": data,
        "mittente": mittente,
        "azienda": azienda,
        "tipo_documento": tipo_documento,
        "stato": stato,
        "confidenza": int(confidenza or 0),
        "oggetto": oggetto,
        "nome_originale": nome_originale,
        "percorso_salvato": percorso_salvato,
        "percorso_cliente": percorso_cliente,
        "file_hash": file_hash_value,
        "note": note,
    }


def scarica_allegati_account(account, data_inizio, data_fine, mittenti, cartella_base, log_callback, salva_eml=True, salta_immagini=True, usa_da_verificare=True, analizza_contenuto=True, crea_archivio_clienti=True, conn=None, run_id=None, applica_etichetta=False, gmail_label=DEFAULT_GMAIL_LABEL):
    mail = login_imap(
        account.get("host", "imap.gmail.com"),
        account.get("port", "993"),
        account.get("email", ""),
        account.get("password", ""),
        bool(account.get("ignore_ssl", True)),
        account.get("mailbox", "INBOX"),
    )

    email_account = normalize_email(account.get("email", ""))
    start = datetime.strptime(data_inizio, "%Y-%m-%d")
    end = datetime.strptime(data_fine, "%Y-%m-%d") + timedelta(days=1)

    # Nuovo archivio richiesto: Cartella generale / mittente / mese anno / file
    # Non viene piu creata la sottocartella azienda; l'azienda resta nel nome file e nei report.
    base = Path(cartella_base)
    base.mkdir(parents=True, exist_ok=True)
    mese_scarico = mese_anno(datetime.now())

    totale_email = 0
    totale_allegati = 0
    totale_eml = 0
    report_rows = []

    for mittente in mittenti:
        mittente = mittente.strip()
        if not mittente:
            continue

        sender_folder = base / safe_folder(mittente.lower())
        query = f'(FROM "{mittente}" SINCE "{imap_date(start)}" BEFORE "{imap_date(end)}")'
        status, data = mail.search(None, query)
        if status != "OK":
            log_callback(f"ERRORE ricerca per {mittente} su {email_account}\n")
            continue

        ids = data[0].split()
        log_callback(f"[{email_account}] {mittente}: trovate {len(ids)} email\n")

        for msg_id in ids:
            status, msg_data = mail.fetch(msg_id, "(RFC822)")
            if status != "OK":
                continue

            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)
            subject = decode_mime_words(msg.get("Subject", ""))
            msg_date = msg.get("Date", "")
            try:
                dt = parsedate_to_datetime(msg_date)
                # v11: data italiana; nome allegato AZIENDA_documento_data; immagini escluse se opzione attiva.
                # - Nomi file: GG-MM-AAAA, per evitare caratteri non validi come /.
                # - Report CSV/PDF: GG/MM/AAAA.
                date_file = data_nome_file(dt)
                date_report_value = data_report(dt)
            except Exception:
                now_dt = datetime.now()
                date_file = data_nome_file(now_dt)
                date_report_value = data_report(now_dt)

            body = message_text(msg)
            email_has_attachment = False
            azienda_for_eml, conf_eml, _reason_eml = identifica_azienda_con_confidenza(subject, body, "", "")

            if salva_eml:
                try:
                    eml_dir = sender_folder / safe_folder(mese_scarico) / "_EMAIL_EML"
                    eml_name = make_eml_filename(date_file, azienda_for_eml, subject)
                    saved_eml = safe_write_unique(eml_dir / eml_name, raw)
                    totale_eml += 1
                    log_callback(f"  mail salvata: {saved_eml}\n")
                except Exception as e:
                    log_callback(f"  ERRORE salvataggio mail .eml: {e}\n")

            for part in msg.walk():
                disp = str(part.get("Content-Disposition", "")).lower()
                filename = part.get_filename()
                if filename:
                    filename = clean_filename(filename, 140)
                if not filename and "attachment" in disp:
                    filename = "allegato.bin"
                if not filename:
                    continue

                if salta_immagini and is_image_attachment(filename, part):
                    log_callback(f"  immagine ignorata: {filename}\n")
                    row = make_row(email_account, date_report_value, mittente, "", "Immagine", "IGNORATO_IMMAGINE", 0, subject, filename, "", "", "", "file immagine escluso dallo scarico automatico")
                    report_rows.append(row)
                    db_insert_attachment(conn, run_id, row)
                    continue

                payload = part.get_payload(decode=True)
                if not payload:
                    continue

                payload_hash = file_hash(payload)
                existing_path = db_attachment_hash_exists(conn, payload_hash) if conn else ""
                if existing_path:
                    row = make_row(email_account, date_report_value, mittente, "", "Duplicato", "DUPLICATO", 0, subject, filename, existing_path, "", payload_hash, "gia presente in archivio/database")
                    report_rows.append(row)
                    db_insert_attachment(conn, run_id, row)
                    log_callback(f"  duplicato ignorato: {filename} gia presente in {existing_path}\n")
                    continue

                doc_text = extract_text_from_attachment(filename, payload) if analizza_contenuto else ""
                azienda, confidenza, motivo_azienda = identifica_azienda_con_confidenza(subject, body, filename, doc_text)
                tipo_documento = classifica_documento(filename, subject, body, doc_text)
                try:
                    if usa_da_verificare and is_company_uncertain(azienda, confidenza):
                        dest_dir = base / VERIFY_FOLDER_NAME / safe_folder(mittente.lower()) / safe_folder(mese_scarico)
                        stato = "DA_VERIFICARE"
                    else:
                        dest_dir = sender_folder / safe_folder(mese_scarico)
                        stato = "SALVATO"

                    final_name = make_attachment_filename(date_file, azienda, filename)
                    saved_path = safe_write_unique(dest_dir / final_name, payload)
                    percorso_cliente = ""
                    if crea_archivio_clienti and stato == "SALVATO":
                        try:
                            percorso_cliente = copy_to_client_archive(base, azienda, tipo_documento, saved_path)
                        except Exception as e_copy:
                            log_callback(f"  avviso copia archivio clienti non riuscita: {e_copy}\n")

                    totale_allegati += 1
                    email_has_attachment = True
                    note = motivo_azienda
                    row = make_row(email_account, date_report_value, mittente, azienda, tipo_documento, stato, confidenza, subject, filename, str(saved_path), percorso_cliente, payload_hash, note)
                    report_rows.append(row)
                    db_insert_attachment(conn, run_id, row)
                    log_callback(f"  allegato salvato: {saved_path} | azienda={azienda} | tipo={tipo_documento} | stato={stato} | conf={confidenza}%\n")
                except Exception as e:
                    row = make_row(email_account, date_report_value, mittente, azienda if 'azienda' in locals() else "", tipo_documento if 'tipo_documento' in locals() else "", "ERRORE", confidenza if 'confidenza' in locals() else 0, subject, filename, "", "", payload_hash if 'payload_hash' in locals() else "", str(e))
                    report_rows.append(row)
                    db_insert_attachment(conn, run_id, row)
                    db_insert_error(conn, run_id, email_account, mittente, e)
                    log_callback(f"  ERRORE salvataggio allegato {filename}: {e}\n")

            if email_has_attachment or salva_eml:
                totale_email += 1
                if applica_etichetta:
                    try:
                        apply_gmail_label(mail, msg_id, gmail_label)
                        log_callback(f"  etichetta Gmail applicata: {gmail_label}\n")
                    except Exception as e_label:
                        log_callback(f"  avviso: etichetta Gmail non applicata: {e_label}\n")

    try:
        mail.logout()
    except Exception:
        pass

    return totale_email, totale_allegati, totale_eml, report_rows


def pdf_escape(value: str) -> str:
    value = str(value or "")
    value = value.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
    return value.encode("latin-1", errors="replace").decode("latin-1")


def write_simple_pdf(path: Path, title: str, lines, font_size=8):
    """Generatore PDF minimale senza librerie esterne: report leggibile e apribile da Acrobat/Edge."""
    path.parent.mkdir(parents=True, exist_ok=True)
    width, height = 842, 595  # A4 landscape
    margin_x, start_y = 32, 560
    leading = 11
    max_lines = int((start_y - 34) / leading)

    clean_lines = []
    for line in lines:
        line = str(line).replace("\t", "    ")
        if len(line) <= 150:
            clean_lines.append(line)
        else:
            clean_lines.extend(textwrap.wrap(line, width=150, replace_whitespace=False, drop_whitespace=False) or [""])

    pages = []
    for i in range(0, max(len(clean_lines), 1), max_lines):
        pages.append(clean_lines[i:i + max_lines] or [""])

    objects = []
    objects.append("<< /Type /Catalog /Pages 2 0 R >>")
    # placeholder Pages at object 2
    objects.append(None)
    objects.append("<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>")

    page_object_numbers = []
    for page_lines in pages:
        content_parts = [f"BT /F1 {font_size} Tf {leading} TL {margin_x} {start_y} Td"]
        for idx, line in enumerate(page_lines):
            if idx == 0:
                content_parts.append(f"({pdf_escape(line)}) Tj")
            else:
                content_parts.append(f"T* ({pdf_escape(line)}) Tj")
        content_parts.append("ET")
        stream = "\n".join(content_parts)
        content_obj_num = len(objects) + 2
        page_obj_num = len(objects) + 1
        page_object_numbers.append(page_obj_num)
        objects.append(
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {width} {height}] "
            f"/Resources << /Font << /F1 3 0 R >> >> /Contents {content_obj_num} 0 R >>"
        )
        stream_bytes = stream.encode("latin-1", errors="replace")
        objects.append(f"<< /Length {len(stream_bytes)} >>\nstream\n{stream}\nendstream")

    kids = " ".join(f"{n} 0 R" for n in page_object_numbers)
    objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_object_numbers)} >>"

    out = bytearray()
    out.extend(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for idx, obj in enumerate(objects, start=1):
        offsets.append(len(out))
        out.extend(f"{idx} 0 obj\n".encode("latin-1"))
        out.extend(str(obj).encode("latin-1", errors="replace"))
        out.extend(b"\nendobj\n")
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects)+1}\n".encode("latin-1"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    out.extend(
        f"trailer\n<< /Size {len(objects)+1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1")
    )
    path.write_bytes(out)
    return path


def make_report_lines(title: str, rows):
    now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    statuses = {}
    for r in rows:
        statuses[r.get("stato", "")] = statuses.get(r.get("stato", ""), 0) + 1
    lines = [
        title,
        f"Generato il: {now}",
        f"Righe report: {len(rows)}",
        "Riepilogo stati: " + ", ".join(f"{k}={v}" for k, v in sorted(statuses.items()) if k) if statuses else "Riepilogo stati: nessuna riga",
        "=" * 170,
        f"{'DATA':<10} | {'STATO':<16} | {'CONF':<4} | {'ACCOUNT':<28} | {'MITTENTE':<30} | {'AZIENDA':<30} | {'TIPO':<22} | {'ALLEGATO':<28}",
        "-" * 170,
    ]
    for r in rows:
        lines.append(
            f"{str(r.get('data',''))[:10]:<10} | {str(r.get('stato',''))[:16]:<16} | {str(r.get('confidenza',''))[:4]:<4} | "
            f"{str(r.get('account',''))[:28]:<28} | {str(r.get('mittente',''))[:30]:<30} | "
            f"{str(r.get('azienda',''))[:30]:<30} | {str(r.get('tipo_documento',''))[:22]:<22} | {str(r.get('nome_originale',''))[:28]:<28}"
        )
        lines.append(f"  Oggetto: {str(r.get('oggetto',''))[:140]}")
        if r.get('percorso_salvato'):
            lines.append(f"  File: {r.get('percorso_salvato')}")
        if r.get('percorso_cliente'):
            lines.append(f"  Cliente: {r.get('percorso_cliente')}")
        if r.get('note'):
            lines.append(f"  Note: {str(r.get('note'))[:160]}")
    if not rows:
        lines.append("Nessun allegato scaricato in questa esecuzione.")
    return lines


def generate_pdf_reports(base: Path, rows):
    report_dir = base / REPORT_FOLDER_NAME
    report_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%d%m%Y_%H%M%S")
    pdfs = []

    generale = report_dir / f"REPORT_GENERALE_SCARICO_{ts}.pdf"
    write_simple_pdf(generale, "FinancePlus - Report generale scarico allegati", make_report_lines("FinancePlus - Report generale scarico allegati", rows))
    pdfs.append(generale)

    by_sender = {}
    for r in rows:
        mittente = str(r.get("mittente", "mittente"))
        by_sender.setdefault(mittente, []).append(r)

    for mittente, sender_rows in sorted(by_sender.items(), key=lambda x: x[0].lower()):
        sender_safe = shorten_text(mittente.replace("@", "_at_"), 70, suffix_hash=True)
        p = report_dir / f"REPORT_{sender_safe}_{ts}.pdf"
        write_simple_pdf(p, f"FinancePlus - Report scarico {mittente}", make_report_lines(f"FinancePlus - Report scarico mittente: {mittente}", sender_rows))
        pdfs.append(p)
    return pdfs


def scarica_allegati_multi_account(accounts, data_inizio, data_fine, mittenti, cartella_base, log_callback, salva_eml=True, salta_immagini=True, usa_da_verificare=True, analizza_contenuto=True, crea_archivio_clienti=True, usa_sqlite=True, applica_etichetta=False, gmail_label=DEFAULT_GMAIL_LABEL):
    base = Path(cartella_base)
    base.mkdir(parents=True, exist_ok=True)

    conn = init_database(base) if usa_sqlite else None
    run_id = db_start_run(conn, data_inizio, data_fine) if conn else None

    totale_email = 0
    totale_allegati = 0
    totale_eml = 0
    all_rows = []

    for account in accounts:
        email_account = normalize_email(account.get("email", ""))
        log_callback(f"\n=== Account: {email_account} ===\n")
        e, a, m, rows = scarica_allegati_account(
            account,
            data_inizio,
            data_fine,
            mittenti,
            cartella_base,
            log_callback,
            salva_eml,
            salta_immagini,
            usa_da_verificare,
            analizza_contenuto,
            crea_archivio_clienti,
            conn,
            run_id,
            applica_etichetta,
            gmail_label,
        )
        totale_email += e
        totale_allegati += a
        totale_eml += m
        all_rows.extend(rows)

    report = base / "REPORT_ARCHIVIAZIONE_MULTI_ACCOUNT.csv"
    fields = ["account", "data", "mittente", "azienda", "tipo_documento", "stato", "confidenza", "oggetto", "nome_originale", "percorso_salvato", "percorso_cliente", "file_hash", "note"]
    with report.open("w", encoding="utf-8-sig") as f:
        f.write(";".join(fields) + "\n")
        for r in all_rows:
            values = [r.get(k, "") for k in fields]
            f.write(";".join('"' + str(x).replace('"', '""') + '"' for x in values) + "\n")

    report_pdfs = generate_pdf_reports(base, all_rows)
    if conn:
        db_finish_run(conn, run_id, "COMPLETATO", f"allegati={totale_allegati}; eml={totale_eml}; righe={len(all_rows)}")
        conn.close()
    return totale_email, totale_allegati, totale_eml, report, report_pdfs



# =============================
# V13 SUPER UNICO - funzioni extra operative
# =============================

def html_escape(value):
    value = str(value or "")
    return (value.replace("&", "&amp;")
                 .replace("<", "&lt;")
                 .replace(">", "&gt;")
                 .replace('"', "&quot;"))


def path_to_file_url(path_value):
    try:
        return Path(path_value).resolve().as_uri()
    except Exception:
        return ""


def collect_archive_rows(base: Path, limit=10000):
    """Raccoglie righe archivio da SQLite; fallback su filesystem se il DB non esiste."""
    base = Path(base)
    rows = []
    db = db_path(base)
    if db.exists():
        try:
            conn = sqlite3.connect(str(db))
            cur = conn.cursor()
            cur.execute(
                """SELECT data_email, stato, azienda, tipo_documento, mittente, nome_originale, percorso_salvato, account, confidenza, note
                   FROM attachments
                   ORDER BY id DESC
                   LIMIT ?""",
                (int(limit),)
            )
            for r in cur.fetchall():
                rows.append({
                    "data": r[0] or "",
                    "stato": r[1] or "",
                    "azienda": r[2] or "",
                    "tipo": r[3] or "",
                    "mittente": r[4] or "",
                    "file": r[5] or Path(r[6] or "").name,
                    "percorso": r[6] or "",
                    "account": r[7] or "",
                    "confidenza": r[8] or 0,
                    "note": r[9] or "",
                })
            conn.close()
        except Exception:
            rows = []

    if rows:
        return rows

    excluded_roots = {REPORT_FOLDER_NAME, BACKUP_FOLDER_NAME, LOG_FOLDER_NAME, "__pycache__"}
    try:
        for p in base.rglob("*"):
            if len(rows) >= limit:
                break
            if not p.is_file():
                continue
            if any(part in excluded_roots for part in p.parts):
                continue
            if p.name.lower() in {INDEX_HTML_NAME.lower(), DB_FILE_NAME.lower()}:
                continue
            rel = p.relative_to(base)
            parts = list(rel.parts)
            mittente = parts[0] if len(parts) > 1 else ""
            mese = parts[1] if len(parts) > 2 else ""
            rows.append({
                "data": mese,
                "stato": "FILE",
                "azienda": "",
                "tipo": p.suffix.lower().lstrip(".").upper(),
                "mittente": mittente,
                "file": p.name,
                "percorso": str(p),
                "account": "",
                "confidenza": "",
                "note": "rilevato da cartella",
            })
    except Exception:
        pass
    return rows


def archive_stats(base: Path):
    rows = collect_archive_rows(base, limit=50000)
    stats = {
        "totale_file": len([r for r in rows if r.get("percorso")]),
        "salvati": sum(1 for r in rows if str(r.get("stato", "")).upper() == "SALVATO"),
        "da_verificare": sum(1 for r in rows if "VERIFICARE" in str(r.get("stato", "")).upper()),
        "duplicati": sum(1 for r in rows if "DUPLICATO" in str(r.get("stato", "")).upper()),
        "immagini_ignorate": sum(1 for r in rows if "IMMAGINE" in str(r.get("stato", "")).upper()),
        "errori": sum(1 for r in rows if "ERRORE" in str(r.get("stato", "")).upper()),
        "clienti": len(set(r.get("azienda", "") for r in rows if r.get("azienda") and not str(r.get("azienda")).startswith("AZIENDA_NON"))),
        "mittenti": len(set(r.get("mittente", "") for r in rows if r.get("mittente"))),
    }
    by_type = {}
    by_sender = {}
    for r in rows:
        tipo = r.get("tipo") or "Altro"
        mitt = r.get("mittente") or "Senza mittente"
        by_type[tipo] = by_type.get(tipo, 0) + 1
        by_sender[mitt] = by_sender.get(mitt, 0) + 1
    return stats, by_type, by_sender, rows


def generate_html_index(base: Path):
    """Crea un indice HTML locale, ricercabile, dell'archivio FinancePlus."""
    base = Path(base)
    base.mkdir(parents=True, exist_ok=True)
    stats, by_type, by_sender, rows = archive_stats(base)
    now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    type_cards = "".join(
        f"<tr><td>{html_escape(k)}</td><td>{v}</td></tr>" for k, v in sorted(by_type.items(), key=lambda x: (-x[1], x[0]))[:30]
    ) or "<tr><td colspan='2'>Nessun dato</td></tr>"
    sender_cards = "".join(
        f"<tr><td>{html_escape(k)}</td><td>{v}</td></tr>" for k, v in sorted(by_sender.items(), key=lambda x: (-x[1], x[0]))[:30]
    ) or "<tr><td colspan='2'>Nessun dato</td></tr>"

    body_rows = []
    for r in rows[:10000]:
        path = r.get("percorso", "")
        url = path_to_file_url(path) if path else ""
        link = f"<a href='{html_escape(url)}'>Apri</a>" if url else ""
        body_rows.append(
            "<tr>"
            f"<td>{html_escape(r.get('data'))}</td>"
            f"<td>{html_escape(r.get('stato'))}</td>"
            f"<td>{html_escape(r.get('confidenza'))}</td>"
            f"<td>{html_escape(r.get('azienda'))}</td>"
            f"<td>{html_escape(r.get('tipo'))}</td>"
            f"<td>{html_escape(r.get('mittente'))}</td>"
            f"<td>{html_escape(r.get('file'))}</td>"
            f"<td>{link}</td>"
            f"<td class='path'>{html_escape(path)}</td>"
            f"<td>{html_escape(r.get('note'))}</td>"
            "</tr>"
        )
    table_rows = "\n".join(body_rows) or "<tr><td colspan='10'>Nessun file indicizzato.</td></tr>"

    html = f"""<!doctype html>
<html lang="it">
<head>
<meta charset="utf-8">
<title>Indice Archivio FinancePlus</title>
<style>
body {{ font-family: Segoe UI, Arial, sans-serif; margin: 24px; background: #f4f6f8; color: #1d2733; }}
h1 {{ margin-bottom: 4px; color: #0b2f4f; }}
.subtitle {{ color: #5b6775; margin-bottom: 18px; }}
.cards {{ display: grid; grid-template-columns: repeat(4, minmax(160px, 1fr)); gap: 12px; margin: 18px 0; }}
.card {{ background: white; border: 1px solid #d8dee6; border-radius: 10px; padding: 14px; box-shadow: 0 1px 4px rgba(0,0,0,.05); }}
.card b {{ display:block; font-size: 24px; color: #8a5a22; }}
.grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin: 18px 0; }}
.panel {{ background:white; border:1px solid #d8dee6; border-radius:10px; padding:12px; }}
input {{ width: 100%; padding: 11px; border: 1px solid #b9c2cd; border-radius: 8px; font-size: 15px; margin: 10px 0 14px; }}
table {{ border-collapse: collapse; width: 100%; background:white; }}
th, td {{ border: 1px solid #d8dee6; padding: 7px; font-size: 12px; vertical-align: top; }}
th {{ background: #0b2f4f; color: white; position: sticky; top: 0; }}
.path {{ max-width: 420px; word-break: break-all; color: #566; }}
.bad {{ color:#a33; font-weight:600; }}
.ok {{ color:#176b3a; font-weight:600; }}
a {{ color:#0b62a4; }}
</style>
<script>
function filtra() {{
  const q = document.getElementById('q').value.toLowerCase();
  const rows = document.querySelectorAll('#rows tr');
  for (const tr of rows) {{
    tr.style.display = tr.innerText.toLowerCase().includes(q) ? '' : 'none';
  }}
}}
</script>
</head>
<body>
<h1>FinancePlus - Indice Archivio</h1>
<div class="subtitle">Generato il {html_escape(now)} - Cartella: {html_escape(str(base))}</div>
<div class="cards">
  <div class="card">File indicizzati<b>{stats['totale_file']}</b></div>
  <div class="card">Clienti riconosciuti<b>{stats['clienti']}</b></div>
  <div class="card">Mittenti<b>{stats['mittenti']}</b></div>
  <div class="card">Da verificare<b>{stats['da_verificare']}</b></div>
  <div class="card">Salvati<b>{stats['salvati']}</b></div>
  <div class="card">Duplicati<b>{stats['duplicati']}</b></div>
  <div class="card">Immagini ignorate<b>{stats['immagini_ignorate']}</b></div>
  <div class="card">Errori<b>{stats['errori']}</b></div>
</div>
<div class="grid2">
  <div class="panel"><h3>Documenti per tipologia</h3><table><tr><th>Tipo</th><th>N.</th></tr>{type_cards}</table></div>
  <div class="panel"><h3>Documenti per mittente</h3><table><tr><th>Mittente</th><th>N.</th></tr>{sender_cards}</table></div>
</div>
<h2>Ricerca rapida</h2>
<input id="q" onkeyup="filtra()" placeholder="Cerca azienda, mittente, file, stato, tipo documento, percorso...">
<table>
<thead><tr><th>Data</th><th>Stato</th><th>Conf.</th><th>Azienda</th><th>Tipo</th><th>Mittente</th><th>File</th><th>Apri</th><th>Percorso</th><th>Note</th></tr></thead>
<tbody id="rows">
{table_rows}
</tbody>
</table>
</body>
</html>"""
    out = base / INDEX_HTML_NAME
    out.write_text(html, encoding="utf-8")
    return out


def export_archive_to_zip(base: Path, output_zip: Path):
    """Esporta l'archivio in ZIP, evitando backup annidati e cache."""
    base = Path(base)
    output_zip = Path(output_zip)
    output_zip.parent.mkdir(parents=True, exist_ok=True)
    skip_dirs = {BACKUP_FOLDER_NAME, "__pycache__"}
    skip_suffix = {".pyc"}
    with zipfile.ZipFile(output_zip, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for p in base.rglob("*"):
            try:
                if not p.is_file():
                    continue
                if any(part in skip_dirs for part in p.parts):
                    continue
                if p.suffix.lower() in skip_suffix:
                    continue
                if p.resolve() == output_zip.resolve():
                    continue
                z.write(str(p), str(p.relative_to(base)))
            except Exception:
                continue
    return output_zip


def auth_error_message(err: Exception, account_email: str = "") -> str:
    text = str(err)
    prefix = f"Account {account_email}:\n" if account_email else ""
    if "AUTHENTICATIONFAILED" in text or "Invalid credentials" in text:
        return (
            prefix +
            "Il server ha rifiutato l'accesso: AUTHENTICATIONFAILED / Invalid credentials.\n\n"
            "Controlli immediati:\n"
            "1) Email account completa e corretta.\n"
            "2) Se l'account usa Gmail/Google Workspace, usa la Password per le app, non la password normale.\n"
            "3) La Password per le app deve avere 16 caratteri: il programma rimuove automaticamente gli spazi.\n"
            "4) Verifica che IMAP sia attivo nella casella email.\n"
            "5) Per FinancePlus, se la posta non e su Google Workspace, cambia Host IMAP con quello del provider.\n\n"
            f"Dettaglio tecnico: {text}"
        )
    if "CERTIFICATE_VERIFY_FAILED" in text or "Basic Constraints" in text:
        return (
            prefix +
            "Errore certificato SSL del PC/antivirus/proxy.\n\n"
            "Soluzione: lascia selezionata la casella SSL IGNORA e riprova.\n\n"
            f"Dettaglio tecnico: {text}"
        )
    if "No such file or directory" in text or "Errno 2" in text or "path" in text.lower():
        return (
            prefix +
            "Errore di salvataggio file/percorso. Questa versione accorcia automaticamente cartelle e nomi file.\n\n"
            f"Dettaglio tecnico: {text}"
        )
    return prefix + text


class DatePickerDialog(tk.Toplevel):
    """Calendario semplice in Tkinter, senza librerie esterne.

    Il campo Entry resta nel formato tecnico YYYY-MM-DD per evitare errori IMAP/Gmail.
    L'utente sceglie pero' la data dal calendario.
    """

    WEEKDAYS = ["Lun", "Mar", "Mer", "Gio", "Ven", "Sab", "Dom"]

    def __init__(self, master, target_entry, title="Seleziona data"):
        super().__init__(master)
        self.master = master
        self.target_entry = target_entry
        self.title(title)
        self.resizable(False, False)
        self.configure(bg="#f4f6f8")
        self.transient(master)
        self.grab_set()

        selected = self._parse_entry_date() or datetime.now()
        self.year = selected.year
        self.month = selected.month
        self.selected_day = selected.day

        self._build()
        self._refresh_days()
        self._center_on_master()
        self.bind("<Escape>", lambda event: self.destroy())

    def _parse_entry_date(self):
        value = self.target_entry.get().strip()
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(value, fmt)
            except ValueError:
                continue
        return None

    def _build(self):
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill="both", expand=True)

        header = ttk.Frame(outer)
        header.grid(row=0, column=0, columnspan=7, sticky="we", pady=(0, 8))
        ttk.Button(header, text="<", width=4, command=self._prev_month).pack(side="left")
        self.month_label = ttk.Label(header, text="", width=24, anchor="center", font=("Segoe UI", 11, "bold"))
        self.month_label.pack(side="left", expand=True, fill="x", padx=8)
        ttk.Button(header, text=">", width=4, command=self._next_month).pack(side="right")

        for col, name in enumerate(self.WEEKDAYS):
            ttk.Label(outer, text=name, anchor="center", font=("Segoe UI", 9, "bold")).grid(row=1, column=col, padx=2, pady=2, sticky="we")

        self.day_buttons = []
        for r in range(6):
            row_buttons = []
            for c in range(7):
                btn = ttk.Button(outer, text="", width=5)
                btn.grid(row=2 + r, column=c, padx=2, pady=2)
                row_buttons.append(btn)
            self.day_buttons.append(row_buttons)

        actions = ttk.Frame(outer)
        actions.grid(row=8, column=0, columnspan=7, sticky="we", pady=(10, 0))
        ttk.Button(actions, text="Oggi", command=self._select_today).pack(side="left")
        ttk.Button(actions, text="Annulla", command=self.destroy).pack(side="right")

    def _center_on_master(self):
        self.update_idletasks()
        try:
            x = self.master.winfo_rootx() + 160
            y = self.master.winfo_rooty() + 160
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

    def _refresh_days(self):
        month_name = MESI_IT.get(self.month, str(self.month)).capitalize()
        self.month_label.config(text=f"{month_name} {self.year}")

        weeks = calendar.monthcalendar(self.year, self.month)
        while len(weeks) < 6:
            weeks.append([0, 0, 0, 0, 0, 0, 0])

        today = datetime.now()
        for r in range(6):
            for c in range(7):
                day = weeks[r][c]
                btn = self.day_buttons[r][c]
                if day == 0:
                    btn.config(text="", state="disabled", command=lambda: None)
                    continue
                label = str(day)
                if self.year == today.year and self.month == today.month and day == today.day:
                    label = f"*{day}"
                btn.config(text=label, state="normal", command=lambda d=day: self._choose_day(d))

    def _prev_month(self):
        self.month -= 1
        if self.month < 1:
            self.month = 12
            self.year -= 1
        self._refresh_days()

    def _next_month(self):
        self.month += 1
        if self.month > 12:
            self.month = 1
            self.year += 1
        self._refresh_days()

    def _select_today(self):
        today = datetime.now()
        self.year = today.year
        self.month = today.month
        self._choose_day(today.day)

    def _choose_day(self, day):
        value = f"{self.year:04d}-{self.month:02d}-{day:02d}"
        self.target_entry.delete(0, tk.END)
        self.target_entry.insert(0, value)
        self.destroy()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Scarica allegati email - FinancePlus v13 SUPER Unico")
        self.geometry("1220x850")
        self.minsize(1120, 760)
        self.configure(bg="#f4f6f8")
        self.cfg = load_config_file()
        self.account_widgets = []
        self.create_widgets()
        self.apply_config(self.cfg)

    def create_widgets(self):
        frame = ttk.Frame(self, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="Scarica allegati/email - FinancePlus v13 SUPER Unico", font=("Segoe UI", 18, "bold")).grid(
            row=0, column=0, columnspan=8, sticky="w", pady=(0, 10)
        )

        ttk.Label(frame, text="Account email da scaricare", font=("Segoe UI", 12, "bold")).grid(
            row=1, column=0, columnspan=8, sticky="w", pady=(0, 6)
        )

        headers = ["Attivo", "Nome", "Email account", "Password app/IMAP", "Host IMAP", "Porta", "Cartella", "SSL"]
        for col, h in enumerate(headers):
            ttk.Label(frame, text=h).grid(row=2, column=col, sticky="w", padx=4)

        for i in range(MAX_ACCOUNTS):
            row = 3 + i
            enabled = tk.BooleanVar(value=False)
            ignore_ssl = tk.BooleanVar(value=True)
            chk = ttk.Checkbutton(frame, variable=enabled)
            chk.grid(row=row, column=0, sticky="w", padx=4, pady=3)

            label = ttk.Entry(frame, width=18)
            label.grid(row=row, column=1, sticky="we", padx=4, pady=3)

            email_entry = ttk.Entry(frame, width=32)
            email_entry.grid(row=row, column=2, sticky="we", padx=4, pady=3)

            password_entry = ttk.Entry(frame, width=28, show="*")
            password_entry.grid(row=row, column=3, sticky="we", padx=4, pady=3)

            host_entry = ttk.Entry(frame, width=24)
            host_entry.grid(row=row, column=4, sticky="we", padx=4, pady=3)

            port_entry = ttk.Entry(frame, width=8)
            port_entry.grid(row=row, column=5, sticky="we", padx=4, pady=3)

            mailbox_entry = ttk.Entry(frame, width=12)
            mailbox_entry.grid(row=row, column=6, sticky="we", padx=4, pady=3)

            ssl_chk = ttk.Checkbutton(frame, text="Ignora", variable=ignore_ssl)
            ssl_chk.grid(row=row, column=7, sticky="w", padx=4, pady=3)

            self.account_widgets.append({
                "enabled": enabled,
                "ignore_ssl": ignore_ssl,
                "label": label,
                "email": email_entry,
                "password": password_entry,
                "host": host_entry,
                "port": port_entry,
                "mailbox": mailbox_entry,
            })

        ttk.Label(
            frame,
            text="Nota: per Gmail o Google Workspace usare Host imap.gmail.com, porta 993 e Password per le app. Archivio: mittente / mese anno.",
        ).grid(row=6, column=1, columnspan=7, sticky="w", pady=(2, 8))

        self.save_password = tk.BooleanVar(value=False)
        self.show_password = tk.BooleanVar(value=False)
        self.save_eml = tk.BooleanVar(value=True)
        self.skip_images = tk.BooleanVar(value=True)
        self.use_verify_folder = tk.BooleanVar(value=True)
        self.read_document_content = tk.BooleanVar(value=True)
        self.create_client_archive = tk.BooleanVar(value=True)
        self.use_sqlite = tk.BooleanVar(value=True)
        self.apply_gmail_label = tk.BooleanVar(value=False)

        ttk.Checkbutton(
            frame,
            text="Salva password app protetta nel PC quando possibile",
            variable=self.save_password,
        ).grid(row=7, column=1, columnspan=2, sticky="w", padx=4, pady=4)

        ttk.Checkbutton(
            frame,
            text="Mostra password mentre scrivo",
            variable=self.show_password,
            command=self.toggle_password_visibility,
        ).grid(row=7, column=3, columnspan=2, sticky="w", padx=4, pady=4)

        ttk.Checkbutton(
            frame,
            text="Salva anche la mail completa in .eml",
            variable=self.save_eml,
        ).grid(row=7, column=5, columnspan=3, sticky="w", padx=4, pady=4)

        ttk.Checkbutton(
            frame,
            text="Non scaricare automaticamente file immagine (JPG, PNG, GIF, WEBP, HEIC, TIFF, BMP, SVG)",
            variable=self.skip_images,
        ).grid(row=8, column=1, columnspan=7, sticky="w", padx=4, pady=4)

        ttk.Checkbutton(frame, text="DA VERIFICARE automatico se azienda incerta", variable=self.use_verify_folder).grid(row=9, column=1, columnspan=2, sticky="w", padx=4, pady=2)
        ttk.Checkbutton(frame, text="Analizza contenuto PDF/DOCX/TXT", variable=self.read_document_content).grid(row=9, column=3, columnspan=2, sticky="w", padx=4, pady=2)
        ttk.Checkbutton(frame, text="Crea archivio CLIENTI automatico", variable=self.create_client_archive).grid(row=9, column=5, columnspan=3, sticky="w", padx=4, pady=2)

        ttk.Checkbutton(frame, text="Database SQLite anti-duplicati", variable=self.use_sqlite).grid(row=10, column=1, columnspan=2, sticky="w", padx=4, pady=2)
        ttk.Checkbutton(frame, text="Etichetta Gmail dopo scarico", variable=self.apply_gmail_label).grid(row=10, column=3, columnspan=2, sticky="w", padx=4, pady=2)
        ttk.Label(frame, text="Nome etichetta").grid(row=10, column=5, sticky="e", padx=4, pady=2)
        self.gmail_label = ttk.Entry(frame, width=28)
        self.gmail_label.grid(row=10, column=6, columnspan=2, sticky="we", padx=4, pady=2)

        ttk.Separator(frame, orient="horizontal").grid(row=11, column=0, columnspan=8, sticky="we", pady=8)

        ttk.Label(frame, text="Data inizio").grid(row=12, column=0, sticky="w")
        self.data_inizio = ttk.Entry(frame, width=18)
        self.data_inizio.grid(row=12, column=1, sticky="w", padx=(8, 2), pady=4)
        ttk.Button(
            frame,
            text="Calendario",
            command=lambda: self.open_calendar(self.data_inizio, "Seleziona data inizio"),
        ).grid(row=12, column=2, sticky="w", padx=(0, 8), pady=4)

        ttk.Label(frame, text="Data fine").grid(row=12, column=3, sticky="w")
        self.data_fine = ttk.Entry(frame, width=18)
        self.data_fine.grid(row=12, column=4, sticky="w", padx=(8, 2), pady=4)
        ttk.Button(
            frame,
            text="Calendario",
            command=lambda: self.open_calendar(self.data_fine, "Seleziona data fine"),
        ).grid(row=12, column=5, sticky="w", padx=(0, 8), pady=4)

        ttk.Label(frame, text="Cartella generale").grid(row=13, column=0, sticky="w")
        self.cartella = ttk.Entry(frame, width=80)
        self.cartella.grid(row=13, column=1, columnspan=6, sticky="we", padx=8, pady=4)
        ttk.Button(frame, text="Scegli", command=self.choose_folder).grid(row=13, column=7, sticky="w")

        ttk.Separator(frame, orient="horizontal").grid(row=14, column=0, columnspan=8, sticky="we", pady=8)

        ttk.Label(frame, text="Aggiungi mittente").grid(row=15, column=0, sticky="w")
        self.nuovo_mittente = ttk.Entry(frame, width=46)
        self.nuovo_mittente.grid(row=15, column=1, columnspan=2, sticky="we", padx=8, pady=4)
        ttk.Button(frame, text="Aggiungi", command=self.add_mittente).grid(row=15, column=3, sticky="w")
        ttk.Button(frame, text="Elimina duplicati", command=self.remove_duplicates).grid(row=15, column=4, sticky="w", padx=4)
        ttk.Button(frame, text="Reset default", command=self.reset_mittenti_default).grid(row=15, column=5, sticky="w")

        ttk.Label(frame, text="Mittenti da monitorare (uno per riga)").grid(row=16, column=0, sticky="nw", pady=(10, 4))
        self.mittenti = tk.Text(frame, width=100, height=9)
        self.mittenti.grid(row=16, column=1, columnspan=7, sticky="we", padx=8, pady=(10, 4))

        buttons = ttk.Frame(frame)
        buttons.grid(row=17, column=1, columnspan=7, sticky="w", pady=12)
        self.btn_save = ttk.Button(buttons, text="SALVA CONFIGURAZIONE", command=self.save_config)
        self.btn_save.pack(side="left", padx=(0, 8))
        self.btn_test = ttk.Button(buttons, text="TEST CONNESSIONI", command=self.run_test)
        self.btn_test.pack(side="left", padx=(0, 8))
        self.btn = ttk.Button(buttons, text="SCARICA ALLEGATI/EMAIL", command=self.run_download)
        self.btn.pack(side="left", padx=(0, 8))
        self.btn_reports = ttk.Button(buttons, text="REPORT PDF", command=self.open_reports_window)
        self.btn_reports.pack(side="left", padx=(0, 8))
        self.btn_docs = ttk.Button(buttons, text="DOCUMENTI", command=self.open_documents_window)
        self.btn_docs.pack(side="left", padx=(0, 8))
        self.btn_search = ttk.Button(buttons, text="CERCA", command=self.open_search_window)
        self.btn_search.pack(side="left", padx=(0, 8))
        self.btn_clients = ttk.Button(buttons, text="CLIENTI", command=self.open_clients_window)
        self.btn_clients.pack(side="left", padx=(0, 8))
        self.btn_verify = ttk.Button(buttons, text="DA VERIFICARE", command=self.open_verify_folder)
        self.btn_verify.pack(side="left", padx=(0, 8))
        self.btn_backup = ttk.Button(buttons, text="BACKUP", command=self.run_backup)
        self.btn_backup.pack(side="left", padx=(0, 8))
        self.btn_dashboard = ttk.Button(buttons, text="DASHBOARD", command=self.open_dashboard_window)
        self.btn_dashboard.pack(side="left", padx=(0, 8))
        self.btn_index = ttk.Button(buttons, text="INDICE HTML", command=self.open_index_html)
        self.btn_index.pack(side="left", padx=(0, 8))
        self.btn_export_zip = ttk.Button(buttons, text="ESPORTA ZIP", command=self.export_zip_archive)
        self.btn_export_zip.pack(side="left", padx=(0, 8))

        ttk.Label(frame, text=f"Configurazione: {CONFIG_PATH}").grid(row=18, column=1, columnspan=7, sticky="w")

        ttk.Label(frame, text="Log operazioni").grid(row=19, column=0, sticky="nw")
        self.log = tk.Text(frame, width=120, height=18, bg="white")
        self.log.grid(row=19, column=0, columnspan=8, sticky="nsew", pady=(4, 0))

        for c in range(1, 5):
            frame.columnconfigure(c, weight=1)
        frame.rowconfigure(19, weight=1)

    def set_entry(self, widget, value):
        widget.delete(0, tk.END)
        widget.insert(0, str(value or ""))

    def toggle_password_visibility(self):
        # Checkbox globale: mostra o nasconde tutte le password dei 3 account.
        show_char = "" if self.show_password.get() else "*"
        for w in self.account_widgets:
            w["password"].config(show=show_char)

    def apply_config(self, cfg):
        accounts = normalize_accounts(cfg.get("accounts"))
        for i, acc in enumerate(accounts):
            w = self.account_widgets[i]
            w["enabled"].set(bool(acc.get("enabled", False)))
            w["ignore_ssl"].set(bool(acc.get("ignore_ssl", True)))
            self.set_entry(w["label"], acc.get("label", f"Account {i + 1}"))
            self.set_entry(w["email"], acc.get("email", ""))
            self.set_entry(w["password"], acc.get("password", "") if cfg.get("save_password") else "")
            self.set_entry(w["host"], acc.get("host", "imap.gmail.com"))
            self.set_entry(w["port"], acc.get("port", "993"))
            self.set_entry(w["mailbox"], acc.get("mailbox", "INBOX"))

        self.save_password.set(bool(cfg.get("save_password", False)))
        self.save_eml.set(bool(cfg.get("save_eml", True)))
        self.skip_images.set(bool(cfg.get("skip_images", True)))
        self.use_verify_folder.set(bool(cfg.get("use_verify_folder", True)))
        self.read_document_content.set(bool(cfg.get("read_document_content", True)))
        self.create_client_archive.set(bool(cfg.get("create_client_archive", True)))
        self.use_sqlite.set(bool(cfg.get("use_sqlite", True)))
        self.apply_gmail_label.set(bool(cfg.get("apply_gmail_label", False)))
        self.set_entry(self.gmail_label, cfg.get("gmail_label", DEFAULT_GMAIL_LABEL))
        self.set_entry(self.data_inizio, cfg.get("data_inizio", current_month_range()[0]))
        self.set_entry(self.data_fine, cfg.get("data_fine", current_month_range()[1]))
        self.set_entry(self.cartella, cfg.get("cartella", str(desktop_path() / "Mail scaricate allegati")))

        self.mittenti.delete("1.0", tk.END)
        self.mittenti.insert("1.0", "\n".join(cfg.get("mittenti") or MITTENTI_DEFAULT))
        self.toggle_password_visibility()

    def get_accounts_from_ui(self, for_saving=False):
        accounts = []
        for i, w in enumerate(self.account_widgets):
            password = normalize_app_password(w["password"].get())
            accounts.append({
                "label": w["label"].get().strip() or f"Account {i + 1}",
                "enabled": bool(w["enabled"].get()),
                "email": normalize_email(w["email"].get()),
                "password": (protect_secret(password) if (for_saving and self.save_password.get()) else (password if not for_saving else "")),
                "host": w["host"].get().strip() or "imap.gmail.com",
                "port": w["port"].get().strip() or "993",
                "mailbox": w["mailbox"].get().strip() or "INBOX",
                "ignore_ssl": bool(w["ignore_ssl"].get()),
            })
        return accounts

    def get_active_accounts(self):
        accounts = self.get_accounts_from_ui(for_saving=False)
        return [a for a in accounts if a.get("enabled")]

    def get_mittenti(self):
        raw = self.mittenti.get("1.0", tk.END).splitlines()
        return normalize_mittenti(raw)

    def gather_config(self):
        return {
            "version": 13,
            "save_password": bool(self.save_password.get()),
            "save_eml": bool(self.save_eml.get()),
            "skip_images": bool(self.skip_images.get()),
            "use_verify_folder": bool(self.use_verify_folder.get()),
            "read_document_content": bool(self.read_document_content.get()),
            "create_client_archive": bool(self.create_client_archive.get()),
            "use_sqlite": bool(self.use_sqlite.get()),
            "apply_gmail_label": bool(self.apply_gmail_label.get()),
            "gmail_label": self.gmail_label.get().strip() or DEFAULT_GMAIL_LABEL,
            "data_inizio": self.data_inizio.get().strip(),
            "data_fine": self.data_fine.get().strip(),
            "cartella": self.cartella.get().strip(),
            "mittenti": self.get_mittenti(),
            "accounts": self.get_accounts_from_ui(for_saving=True),
        }

    def open_calendar(self, entry_widget, title):
        DatePickerDialog(self, entry_widget, title=title)

    def choose_folder(self):
        folder = filedialog.askdirectory(initialdir=str(desktop_path()))
        if folder:
            self.cartella.delete(0, tk.END)
            self.cartella.insert(0, folder)

    def add_mittente(self):
        m = normalize_email(self.nuovo_mittente.get())
        if not m:
            return
        current = self.get_mittenti()
        if m.lower() not in [x.lower() for x in current]:
            current.append(m)
            self.mittenti.delete("1.0", tk.END)
            self.mittenti.insert("1.0", "\n".join(current))
        self.nuovo_mittente.delete(0, tk.END)

    def remove_duplicates(self):
        current = self.get_mittenti()
        self.mittenti.delete("1.0", tk.END)
        self.mittenti.insert("1.0", "\n".join(current))
        messagebox.showinfo("FinancePlus", f"Lista pulita. Mittenti presenti: {len(current)}")

    def reset_mittenti_default(self):
        self.mittenti.delete("1.0", tk.END)
        self.mittenti.insert("1.0", "\n".join(MITTENTI_DEFAULT))

    def save_config(self, show_message=True):
        cfg = self.gather_config()
        save_config_file(cfg)
        if show_message:
            messagebox.showinfo("Configurazione salvata", f"Configurazione salvata qui:\n{CONFIG_PATH}")

    def log_write(self, text):
        self.log.insert(tk.END, text)
        self.log.see(tk.END)
        self.update_idletasks()

    def log_threadsafe(self, text):
        self.after(0, lambda: self.log_write(text))

    def validate_dates(self):
        try:
            datetime.strptime(self.data_inizio.get().strip(), "%Y-%m-%d")
            datetime.strptime(self.data_fine.get().strip(), "%Y-%m-%d")
        except ValueError:
            messagebox.showerror("Errore", "Scegli le date dal calendario oppure scrivile nel formato YYYY-MM-DD")
            return False
        return True

    def validate_inputs(self):
        if not self.validate_dates():
            return False

        active = self.get_active_accounts()
        if not active:
            messagebox.showerror("Errore", "Attiva almeno un account email da scaricare.")
            return False

        for acc in active:
            if not acc.get("email"):
                messagebox.showerror("Errore", "Ogni account attivo deve avere una email compilata.")
                return False
            if not normalize_app_password(acc.get("password")):
                messagebox.showerror("Errore", f"Inserisci password app/IMAP per {acc.get('email')}")
                return False
            if not acc.get("host") or not acc.get("port"):
                messagebox.showerror("Errore", f"Compila host e porta per {acc.get('email')}")
                return False

        if not self.get_mittenti():
            messagebox.showerror("Errore", "Inserisci almeno un mittente da monitorare.")
            return False

        return True

    def set_buttons_state(self, state):
        self.btn.config(state=state)
        self.btn_test.config(state=state)
        self.btn_save.config(state=state)
        self.btn_reports.config(state=state)
        self.btn_docs.config(state=state)
        self.btn_search.config(state=state)
        self.btn_clients.config(state=state)
        self.btn_verify.config(state=state)
        self.btn_backup.config(state=state)
        self.btn_dashboard.config(state=state)
        self.btn_index.config(state=state)
        self.btn_export_zip.config(state=state)

    def open_reports_window(self):
        base = Path(self.cartella.get().strip() or desktop_path())
        report_dir = base / REPORT_FOLDER_NAME
        report_dir.mkdir(parents=True, exist_ok=True)

        win = tk.Toplevel(self)
        win.title("FinancePlus - Report PDF")
        win.geometry("980x560")
        win.minsize(820, 460)

        top = ttk.Frame(win, padding=10)
        top.pack(fill="both", expand=True)
        ttk.Label(top, text="Elenco report PDF generati", font=("Segoe UI", 15, "bold")).pack(anchor="w")
        ttk.Label(top, text=str(report_dir)).pack(anchor="w", pady=(0, 8))

        columns = ("data", "nome", "percorso")
        tree = ttk.Treeview(top, columns=columns, show="headings", selectmode="browse")
        tree.heading("data", text="Ultima modifica")
        tree.heading("nome", text="Report PDF")
        tree.heading("percorso", text="Percorso")
        tree.column("data", width=145, anchor="w")
        tree.column("nome", width=310, anchor="w")
        tree.column("percorso", width=480, anchor="w")

        ysb = ttk.Scrollbar(top, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(top, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        tree.pack(side="top", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        xsb.pack(side="bottom", fill="x")

        path_by_iid = {}

        def refresh():
            tree.delete(*tree.get_children())
            path_by_iid.clear()
            pdfs = sorted(report_dir.glob("*.pdf"), key=lambda p: p.stat().st_mtime if p.exists() else 0, reverse=True)
            for p in pdfs:
                try:
                    mod = datetime.fromtimestamp(p.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
                except Exception:
                    mod = ""
                iid = tree.insert("", "end", values=(mod, p.name, str(p)))
                path_by_iid[iid] = p

        def selected_pdf():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Report PDF", "Seleziona un report PDF.")
                return None
            return path_by_iid.get(sel[0])

        def open_selected():
            p = selected_pdf()
            if p:
                open_path(p)

        def open_report_folder():
            open_path(report_dir)

        btns = ttk.Frame(top)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Aggiorna elenco", command=refresh).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri PDF selezionato", command=open_selected).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri cartella report", command=open_report_folder).pack(side="left", padx=(0, 8))

        tree.bind("<Double-1>", lambda _e: open_selected())
        refresh()

    def preview_file_content(self, path: Path) -> str:
        suffix = path.suffix.lower()
        header = [
            f"FILE: {path.name}",
            f"PERCORSO: {path}",
            f"DIMENSIONE: {path.stat().st_size if path.exists() else 0} byte",
            "=" * 120,
        ]

        if suffix in {".txt", ".csv", ".eml", ".xml", ".html", ".htm", ".json", ".log"}:
            for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
                try:
                    data = path.read_text(encoding=enc, errors="replace")
                    return "\n".join(header) + "\n" + data[:PREVIEW_MAX_CHARS]
                except Exception:
                    continue
            return "\n".join(header) + "\nAnteprima testuale non disponibile."

        if suffix == ".pdf":
            try:
                from PyPDF2 import PdfReader  # opzionale, se installato nel PC
                reader = PdfReader(str(path))
                texts = []
                for idx, page in enumerate(reader.pages[:5], start=1):
                    try:
                        texts.append(f"\n--- Pagina {idx} ---\n" + (page.extract_text() or ""))
                    except Exception:
                        texts.append(f"\n--- Pagina {idx}: testo non estraibile ---\n")
                if texts:
                    return "\n".join(header) + "\n" + "\n".join(texts)[:PREVIEW_MAX_CHARS]
            except Exception:
                pass
            return (
                "\n".join(header)
                + "\nAnteprima PDF visuale non disponibile senza librerie aggiuntive. "
                + "Usa 'Apri file' per visualizzarlo con il lettore PDF del PC."
            )

        if suffix in {".docx"}:
            try:
                import zipfile
                import xml.etree.ElementTree as ET
                with zipfile.ZipFile(path) as z:
                    xml_data = z.read("word/document.xml")
                root = ET.fromstring(xml_data)
                parts = []
                for node in root.iter():
                    if node.tag.endswith("}t") and node.text:
                        parts.append(node.text)
                return "\n".join(header) + "\n" + " ".join(parts)[:PREVIEW_MAX_CHARS]
            except Exception:
                return "\n".join(header) + "\nAnteprima DOCX non disponibile. Usa 'Apri file'."

        return "\n".join(header) + "\nAnteprima non disponibile per questo formato. Usa 'Apri file'."

    def open_documents_window(self, base_override=None, window_title="FinancePlus - Documenti scaricati", heading="Documenti archiviati per mittente / mese"):
        base = Path(base_override) if base_override else Path(self.cartella.get().strip() or desktop_path())
        base.mkdir(parents=True, exist_ok=True)

        win = tk.Toplevel(self)
        win.title(window_title)
        win.geometry("1280x760")
        win.minsize(1040, 620)

        outer = ttk.Frame(win, padding=10)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=heading, font=("Segoe UI", 15, "bold")).pack(anchor="w")
        ttk.Label(outer, text=str(base)).pack(anchor="w", pady=(0, 8))

        main = ttk.PanedWindow(outer, orient="horizontal")
        main.pack(fill="both", expand=True)

        left = ttk.Frame(main)
        right = ttk.Frame(main)
        main.add(left, weight=1)
        main.add(right, weight=2)

        tree = ttk.Treeview(left, columns=("tipo", "dimensione"), show="tree headings", selectmode="extended")
        tree.heading("#0", text="Cartelle / File")
        tree.heading("tipo", text="Tipo")
        tree.heading("dimensione", text="Dim.")
        tree.column("#0", width=360, anchor="w")
        tree.column("tipo", width=80, anchor="w")
        tree.column("dimensione", width=80, anchor="e")
        ytree = ttk.Scrollbar(left, orient="vertical", command=tree.yview)
        xtree = ttk.Scrollbar(left, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ytree.set, xscrollcommand=xtree.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ytree.grid(row=0, column=1, sticky="ns")
        xtree.grid(row=1, column=0, sticky="ew")
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)

        preview = tk.Text(right, wrap="none", bg="white")
        yprev = ttk.Scrollbar(right, orient="vertical", command=preview.yview)
        xprev = ttk.Scrollbar(right, orient="horizontal", command=preview.xview)
        preview.configure(yscrollcommand=yprev.set, xscrollcommand=xprev.set)
        preview.grid(row=0, column=0, sticky="nsew")
        yprev.grid(row=0, column=1, sticky="ns")
        xprev.grid(row=1, column=0, sticky="ew")
        right.rowconfigure(0, weight=1)
        right.columnconfigure(0, weight=1)

        path_by_iid = {}

        def item_size(p: Path):
            try:
                if p.is_file():
                    size = p.stat().st_size
                    if size >= 1024 * 1024:
                        return f"{size / (1024 * 1024):.1f} MB"
                    if size >= 1024:
                        return f"{size / 1024:.1f} KB"
                    return f"{size} B"
            except Exception:
                pass
            return ""

        def add_dummy(iid):
            tree.insert(iid, "end", text="...", values=("", ""), tags=("dummy",))

        def has_real_children(iid):
            return any("dummy" not in tree.item(c, "tags") for c in tree.get_children(iid))

        def populate(parent_iid, folder: Path):
            for child in tree.get_children(parent_iid):
                if "dummy" in tree.item(child, "tags"):
                    tree.delete(child)
            if has_real_children(parent_iid):
                return
            try:
                children = sorted(folder.iterdir(), key=lambda p: (p.is_file(), p.name.lower()))
            except Exception as e:
                preview.delete("1.0", tk.END)
                preview.insert("1.0", f"Errore apertura cartella:\n{folder}\n\n{e}")
                return
            for p in children:
                # I report hanno pulsante separato; qui si mostrano i documenti operativi.
                if p.name == REPORT_FOLDER_NAME:
                    continue
                tipo = "Cartella" if p.is_dir() else p.suffix.lower().lstrip(".").upper() or "File"
                iid = tree.insert(parent_iid, "end", text=p.name, values=(tipo, item_size(p)), open=False)
                path_by_iid[iid] = p
                if p.is_dir():
                    add_dummy(iid)

        root_iid = tree.insert("", "end", text=base.name or str(base), values=("Cartella", ""), open=True)
        path_by_iid[root_iid] = base
        populate(root_iid, base)

        def on_open(_event=None):
            iid = tree.focus()
            p = path_by_iid.get(iid)
            if p and p.is_dir():
                populate(iid, p)

        def selected_paths():
            paths = []
            for iid in tree.selection():
                p = path_by_iid.get(iid)
                if p:
                    paths.append(p)
            return paths

        def show_preview(paths=None):
            paths = paths or selected_paths()
            preview.delete("1.0", tk.END)
            if not paths:
                preview.insert("1.0", "Seleziona uno o piu file per visualizzare l'anteprima.")
                return
            files = [p for p in paths if p.is_file()]
            folders = [p for p in paths if p.is_dir()]
            if folders and not files:
                p = folders[0]
                try:
                    items = list(p.iterdir())
                    txt = [f"CARTELLA: {p}", "=" * 120]
                    for x in sorted(items, key=lambda z: (z.is_file(), z.name.lower())):
                        txt.append(("[DIR]  " if x.is_dir() else "[FILE] ") + x.name)
                    preview.insert("1.0", "\n".join(txt))
                except Exception as e:
                    preview.insert("1.0", f"Errore lettura cartella: {e}")
                return
            chunks = []
            for p in files[:8]:
                chunks.append(self.preview_file_content(p))
                chunks.append("\n\n" + "#" * 120 + "\n\n")
            if len(files) > 8:
                chunks.append(f"Altri file selezionati non mostrati in anteprima: {len(files) - 8}")
            preview.insert("1.0", "".join(chunks))

        def open_selected_files():
            paths = selected_paths()
            if not paths:
                messagebox.showinfo("Documenti", "Seleziona almeno un file o una cartella.")
                return
            for p in paths:
                open_path(p)

        def open_selected_folder():
            paths = selected_paths()
            if not paths:
                open_path(base)
                return
            p = paths[0]
            open_path(p if p.is_dir() else p.parent)

        tree.bind("<<TreeviewOpen>>", on_open)
        tree.bind("<<TreeviewSelect>>", lambda _e: show_preview())
        tree.bind("<Double-1>", lambda _e: open_selected_files())

        btns = ttk.Frame(outer)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Anteprima selezionati", command=show_preview).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri file/cartella", command=open_selected_files).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri cartella contenitore", command=open_selected_folder).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri archivio generale", command=lambda: open_path(base)).pack(side="left", padx=(0, 8))


    def open_clients_window(self):
        base = Path(self.cartella.get().strip() or desktop_path()) / CLIENTS_FOLDER_NAME
        self.open_documents_window(base, "FinancePlus - Archivio Clienti", "Archivio CLIENTI automatico")

    def open_verify_folder(self):
        base = Path(self.cartella.get().strip() or desktop_path()) / VERIFY_FOLDER_NAME
        self.open_documents_window(base, "FinancePlus - Da Verificare", "Documenti DA VERIFICARE")

    def run_backup(self):
        base = Path(self.cartella.get().strip() or desktop_path())
        if not base.exists():
            messagebox.showerror("Backup", "La cartella generale non esiste ancora.")
            return
        dest_root = filedialog.askdirectory(title="Scegli cartella backup: anche Google Drive/pCloud sincronizzati", initialdir=str(desktop_path()))
        if not dest_root:
            return
        dest = Path(dest_root) / f"FinancePlus_Backup_{datetime.now().strftime('%d%m%Y_%H%M%S')}"
        try:
            def ignore_func(_dir, names):
                return {"__pycache__"}.intersection(names)
            shutil.copytree(str(base), str(dest), ignore=ignore_func)
            messagebox.showinfo("Backup completato", f"Backup creato qui:\n{dest}")
            open_path(dest)
        except Exception as e:
            messagebox.showerror("Errore backup", str(e))

    def open_search_window(self):
        base = Path(self.cartella.get().strip() or desktop_path())
        db = db_path(base)
        win = tk.Toplevel(self)
        win.title("FinancePlus - Cerca archivio")
        win.geometry("1220x680")
        win.minsize(980, 560)

        outer = ttk.Frame(win, padding=10)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="Cerca in archivio FinancePlus", font=("Segoe UI", 15, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Cerca per azienda, mittente, oggetto, file, tipo documento o percorso.").pack(anchor="w", pady=(0, 8))

        search_bar = ttk.Frame(outer)
        search_bar.pack(fill="x", pady=(0, 8))
        query_entry = ttk.Entry(search_bar, width=70)
        query_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        columns = ("data", "stato", "azienda", "tipo", "mittente", "file", "percorso")
        tree = ttk.Treeview(outer, columns=columns, show="headings", selectmode="extended")
        for col, label, width in [
            ("data", "Data", 90), ("stato", "Stato", 115), ("azienda", "Azienda", 190),
            ("tipo", "Tipo", 140), ("mittente", "Mittente", 210), ("file", "File", 250), ("percorso", "Percorso", 420),
        ]:
            tree.heading(col, text=label)
            tree.column(col, width=width, anchor="w")
        ysb = ttk.Scrollbar(outer, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(outer, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        tree.pack(side="top", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        xsb.pack(side="bottom", fill="x")

        path_by_iid = {}

        def do_search():
            q = query_entry.get().strip()
            tree.delete(*tree.get_children())
            path_by_iid.clear()
            if not q:
                return
            like = f"%{q}%"
            rows = []
            if db.exists():
                try:
                    conn = sqlite3.connect(str(db))
                    cur = conn.cursor()
                    cur.execute(
                        """SELECT data_email, stato, azienda, tipo_documento, mittente, nome_originale, percorso_salvato
                           FROM attachments
                           WHERE azienda LIKE ? OR mittente LIKE ? OR oggetto LIKE ? OR nome_originale LIKE ?
                              OR tipo_documento LIKE ? OR percorso_salvato LIKE ? OR note LIKE ?
                           ORDER BY id DESC LIMIT 500""",
                        (like, like, like, like, like, like, like)
                    )
                    rows = cur.fetchall()
                    conn.close()
                except Exception as e:
                    messagebox.showerror("Cerca", f"Errore lettura database:\n{e}")
            if not rows:
                # fallback filesystem se database non presente o nessun risultato
                qlow = q.lower()
                for p in base.rglob("*"):
                    try:
                        if p.is_file() and qlow in p.name.lower():
                            rows.append(("", "FILE", "", p.suffix.lower().lstrip('.').upper(), "", p.name, str(p)))
                            if len(rows) >= 500:
                                break
                    except Exception:
                        pass
            for r in rows:
                iid = tree.insert("", "end", values=r)
                if r[6]:
                    path_by_iid[iid] = Path(r[6])

        def selected_paths():
            return [path_by_iid[i] for i in tree.selection() if i in path_by_iid]

        def open_selected():
            paths = selected_paths()
            if not paths:
                messagebox.showinfo("Cerca", "Seleziona un risultato con percorso file.")
                return
            for p in paths:
                if p.exists():
                    open_path(p)

        def open_folder():
            paths = selected_paths()
            if not paths:
                open_path(base)
                return
            p = paths[0]
            open_path(p.parent if p.is_file() else p)

        ttk.Button(search_bar, text="Cerca", command=do_search).pack(side="left", padx=(0, 8))
        ttk.Button(search_bar, text="Apri file", command=open_selected).pack(side="left", padx=(0, 8))
        ttk.Button(search_bar, text="Apri cartella", command=open_folder).pack(side="left", padx=(0, 8))
        query_entry.bind("<Return>", lambda _e: do_search())
        tree.bind("<Double-1>", lambda _e: open_selected())


    def open_dashboard_window(self):
        """Dashboard locale con indicatori archivio, senza dipendenze esterne."""
        base = Path(self.cartella.get().strip() or desktop_path())
        stats, by_type, by_sender, rows = archive_stats(base)

        win = tk.Toplevel(self)
        win.title("FinancePlus - Dashboard archivio")
        win.geometry("1180x720")
        win.minsize(980, 560)

        outer = ttk.Frame(win, padding=12)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="Dashboard Archivio FinancePlus", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        ttk.Label(outer, text=str(base)).pack(anchor="w", pady=(0, 10))

        cards = ttk.Frame(outer)
        cards.pack(fill="x", pady=(0, 12))
        card_values = [
            ("File indicizzati", stats.get("totale_file", 0)),
            ("Clienti", stats.get("clienti", 0)),
            ("Mittenti", stats.get("mittenti", 0)),
            ("Da verificare", stats.get("da_verificare", 0)),
            ("Salvati", stats.get("salvati", 0)),
            ("Duplicati", stats.get("duplicati", 0)),
            ("Immagini ignorate", stats.get("immagini_ignorate", 0)),
            ("Errori", stats.get("errori", 0)),
        ]
        for i, (label, value) in enumerate(card_values):
            box = ttk.LabelFrame(cards, text=label, padding=10)
            box.grid(row=i // 4, column=i % 4, sticky="nsew", padx=5, pady=5)
            ttk.Label(box, text=str(value), font=("Segoe UI", 20, "bold")).pack(anchor="center")
        for c in range(4):
            cards.columnconfigure(c, weight=1)

        main = ttk.PanedWindow(outer, orient="horizontal")
        main.pack(fill="both", expand=True)
        left = ttk.Frame(main)
        right = ttk.Frame(main)
        main.add(left, weight=1)
        main.add(right, weight=2)

        ttk.Label(left, text="Classifiche", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        txt = tk.Text(left, width=42, height=28, bg="white")
        txt.pack(fill="both", expand=True)
        txt.insert(tk.END, "DOCUMENTI PER TIPOLOGIA\n" + "=" * 36 + "\n")
        for k, v in sorted(by_type.items(), key=lambda x: (-x[1], x[0]))[:30]:
            txt.insert(tk.END, f"{k:<28} {v:>5}\n")
        txt.insert(tk.END, "\nDOCUMENTI PER MITTENTE\n" + "=" * 36 + "\n")
        for k, v in sorted(by_sender.items(), key=lambda x: (-x[1], x[0]))[:30]:
            txt.insert(tk.END, f"{k:<28} {v:>5}\n")
        txt.config(state="disabled")

        ttk.Label(right, text="Ultimi documenti indicizzati", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        columns = ("data", "stato", "azienda", "tipo", "mittente", "file")
        tree = ttk.Treeview(right, columns=columns, show="headings", selectmode="browse")
        for col, label, width in [
            ("data", "Data", 90), ("stato", "Stato", 115), ("azienda", "Azienda", 210),
            ("tipo", "Tipo", 150), ("mittente", "Mittente", 220), ("file", "File", 290),
        ]:
            tree.heading(col, text=label)
            tree.column(col, width=width, anchor="w")
        ysb = ttk.Scrollbar(right, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(right, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        tree.pack(side="top", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        xsb.pack(side="bottom", fill="x")
        path_by_iid = {}
        for r in rows[:500]:
            iid = tree.insert("", "end", values=(r.get("data"), r.get("stato"), r.get("azienda"), r.get("tipo"), r.get("mittente"), r.get("file")))
            if r.get("percorso"):
                path_by_iid[iid] = Path(r.get("percorso"))

        def open_selected():
            sel = tree.selection()
            if not sel:
                return
            p = path_by_iid.get(sel[0])
            if p and p.exists():
                open_path(p)

        btns = ttk.Frame(outer)
        btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="Apri indice HTML", command=self.open_index_html).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri file selezionato", command=open_selected).pack(side="left", padx=(0, 8))
        ttk.Button(btns, text="Apri cartella archivio", command=lambda: open_path(base)).pack(side="left", padx=(0, 8))
        tree.bind("<Double-1>", lambda _e: open_selected())

    def open_index_html(self):
        base = Path(self.cartella.get().strip() or desktop_path())
        try:
            index = generate_html_index(base)
            open_path(index)
        except Exception as e:
            messagebox.showerror("Indice HTML", f"Errore generazione indice:\n{e}")

    def export_zip_archive(self):
        base = Path(self.cartella.get().strip() or desktop_path())
        base.mkdir(parents=True, exist_ok=True)
        default_name = f"FinancePlus_Archivio_Export_{datetime.now().strftime('%d%m%Y_%H%M%S')}.zip"
        output = filedialog.asksaveasfilename(
            title="Salva esportazione ZIP archivio FinancePlus",
            initialfile=default_name,
            defaultextension=".zip",
            filetypes=[("Archivio ZIP", "*.zip")],
        )
        if not output:
            return
        try:
            # Prima genera indice aggiornato e poi esporta tutto in ZIP.
            generate_html_index(base)
            z = export_archive_to_zip(base, Path(output))
            messagebox.showinfo("Esportazione completata", f"Archivio esportato qui:\n{z}")
            open_path(z.parent)
        except Exception as e:
            messagebox.showerror("Errore esportazione ZIP", str(e))

    def run_test(self):
        active = self.get_active_accounts()
        if not active:
            messagebox.showerror("Errore", "Attiva almeno un account email da testare.")
            return

        for acc in active:
            if not acc.get("email") or not normalize_app_password(acc.get("password")):
                messagebox.showerror("Errore", f"Compila email e password per l'account attivo: {acc.get('label')}")
                return

        self.save_config(show_message=False)
        self.set_buttons_state("disabled")
        self.log.delete("1.0", tk.END)
        self.log_write("Test connessioni IMAP in corso...\n")

        def worker():
            errors = []
            for acc in active:
                email_acc = acc.get("email", "")
                try:
                    self.log_threadsafe(f"Test {email_acc}...\n")
                    test_connessione_account(acc)
                    self.log_threadsafe(f"OK: {email_acc}\n")
                except Exception as e:
                    msg = auth_error_message(e, email_acc)
                    errors.append(msg)
                    self.log_threadsafe(f"ERRORE: {msg}\n")

            if errors:
                self.after(0, lambda: messagebox.showerror("Errore connessione", "\n\n---\n\n".join(errors)))
            else:
                self.after(0, lambda: messagebox.showinfo("Connessioni OK", "Tutti gli account attivi accedono correttamente."))
            self.after(0, lambda: self.set_buttons_state("normal"))

        threading.Thread(target=worker, daemon=True).start()

    def run_download(self):
        if not self.validate_inputs():
            return

        self.save_config(show_message=False)
        accounts = self.get_active_accounts()
        mittenti = self.get_mittenti()

        self.set_buttons_state("disabled")
        self.log.delete("1.0", tk.END)
        self.log_write("Avvio scaricamento allegati/email multi-account...\n")
        self.log_write(f"Account attivi: {len(accounts)}\n")
        self.log_write(f"Mittenti configurati: {len(mittenti)}\n")
        self.log_write(f"Cartella: {self.cartella.get().strip()}\n")
        if self.skip_images.get():
            self.log_write("File immagine: esclusi dallo scarico automatico\n")
        if self.use_verify_folder.get():
            self.log_write("DA VERIFICARE: attivo per aziende incerte/non riconosciute\n")
        if self.read_document_content.get():
            self.log_write("Analisi contenuto documenti: attiva per PDF/DOCX/TXT quando possibile\n")
        if self.create_client_archive.get():
            self.log_write("Archivio CLIENTI automatico: attivo\n")
        if self.use_sqlite.get():
            self.log_write(f"Database SQLite: {Path(self.cartella.get().strip()) / DB_FILE_NAME}\n")
        self.log_write("\n")

        def worker():
            try:
                totale_email, totale_allegati, totale_eml, report, report_pdfs = scarica_allegati_multi_account(
                    accounts,
                    self.data_inizio.get().strip(),
                    self.data_fine.get().strip(),
                    mittenti,
                    self.cartella.get().strip(),
                    self.log_threadsafe,
                    self.save_eml.get(),
                    self.skip_images.get(),
                    self.use_verify_folder.get(),
                    self.read_document_content.get(),
                    self.create_client_archive.get(),
                    self.use_sqlite.get(),
                    self.apply_gmail_label.get(),
                    self.gmail_label.get().strip() or DEFAULT_GMAIL_LABEL,
                )
                self.log_threadsafe(
                    f"\nCOMPLETATO. Email elaborate: {totale_email}. "
                    f"Allegati salvati: {totale_allegati}. Mail .eml salvate: {totale_eml}.\n"
                )
                self.log_threadsafe(f"Report CSV: {report}\n")
                for pdf in report_pdfs:
                    self.log_threadsafe(f"Report PDF: {pdf}\n")
                index_html = generate_html_index(Path(self.cartella.get().strip()))
                self.log_threadsafe(f"Indice HTML archivio: {index_html}\n")
                self.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Completato",
                        f"Account elaborati: {len(accounts)}\n"
                        f"Allegati salvati: {totale_allegati}\n"
                        f"Mail .eml salvate: {totale_eml}\n"
                        f"Report CSV: {report}\n"
                        f"Report PDF generati: {len(report_pdfs)}\n"
                        f"Indice HTML: {index_html.name}"
                    )
                )
            except Exception as e:
                msg = auth_error_message(e)
                self.after(0, lambda: messagebox.showerror("Errore", msg))
                self.log_threadsafe(f"\nERRORE: {msg}\n")
            finally:
                self.after(0, lambda: self.set_buttons_state("normal"))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    App().mainloop()
