# -*- coding: utf-8 -*-
"""
FinancePlus Archive AI - Streamlit Web App
Sistema su misura per lettura automatica documenti, anagrafica cliente,
archiviazione intelligente, ricerca totale, report PDF, workflow pratiche,
controllo documenti mancanti e predisposizione storage locale / cloud.

Avvio locale:
    streamlit run app.py
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import sqlite3
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import pandas as pd
import streamlit as st
from PIL import Image
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

try:
    import fitz  # PyMuPDF
except Exception:  # pragma: no cover
    fitz = None

try:
    import pytesseract
except Exception:  # pragma: no cover
    pytesseract = None

try:
    from pdf2image import convert_from_bytes
except Exception:  # pragma: no cover
    convert_from_bytes = None

try:
    import requests
except Exception:  # pragma: no cover
    requests = None

APP_NAME = "FinancePlus Archive AI"
APP_VERSION = "1.0.0"
BASE_DIR = Path(os.getenv("FINANCEPLUS_DATA_DIR", "financeplus_archive_data")).resolve()
DB_PATH = BASE_DIR / "financeplus_archive.db"
ARCHIVE_DIR = BASE_DIR / "archivio_clienti"
INBOX_DIR = BASE_DIR / "documenti_da_catalogare"
UNKNOWN_DIR = BASE_DIR / "coda_non_riconosciuti"
REPORT_DIR = BASE_DIR / "report_generati"
EXPORT_DIR = BASE_DIR / "export"
TEMP_DIR = BASE_DIR / "temp"
ASSETS_DIR = Path(__file__).parent / "assets"
LOGO_PATH = ASSETS_DIR / "financeplus_logo.png"

BRONZE = "#B87333"
BLUE = "#0E2A47"
LIGHT_BLUE = "#F3F7FB"
GREEN = "#1F8A5B"
RED = "#B42318"
YELLOW = "#B7791F"

ITALIAN_MONTHS = {
    1: "Gennaio",
    2: "Febbraio",
    3: "Marzo",
    4: "Aprile",
    5: "Maggio",
    6: "Giugno",
    7: "Luglio",
    8: "Agosto",
    9: "Settembre",
    10: "Ottobre",
    11: "Novembre",
    12: "Dicembre",
}

DOCUMENT_TYPES = [
    "Visura Camerale",
    "Bilancio",
    "Centrale Rischi",
    "Estratto Conto",
    "DURC",
    "Documento Identita",
    "Codice Fiscale/Tessera Sanitaria",
    "Business Plan",
    "Preventivo",
    "Contratto",
    "Fattura",
    "Mandato",
    "Report Bancario",
    "Dichiarazione Redditi",
    "Atto Societario",
    "Altro",
]

PRACTICE_TEMPLATES: Dict[str, List[str]] = {
    "Finanziamento Bancario": [
        "Visura Camerale",
        "Bilancio",
        "Centrale Rischi",
        "Estratto Conto",
        "Documento Identita",
        "Codice Fiscale/Tessera Sanitaria",
        "Business Plan",
        "Preventivo",
    ],
    "MCC / Garanzia Pubblica": [
        "Visura Camerale",
        "Bilancio",
        "Centrale Rischi",
        "DURC",
        "Documento Identita",
        "Codice Fiscale/Tessera Sanitaria",
        "Business Plan",
        "Preventivo",
    ],
    "Analisi Centrale Rischi": [
        "Visura Camerale",
        "Centrale Rischi",
        "Estratto Conto",
        "Report Bancario",
    ],
    "Business Plan": [
        "Visura Camerale",
        "Bilancio",
        "Business Plan",
        "Preventivo",
        "Contratto",
    ],
    "Archivio Generale": [
        "Visura Camerale",
        "Bilancio",
        "Documento Identita",
        "Contratto",
    ],
}

CLASSIFIER_KEYWORDS: Dict[str, List[str]] = {
    "Visura Camerale": [
        "camera di commercio",
        "registro imprese",
        "visura ordinaria",
        "visura camerale",
        "rea",
        "codice ateco",
        "sede legale",
        "amministratore unico",
        "capitale sociale",
    ],
    "Bilancio": [
        "stato patrimoniale",
        "conto economico",
        "nota integrativa",
        "bilancio d'esercizio",
        "bilancio",
        "totale attivo",
        "utile d'esercizio",
        "ricavi delle vendite",
    ],
    "Centrale Rischi": [
        "centrale dei rischi",
        "banca d'italia",
        "accordato",
        "utilizzato",
        "sconfinamento",
        "sofferenze",
        "rischi a revoca",
        "autoliquidanti",
    ],
    "Estratto Conto": [
        "estratto conto",
        "saldo iniziale",
        "saldo finale",
        "movimenti",
        "bonifico",
        "addebito",
        "accredito",
        "iban",
    ],
    "DURC": [
        "durc",
        "documento unico di regolarita contributiva",
        "inps",
        "inail",
        "cnce",
        "regolare nei confronti",
    ],
    "Documento Identita": [
        "carta d'identita",
        "carta di identita",
        "passaporto",
        "patente di guida",
        "documento di riconoscimento",
        "comune di",
        "nato a",
    ],
    "Codice Fiscale/Tessera Sanitaria": [
        "tessera sanitaria",
        "codice fiscale",
        "ministero dell'economia",
        "sistema sanitario nazionale",
    ],
    "Business Plan": [
        "business plan",
        "piano economico finanziario",
        "dscr",
        "previsionale",
        "cash flow",
        "investimento",
        "piano industriale",
    ],
    "Preventivo": [
        "preventivo",
        "offerta economica",
        "proposta commerciale",
        "validita offerta",
        "totale preventivo",
    ],
    "Contratto": [
        "contratto",
        "scrittura privata",
        "accordo",
        "le parti convengono",
        "condizioni generali",
        "durata del contratto",
    ],
    "Fattura": [
        "fattura",
        "imponibile",
        "iva",
        "totale documento",
        "numero fattura",
        "codice destinatario",
    ],
    "Mandato": [
        "mandato",
        "incarico professionale",
        "conferisce incarico",
        "compenso professionale",
    ],
    "Report Bancario": [
        "rating",
        "scoring",
        "merito creditizio",
        "pf n",
        "pfn",
        "ebitda",
        "analisi bancaria",
        "dossier banca",
    ],
    "Dichiarazione Redditi": [
        "dichiarazione dei redditi",
        "modello redditi",
        "agenzia delle entrate",
        "quadro rn",
        "quadro re",
        "quadro rg",
    ],
    "Atto Societario": [
        "atto costitutivo",
        "statuto",
        "verbale assemblea",
        "delibera",
        "cessione quote",
        "notaio",
    ],
}

STOPWORDS_FOR_NAME = {
    "societa",
    "impresa",
    "registro",
    "camera",
    "commercio",
    "visura",
    "ordinaria",
    "sede",
    "legale",
    "denominazione",
}


@dataclass
class ArchiveResult:
    ok: bool
    message: str
    document_id: Optional[int] = None
    duplicate: bool = False
    storage_path: Optional[str] = None
    client_id: Optional[int] = None
    doc_type: str = "Altro"
    extracted_client_name: str = ""


def ensure_dirs() -> None:
    for path in [BASE_DIR, ARCHIVE_DIR, INBOX_DIR, UNKNOWN_DIR, REPORT_DIR, EXPORT_DIR, TEMP_DIR]:
        path.mkdir(parents=True, exist_ok=True)


def db_connect() -> sqlite3.Connection:
    ensure_dirs()
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db() -> None:
    with db_connect() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS clients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                vat_number TEXT,
                fiscal_code TEXT,
                pec TEXT,
                email TEXT,
                phone TEXT,
                legal_address TEXT,
                legal_rep TEXT,
                ateco TEXT,
                notes TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER,
                original_filename TEXT NOT NULL,
                stored_filename TEXT NOT NULL,
                doc_type TEXT NOT NULL,
                tags TEXT,
                doc_date TEXT,
                storage_path TEXT NOT NULL,
                file_hash TEXT NOT NULL UNIQUE,
                ocr_text TEXT,
                status TEXT NOT NULL DEFAULT 'archiviato',
                source TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE SET NULL
            );

            CREATE VIRTUAL TABLE IF NOT EXISTS documents_fts USING fts5(
                original_filename,
                stored_filename,
                doc_type,
                tags,
                ocr_text,
                content='documents',
                content_rowid='id'
            );

            CREATE TRIGGER IF NOT EXISTS documents_ai AFTER INSERT ON documents BEGIN
                INSERT INTO documents_fts(rowid, original_filename, stored_filename, doc_type, tags, ocr_text)
                VALUES (new.id, new.original_filename, new.stored_filename, new.doc_type, new.tags, COALESCE(new.ocr_text, ''));
            END;

            CREATE TRIGGER IF NOT EXISTS documents_ad AFTER DELETE ON documents BEGIN
                INSERT INTO documents_fts(documents_fts, rowid, original_filename, stored_filename, doc_type, tags, ocr_text)
                VALUES('delete', old.id, old.original_filename, old.stored_filename, old.doc_type, old.tags, COALESCE(old.ocr_text, ''));
            END;

            CREATE TRIGGER IF NOT EXISTS documents_au AFTER UPDATE ON documents BEGIN
                INSERT INTO documents_fts(documents_fts, rowid, original_filename, stored_filename, doc_type, tags, ocr_text)
                VALUES('delete', old.id, old.original_filename, old.stored_filename, old.doc_type, old.tags, COALESCE(old.ocr_text, ''));
                INSERT INTO documents_fts(rowid, original_filename, stored_filename, doc_type, tags, ocr_text)
                VALUES (new.id, new.original_filename, new.stored_filename, new.doc_type, new.tags, COALESCE(new.ocr_text, ''));
            END;

            CREATE TABLE IF NOT EXISTS practices (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id INTEGER NOT NULL,
                title TEXT NOT NULL,
                practice_type TEXT NOT NULL,
                amount REAL,
                bank TEXT,
                status TEXT NOT NULL DEFAULT 'aperta',
                priority TEXT NOT NULL DEFAULT 'media',
                deadline TEXT,
                notes TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                FOREIGN KEY(client_id) REFERENCES clients(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS required_documents (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                practice_id INTEGER NOT NULL,
                doc_type TEXT NOT NULL,
                required INTEGER NOT NULL DEFAULT 1,
                checked INTEGER NOT NULL DEFAULT 0,
                notes TEXT,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                UNIQUE(practice_id, doc_type),
                FOREIGN KEY(practice_id) REFERENCES practices(id) ON DELETE CASCADE
            );

            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                action TEXT NOT NULL,
                entity TEXT,
                entity_id INTEGER,
                detail TEXT,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT,
                updated_at TEXT NOT NULL
            );
            """
        )


def now_iso() -> str:
    return datetime.now().replace(microsecond=0).isoformat()


def log_action(action: str, entity: str = "", entity_id: Optional[int] = None, detail: str = "") -> None:
    with db_connect() as conn:
        conn.execute(
            "INSERT INTO audit_log(action, entity, entity_id, detail, created_at) VALUES (?, ?, ?, ?, ?)",
            (action, entity, entity_id, detail, now_iso()),
        )


def normalize_text(value: str) -> str:
    value = value or ""
    value = unicodedata.normalize("NFKD", value)
    value = "".join(c for c in value if not unicodedata.combining(c))
    return value.lower().strip()


def clean_spaces(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def slugify(value: str, fallback: str = "senza_nome") -> str:
    value = normalize_text(value)
    value = re.sub(r"[^a-z0-9]+", "_", value)
    value = re.sub(r"_+", "_", value).strip("_")
    return value or fallback


def display_name_from_slug(value: str) -> str:
    return value.replace("_", " ").title()


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def safe_ext(filename: str) -> str:
    ext = Path(filename).suffix.lower()
    return ext if ext else ".bin"


def pdf_text_from_bytes(data: bytes) -> str:
    if fitz is None:
        return ""
    try:
        doc = fitz.open(stream=data, filetype="pdf")
        pages: List[str] = []
        for page in doc:
            pages.append(page.get_text("text") or "")
        doc.close()
        return clean_spaces("\n".join(pages))
    except Exception:
        return ""


def ocr_pdf_from_bytes(data: bytes, max_pages: int = 5) -> str:
    if pytesseract is None or convert_from_bytes is None:
        return ""
    try:
        images = convert_from_bytes(data, first_page=1, last_page=max_pages, dpi=220)
        text_parts = []
        for image in images:
            text_parts.append(pytesseract.image_to_string(image, lang="ita+eng"))
        return clean_spaces("\n".join(text_parts))
    except Exception:
        return ""


def ocr_image_from_bytes(data: bytes) -> str:
    if pytesseract is None:
        return ""
    try:
        image = Image.open(io.BytesIO(data))
        return clean_spaces(pytesseract.image_to_string(image, lang="ita+eng"))
    except Exception:
        return ""


def extract_text(filename: str, data: bytes) -> Tuple[str, str]:
    ext = safe_ext(filename)
    method = "nessuno"
    text = ""
    if ext == ".pdf":
        text = pdf_text_from_bytes(data)
        method = "pdf_text"
        if len(text) < 80:
            ocr_text = ocr_pdf_from_bytes(data)
            if len(ocr_text) > len(text):
                text = ocr_text
                method = "ocr_pdf"
    elif ext in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}:
        text = ocr_image_from_bytes(data)
        method = "ocr_immagine"
    elif ext in {".txt", ".csv"}:
        try:
            text = data.decode("utf-8", errors="ignore")
            method = "testo"
        except Exception:
            text = ""
    return clean_spaces(text), method


def classify_document(text: str, filename: str = "") -> Tuple[str, Dict[str, int]]:
    source = normalize_text(f"{filename}\n{text}")
    scores: Dict[str, int] = {}
    for doc_type, keywords in CLASSIFIER_KEYWORDS.items():
        score = 0
        for kw in keywords:
            kw_n = normalize_text(kw)
            if kw_n and kw_n in source:
                score += 3 if " " in kw_n else 1
        if score:
            scores[doc_type] = score
    if not scores:
        return "Altro", {}
    best = max(scores.items(), key=lambda x: x[1])
    return best[0], scores


def extract_first(patterns: Iterable[str], text: str, flags: int = re.I | re.M) -> str:
    for pattern in patterns:
        match = re.search(pattern, text, flags)
        if match:
            value = match.group(1) if match.groups() else match.group(0)
            return clean_spaces(value)
    return ""


def extract_company_name(text: str, filename: str = "") -> str:
    raw = clean_spaces(text[:5000])
    patterns = [
        r"Denominazione\s*[:\-]?\s*([A-Z0-9&.,'\- ]{3,90}(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|SAS|SNC|SOC(?:IETA)?\.? COOP(?:ERATIVA)?\.?))",
        r"Impresa\s*[:\-]?\s*([A-Z0-9&.,'\- ]{3,90}(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|SAS|SNC|SOC(?:IETA)?\.? COOP(?:ERATIVA)?\.?))",
        r"([A-Z0-9&.,'\- ]{3,90}\s+(?:S\.?R\.?L\.?|SRL|S\.?P\.?A\.?|SPA|SAS|SNC|SOC(?:IETA)?\.? COOP(?:ERATIVA)?\.?))",
    ]
    for pattern in patterns:
        match = re.search(pattern, raw, re.I)
        if match:
            name = clean_company_name(match.group(1))
            if name:
                return name
    base = Path(filename).stem
    base = re.sub(r"[_\-]+", " ", base)
    base = re.sub(r"\b(20\d{2}|19\d{2}|pdf|visura|bilancio|cr|centrale|rischi|durc|report)\b", "", base, flags=re.I)
    base = clean_company_name(base)
    return base


def clean_company_name(value: str) -> str:
    value = clean_spaces(value.upper())
    value = re.sub(r"\b(DENOMINAZIONE|IMPRESA|SOCIETA'|SOCIETA)\b", "", value, flags=re.I)
    value = re.sub(r"[^A-Z0-9&.,'\- ]", " ", value)
    value = clean_spaces(value)
    tokens = [t for t in value.split() if normalize_text(t) not in STOPWORDS_FOR_NAME]
    value = clean_spaces(" ".join(tokens))
    if len(value) < 3:
        return ""
    return value[:120]


def extract_client_data(text: str, filename: str = "") -> Dict[str, str]:
    t = text or ""
    vat = extract_first([
        r"(?:P\.?\s*IVA|Partita\s+IVA)\s*[:\-]?\s*([0-9]{11})",
        r"\bIT\s*([0-9]{11})\b",
        r"\b([0-9]{11})\b",
    ], t)
    fiscal_code = extract_first([
        r"(?:Codice\s+Fiscale|C\.?F\.?)\s*[:\-]?\s*([A-Z0-9]{11,16})",
        r"\b([A-Z]{6}[0-9]{2}[A-Z][0-9]{2}[A-Z][0-9]{3}[A-Z])\b",
    ], t)
    pec = extract_first([
        r"(?:PEC|Posta\s+elettronica\s+certificata)\s*[:\-]?\s*([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})",
        r"\b([A-Z0-9._%+\-]+@(?:pec|legalmail|arubapec|postecert|cert)\.[A-Z0-9.\-]+)\b",
    ], t)
    email = extract_first([
        r"(?:email|e-mail|mail)\s*[:\-]?\s*([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})",
        r"\b([A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,})\b",
    ], t)
    legal_rep = extract_first([
        r"(?:Amministratore\s+Unico|Legale\s+Rappresentante|Rappresentante\s+Legale)\s*[:\-]?\s*([A-ZÀ-Ù' ]{5,80})",
        r"(?:Carica\s*[:\-]?\s*Amministratore\s+Unico).*?Nome\s*[:\-]?\s*([A-ZÀ-Ù' ]{5,80})",
    ], t, flags=re.I | re.S)
    ateco = extract_first([
        r"(?:Codice\s+ATECO|ATECO)\s*[:\-]?\s*([0-9]{2}(?:\.[0-9]{2}){0,3})",
    ], t)
    address = extract_first([
        r"Sede\s+legale\s*[:\-]?\s*([A-Z0-9À-Ù.,'\-/ ]{8,160})",
        r"Indirizzo\s+sede\s*[:\-]?\s*([A-Z0-9À-Ù.,'\-/ ]{8,160})",
    ], t)
    company = extract_company_name(t, filename)
    return {
        "name": company,
        "vat_number": vat,
        "fiscal_code": fiscal_code,
        "pec": pec,
        "email": email if email != pec else "",
        "legal_rep": clean_spaces(legal_rep.title()) if legal_rep else "",
        "ateco": ateco,
        "legal_address": clean_spaces(address.title()) if address else "",
    }


def get_setting(key: str, default: str = "") -> str:
    with db_connect() as conn:
        row = conn.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row and row["value"] is not None else default


def set_setting(key: str, value: str) -> None:
    with db_connect() as conn:
        conn.execute(
            "INSERT INTO settings(key, value, updated_at) VALUES(?, ?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value=excluded.value, updated_at=excluded.updated_at",
            (key, value, now_iso()),
        )


def create_or_update_client(data: Dict[str, str], force_name: Optional[str] = None) -> int:
    name = clean_spaces((force_name or data.get("name") or "").upper())
    if not name:
        name = "CLIENTE_DA_VERIFICARE"
    now = now_iso()
    with db_connect() as conn:
        row = None
        vat = data.get("vat_number") or ""
        fiscal_code = data.get("fiscal_code") or ""
        if vat:
            row = conn.execute("SELECT id FROM clients WHERE vat_number=?", (vat,)).fetchone()
        if row is None and fiscal_code:
            row = conn.execute("SELECT id FROM clients WHERE fiscal_code=?", (fiscal_code,)).fetchone()
        if row is None:
            row = conn.execute("SELECT id FROM clients WHERE lower(name)=lower(?)", (name,)).fetchone()
        if row:
            client_id = int(row["id"])
            conn.execute(
                """
                UPDATE clients
                SET name=COALESCE(NULLIF(?, ''), name),
                    vat_number=COALESCE(NULLIF(?, ''), vat_number),
                    fiscal_code=COALESCE(NULLIF(?, ''), fiscal_code),
                    pec=COALESCE(NULLIF(?, ''), pec),
                    email=COALESCE(NULLIF(?, ''), email),
                    legal_address=COALESCE(NULLIF(?, ''), legal_address),
                    legal_rep=COALESCE(NULLIF(?, ''), legal_rep),
                    ateco=COALESCE(NULLIF(?, ''), ateco),
                    updated_at=?
                WHERE id=?
                """,
                (
                    name,
                    data.get("vat_number", ""),
                    data.get("fiscal_code", ""),
                    data.get("pec", ""),
                    data.get("email", ""),
                    data.get("legal_address", ""),
                    data.get("legal_rep", ""),
                    data.get("ateco", ""),
                    now,
                    client_id,
                ),
            )
            log_action("cliente aggiornato", "client", client_id, name)
            return client_id
        cur = conn.execute(
            """
            INSERT INTO clients(name, vat_number, fiscal_code, pec, email, phone, legal_address, legal_rep, ateco, notes, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                name,
                data.get("vat_number", ""),
                data.get("fiscal_code", ""),
                data.get("pec", ""),
                data.get("email", ""),
                data.get("phone", ""),
                data.get("legal_address", ""),
                data.get("legal_rep", ""),
                data.get("ateco", ""),
                data.get("notes", ""),
                now,
                now,
            ),
        )
        client_id = int(cur.lastrowid)
    log_action("cliente creato", "client", client_id, name)
    return client_id


def get_clients_df() -> pd.DataFrame:
    with db_connect() as conn:
        df = pd.read_sql_query(
            """
            SELECT c.*, COUNT(d.id) AS documenti,
                   COUNT(p.id) AS pratiche
            FROM clients c
            LEFT JOIN documents d ON d.client_id = c.id
            LEFT JOIN practices p ON p.client_id = c.id
            GROUP BY c.id
            ORDER BY c.name
            """,
            conn,
        )
    return df


def get_client(client_id: int) -> Optional[sqlite3.Row]:
    with db_connect() as conn:
        return conn.execute("SELECT * FROM clients WHERE id=?", (client_id,)).fetchone()


def get_client_options(include_unknown: bool = False) -> Dict[str, int]:
    df = get_clients_df()
    options: Dict[str, int] = {}
    for _, row in df.iterrows():
        label = f"{row['name']} | P.IVA {row.get('vat_number') or '-'} | ID {row['id']}"
        options[label] = int(row["id"])
    if include_unknown:
        options = {"Automatico / da riconoscere": 0, **options}
    return options


def find_client_by_text(data: Dict[str, str], text: str) -> Optional[int]:
    with db_connect() as conn:
        if data.get("vat_number"):
            row = conn.execute("SELECT id FROM clients WHERE vat_number=?", (data["vat_number"],)).fetchone()
            if row:
                return int(row["id"])
        if data.get("fiscal_code"):
            row = conn.execute("SELECT id FROM clients WHERE fiscal_code=?", (data["fiscal_code"],)).fetchone()
            if row:
                return int(row["id"])
        name = data.get("name") or ""
        if name:
            row = conn.execute("SELECT id FROM clients WHERE lower(name)=lower(?)", (name,)).fetchone()
            if row:
                return int(row["id"])
            short = normalize_text(name).replace("s r l", "srl").replace("s p a", "spa")
            rows = conn.execute("SELECT id, name FROM clients").fetchall()
            for r in rows:
                existing = normalize_text(r["name"]).replace("s r l", "srl").replace("s p a", "spa")
                if existing and (existing in short or short in existing):
                    return int(r["id"])
        # last resort: search VAT/name tokens in raw text
        text_n = normalize_text(text)
        rows = conn.execute("SELECT id, name, vat_number FROM clients").fetchall()
        for r in rows:
            if r["vat_number"] and r["vat_number"] in text_n:
                return int(r["id"])
            tokens = [x for x in normalize_text(r["name"]).split() if len(x) > 3]
            if tokens and sum(1 for token in tokens if token in text_n) >= min(2, len(tokens)):
                return int(r["id"])
    return None


def archive_folder_for_client(client_name: str, dt: Optional[date] = None) -> Path:
    dt = dt or date.today()
    month_folder = f"{ITALIAN_MONTHS[dt.month]} {dt.year}"
    return ARCHIVE_DIR / slugify(client_name) / month_folder


def create_stored_filename(client_name: str, doc_type: str, file_hash: str, ext: str, dt: Optional[date] = None) -> str:
    dt = dt or date.today()
    d = dt.strftime("%d-%m-%Y")
    return f"{slugify(client_name)}_{slugify(doc_type)}_{d}_{file_hash[:8]}{ext}"


def existing_document_by_hash(file_hash: str) -> Optional[sqlite3.Row]:
    with db_connect() as conn:
        return conn.execute("SELECT * FROM documents WHERE file_hash=?", (file_hash,)).fetchone()


def insert_document(
    client_id: Optional[int],
    original_filename: str,
    stored_filename: str,
    doc_type: str,
    tags: str,
    storage_path: str,
    file_hash: str,
    ocr_text: str,
    status: str,
    source: str,
) -> int:
    now = now_iso()
    with db_connect() as conn:
        cur = conn.execute(
            """
            INSERT INTO documents(client_id, original_filename, stored_filename, doc_type, tags, doc_date, storage_path,
                                  file_hash, ocr_text, status, source, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                client_id,
                original_filename,
                stored_filename,
                doc_type,
                tags,
                date.today().isoformat(),
                storage_path,
                file_hash,
                ocr_text[:500000],
                status,
                source,
                now,
                now,
            ),
        )
        document_id = int(cur.lastrowid)
    log_action("documento archiviato", "document", document_id, f"{original_filename} -> {storage_path}")
    return document_id


def archive_uploaded_file(
    filename: str,
    data: bytes,
    selected_client_id: int = 0,
    source: str = "upload_streamlit",
    force_doc_type: Optional[str] = None,
) -> ArchiveResult:
    file_hash = sha256_bytes(data)
    existing = existing_document_by_hash(file_hash)
    if existing:
        return ArchiveResult(
            ok=True,
            message=f"Duplicato rilevato: gia archiviato come {existing['stored_filename']}",
            document_id=int(existing["id"]),
            duplicate=True,
            storage_path=existing["storage_path"],
            client_id=existing["client_id"],
            doc_type=existing["doc_type"],
        )

    text, method = extract_text(filename, data)
    doc_type, scores = classify_document(text, filename)
    if force_doc_type and force_doc_type != "Automatico":
        doc_type = force_doc_type
    extracted = extract_client_data(text, filename)
    client_id: Optional[int] = selected_client_id or None

    if not client_id:
        client_id = find_client_by_text(extracted, text)
    auto_created = False
    if not client_id and extracted.get("name") and doc_type in {"Visura Camerale", "Bilancio", "Centrale Rischi", "Report Bancario", "Contratto", "Fattura"}:
        client_id = create_or_update_client(extracted)
        auto_created = True

    if client_id:
        client = get_client(client_id)
        client_name = client["name"] if client else extracted.get("name") or "CLIENTE"
        target_dir = archive_folder_for_client(client_name)
        status = "archiviato"
    else:
        client_name = extracted.get("name") or "DA_RICONOSCERE"
        target_dir = UNKNOWN_DIR / f"{ITALIAN_MONTHS[date.today().month]} {date.today().year}"
        status = "da_verificare"

    target_dir.mkdir(parents=True, exist_ok=True)
    ext = safe_ext(filename)
    stored_filename = create_stored_filename(client_name, doc_type, file_hash, ext)
    target_path = target_dir / stored_filename
    with open(target_path, "wb") as f:
        f.write(data)

    tags = json.dumps({
        "ocr_method": method,
        "classifier_scores": scores,
        "estratto_nome": extracted.get("name", ""),
        "partita_iva": extracted.get("vat_number", ""),
        "auto_cliente_creato": auto_created,
    }, ensure_ascii=False)
    document_id = insert_document(
        client_id=client_id,
        original_filename=filename,
        stored_filename=stored_filename,
        doc_type=doc_type,
        tags=tags,
        storage_path=str(target_path),
        file_hash=file_hash,
        ocr_text=text,
        status=status,
        source=source,
    )
    sync_storage_if_enabled(target_path, client_name, doc_type)
    msg = "Archiviato" if status == "archiviato" else "Inserito in coda non riconosciuti"
    return ArchiveResult(
        ok=True,
        message=f"{msg}: {stored_filename}",
        document_id=document_id,
        duplicate=False,
        storage_path=str(target_path),
        client_id=client_id,
        doc_type=doc_type,
        extracted_client_name=extracted.get("name", ""),
    )


def get_documents_df(client_id: Optional[int] = None, status: Optional[str] = None) -> pd.DataFrame:
    query = """
        SELECT d.id, d.client_id, c.name AS cliente, d.original_filename, d.stored_filename, d.doc_type,
               d.status, d.storage_path, d.source, d.created_at, d.updated_at, d.file_hash
        FROM documents d
        LEFT JOIN clients c ON c.id = d.client_id
        WHERE 1=1
    """
    params: List[Any] = []
    if client_id:
        query += " AND d.client_id=?"
        params.append(client_id)
    if status:
        query += " AND d.status=?"
        params.append(status)
    query += " ORDER BY d.created_at DESC"
    with db_connect() as conn:
        return pd.read_sql_query(query, conn, params=params)


def update_document_client_and_type(document_id: int, client_id: int, doc_type: str) -> None:
    client = get_client(client_id)
    if not client:
        return
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM documents WHERE id=?", (document_id,)).fetchone()
    if not row:
        return
    old_path = Path(row["storage_path"])
    target_dir = archive_folder_for_client(client["name"])
    target_dir.mkdir(parents=True, exist_ok=True)
    new_filename = create_stored_filename(client["name"], doc_type, row["file_hash"], safe_ext(row["stored_filename"]))
    new_path = target_dir / new_filename
    if old_path.exists():
        shutil.move(str(old_path), str(new_path))
    else:
        new_path = old_path
        new_filename = old_path.name
    with db_connect() as conn:
        conn.execute(
            """
            UPDATE documents
            SET client_id=?, doc_type=?, stored_filename=?, storage_path=?, status='archiviato', updated_at=?
            WHERE id=?
            """,
            (client_id, doc_type, new_filename, str(new_path), now_iso(), document_id),
        )
    log_action("documento riassegnato", "document", document_id, f"cliente={client['name']} tipo={doc_type}")


def search_documents(query: str) -> pd.DataFrame:
    q = clean_spaces(query)
    if not q:
        return pd.DataFrame()
    with db_connect() as conn:
        try:
            df = pd.read_sql_query(
                """
                SELECT d.id, c.name AS cliente, d.original_filename, d.stored_filename, d.doc_type,
                       d.status, d.storage_path, snippet(documents_fts, 4, '[', ']', '...', 12) AS anteprima,
                       d.created_at
                FROM documents_fts
                JOIN documents d ON d.id = documents_fts.rowid
                LEFT JOIN clients c ON c.id = d.client_id
                WHERE documents_fts MATCH ?
                ORDER BY rank
                LIMIT 100
                """,
                conn,
                params=(q,),
            )
        except Exception:
            like = f"%{q}%"
            df = pd.read_sql_query(
                """
                SELECT d.id, c.name AS cliente, d.original_filename, d.stored_filename, d.doc_type,
                       d.status, d.storage_path, substr(d.ocr_text, 1, 250) AS anteprima, d.created_at
                FROM documents d
                LEFT JOIN clients c ON c.id = d.client_id
                WHERE d.original_filename LIKE ? OR d.stored_filename LIKE ? OR d.doc_type LIKE ? OR d.ocr_text LIKE ?
                ORDER BY d.created_at DESC
                LIMIT 100
                """,
                conn,
                params=(like, like, like, like),
            )
    return df


def create_practice(client_id: int, title: str, practice_type: str, amount: float, bank: str, status: str, priority: str, deadline: str, notes: str) -> int:
    now = now_iso()
    with db_connect() as conn:
        cur = conn.execute(
            """
            INSERT INTO practices(client_id, title, practice_type, amount, bank, status, priority, deadline, notes, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (client_id, title, practice_type, amount, bank, status, priority, deadline, notes, now, now),
        )
        practice_id = int(cur.lastrowid)
        for doc_type in PRACTICE_TEMPLATES.get(practice_type, []):
            conn.execute(
                """
                INSERT OR IGNORE INTO required_documents(practice_id, doc_type, required, checked, notes, created_at, updated_at)
                VALUES (?, ?, 1, 0, '', ?, ?)
                """,
                (practice_id, doc_type, now, now),
            )
    log_action("pratica creata", "practice", practice_id, title)
    return practice_id


def get_practices_df(client_id: Optional[int] = None) -> pd.DataFrame:
    query = """
        SELECT p.id, c.name AS cliente, p.title, p.practice_type, p.amount, p.bank, p.status,
               p.priority, p.deadline, p.created_at, p.notes
        FROM practices p
        JOIN clients c ON c.id = p.client_id
        WHERE 1=1
    """
    params: List[Any] = []
    if client_id:
        query += " AND p.client_id=?"
        params.append(client_id)
    query += " ORDER BY p.created_at DESC"
    with db_connect() as conn:
        return pd.read_sql_query(query, conn, params=params)


def get_practice(practice_id: int) -> Optional[sqlite3.Row]:
    with db_connect() as conn:
        return conn.execute("SELECT * FROM practices WHERE id=?", (practice_id,)).fetchone()


def get_missing_docs_for_practice(practice_id: int) -> pd.DataFrame:
    with db_connect() as conn:
        practice = conn.execute("SELECT * FROM practices WHERE id=?", (practice_id,)).fetchone()
        if not practice:
            return pd.DataFrame()
        required = conn.execute(
            "SELECT doc_type, required, checked, notes FROM required_documents WHERE practice_id=? ORDER BY doc_type",
            (practice_id,),
        ).fetchall()
        rows = []
        for r in required:
            count = conn.execute(
                """
                SELECT COUNT(*) AS n FROM documents
                WHERE client_id=? AND status='archiviato' AND doc_type=?
                """,
                (practice["client_id"], r["doc_type"]),
            ).fetchone()["n"]
            rows.append(
                {
                    "Documento richiesto": r["doc_type"],
                    "Presente": "SI" if count > 0 or r["checked"] else "NO",
                    "Numero file": int(count),
                    "Note": r["notes"] or "",
                }
            )
    return pd.DataFrame(rows)


def practice_progress(practice_id: int) -> Tuple[int, int, float]:
    df = get_missing_docs_for_practice(practice_id)
    if df.empty:
        return 0, 0, 0.0
    total = len(df)
    present = int((df["Presente"] == "SI").sum())
    pct = present / total if total else 0.0
    return present, total, pct


def update_required_checked(practice_id: int, doc_type: str, checked: bool, notes: str = "") -> None:
    with db_connect() as conn:
        conn.execute(
            "UPDATE required_documents SET checked=?, notes=?, updated_at=? WHERE practice_id=? AND doc_type=?",
            (1 if checked else 0, notes, now_iso(), practice_id, doc_type),
        )


def sync_storage_if_enabled(path: Path, client_name: str, doc_type: str) -> None:
    backend = get_setting("storage_backend", "Locale")
    if backend == "Locale":
        return
    if backend == "Server locale / NAS":
        target_root = get_setting("server_path", "")
        if target_root:
            try:
                rel_dir = Path(slugify(client_name)) / f"{ITALIAN_MONTHS[date.today().month]} {date.today().year}"
                target_dir = Path(target_root).expanduser() / rel_dir
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(path, target_dir / path.name)
                log_action("sync server", "document", None, str(target_dir / path.name))
            except Exception as exc:
                log_action("errore sync server", "document", None, str(exc))
    elif backend == "pCloud API":
        # Predisposizione: usa un webhook/proxy personale o integrazione futura pCloud OAuth.
        endpoint = get_setting("pcloud_endpoint", "")
        token = get_setting("pcloud_token", "")
        if requests and endpoint and token:
            try:
                with open(path, "rb") as f:
                    requests.post(
                        endpoint,
                        headers={"Authorization": f"Bearer {token}"},
                        data={"client": client_name, "doc_type": doc_type},
                        files={"file": (path.name, f)},
                        timeout=30,
                    )
                log_action("sync pcloud", "document", None, path.name)
            except Exception as exc:
                log_action("errore sync pcloud", "document", None, str(exc))
    elif backend == "Google Drive":
        # Predisposizione: per Streamlit Cloud si consiglia Service Account + Google Drive API.
        # La web app archivia comunque localmente; l'integrazione Drive puo essere agganciata qui.
        log_action("sync google drive predisposto", "document", None, str(path))


def generate_client_report(client_id: int, practice_id: Optional[int] = None) -> Path:
    client = get_client(client_id)
    if not client:
        raise ValueError("Cliente non trovato")
    safe_name = slugify(client["name"])
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    output = REPORT_DIR / f"report_{safe_name}_{ts}.pdf"
    doc = SimpleDocTemplate(str(output), pagesize=A4, rightMargin=1.4 * cm, leftMargin=1.4 * cm, topMargin=1.3 * cm, bottomMargin=1.2 * cm)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("TitleFP", parent=styles["Title"], textColor=colors.HexColor(BLUE), alignment=TA_CENTER, fontSize=20, leading=24)
    h_style = ParagraphStyle("HeaderFP", parent=styles["Heading2"], textColor=colors.HexColor(BLUE), fontSize=13, leading=16, spaceBefore=12)
    p_style = ParagraphStyle("BodyFP", parent=styles["BodyText"], fontSize=9.5, leading=12, alignment=TA_LEFT)
    small = ParagraphStyle("SmallFP", parent=styles["BodyText"], fontSize=8, leading=10)

    story: List[Any] = []
    if LOGO_PATH.exists():
        try:
            story.append(RLImage(str(LOGO_PATH), width=4.0 * cm, height=1.4 * cm))
        except Exception:
            pass
    story.append(Paragraph(APP_NAME, title_style))
    story.append(Paragraph("Report archivio cliente e controllo documentale", p_style))
    story.append(Spacer(1, 0.35 * cm))

    client_rows = [
        ["Cliente", client["name"] or ""],
        ["P.IVA", client["vat_number"] or ""],
        ["Codice fiscale", client["fiscal_code"] or ""],
        ["PEC", client["pec"] or ""],
        ["Email", client["email"] or ""],
        ["Legale rappresentante", client["legal_rep"] or ""],
        ["ATECO", client["ateco"] or ""],
        ["Sede", client["legal_address"] or ""],
        ["Generato il", datetime.now().strftime("%d/%m/%Y %H:%M")],
    ]
    story.append(Paragraph("1. Anagrafica cliente", h_style))
    story.append(make_table(client_rows, col_widths=[4.0 * cm, 13.0 * cm]))

    docs = get_documents_df(client_id=client_id)
    story.append(Paragraph("2. Documenti archiviati", h_style))
    if docs.empty:
        story.append(Paragraph("Nessun documento archiviato.", p_style))
    else:
        grouped = docs.groupby("doc_type").size().reset_index(name="Numero")
        rows = [["Tipologia", "Numero"]] + grouped.values.tolist()
        story.append(make_table(rows, header=True, col_widths=[10.0 * cm, 4.0 * cm]))
        latest = docs.head(20)[["doc_type", "original_filename", "created_at"]]
        rows2 = [["Tipo", "File", "Data"]] + latest.values.tolist()
        story.append(Spacer(1, 0.25 * cm))
        story.append(make_table(rows2, header=True, col_widths=[4.3 * cm, 8.5 * cm, 4.0 * cm], font_size=7.3))

    practices = get_practices_df(client_id=client_id)
    story.append(Paragraph("3. Workflow pratiche", h_style))
    if practices.empty:
        story.append(Paragraph("Nessuna pratica aperta.", p_style))
    else:
        rows = [["Pratica", "Tipo", "Stato", "Priorita", "Scadenza"]]
        for _, r in practices.iterrows():
            rows.append([r["title"], r["practice_type"], r["status"], r["priority"], r["deadline"] or ""])
        story.append(make_table(rows, header=True, col_widths=[4.2 * cm, 4.2 * cm, 2.7 * cm, 2.7 * cm, 3.0 * cm], font_size=7.4))

    if practice_id:
        practice = get_practice(practice_id)
        if practice:
            story.append(PageBreak())
            story.append(Paragraph("4. Controllo documenti mancanti", h_style))
            present, total, pct = practice_progress(practice_id)
            story.append(Paragraph(f"Pratica: {practice['title']} - avanzamento {present}/{total} ({pct:.0%}).", p_style))
            missing = get_missing_docs_for_practice(practice_id)
            rows = [["Documento", "Presente", "Numero file", "Note"]] + missing.values.tolist()
            story.append(make_table(rows, header=True, col_widths=[6.0 * cm, 2.5 * cm, 2.5 * cm, 6.0 * cm], font_size=8))

    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("Nota: il report riepiloga i dati presenti nel database locale FinancePlus Archive AI. I documenti classificati come 'da verificare' devono essere assegnati manualmente al cliente corretto.", small))

    def add_page(canvas, _doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor(BRONZE))
        canvas.line(1.4 * cm, 1.0 * cm, 19.6 * cm, 1.0 * cm)
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor(BLUE))
        canvas.drawString(1.4 * cm, 0.65 * cm, f"{APP_NAME} v{APP_VERSION}")
        canvas.drawRightString(19.6 * cm, 0.65 * cm, f"Pagina {canvas.getPageNumber()}")
        canvas.restoreState()

    doc.build(story, onFirstPage=add_page, onLaterPages=add_page)
    log_action("report generato", "client", client_id, str(output))
    return output


def make_table(rows: List[List[Any]], header: bool = False, col_widths: Optional[List[float]] = None, font_size: float = 8.5) -> Table:
    data: List[List[Any]] = []
    for row in rows:
        data.append([Paragraph(str(cell or ""), ParagraphStyle("tbl", fontName="Helvetica", fontSize=font_size, leading=font_size + 2)) for cell in row])
    table = Table(data, colWidths=col_widths, hAlign="LEFT")
    style_cmds = [
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#D9E2EC")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]
    if header:
        style_cmds += [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(BLUE)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ]
    else:
        style_cmds.append(("BACKGROUND", (0, 0), (0, -1), colors.HexColor(LIGHT_BLUE)))
    table.setStyle(TableStyle(style_cmds))
    return table


def export_database_to_excel() -> Path:
    output = EXPORT_DIR / f"export_financeplus_archive_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    with db_connect() as conn:
        clients = pd.read_sql_query("SELECT * FROM clients ORDER BY name", conn)
        docs = pd.read_sql_query("SELECT * FROM documents ORDER BY created_at DESC", conn)
        practices = pd.read_sql_query("SELECT * FROM practices ORDER BY created_at DESC", conn)
        required = pd.read_sql_query("SELECT * FROM required_documents ORDER BY practice_id, doc_type", conn)
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        clients.to_excel(writer, sheet_name="Clienti", index=False)
        docs.drop(columns=["ocr_text"], errors="ignore").to_excel(writer, sheet_name="Documenti", index=False)
        practices.to_excel(writer, sheet_name="Pratiche", index=False)
        required.to_excel(writer, sheet_name="Checklist", index=False)
    return output


def inject_css() -> None:
    st.markdown(
        f"""
        <style>
        .stApp {{ background: linear-gradient(180deg, #F8FBFF 0%, #FFFFFF 45%); }}
        [data-testid="stSidebar"] {{ background: {BLUE}; }}
        [data-testid="stSidebar"] * {{ color: white !important; }}
        .fp-card {{
            background: white;
            border: 1px solid #D9E2EC;
            border-radius: 18px;
            padding: 18px 20px;
            box-shadow: 0 8px 24px rgba(14,42,71,0.08);
            margin-bottom: 12px;
        }}
        .fp-title {{ color: {BLUE}; font-weight: 800; font-size: 30px; line-height: 1.1; }}
        .fp-subtitle {{ color: #536B7E; font-size: 15px; }}
        .fp-pill {{
            display: inline-block;
            padding: 4px 10px;
            border-radius: 999px;
            background: {LIGHT_BLUE};
            border: 1px solid #D9E2EC;
            color: {BLUE};
            font-size: 12px;
            margin-right: 6px;
        }}
        .metric-card {{
            background: white;
            border-left: 6px solid {BRONZE};
            border-radius: 14px;
            padding: 14px;
            box-shadow: 0 5px 14px rgba(14,42,71,0.08);
        }}
        .ok {{ color: {GREEN}; font-weight: 700; }}
        .ko {{ color: {RED}; font-weight: 700; }}
        .warn {{ color: {YELLOW}; font-weight: 700; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def top_header(title: str, subtitle: str = "") -> None:
    st.markdown(
        f"""
        <div class="fp-card">
            <div class="fp-title">{title}</div>
            <div class="fp-subtitle">{subtitle}</div>
            <div style="margin-top:10px;">
                <span class="fp-pill">OCR</span>
                <span class="fp-pill">AI classificazione</span>
                <span class="fp-pill">SQLite</span>
                <span class="fp-pill">PDF report</span>
                <span class="fp-pill">Drive / pCloud / locale</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def sidebar_nav() -> str:
    with st.sidebar:
        st.markdown(f"## {APP_NAME}")
        st.caption(f"Versione {APP_VERSION}")
        menu = st.radio(
            "Menu",
            [
                "Dashboard",
                "Nuovo Cliente",
                "Carica Documenti",
                "Elenco Clienti",
                "Ricerca Totale",
                "Workflow Pratiche",
                "Documenti Mancanti",
                "Report PDF",
                "Coda Non Riconosciuti",
                "Impostazioni Storage",
                "Export",
            ],
            label_visibility="collapsed",
        )
        st.divider()
        st.caption("Percorsi locali")
        st.code(str(BASE_DIR), language="text")
        return menu


def page_dashboard() -> None:
    top_header("Dashboard", "Quadro operativo dell'archivio documentale intelligente.")
    with db_connect() as conn:
        n_clients = conn.execute("SELECT COUNT(*) AS n FROM clients").fetchone()["n"]
        n_docs = conn.execute("SELECT COUNT(*) AS n FROM documents").fetchone()["n"]
        n_unknown = conn.execute("SELECT COUNT(*) AS n FROM documents WHERE status='da_verificare'").fetchone()["n"]
        n_practices = conn.execute("SELECT COUNT(*) AS n FROM practices WHERE status!='chiusa'").fetchone()["n"]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Clienti", n_clients)
    c2.metric("Documenti", n_docs)
    c3.metric("Da verificare", n_unknown)
    c4.metric("Pratiche aperte", n_practices)

    st.subheader("Ultimi documenti archiviati")
    docs = get_documents_df().head(12)
    if docs.empty:
        st.info("Nessun documento ancora archiviato. Vai su Carica Documenti.")
    else:
        st.dataframe(docs[["created_at", "cliente", "doc_type", "original_filename", "status"]], use_container_width=True, hide_index=True)

    st.subheader("Pratiche in corso")
    practices = get_practices_df().head(10)
    if practices.empty:
        st.info("Nessuna pratica creata.")
    else:
        st.dataframe(practices[["cliente", "title", "practice_type", "status", "priority", "deadline"]], use_container_width=True, hide_index=True)


def page_new_client() -> None:
    top_header("Nuovo Cliente", "Crea anagrafica manuale oppure compilala automaticamente caricando visura/report PDF.")
    tab_manual, tab_auto = st.tabs(["Inserimento manuale", "Compila da PDF/immagine"])
    with tab_manual:
        with st.form("client_form"):
            name = st.text_input("Ragione sociale *")
            vat = st.text_input("Partita IVA")
            fiscal_code = st.text_input("Codice fiscale")
            pec = st.text_input("PEC")
            email = st.text_input("Email")
            phone = st.text_input("Telefono")
            address = st.text_area("Sede legale")
            legal_rep = st.text_input("Amministratore / Legale rappresentante")
            ateco = st.text_input("ATECO")
            notes = st.text_area("Note")
            submit = st.form_submit_button("Salva cliente", type="primary")
        if submit:
            if not name.strip():
                st.error("La ragione sociale e obbligatoria.")
            else:
                client_id = create_or_update_client({
                    "name": name,
                    "vat_number": vat,
                    "fiscal_code": fiscal_code,
                    "pec": pec,
                    "email": email,
                    "phone": phone,
                    "legal_address": address,
                    "legal_rep": legal_rep,
                    "ateco": ateco,
                    "notes": notes,
                })
                st.success(f"Cliente salvato con ID {client_id}.")

    with tab_auto:
        upload = st.file_uploader("Carica visura camerale, report PDF o documento aziendale", type=["pdf", "png", "jpg", "jpeg", "tif", "tiff"], key="auto_client")
        if upload:
            data = upload.getvalue()
            text, method = extract_text(upload.name, data)
            extracted = extract_client_data(text, upload.name)
            st.caption(f"Metodo lettura: {method}. Caratteri estratti: {len(text)}")
            with st.form("confirm_auto_client"):
                name = st.text_input("Ragione sociale", extracted.get("name", ""))
                vat = st.text_input("Partita IVA", extracted.get("vat_number", ""))
                fiscal_code = st.text_input("Codice fiscale", extracted.get("fiscal_code", ""))
                pec = st.text_input("PEC", extracted.get("pec", ""))
                email = st.text_input("Email", extracted.get("email", ""))
                address = st.text_area("Sede legale", extracted.get("legal_address", ""))
                legal_rep = st.text_input("Amministratore / Legale rappresentante", extracted.get("legal_rep", ""))
                ateco = st.text_input("ATECO", extracted.get("ateco", ""))
                notes = st.text_area("Note", "Creato da lettura automatica documento.")
                save_and_archive = st.checkbox("Archivia anche il documento nel fascicolo cliente", value=True)
                submit = st.form_submit_button("Salva anagrafica", type="primary")
            if submit:
                client_id = create_or_update_client({
                    "name": name,
                    "vat_number": vat,
                    "fiscal_code": fiscal_code,
                    "pec": pec,
                    "email": email,
                    "legal_address": address,
                    "legal_rep": legal_rep,
                    "ateco": ateco,
                    "notes": notes,
                })
                st.success(f"Anagrafica creata/aggiornata. ID cliente: {client_id}")
                if save_and_archive:
                    result = archive_uploaded_file(upload.name, data, selected_client_id=client_id)
                    st.info(result.message)
            with st.expander("Anteprima testo letto"):
                st.text_area("OCR/testo", text[:8000], height=260)


def page_upload_documents() -> None:
    top_header("Carica Documenti", "Il sistema legge, classifica, rinomina e archivia nella cartella del cliente.")
    client_options = get_client_options(include_unknown=True)
    selected_label = st.selectbox("Cliente", list(client_options.keys()))
    selected_client_id = client_options[selected_label]
    doc_type_choice = st.selectbox("Tipo documento", ["Automatico"] + DOCUMENT_TYPES)
    uploads = st.file_uploader(
        "Carica uno o piu documenti",
        type=["pdf", "png", "jpg", "jpeg", "tif", "tiff", "txt", "csv"],
        accept_multiple_files=True,
    )
    col1, col2 = st.columns([1, 3])
    process = col1.button("Archivia documenti", type="primary", disabled=not uploads)
    col2.caption("Regola: se il cliente non viene riconosciuto, il file va nella coda non riconosciuti.")
    if process and uploads:
        rows = []
        progress = st.progress(0)
        for idx, uploaded in enumerate(uploads, start=1):
            result = archive_uploaded_file(
                uploaded.name,
                uploaded.getvalue(),
                selected_client_id=selected_client_id,
                force_doc_type=doc_type_choice,
            )
            rows.append({
                "file": uploaded.name,
                "esito": result.message,
                "tipo": result.doc_type,
                "duplicato": "SI" if result.duplicate else "NO",
                "cliente_id": result.client_id or "",
                "percorso": result.storage_path or "",
            })
            progress.progress(idx / len(uploads))
        st.success("Processo completato.")
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def page_clients() -> None:
    top_header("Elenco Clienti", "Consulta anagrafiche, documenti e pratiche collegate.")
    df = get_clients_df()
    if df.empty:
        st.info("Nessun cliente presente.")
        return
    search = st.text_input("Filtra clienti")
    view = df.copy()
    if search:
        s = normalize_text(search)
        mask = view.apply(lambda row: s in normalize_text(" ".join(str(x) for x in row.values)), axis=1)
        view = view[mask]
    st.dataframe(view[["id", "name", "vat_number", "pec", "legal_rep", "documenti", "pratiche"]], use_container_width=True, hide_index=True)
    options = {f"{r['name']} | ID {int(r['id'])}": int(r["id"]) for _, r in view.iterrows()}
    if not options:
        return
    selected = st.selectbox("Apri scheda cliente", list(options.keys()))
    client_id = options[selected]
    client = get_client(client_id)
    if client:
        st.subheader(client["name"])
        c1, c2 = st.columns(2)
        c1.write({
            "P.IVA": client["vat_number"],
            "Codice fiscale": client["fiscal_code"],
            "PEC": client["pec"],
            "Email": client["email"],
        })
        c2.write({
            "Legale rappresentante": client["legal_rep"],
            "ATECO": client["ateco"],
            "Sede": client["legal_address"],
        })
        docs = get_documents_df(client_id=client_id)
        st.markdown("### Documenti")
        if docs.empty:
            st.info("Nessun documento collegato.")
        else:
            st.dataframe(docs[["created_at", "doc_type", "original_filename", "stored_filename", "status", "storage_path"]], use_container_width=True, hide_index=True)
        practices = get_practices_df(client_id=client_id)
        st.markdown("### Pratiche")
        if practices.empty:
            st.info("Nessuna pratica collegata.")
        else:
            st.dataframe(practices[["title", "practice_type", "status", "priority", "deadline", "amount"]], use_container_width=True, hide_index=True)


def page_search() -> None:
    top_header("Ricerca Totale", "Cerca in nome file, tipo documento, tag e testo OCR indicizzato.")
    q = st.text_input("Cerca in tutto l'archivio", placeholder="Esempio: centrale rischi, partita iva, nome cliente, importo, amministratore...")
    if q:
        results = search_documents(q)
        st.caption(f"Risultati: {len(results)}")
        if results.empty:
            st.warning("Nessun risultato trovato.")
        else:
            st.dataframe(results, use_container_width=True, hide_index=True)
            st.download_button(
                "Scarica risultati CSV",
                data=results.to_csv(index=False).encode("utf-8"),
                file_name="risultati_ricerca_financeplus.csv",
                mime="text/csv",
            )


def page_practices() -> None:
    top_header("Workflow Pratiche", "Apri pratiche, assegna priorita e genera checklist documentale automatica.")
    clients = get_client_options()
    if not clients:
        st.warning("Prima crea almeno un cliente.")
        return
    tab_new, tab_list = st.tabs(["Nuova pratica", "Elenco pratiche"])
    with tab_new:
        with st.form("practice_form"):
            selected = st.selectbox("Cliente", list(clients.keys()))
            title = st.text_input("Titolo pratica", placeholder="Es. Finanziamento Intesa 300k")
            practice_type = st.selectbox("Tipo pratica", list(PRACTICE_TEMPLATES.keys()))
            amount = st.number_input("Importo richiesto", min_value=0.0, step=1000.0, format="%.2f")
            bank = st.text_input("Banca / partner")
            status = st.selectbox("Stato", ["aperta", "in istruttoria", "in attesa documenti", "deliberata", "respinta", "chiusa"])
            priority = st.selectbox("Priorita", ["bassa", "media", "alta", "urgente"], index=1)
            deadline = st.date_input("Scadenza", value=None)
            notes = st.text_area("Note operative")
            submit = st.form_submit_button("Crea pratica", type="primary")
        if submit:
            if not title.strip():
                st.error("Inserisci un titolo pratica.")
            else:
                practice_id = create_practice(
                    client_id=clients[selected],
                    title=title,
                    practice_type=practice_type,
                    amount=amount,
                    bank=bank,
                    status=status,
                    priority=priority,
                    deadline=deadline.isoformat() if deadline else "",
                    notes=notes,
                )
                st.success(f"Pratica creata con ID {practice_id}. Checklist documentale generata.")
    with tab_list:
        practices = get_practices_df()
        if practices.empty:
            st.info("Nessuna pratica presente.")
        else:
            enriched = practices.copy()
            enriched["avanzamento"] = enriched["id"].apply(lambda pid: f"{practice_progress(int(pid))[2]:.0%}")
            st.dataframe(enriched[["id", "cliente", "title", "practice_type", "status", "priority", "deadline", "amount", "avanzamento"]], use_container_width=True, hide_index=True)


def page_missing_docs() -> None:
    top_header("Controllo Documenti Mancanti", "Verifica automaticamente la completezza documentale per ogni pratica.")
    practices = get_practices_df()
    if practices.empty:
        st.info("Nessuna pratica disponibile.")
        return
    options = {f"{r['cliente']} | {r['title']} | ID {int(r['id'])}": int(r["id"]) for _, r in practices.iterrows()}
    selected = st.selectbox("Seleziona pratica", list(options.keys()))
    practice_id = options[selected]
    present, total, pct = practice_progress(practice_id)
    st.progress(pct)
    st.metric("Avanzamento documentale", f"{present}/{total}", f"{pct:.0%}")
    df = get_missing_docs_for_practice(practice_id)
    if df.empty:
        st.info("Checklist vuota.")
        return
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.markdown("### Forza controllo manuale")
    doc_type = st.selectbox("Documento", df["Documento richiesto"].tolist())
    checked = st.checkbox("Considera presente anche se non archiviato", value=False)
    notes = st.text_input("Note")
    if st.button("Aggiorna checklist"):
        update_required_checked(practice_id, doc_type, checked, notes)
        st.success("Checklist aggiornata.")
        st.rerun()


def page_reports() -> None:
    top_header("Report PDF", "Genera report cliente con anagrafica, documenti, pratiche e checklist documenti mancanti.")
    clients = get_client_options()
    if not clients:
        st.warning("Prima crea almeno un cliente.")
        return
    selected = st.selectbox("Cliente", list(clients.keys()))
    client_id = clients[selected]
    practices = get_practices_df(client_id=client_id)
    practice_id: Optional[int] = None
    if not practices.empty:
        practice_options = {"Nessuna pratica specifica": 0}
        for _, r in practices.iterrows():
            practice_options[f"{r['title']} | ID {int(r['id'])}"] = int(r["id"])
        practice_label = st.selectbox("Checklist pratica da includere", list(practice_options.keys()))
        practice_id = practice_options[practice_label] or None
    if st.button("Genera report PDF", type="primary"):
        try:
            output = generate_client_report(client_id, practice_id)
            st.success(f"Report generato: {output.name}")
            st.download_button("Scarica report PDF", data=output.read_bytes(), file_name=output.name, mime="application/pdf")
        except Exception as exc:
            st.error(f"Errore generazione report: {exc}")
    st.subheader("Report gia generati")
    reports = sorted(REPORT_DIR.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)[:20]
    if reports:
        for p in reports:
            with st.expander(p.name):
                st.caption(str(p))
                st.download_button("Scarica", p.read_bytes(), file_name=p.name, mime="application/pdf", key=f"report_{p.name}")
    else:
        st.info("Nessun report generato.")


def page_unknown_queue() -> None:
    top_header("Coda Non Riconosciuti", "Documenti che l'AI non ha potuto collegare con certezza a un cliente.")
    df = get_documents_df(status="da_verificare")
    if df.empty:
        st.success("Coda vuota. Tutti i documenti sono assegnati.")
        return
    st.dataframe(df[["id", "original_filename", "doc_type", "created_at", "storage_path"]], use_container_width=True, hide_index=True)
    clients = get_client_options()
    if not clients:
        st.warning("Crea almeno un cliente per assegnare i file.")
        return
    doc_id = st.selectbox("Documento da assegnare", df["id"].tolist())
    client_label = st.selectbox("Cliente corretto", list(clients.keys()))
    doc_type = st.selectbox("Tipo documento corretto", DOCUMENT_TYPES, index=DOCUMENT_TYPES.index("Altro"))
    if st.button("Assegna e sposta nel fascicolo cliente", type="primary"):
        update_document_client_and_type(int(doc_id), clients[client_label], doc_type)
        st.success("Documento assegnato e spostato.")
        st.rerun()


def page_storage() -> None:
    top_header("Impostazioni Storage", "Scegli archivio locale, server/NAS, Google Drive o predisposizione pCloud.")
    current = get_setting("storage_backend", "Locale")
    backend = st.selectbox("Backend archiviazione", ["Locale", "Server locale / NAS", "Google Drive", "pCloud API"], index=["Locale", "Server locale / NAS", "Google Drive", "pCloud API"].index(current if current in ["Locale", "Server locale / NAS", "Google Drive", "pCloud API"] else "Locale"))
    st.info("La copia primaria viene sempre mantenuta nel database/cartella locale. I backend cloud sono predisposti per sincronizzazione aggiuntiva.")
    server_path = st.text_input("Percorso server/NAS", get_setting("server_path", ""), help="Esempio Windows: Z:\\FinancePlusArchive - Esempio Mac/Linux: /Volumes/FinancePlusArchive")
    pcloud_endpoint = st.text_input("Endpoint/proxy pCloud", get_setting("pcloud_endpoint", ""))
    pcloud_token = st.text_input("Token pCloud/proxy", get_setting("pcloud_token", ""), type="password")
    google_note = st.text_area(
        "Note Google Drive",
        get_setting("google_drive_note", "Predisporre Service Account Google Drive API e collegare la funzione sync_storage_if_enabled in app.py."),
        height=90,
    )
    if st.button("Salva impostazioni", type="primary"):
        set_setting("storage_backend", backend)
        set_setting("server_path", server_path)
        set_setting("pcloud_endpoint", pcloud_endpoint)
        set_setting("pcloud_token", pcloud_token)
        set_setting("google_drive_note", google_note)
        st.success("Impostazioni salvate.")

    st.subheader("Stato tecnico")
    st.write({
        "Base dati": str(DB_PATH),
        "Archivio clienti": str(ARCHIVE_DIR),
        "Coda non riconosciuti": str(UNKNOWN_DIR),
        "Report": str(REPORT_DIR),
        "OCR Tesseract disponibile": bool(pytesseract),
        "PDF text PyMuPDF disponibile": bool(fitz),
        "OCR PDF pdf2image disponibile": bool(convert_from_bytes),
    })


def page_export() -> None:
    top_header("Export", "Esporta database e consultazione operativa per backup o migrazione.")
    if st.button("Genera Excel export", type="primary"):
        output = export_database_to_excel()
        st.success(f"Export creato: {output.name}")
        st.download_button("Scarica Excel", output.read_bytes(), file_name=output.name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.subheader("Backup cartella dati")
    st.code(str(BASE_DIR), language="text")
    st.caption("Per backup completo: copiare tutta la cartella indicata, inclusi database, archivio clienti e report.")


def main() -> None:
    st.set_page_config(page_title=APP_NAME, page_icon="📁", layout="wide")
    ensure_dirs()
    init_db()
    inject_css()
    menu = sidebar_nav()
    if menu == "Dashboard":
        page_dashboard()
    elif menu == "Nuovo Cliente":
        page_new_client()
    elif menu == "Carica Documenti":
        page_upload_documents()
    elif menu == "Elenco Clienti":
        page_clients()
    elif menu == "Ricerca Totale":
        page_search()
    elif menu == "Workflow Pratiche":
        page_practices()
    elif menu == "Documenti Mancanti":
        page_missing_docs()
    elif menu == "Report PDF":
        page_reports()
    elif menu == "Coda Non Riconosciuti":
        page_unknown_queue()
    elif menu == "Impostazioni Storage":
        page_storage()
    elif menu == "Export":
        page_export()


if __name__ == "__main__":
    main()
