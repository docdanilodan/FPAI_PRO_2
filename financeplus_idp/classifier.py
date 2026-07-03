from __future__ import annotations

import re
import json
from dataclasses import dataclass, asdict
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

from .config import DOCUMENT_TYPES
from .db import query_all, query_one
from .utils import normalize_spaces, parse_date_any, text_signature, now_iso

KEYWORDS = {
    "Visura": ["visura", "registro imprese", "rea", "camera di commercio", "ateco", "capitale sociale", "amministratore"],
    "Bilancio": ["stato patrimoniale", "conto economico", "nota integrativa", "bilancio", "utile", "perdita", "patrimonio netto", "ebitda"],
    "Centrale Rischi": ["centrale rischi", "banca d'italia", "accordato", "utilizzato", "sconfin", "garanzie", "revoca", "autoliquidanti"],
    "DURC": ["durc", "regolarita contributiva", "inps", "inail", "cnce", "protocollo", "scadenza validita"],
    "Documento identita": ["carta d'identita", "carta di identita", "documento di identita", "passaporto", "patente", "comune di", "nato a"],
    "Contratto": ["contratto", "scrittura privata", "parti", "decorrenza", "durata", "clausola", "recesso", "penale"],
    "Fattura": ["fattura", "numero fattura", "imponibile", "iva", "totale documento", "split payment", "codice destinatario"],
    "Estratto conto": ["estratto conto", "iban", "saldo iniziale", "saldo finale", "movimenti", "banca", "conto corrente"],
    "Preventivo": ["preventivo", "offerta", "validita offerta", "fornitura", "prezzo", "totale preventivo"],
    "Business plan": ["business plan", "piano economico", "piano finanziario", "forecast", "break even", "investimento", "dscr"],
    "Report bancario": ["report bancario", "merito creditizio", "rating", "mcc", "garanzia", "durata finanziamento", "importo richiesto"],
    "Dichiarazione fiscale": ["dichiarazione", "modello redditi", "irap", "iva", "f24", "quadro", "agenzia delle entrate"],
}

@dataclass
class Classification:
    doc_type: str = "Altro"
    confidence: float = 0.0
    ragione_sociale: str | None = None
    piva: str | None = None
    cf: str | None = None
    sede: str | None = None
    amministratore: str | None = None
    ateco: str | None = None
    capitale_sociale: str | None = None
    doc_date: str | None = None
    amount_total: float | None = None
    metadata: dict[str, Any] | None = None
    matched_client_id: int | None = None
    needs_review: bool = True
    reasons: list[str] | None = None

def clean_text_for_match(text: str) -> str:
    return normalize_spaces(text).lower()

def extract_piva(text: str) -> str | None:
    t = text or ""
    patterns = [
        r"(?:p\.?\s*iva|partita\s+iva|piva|vat)\s*[:\-.]?\s*([0-9]{11})",
        r"(?:codice\s+fiscale\s+(?:impresa|societa)?|c\.?\s*f\.?)\s*[:\-.]?\s*([0-9]{11})",
    ]
    for p in patterns:
        m = re.search(p, t, flags=re.I)
        if m:
            return m.group(1)
    # fallback: identifica possibili P.IVA italiane vicino a parole fiscali.
    for m in re.finditer(r"\b([0-9]{11})\b", t):
        start = max(0, m.start() - 90)
        ctx = t[start:m.end()+30].lower()
        if any(k in ctx for k in ["iva", "fiscale", "rea", "impresa", "societa", "fattura"]):
            return m.group(1)
    return None

def extract_cf(text: str) -> str | None:
    t = text or ""
    m = re.search(r"(?:codice\s+fiscale|c\.?\s*f\.?)\s*[:\-.]?\s*([A-Z0-9]{11,16})\b", t, flags=re.I)
    if m:
        return m.group(1).upper()
    m = re.search(r"\b([A-Z]{6}[0-9]{2}[A-Z][0-9]{2}[A-Z][0-9]{3}[A-Z])\b", t, flags=re.I)
    return m.group(1).upper() if m else None

def extract_ragione_sociale(text: str) -> str | None:
    t = text or ""
    suffix = r"(?:S\.?\s*R\.?\s*L\.?|SRL|S\.?\s*P\.?\s*A\.?|SPA|SOCIETA'? A RESPONSABILITA'? LIMITATA|S\.?\s*A\.?\s*S\.?|SAS|SNC|S\.?\s*N\.?\s*C\.?)"
    patterns = [
        rf"(?P<name>[A-Z0-9][A-Z0-9 '&\.-]{{2,80}}\s+{suffix})",
        rf"(?:denominazione|ragione sociale|impresa)\s*[:\-.]?\s*(?P<name>[A-Z0-9][A-Z0-9 '&\.-]{{2,90}})",
        rf"(?:cliente|azienda|societa)\s*[:\-.]?\s*(?P<name>[A-Z0-9][A-Z0-9 '&\.-]{{2,90}})",
    ]
    for p in patterns:
        m = re.search(p, t, flags=re.I)
        if m:
            name = normalize_spaces(m.group("name")).strip(" -:.;,")
            # evita intestazioni generiche
            if len(name) >= 4 and not re.match(r"^(registro|camera|agenzia|banca)\b", name, flags=re.I):
                return name.upper()
    return None

def extract_admin(text: str) -> str | None:
    m = re.search(
        r"(?:amministratore(?:\s+unico)?|legale\s+rappresentante|rappresentante\s+legale)\s*[:\-.]?\s*([A-Z][A-Z '\.-]{3,70})",
        text or "",
        flags=re.I,
    )
    return normalize_spaces(m.group(1)).strip(" -:.;,").upper() if m else None

def extract_ateco(text: str) -> str | None:
    m = re.search(r"(?:ateco|codice\s+attivita')\s*[:\-.]?\s*([0-9]{2}(?:\.[0-9]{1,2}){0,3}|[0-9]{6})", text or "", flags=re.I)
    return m.group(1) if m else None

def extract_capitale(text: str) -> str | None:
    m = re.search(r"(?:capitale\s+sociale)[^\d]{0,30}([0-9\.\,]+\s*(?:euro|€)?)", text or "", flags=re.I)
    return normalize_spaces(m.group(1)) if m else None

def extract_sede(text: str) -> str | None:
    m = re.search(r"(?:sede\s+legale|sede)\s*[:\-.]?\s*([A-Z0-9][A-Z0-9 '\.,/\-]{8,140})", text or "", flags=re.I)
    return normalize_spaces(m.group(1)).strip(" -:.;,").upper() if m else None

def extract_doc_date(text: str) -> str | None:
    candidates = re.findall(r"\b([0-3]?\d[\/\-.][01]?\d[\/\-.](?:20)?[0-9]{2}|20[0-9]{2}[\/\-.][01]?\d[\/\-.][0-3]?\d)\b", text or "")
    parsed = []
    for c in candidates[:20]:
        d = parse_date_any(c)
        if d and 1990 <= d.year <= 2100:
            parsed.append(d)
    if not parsed:
        return None
    # di solito la prima data in alto è la più utile; se molte date, evita scadenze future troppo lontane.
    return parsed[0].strftime("%Y-%m-%d")

def parse_amount(value: str) -> float | None:
    if not value:
        return None
    s = value.replace("€", "").replace("EUR", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None

def extract_amount(text: str) -> float | None:
    t = text or ""
    patterns = [
        r"(?:totale\s+(?:documento|fattura|preventivo)?|importo\s+(?:richiesto|totale)?|saldo\s+finale)[^\d]{0,30}([0-9]{1,3}(?:\.[0-9]{3})*(?:,[0-9]{2})|[0-9]+(?:,[0-9]{2})?)",
        r"€\s*([0-9]{1,3}(?:\.[0-9]{3})*(?:,[0-9]{2})|[0-9]+(?:,[0-9]{2})?)",
    ]
    amounts = []
    for p in patterns:
        for m in re.finditer(p, t, flags=re.I):
            val = parse_amount(m.group(1))
            if val is not None:
                amounts.append(val)
    return max(amounts) if amounts else None

def keyword_scores(text: str) -> dict[str, float]:
    ct = clean_text_for_match(text)
    scores = {}
    for typ, keys in KEYWORDS.items():
        score = 0.0
        for k in keys:
            if k.lower() in ct:
                score += 1.0
        scores[typ] = score / max(1, len(keys))
    return scores

def pick_doc_type(text: str, learned_type: str | None = None) -> tuple[str, float, list[str]]:
    scores = keyword_scores(text)
    best_type, best_score = max(scores.items(), key=lambda x: x[1])
    reasons = []
    if learned_type and learned_type in DOCUMENT_TYPES:
        best_type = learned_type
        best_score = max(best_score, 0.80)
        reasons.append("match da apprendimento")
    if best_score < 0.10:
        return "Altro", best_score, ["keyword insufficienti"]
    reasons.append(f"keyword {best_type}: {best_score:.2f}")
    return best_type, min(0.95, best_score + 0.20), reasons

def find_matching_client(db_path: str | Path, piva: str | None, cf: str | None, ragione: str | None) -> dict | None:
    if piva:
        row = query_one(db_path, "SELECT * FROM clients WHERE piva=?", (piva,))
        if row:
            return row
    if cf:
        row = query_one(db_path, "SELECT * FROM clients WHERE cf=?", (cf,))
        if row:
            return row
    if ragione:
        rows = query_all(db_path, "SELECT * FROM clients")
        best = None
        best_score = 0.0
        for r in rows:
            s = SequenceMatcher(None, (ragione or "").lower(), (r.get("ragione_sociale") or "").lower()).ratio()
            if s > best_score:
                best, best_score = r, s
        if best and best_score >= 0.84:
            return best
    return None

def learned_prediction(db_path: str | Path, text: str, piva: str | None, ragione: str | None) -> dict:
    rows = query_all(db_path, "SELECT * FROM training_examples ORDER BY id DESC LIMIT 1000")
    ct = clean_text_for_match(text)
    best = {"score": 0.0}
    for r in rows:
        score = 0.0
        if piva and r.get("piva") == piva:
            score += 0.60
        if ragione and r.get("ragione_sociale"):
            score += 0.30 * SequenceMatcher(None, ragione.lower(), r["ragione_sociale"].lower()).ratio()
        try:
            keys = json.loads(r.get("keywords_json") or "[]")
        except Exception:
            keys = []
        for k in keys[:12]:
            if k and k.lower() in ct:
                score += 0.04
        score += float(r.get("confidence") or 0) * 0.08
        if score > best["score"]:
            best = {"score": score, "row": r}
    if best["score"] >= 0.58:
        return best
    return {"score": 0.0}

def top_keywords(text: str, limit: int = 18) -> list[str]:
    words = re.findall(r"[A-Za-zÀ-ÿ0-9]{4,}", (text or "").lower())
    stop = {
        "della","delle","degli","allo","alla","alle","con","per","nel","nella","sono","come",
        "euro","totale","documento","data","pagina","codice","fiscale","partita"
    }
    freq = {}
    for w in words:
        if w in stop or len(w) < 4:
            continue
        freq[w] = freq.get(w, 0) + 1
    return [w for w, _ in sorted(freq.items(), key=lambda x: x[1], reverse=True)[:limit]]

def classify_document(db_path: str | Path, text: str) -> Classification:
    text = text or ""
    piva = extract_piva(text)
    cf = extract_cf(text)
    ragione = extract_ragione_sociale(text)
    learned = learned_prediction(db_path, text, piva, ragione)
    learned_type = None
    learned_client_id = None
    if learned.get("row"):
        learned_type = learned["row"].get("doc_type")
        learned_client_id = learned["row"].get("client_id")

    doc_type, type_conf, reasons = pick_doc_type(text, learned_type=learned_type)
    client = find_matching_client(db_path, piva, cf, ragione)
    if not client and learned_client_id:
        client = query_one(db_path, "SELECT * FROM clients WHERE id=?", (learned_client_id,))

    admin = extract_admin(text)
    ateco = extract_ateco(text)
    sede = extract_sede(text)
    capitale = extract_capitale(text)
    doc_date = extract_doc_date(text)
    amount = extract_amount(text)

    client_conf = 0.0
    if piva:
        client_conf += 0.35
    if ragione:
        client_conf += 0.25
    if client:
        client_conf += 0.25
        ragione = ragione or client.get("ragione_sociale")
        piva = piva or client.get("piva")
        cf = cf or client.get("cf")
    if ateco or admin or sede:
        client_conf += 0.08

    confidence = min(0.99, type_conf * 0.48 + client_conf + min(learned.get("score", 0.0), 0.25))
    needs_review = confidence < 0.62 or (not piva and not ragione) or doc_type == "Altro"
    if needs_review:
        reasons.append("soglia verifica non superata")

    metadata = {
        "piva": piva,
        "cf": cf,
        "ragione_sociale": ragione,
        "sede": sede,
        "amministratore": admin,
        "ateco": ateco,
        "capitale_sociale": capitale,
        "doc_date": doc_date,
        "amount_total": amount,
        "keywords": top_keywords(text),
        "learned_score": learned.get("score", 0.0),
    }

    return Classification(
        doc_type=doc_type,
        confidence=round(confidence, 3),
        ragione_sociale=ragione,
        piva=piva,
        cf=cf,
        sede=sede,
        amministratore=admin,
        ateco=ateco,
        capitale_sociale=capitale,
        doc_date=doc_date,
        amount_total=amount,
        metadata=metadata,
        matched_client_id=client.get("id") if client else None,
        needs_review=needs_review,
        reasons=reasons,
    )

def classification_to_json(c: Classification) -> str:
    return json.dumps(asdict(c), ensure_ascii=False, indent=2)
