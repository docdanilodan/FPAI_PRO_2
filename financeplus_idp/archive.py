from __future__ import annotations

from pathlib import Path
import json
import shutil
from datetime import datetime

from .classifier import classify_document, Classification, top_keywords
from .config import DOCUMENT_TYPES
from .db import connect, execute, query_one, query_all, log_event
from .extractors import extract_text
from .utils import copy_file_unique, ddmmyyyy, month_folder_from_date, now_iso, safe_filename, sha256_file, parse_date_any, text_signature, unique_path

def ensure_client(db_path: str | Path, c: Classification, create_unknown: bool = True) -> int | None:
    if c.matched_client_id:
        return c.matched_client_id
    if c.piva:
        row = query_one(db_path, "SELECT id FROM clients WHERE piva=?", (c.piva,))
        if row:
            return row["id"]
    if not c.ragione_sociale and not create_unknown:
        return None
    ragione = c.ragione_sociale or "CLIENTE_DA_VERIFICARE"
    now = now_iso()
    conn = connect(db_path)
    try:
        cur = conn.execute(
            """
            INSERT INTO clients(ragione_sociale,piva,cf,sede,amministratore,ateco,capitale_sociale,created_at,updated_at)
            VALUES(?,?,?,?,?,?,?,?,?)
            ON CONFLICT(piva) DO UPDATE SET
                ragione_sociale=COALESCE(excluded.ragione_sociale, clients.ragione_sociale),
                cf=COALESCE(excluded.cf, clients.cf),
                sede=COALESCE(excluded.sede, clients.sede),
                amministratore=COALESCE(excluded.amministratore, clients.amministratore),
                ateco=COALESCE(excluded.ateco, clients.ateco),
                capitale_sociale=COALESCE(excluded.capitale_sociale, clients.capitale_sociale),
                updated_at=excluded.updated_at
            """,
            (ragione, c.piva, c.cf, c.sede, c.amministratore, c.ateco, c.capitale_sociale, now, now)
        )
        conn.commit()
        if cur.lastrowid:
            return int(cur.lastrowid)
        row = conn.execute("SELECT id FROM clients WHERE piva=? OR ragione_sociale=?", (c.piva, ragione)).fetchone()
        return int(row["id"]) if row else None
    finally:
        conn.close()

def target_path(paths, src: Path, c: Classification, status: str) -> Path:
    doc_dt = parse_date_any(c.doc_date) if c.doc_date else None
    date_for_folder = doc_dt or datetime.now()
    if status == "da_verificare":
        root = paths.verify
        client_folder = "DA_VERIFICARE"
    else:
        root = paths.archive
        rs = c.ragione_sociale or "CLIENTE_SENZA_NOME"
        piva = c.piva or c.cf or "NO_PIVA"
        client_folder = f"{safe_filename(rs, 90)}__{safe_filename(piva, 30)}"
    month = month_folder_from_date(date_for_folder)
    doc_type = safe_filename(c.doc_type or "Altro", 50)
    date_name = ddmmyyyy(doc_dt or datetime.now())
    rs_name = safe_filename(c.ragione_sociale or "CLIENTE_DA_VERIFICARE", 85)
    ext = src.suffix.lower() or ".bin"
    filename = f"{rs_name}_{safe_filename(c.doc_type or 'Altro', 45)}_{date_name}{ext}"
    return root / client_folder / month / doc_type / filename

def insert_document(db_path: str | Path, sha: str, src: Path, stored: Path, client_id: int | None, c: Classification, text: str, status: str) -> int:
    now = now_iso()
    meta = c.metadata or {}
    conn = connect(db_path)
    try:
        cur = conn.execute(
            """
            INSERT INTO documents(
                sha256, original_filename, stored_path, client_id, ragione_sociale, piva, cf,
                doc_type, doc_date, amount_total, confidence, status, extracted_text, metadata_json,
                created_at, updated_at
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                sha, src.name, str(stored), client_id, c.ragione_sociale, c.piva, c.cf,
                c.doc_type, c.doc_date, c.amount_total, float(c.confidence), status,
                text, json.dumps(meta, ensure_ascii=False), now, now
            )
        )
        doc_id = int(cur.lastrowid)
        try:
            conn.execute(
                "INSERT INTO document_fts(document_id,title,body,metadata) VALUES(?,?,?,?)",
                (doc_id, stored.name, text or "", json.dumps(meta, ensure_ascii=False))
            )
        except Exception:
            pass
        conn.commit()
        return doc_id
    finally:
        conn.close()

def learn_from_document(db_path: str | Path, doc_id: int, c: Classification, text: str, source: str = "auto") -> None:
    if not text:
        return
    keywords = top_keywords(text)
    execute(
        db_path,
        """
        INSERT INTO training_examples(text_signature,keywords_json,doc_type,client_id,piva,ragione_sociale,confidence,source,created_at)
        VALUES(?,?,?,?,?,?,?,?,?)
        """,
        (
            text_signature(text), json.dumps(keywords, ensure_ascii=False), c.doc_type,
            c.matched_client_id, c.piva, c.ragione_sociale, float(c.confidence), source, now_iso()
        )
    )

def process_document(paths, file_path: str | Path, use_local_ocr: bool = True, use_cloud_ocr: bool = False, force_review: bool = False) -> dict:
    src = Path(file_path)
    sha = sha256_file(src)
    existing = query_one(paths.db, "SELECT * FROM documents WHERE sha256=?", (sha,))
    if existing:
        log_event(paths.db, "DUPLICATO", f"Documento duplicato: {src.name}", data={"sha256": sha, "existing_id": existing["id"]})
        return {"ok": True, "duplicate": True, "document": existing, "message": "Duplicato già presente in archivio."}

    extraction = extract_text(src, use_local_ocr=use_local_ocr, use_cloud_ocr=use_cloud_ocr)
    classification = classify_document(paths.db, extraction.text)
    if force_review:
        classification.needs_review = True

    status = "da_verificare" if classification.needs_review else "archiviato"
    client_id = None if status == "da_verificare" else ensure_client(paths.db, classification)
    classification.matched_client_id = client_id or classification.matched_client_id

    dst = target_path(paths, src, classification, status)
    stored = copy_file_unique(src, dst)
    doc_id = insert_document(paths.db, sha, src, stored, client_id, classification, extraction.text, status)

    if status == "archiviato":
        learn_from_document(paths.db, doc_id, classification, extraction.text, source="auto_confermato")
    else:
        log_event(paths.db, "CODA_VERIFICA", f"Documento in coda da verificare: {src.name}", data={"doc_id": doc_id})

    log_event(paths.db, "CATALOGAZIONE", f"{src.name} -> {status}", data={"doc_id": doc_id, "confidence": classification.confidence})

    return {
        "ok": True,
        "duplicate": False,
        "doc_id": doc_id,
        "stored_path": str(stored),
        "status": status,
        "classification": classification,
        "extraction_engine": extraction.engine,
        "warnings": extraction.warnings or [],
        "message": f"Documento {status}.",
    }

def correct_document(paths, document_id: int, ragione_sociale: str, piva: str | None, cf: str | None, doc_type: str, notes: str = "") -> dict:
    row = query_one(paths.db, "SELECT * FROM documents WHERE id=?", (document_id,))
    if not row:
        raise ValueError("Documento non trovato")
    c = Classification(
        doc_type=doc_type or row["doc_type"] or "Altro",
        confidence=0.99,
        ragione_sociale=ragione_sociale,
        piva=piva,
        cf=cf,
        doc_date=row.get("doc_date"),
        amount_total=row.get("amount_total"),
        metadata=json.loads(row.get("metadata_json") or "{}"),
        needs_review=False,
        reasons=["correzione manuale utente"],
    )
    client_id = ensure_client(paths.db, c)
    c.matched_client_id = client_id
    old_path = Path(row["stored_path"])
    new_path = target_path(paths, old_path, c, "archiviato")
    new_path = unique_path(new_path)
    new_path.parent.mkdir(parents=True, exist_ok=True)
    if old_path.exists():
        shutil.move(str(old_path), str(new_path))
    else:
        new_path = old_path

    now = now_iso()
    conn = connect(paths.db)
    try:
        conn.execute(
            """
            UPDATE documents SET client_id=?, ragione_sociale=?, piva=?, cf=?, doc_type=?, confidence=?,
                status='archiviato', stored_path=?, metadata_json=?, updated_at=?
            WHERE id=?
            """,
            (
                client_id, ragione_sociale, piva, cf, c.doc_type, 0.99,
                str(new_path), json.dumps(c.metadata or {}, ensure_ascii=False), now, document_id
            )
        )
        conn.execute(
            "INSERT INTO corrections(document_id,corrected_client_id,corrected_doc_type,notes,created_at) VALUES(?,?,?,?,?)",
            (document_id, client_id, c.doc_type, notes, now)
        )
        conn.commit()
    finally:
        conn.close()

    learn_from_document(paths.db, document_id, c, row.get("extracted_text") or "", source="manual_correction")
    log_event(paths.db, "CORREZIONE", f"Documento corretto e archiviato: {document_id}", data={"doc_id": document_id})
    return {"ok": True, "new_path": str(new_path), "client_id": client_id}

def search_documents(db_path: str | Path, query: str = "", status: str | None = None, doc_type: str | None = None, limit: int = 200) -> list[dict]:
    params = []
    where = []
    if status and status != "Tutti":
        where.append("status=?")
        params.append(status)
    if doc_type and doc_type != "Tutti":
        where.append("doc_type=?")
        params.append(doc_type)
    if query:
        like = f"%{query}%"
        where.append("(original_filename LIKE ? OR ragione_sociale LIKE ? OR piva LIKE ? OR extracted_text LIKE ?)")
        params.extend([like, like, like, like])
    sql = "SELECT * FROM documents"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY id DESC LIMIT ?"
    params.append(limit)
    return query_all(db_path, sql, tuple(params))
