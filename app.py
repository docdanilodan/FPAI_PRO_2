from __future__ import annotations

import os
import json
from pathlib import Path
from datetime import datetime

import pandas as pd
import streamlit as st

from financeplus_idp.config import APP_NAME, APP_VERSION, DOCUMENT_TYPES, DEFAULT_ALLOWED_SENDERS, AppPaths
from financeplus_idp.db import init_db, query_all, query_one, execute, log_event
from financeplus_idp.security import ensure_default_admin, authenticate, create_user, is_admin
from financeplus_idp.archive import process_document, correct_document, search_documents
from financeplus_idp.reporting import export_csv, export_excel, activity_pdf
from financeplus_idp.backup import create_local_backup, copy_backup_to_folder, upload_pcloud_webdav, rclone_copy_to_google_drive
from financeplus_idp.mail_importer import download_attachments
from financeplus_idp.utils import human_bytes, now_iso

st.set_page_config(page_title=APP_NAME, page_icon="📁", layout="wide")

CUSTOM_CSS = """
<style>
:root { --fp-blue:#123B63; --fp-copper:#B87937; --fp-bg:#F5F7FA; }
.block-container { padding-top: 1.3rem; }
div[data-testid="stSidebar"] { background: linear-gradient(180deg,#0B2745,#123B63); }
div[data-testid="stSidebar"] * { color: white !important; }
.fp-card { background:white; border:1px solid #E6E8EE; border-radius:18px; padding:18px; box-shadow:0 6px 18px rgba(18,59,99,.06); }
.fp-title { color:#123B63; font-weight:800; letter-spacing:.2px; }
.fp-sub { color:#5B6470; }
.fp-badge { background:#F2E7D9; color:#7A4E20; padding:4px 9px; border-radius:999px; font-size:12px; }
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

ROOT = Path(__file__).resolve().parent
PATHS = AppPaths.build(ROOT)
init_db(PATHS.db)
ensure_default_admin(PATHS.db)

def login():
    st.markdown("<h1 class='fp-title'>FinancePlus Archive AI IDP</h1>", unsafe_allow_html=True)
    st.caption("Accesso utenti e permessi. Primo accesso: admin / admin123. Cambiare subito la password creando un nuovo admin.")
    with st.form("login"):
        username = st.text_input("Utente")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Accedi")
    if submitted:
        user = authenticate(PATHS.db, username, password)
        if user:
            st.session_state["user"] = user
            log_event(PATHS.db, "LOGIN", f"Accesso utente {username}")
            st.rerun()
        else:
            st.error("Credenziali non valide.")

if "user" not in st.session_state:
    login()
    st.stop()

user = st.session_state["user"]

with st.sidebar:
    st.markdown(f"### {APP_NAME}")
    st.caption(f"Versione {APP_VERSION}")
    st.write(f"Utente: **{user['username']}**")
    st.write(f"Ruolo: **{user['role']}**")
    page = st.radio(
        "Menu",
        [
            "Dashboard",
            "Importa e cataloga",
            "Coda da verificare",
            "Clienti",
            "Documenti e ricerca",
            "Mail",
            "Report ed export",
            "Backup cloud/locale",
            "Utenti e permessi",
            "API e integrazioni",
        ],
    )
    if st.button("Esci"):
        st.session_state.pop("user", None)
        st.rerun()

def metric_row():
    c1, c2, c3, c4, c5 = st.columns(5)
    metrics = {
        "Clienti": "SELECT COUNT(*) AS n FROM clients",
        "Documenti": "SELECT COUNT(*) AS n FROM documents",
        "Archiviati": "SELECT COUNT(*) AS n FROM documents WHERE status='archiviato'",
        "Da verificare": "SELECT COUNT(*) AS n FROM documents WHERE status='da_verificare'",
        "Training AI": "SELECT COUNT(*) AS n FROM training_examples",
    }
    for col, (label, sql) in zip([c1,c2,c3,c4,c5], metrics.items()):
        row = query_one(PATHS.db, sql)
        col.metric(label, row["n"] if row else 0)

if page == "Dashboard":
    st.markdown("<h1 class='fp-title'>Dashboard archivio intelligente</h1>", unsafe_allow_html=True)
    st.caption("OCR locale/cloud, classificazione IDP, apprendimento continuo, controllo duplicati e ricerca full-text.")
    metric_row()

    col_a, col_b = st.columns([2, 1])
    with col_a:
        rows = query_all(PATHS.db, "SELECT doc_type, COUNT(*) AS n FROM documents GROUP BY doc_type ORDER BY n DESC")
        if rows:
            df = pd.DataFrame(rows)
            st.subheader("Documenti per categoria")
            st.bar_chart(df.set_index("doc_type"))
        else:
            st.info("Importa documenti per popolare la dashboard.")
    with col_b:
        st.subheader("Ultime attività")
        logs = query_all(PATHS.db, "SELECT created_at, action, message FROM activity_log ORDER BY id DESC LIMIT 12")
        for r in logs:
            st.write(f"**{r['action']}** · {r['created_at']}")
            st.caption(r.get("message") or "")

    st.divider()
    st.markdown("#### Pipeline IDP applicata")
    st.write(
        "1. Lettura testo PDF/immagini/TXT/Office. "
        "2. OCR locale con Tesseract e predisposizione HTR/OCR cloud. "
        "3. Estrazione P.IVA, CF, ragione sociale, amministratore, ATECO, date, importi. "
        "4. Classificazione automatica per tipologia documento. "
        "5. Archiviazione per cliente/mese/tipo, hash anti-duplicato e apprendimento dai documenti confermati."
    )

elif page == "Importa e cataloga":
    st.markdown("<h1 class='fp-title'>Importa e cataloga documenti</h1>", unsafe_allow_html=True)
    st.caption("Carica PDF, immagini, TXT, DOCX, XLSX. Il sistema archivia dando priorità a Ragione sociale e P.IVA.")
    use_ocr = st.toggle("Usa OCR locale Tesseract per scansioni/immagini", value=True)
    use_cloud = st.toggle("Usa OCR/HTR cloud se configurato", value=False)
    force_review = st.toggle("Forza invio in coda da verificare", value=False)
    uploads = st.file_uploader(
        "Seleziona documenti",
        accept_multiple_files=True,
        type=["pdf","png","jpg","jpeg","tif","tiff","txt","csv","docx","xlsx","xlsm"],
    )
    if uploads and st.button("Cataloga documenti", type="primary"):
        progress = st.progress(0)
        results = []
        for i, up in enumerate(uploads, start=1):
            tmp = PATHS.temp / up.name
            tmp.write_bytes(up.getbuffer())
            res = process_document(PATHS, tmp, use_local_ocr=use_ocr, use_cloud_ocr=use_cloud, force_review=force_review)
            results.append(res)
            progress.progress(i / len(uploads))
        st.success(f"Elaborati {len(results)} file.")
        for res in results:
            if res.get("duplicate"):
                st.warning(f"Duplicato: {res.get('document',{}).get('original_filename')}")
                continue
            c = res.get("classification")
            with st.expander(f"{Path(res.get('stored_path','')).name} · {res.get('status')} · conf. {getattr(c,'confidence',0)}", expanded=True):
                st.write("Percorso:", res.get("stored_path"))
                st.write("Motore lettura:", res.get("extraction_engine"))
                if res.get("warnings"):
                    st.warning(" | ".join(res["warnings"]))
                st.json({
                    "tipo": getattr(c, "doc_type", None),
                    "ragione_sociale": getattr(c, "ragione_sociale", None),
                    "piva": getattr(c, "piva", None),
                    "cf": getattr(c, "cf", None),
                    "data": getattr(c, "doc_date", None),
                    "importo": getattr(c, "amount_total", None),
                    "motivi": getattr(c, "reasons", None),
                })

elif page == "Coda da verificare":
    st.markdown("<h1 class='fp-title'>Coda documenti non riconosciuti</h1>", unsafe_allow_html=True)
    st.caption("Quando correggi un documento, il sistema salva l'esempio e impara per il futuro.")
    docs = search_documents(PATHS.db, status="da_verificare", limit=300)
    if not docs:
        st.success("Nessun documento in coda.")
    else:
        df = pd.DataFrame([{k: d.get(k) for k in ["id","original_filename","ragione_sociale","piva","doc_type","confidence","stored_path"]} for d in docs])
        st.dataframe(df, use_container_width=True, hide_index=True)
        doc_id = st.selectbox("Documento da correggere", [d["id"] for d in docs], format_func=lambda x: f"#{x} - " + next(d["original_filename"] for d in docs if d["id"] == x))
        row = next(d for d in docs if d["id"] == doc_id)
        with st.form("correzione"):
            ragione = st.text_input("Ragione sociale", value=row.get("ragione_sociale") or "")
            piva = st.text_input("P.IVA", value=row.get("piva") or "")
            cf = st.text_input("Codice fiscale", value=row.get("cf") or "")
            doc_type = st.selectbox("Categoria documento", DOCUMENT_TYPES, index=DOCUMENT_TYPES.index(row.get("doc_type")) if row.get("doc_type") in DOCUMENT_TYPES else 0)
            notes = st.text_area("Note correzione/apprendimento")
            submitted = st.form_submit_button("Salva correzione e archivia", type="primary")
        if submitted:
            if not ragione.strip() and not piva.strip():
                st.error("Inserisci almeno Ragione sociale o P.IVA.")
            else:
                res = correct_document(PATHS, int(doc_id), ragione.strip(), piva.strip() or None, cf.strip() or None, doc_type, notes)
                st.success(f"Documento archiviato e modello aggiornato: {res['new_path']}")
                st.rerun()
        with st.expander("Testo estratto"):
            st.text_area("OCR/testo", row.get("extracted_text") or "", height=300)

elif page == "Clienti":
    st.markdown("<h1 class='fp-title'>Clienti</h1>", unsafe_allow_html=True)
    tab1, tab2 = st.tabs(["Elenco clienti", "Nuovo cliente manuale"])
    with tab1:
        rows = query_all(PATHS.db, "SELECT * FROM clients ORDER BY ragione_sociale")
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    with tab2:
        with st.form("new_client"):
            ragione = st.text_input("Ragione sociale")
            piva = st.text_input("P.IVA")
            cf = st.text_input("Codice fiscale")
            sede = st.text_input("Sede")
            amministratore = st.text_input("Amministratore")
            ateco = st.text_input("ATECO")
            capitale = st.text_input("Capitale sociale")
            ok = st.form_submit_button("Salva cliente")
        if ok:
            execute(
                PATHS.db,
                """
                INSERT INTO clients(ragione_sociale,piva,cf,sede,amministratore,ateco,capitale_sociale,created_at,updated_at)
                VALUES(?,?,?,?,?,?,?,?,?)
                ON CONFLICT(piva) DO UPDATE SET updated_at=excluded.updated_at
                """,
                (ragione, piva or None, cf or None, sede or None, amministratore or None, ateco or None, capitale or None, now_iso(), now_iso())
            )
            log_event(PATHS.db, "CLIENTE", f"Cliente salvato: {ragione}")
            st.success("Cliente salvato.")

elif page == "Documenti e ricerca":
    st.markdown("<h1 class='fp-title'>Documenti e ricerca full-text</h1>", unsafe_allow_html=True)
    q = st.text_input("Cerca in nome file, cliente, P.IVA o testo OCR")
    col1, col2 = st.columns(2)
    status = col1.selectbox("Stato", ["Tutti", "archiviato", "da_verificare"])
    doc_type = col2.selectbox("Categoria", ["Tutti"] + DOCUMENT_TYPES)
    rows = search_documents(PATHS.db, query=q, status=status, doc_type=doc_type, limit=500)
    if rows:
        st.dataframe(pd.DataFrame(rows).drop(columns=["extracted_text"], errors="ignore"), use_container_width=True, hide_index=True)
        chosen = st.selectbox("Apri dettaglio", [r["id"] for r in rows], format_func=lambda x: f"#{x} - " + next(r["original_filename"] for r in rows if r["id"] == x))
        row = next(r for r in rows if r["id"] == chosen)
        st.write("Percorso:", row["stored_path"])
        if Path(row["stored_path"]).exists():
            st.download_button("Scarica documento archiviato", data=Path(row["stored_path"]).read_bytes(), file_name=Path(row["stored_path"]).name)
        with st.expander("Testo estratto / OCR"):
            st.text_area("Testo", row.get("extracted_text") or "", height=350)
    else:
        st.info("Nessun documento trovato.")

elif page == "Mail":
    st.markdown("<h1 class='fp-title'>Mail downloader + catalogazione</h1>", unsafe_allow_html=True)
    st.caption("Scarica allegati da IMAP, evita immagini di firma/logo e passa i documenti al catalogatore IDP.")
    with st.form("imap"):
        host = st.text_input("Host IMAP", value="imap.gmail.com")
        port = st.number_input("Porta", value=993, step=1)
        username = st.text_input("Email/utente")
        password = st.text_input("Password app/IMAP", type="password")
        folder = st.text_input("Cartella IMAP", value="INBOX")
        allowed = st.text_area("Mittenti ammessi, uno per riga", value="\n".join(DEFAULT_ALLOWED_SENDERS))
        limit = st.number_input("Numero massimo email da controllare", value=30, min_value=1, max_value=500)
        delete_after = st.toggle("Elimina/sposta in cestino le mail scaricate lato IMAP se supportato", value=False)
        submitted = st.form_submit_button("Scarica allegati e cataloga", type="primary")
    if submitted:
        if not username or not password:
            st.error("Inserisci utente e password app/IMAP.")
        else:
            mail_out = PATHS.temp / "mail_download"
            results = download_attachments(
                host, int(port), username, password, folder, mail_out,
                allowed_senders=[x.strip() for x in allowed.splitlines() if x.strip()],
                limit=int(limit), delete_after_download=delete_after, save_eml=True
            )
            st.write(results)
            files = []
            for r in results:
                for f in r.get("files", []):
                    if Path(f).suffix.lower() != ".eml":
                        files.append(f)
            done = []
            for f in files:
                done.append(process_document(PATHS, f, use_local_ocr=True, use_cloud_ocr=False))
            st.success(f"Allegati catalogati: {len(done)}")

elif page == "Report ed export":
    st.markdown("<h1 class='fp-title'>Report attività ed export</h1>", unsafe_allow_html=True)
    col1, col2, col3 = st.columns(3)
    if col1.button("Genera report PDF attività", type="primary"):
        out = activity_pdf(PATHS.db, PATHS.reports / f"Report_Attivita_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf")
        st.success(f"Report creato: {out}")
        st.download_button("Scarica PDF", data=out.read_bytes(), file_name=out.name)
    if col2.button("Esporta Excel completo"):
        out = export_excel(PATHS.db, PATHS.reports / f"Export_FinancePlus_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
        st.success(f"Excel creato: {out}")
        st.download_button("Scarica Excel", data=out.read_bytes(), file_name=out.name)
    if col3.button("Esporta CSV documenti"):
        out = export_csv(PATHS.db, PATHS.reports / f"Documenti_{datetime.now().strftime('%Y%m%d_%H%M')}.csv", "documents")
        st.success(f"CSV creato: {out}")
        st.download_button("Scarica CSV", data=out.read_bytes(), file_name=out.name)

elif page == "Backup cloud/locale":
    st.markdown("<h1 class='fp-title'>Backup cloud o locale</h1>", unsafe_allow_html=True)
    st.caption("Backup ZIP dell'intero archivio, database e report. Predisposizione Google Drive via rclone e pCloud WebDAV.")
    if st.button("Crea backup locale ZIP", type="primary"):
        out = create_local_backup(PATHS)
        st.success(f"Backup creato: {out} · {human_bytes(out.stat().st_size)}")
        st.download_button("Scarica backup", data=out.read_bytes(), file_name=out.name)

    with st.expander("Copia backup in cartella locale/server"):
        backups = sorted(PATHS.backup.glob("*.zip"), reverse=True)
        if backups:
            chosen = st.selectbox("Backup", backups, format_func=lambda p: p.name)
            dest = st.text_input("Cartella destinazione")
            if st.button("Copia backup") and dest:
                copied = copy_backup_to_folder(chosen, dest)
                st.success(f"Copiato in {copied}")

    with st.expander("Predisposizione Google Drive / pCloud"):
        st.write("Google Drive: installa e configura `rclone`, poi usa remote tipo `gdrive:FinancePlus_Backup`.")
        remote = st.text_input("Remote rclone Google Drive", value="gdrive:FinancePlus_Backup")
        backups = sorted(PATHS.backup.glob("*.zip"), reverse=True)
        if backups and st.button("Invia ultimo backup a Google Drive con rclone"):
            res = rclone_copy_to_google_drive(backups[0], remote)
            st.json(res)
        st.write("pCloud WebDAV: inserisci endpoint e credenziali.")
        webdav = st.text_input("pCloud WebDAV URL")
        pc_user = st.text_input("pCloud username")
        pc_pwd = st.text_input("pCloud password", type="password")
        if backups and st.button("Invia ultimo backup a pCloud"):
            res = upload_pcloud_webdav(backups[0], webdav, pc_user, pc_pwd)
            st.json(res)

elif page == "Utenti e permessi":
    st.markdown("<h1 class='fp-title'>Utenti e permessi</h1>", unsafe_allow_html=True)
    if not is_admin(user):
        st.error("Solo admin.")
        st.stop()
    rows = query_all(PATHS.db, "SELECT id,username,role,active,created_at FROM users ORDER BY id")
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    with st.form("create_user"):
        username = st.text_input("Nuovo utente")
        password = st.text_input("Password", type="password")
        role = st.selectbox("Ruolo", ["user", "admin"])
        ok = st.form_submit_button("Crea utente")
    if ok:
        create_user(PATHS.db, username, password, role)
        st.success("Utente creato.")
        st.rerun()

elif page == "API e integrazioni":
    st.markdown("<h1 class='fp-title'>API e integrazioni</h1>", unsafe_allow_html=True)
    st.write("""
La cartella contiene anche `api_server.py` con endpoint FastAPI per:
- stato archivio;
- elenco documenti;
- upload e catalogazione documento;
- ricerca.

Avvio API:
```bash
pip install -r requirements.txt
uvicorn api_server:app --reload --port 8000
```

Integrazioni predisposte:
- IMAP Gmail/Workspace/PEC compatibile;
- Google Drive tramite rclone;
- pCloud tramite WebDAV;
- OCR/HTR cloud tramite adapter configurabile;
- export CSV/Excel/PDF.
""")
    st.code(f"Archivio locale: {PATHS.archive}\nDatabase: {PATHS.db}\nCoda: {PATHS.verify}", language="text")
