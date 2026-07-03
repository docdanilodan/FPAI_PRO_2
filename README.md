# FinancePlus Archive AI IDP Streamlit PRO

Web app Streamlit/Python per catalogazione e archiviazione intelligente documenti.

## Funzioni incluse

- Dashboard archivio.
- Import documenti PDF, immagini, TXT, CSV, DOCX, XLSX.
- OCR locale con Tesseract e lettura PDF con PyMuPDF.
- Predisposizione OCR/HTR cloud per scansioni deteriorate e scrittura manuale.
- Intelligent Document Processing IDP con:
  - classificazione automatica;
  - estrazione metadati;
  - priorità a Ragione sociale e P.IVA;
  - riconoscimento cliente da P.IVA, CF e ragione sociale;
  - cartella cliente automatica;
  - archiviazione per cliente / mese / tipo documento;
  - rinomina automatica;
  - anti-duplicati SHA256;
  - coda documenti da verificare.
- Apprendimento continuo:
  - apprende dai documenti archiviati con alta confidenza;
  - apprende dalle correzioni manuali nella coda;
  - usa keyword, P.IVA, ragione sociale e tipologia documento per migliorare i riconoscimenti successivi.
- Database SQLite locale, predisposizione PostgreSQL tramite separazione moduli.
- Ricerca full-text su testo OCR.
- Report PDF attività.
- Export CSV ed Excel.
- Permessi utenti con login locale.
- Backup locale ZIP, Google Drive tramite rclone, pCloud tramite WebDAV.
- API FastAPI opzionale.

## Avvio rapido

```bash
cd FinancePlus_Archive_AI_IDP_Streamlit_PRO
python -m venv .venv
# Windows
.venv\Scripts\activate
# macOS/Linux
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

Primo accesso:

- utente: `admin`
- password: `admin123`

Creare subito un nuovo utente admin e usare password diversa.

## Installazione OCR locale

### Windows
1. Installa Tesseract OCR.
2. Aggiungi Tesseract al PATH.
3. Installa lingua italiana.

### macOS
```bash
brew install tesseract tesseract-lang
```

### Ubuntu/Debian
```bash
sudo apt install tesseract-ocr tesseract-ocr-ita
```

## Struttura archivio

```text
data/
  financeplus_archive_ai.db
  archivio_clienti/
    RAGIONE_SOCIALE__PIVA/
      luglio 2026/
        Visura/
          RAGIONE_SOCIALE_Visura_03-07-2026.pdf
  da_verificare/
  backup/
reports/
```

## API

```bash
uvicorn api_server:app --reload --port 8000
```

Endpoint principali:

- `GET /status`
- `GET /documents?q=...`
- `POST /upload`

## Nota importante

Gli adapter cloud OCR/HTR sono predisposti ma non inviano dati senza configurazione esplicita delle credenziali. Questo evita invii non autorizzati di documenti riservati.
