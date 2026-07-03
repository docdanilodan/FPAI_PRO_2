# FinancePlus Archive AI

Web app **Streamlit/Python** per costruire un archivio documentale intelligente su misura:

- lettura automatica documenti PDF/immagini;
- anagrafica cliente manuale o compilata da visura/report;
- archiviazione intelligente in cartella cliente e mese;
- ricerca totale su nome file, tag e testo OCR;
- report PDF cliente/pratica;
- workflow pratiche;
- controllo documenti mancanti;
- controllo duplicati tramite SHA256;
- coda documenti non riconosciuti;
- predisposizione per Google Drive, pCloud o server locale/NAS.

---

## 1. Struttura del progetto

```text
financeplus_archive_streamlit/
├── app.py
├── requirements.txt
├── README.md
├── run_local.bat
├── run_local.sh
├── assets/
│   └── financeplus_logo.png
└── .streamlit/
    ├── config.toml
    └── secrets.example.toml
```

All'avvio il programma crea automaticamente:

```text
financeplus_archive_data/
├── financeplus_archive.db
├── archivio_clienti/
├── documenti_da_catalogare/
├── coda_non_riconosciuti/
├── report_generati/
├── export/
└── temp/
```

---

## 2. Avvio rapido su Windows

1. Installa Python 3.11 o superiore.
2. Estrai lo ZIP.
3. Doppio clic su `run_local.bat`.
4. Si apre la web app nel browser.

Comando manuale alternativo:

```bash
pip install -r requirements.txt
streamlit run app.py
```

---

## 3. Avvio su Mac/Linux

```bash
chmod +x run_local.sh
./run_local.sh
```

Oppure:

```bash
pip install -r requirements.txt
streamlit run app.py
```

---

## 4. OCR

La web app legge i PDF testuali con **PyMuPDF**. Per PDF scannerizzati e immagini usa **Tesseract OCR**.

### Windows

Installa Tesseract OCR da installer ufficiale e verifica che il comando `tesseract` sia nel PATH.

### Mac

```bash
brew install tesseract tesseract-lang
```

### Ubuntu/Debian

```bash
sudo apt-get install tesseract-ocr tesseract-ocr-ita poppler-utils
```

Senza Tesseract, il programma continua a funzionare sui PDF che contengono testo selezionabile, ma non leggerà bene scansioni/foto.

---

## 5. Funzioni principali

### Dashboard

Mostra clienti, documenti, pratiche aperte e documenti da verificare.

### Nuovo Cliente

Consente:

- inserimento manuale;
- compilazione automatica da visura/report PDF;
- estrazione di ragione sociale, P.IVA, codice fiscale, PEC, email, ATECO, sede e legale rappresentante quando presenti nel documento.

### Carica Documenti

Carica uno o più file. Il sistema:

1. calcola l'hash anti-duplicato;
2. legge testo/OCR;
3. riconosce la tipologia documento;
4. prova ad agganciare il documento al cliente;
5. rinomina il file;
6. salva nella cartella cliente/mese;
7. se non riconosce il cliente, salva nella coda non riconosciuti.

Formato nome file generato:

```text
cliente_tipo_documento_gg-mm-aaaa_hash.pdf
```

Esempio:

```text
pelcom_srl_visura_camerale_03-07-2026_a1b2c3d4.pdf
```

### Elenco Clienti

Scheda cliente con anagrafica, documenti e pratiche collegate.

### Ricerca Totale

Ricerca full-text nel contenuto OCR e nei metadati del documento tramite SQLite FTS5.

### Workflow Pratiche

Crea pratiche con stato, priorità, importo, banca, scadenza e checklist automatica.

Tipologie incluse:

- Finanziamento Bancario;
- MCC / Garanzia Pubblica;
- Analisi Centrale Rischi;
- Business Plan;
- Archivio Generale.

### Documenti Mancanti

Per ogni pratica verifica se sono presenti i documenti obbligatori.

### Report PDF

Genera PDF con:

- anagrafica cliente;
- riepilogo documenti;
- elenco pratiche;
- checklist documenti mancanti;
- footer FinancePlus.

### Coda Non Riconosciuti

Permette di assegnare manualmente al cliente corretto i documenti che l'AI non ha riconosciuto con certezza.

### Impostazioni Storage

Modalità previste:

- Locale;
- Server locale / NAS;
- Google Drive predisposto;
- pCloud API predisposto.

La copia primaria resta sempre locale nella cartella `financeplus_archive_data`.

---

## 6. Pubblicazione GitHub

1. Crea un repository GitHub.
2. Carica tutti i file della cartella.
3. Non caricare `financeplus_archive_data/` se contiene dati reali.
4. Non caricare `.streamlit/secrets.toml`.

Comandi:

```bash
git init
git add .
git commit -m "Prima versione FinancePlus Archive AI"
git branch -M main
git remote add origin https://github.com/UTENTE/REPOSITORY.git
git push -u origin main
```

---

## 7. Deploy Streamlit Cloud

1. Vai su Streamlit Cloud.
2. Collega il repository GitHub.
3. Main file: `app.py`.
4. Python: 3.11 o superiore.
5. Deploy.

Nota: su Streamlit Cloud lo storage locale è temporaneo. Per uso produttivo serve collegare Google Drive, pCloud o database/storage esterno.

---

## 8. Google Drive / pCloud

Nel file `app.py` è già presente il punto tecnico da cui agganciare la sincronizzazione:

```python
sync_storage_if_enabled(path, client_name, doc_type)
```

Per uso aziendale reale conviene una di queste soluzioni:

- Google Drive API con Service Account e cartella condivisa;
- pCloud tramite OAuth/API o proxy personale;
- server locale/NAS mappato come disco;
- PostgreSQL + object storage se si vuole una versione multiutente.

---

## 9. Limiti della versione base

Questa versione è pronta come base operativa ma non sostituisce ancora un DMS enterprise completo. Per produzione avanzata andrebbero aggiunti:

- login utenti e ruoli;
- backup automatico pianificato;
- audit trail firmato;
- OCR cloud premium per scansioni difficili;
- classificazione AI con modello LLM collegato;
- firma digitale e conservazione sostitutiva;
- integrazione Gmail/PEC diretta;
- database PostgreSQL per multiutente.

---

## 10. Comando principale

```bash
streamlit run app.py
```
