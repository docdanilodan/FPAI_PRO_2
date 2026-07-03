# File distinti revisionati

Questa cartella contiene i file revisionati collegati al nuovo motore unico `FinancePlus Archive AI IDP`.

## Logica adottata

Invece di mantenere più programmi scollegati e duplicare codice, ogni file revisionato avvia la stessa web app professionale `app.py`, che contiene tutte le funzioni richieste:

- OCR PDF e immagini;
- predisposizione OCR/HTR cloud;
- classificazione IDP;
- estrazione metadati;
- riconoscimento cliente da P.IVA/CF/ragione sociale;
- archiviazione cliente/mese/categoria;
- coda da verificare;
- apprendimento continuo;
- anti-duplicati;
- dashboard, report, ricerca, backup, utenti e API.

I sorgenti originali caricati sono conservati in `legacy_originals/`.
