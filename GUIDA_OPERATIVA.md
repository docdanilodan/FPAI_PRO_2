# Guida operativa essenziale

## 1. Avvio

Esegui:

```bash
pip install -r requirements.txt
streamlit run app.py
```

Poi entra con `admin / admin123`.

## 2. Importa documenti

Vai in **Importa e cataloga**, carica PDF o immagini e clicca **Cataloga documenti**.

Il sistema:
1. legge il testo;
2. applica OCR se serve;
3. riconosce P.IVA, CF, ragione sociale, date, importi, amministratore, ATECO;
4. classifica il documento;
5. crea il cliente se non esiste;
6. rinomina e salva nella cartella corretta;
7. registra tutto in SQLite;
8. salva esempi di apprendimento.

## 3. Coda da verificare

Se la confidenza è bassa, il file entra in **Coda da verificare**.

Correggi:
- ragione sociale;
- P.IVA;
- categoria documento.

Quando salvi, il sistema impara e userà la regola nei prossimi documenti simili.

## 4. Ricerca

Vai in **Documenti e ricerca** e cerca:
- nome cliente;
- P.IVA;
- parole dentro il PDF;
- categoria documento;
- testo OCR.

## 5. Report ed export

Da **Report ed export** generi:
- PDF attività;
- Excel completo;
- CSV documenti.

## 6. Backup

Da **Backup cloud/locale** crei ZIP completo.
Puoi copiare su server locale oppure inviare a Google Drive con rclone o pCloud con WebDAV.

## 7. Permessi utenti

Da **Utenti e permessi** crea utenti `admin` o `user`.
