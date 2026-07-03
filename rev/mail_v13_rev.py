#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FinancePlus Mail Downloader v13 SUPER UNICO REVISIONATO

REVISIONE FINANCEPLUS ARCHIVE AI IDP 2.0
Questo file è stato revisionato per adottare il nuovo motore comune:

- OCR locale/cloud predisposto;
- IDP per classificazione automatica;
- estrazione metadati per Visura, Bilancio, CR, DURC, Documento identità,
  Contratto, Fattura, Estratto conto, Preventivo, Business plan, Report bancario,
  Dichiarazione fiscale;
- priorità a Ragione sociale e P.IVA;
- cartella cliente automatica per mese e categoria;
- anti-duplicati SHA256;
- coda documenti da verificare;
- apprendimento continuo da documenti confermati e correzioni manuali;
- SQLite, ricerca full-text, report PDF, export Excel/CSV, backup, utenti e API.

Avvio consigliato:
    streamlit run app.py

Avvio da questo file:
    python FinancePlus_Mail_Downloader_v13_SUPER_UNICO_REVISIONATO.py
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    app = root / "app.py"
    if not app.exists():
        raise SystemExit("app.py non trovato. Mantieni questo file dentro revised_files/ del progetto.")
    subprocess.run([sys.executable, "-m", "streamlit", "run", str(app)], check=False)


if __name__ == "__main__":
    main()
