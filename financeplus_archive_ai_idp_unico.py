#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FinancePlus Archive AI IDP - file unico di avvio Streamlit.

Questo file avvia la web app principale inclusa nella cartella.
Per la versione modulare completa usare: streamlit run app.py
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

def main() -> None:
    root = Path(__file__).resolve().parent
    app = root / "app.py"
    if not app.exists():
        raise SystemExit("app.py non trovato nella stessa cartella.")
    subprocess.run([sys.executable, "-m", "streamlit", "run", str(app)], check=False)

if __name__ == "__main__":
    main()
