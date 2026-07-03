from __future__ import annotations

from pathlib import Path
from dataclasses import dataclass
import os

APP_NAME = "FinancePlus Archive AI IDP"
APP_VERSION = "2.0.0"

DOCUMENT_TYPES = [
    "Visura",
    "Bilancio",
    "Centrale Rischi",
    "DURC",
    "Documento identita",
    "Contratto",
    "Fattura",
    "Estratto conto",
    "Preventivo",
    "Business plan",
    "Report bancario",
    "Dichiarazione fiscale",
    "Altro",
]

MONTHS_IT = [
    "gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno",
    "luglio", "agosto", "settembre", "ottobre", "novembre", "dicembre"
]

DEFAULT_ALLOWED_SENDERS = [
    "elibetty731@gmail.com",
    "Valentinaboratto82@gmail.com",
    "stefano.faraone@eurofintechsrl.it",
    "praticheBS@proton.me",
    "sergio.pedolazzi@katudi.it",
    "paolo.baldinelli@katudi.it",
    "pratiche@katudi.it",
    "niccolo.sovico@ener2crowd.com",
]

@dataclass
class AppPaths:
    root: Path
    data: Path
    db: Path
    archive: Path
    verify: Path
    temp: Path
    backup: Path
    reports: Path

    @classmethod
    def build(cls, root: str | Path | None = None) -> "AppPaths":
        base = Path(root or os.environ.get("FINANCEPLUS_HOME") or Path.cwd()).resolve()
        data = base / "data"
        obj = cls(
            root=base,
            data=data,
            db=data / "financeplus_archive_ai.db",
            archive=data / "archivio_clienti",
            verify=data / "da_verificare",
            temp=data / "temp",
            backup=data / "backup",
            reports=base / "reports",
        )
        for p in [obj.data, obj.archive, obj.verify, obj.temp, obj.backup, obj.reports]:
            p.mkdir(parents=True, exist_ok=True)
        return obj
