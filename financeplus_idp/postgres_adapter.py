from __future__ import annotations

"""
Predisposizione PostgreSQL.

La web app usa SQLite per funzionare subito in locale.
Per PostgreSQL si può migrare mantenendo invariati i moduli applicativi:
- sostituire le funzioni DB con SQLAlchemy/psycopg;
- impostare DATABASE_URL=postgresql+psycopg://user:password@host:5432/dbname;
- mantenere le stesse tabelle: users, clients, documents, training_examples,
  corrections, activity_log, settings.

Questo adapter è volutamente non invasivo: evita di imporre PostgreSQL a chi usa
l'app offline.
"""

import os

def get_database_url() -> str | None:
    return os.environ.get("DATABASE_URL")

def postgres_enabled() -> bool:
    return bool(get_database_url())

def migration_notes() -> str:
    return (
        "SQLite è attivo di default. Per PostgreSQL configurare DATABASE_URL e "
        "sostituire financeplus_idp.db con un layer SQLAlchemy/psycopg equivalente."
    )
