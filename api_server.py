from __future__ import annotations

from pathlib import Path
import shutil
from tempfile import NamedTemporaryFile

from fastapi import FastAPI, UploadFile, File, Query
from fastapi.responses import JSONResponse

from financeplus_idp.config import AppPaths, APP_NAME, APP_VERSION
from financeplus_idp.db import init_db, query_one
from financeplus_idp.security import ensure_default_admin
from financeplus_idp.archive import process_document, search_documents

ROOT = Path(__file__).resolve().parent
PATHS = AppPaths.build(ROOT)
init_db(PATHS.db)
ensure_default_admin(PATHS.db)

app = FastAPI(title=APP_NAME, version=APP_VERSION)

@app.get("/status")
def status():
    return {
        "app": APP_NAME,
        "version": APP_VERSION,
        "clients": query_one(PATHS.db, "SELECT COUNT(*) AS n FROM clients")["n"],
        "documents": query_one(PATHS.db, "SELECT COUNT(*) AS n FROM documents")["n"],
        "queue": query_one(PATHS.db, "SELECT COUNT(*) AS n FROM documents WHERE status='da_verificare'")["n"],
    }

@app.get("/documents")
def documents(q: str = "", status: str = "Tutti", doc_type: str = "Tutti", limit: int = Query(100, le=1000)):
    return search_documents(PATHS.db, query=q, status=status, doc_type=doc_type, limit=limit)

@app.post("/upload")
async def upload(file: UploadFile = File(...), use_ocr: bool = True, force_review: bool = False):
    suffix = Path(file.filename or "documento.bin").suffix
    tmp = PATHS.temp / (file.filename or f"upload{suffix}")
    with open(tmp, "wb") as f:
        shutil.copyfileobj(file.file, f)
    res = process_document(PATHS, tmp, use_local_ocr=use_ocr, force_review=force_review)
    # JSON serializzabile
    if "classification" in res:
        c = res["classification"]
        res["classification"] = getattr(c, "__dict__", str(c))
    return JSONResponse(res)
