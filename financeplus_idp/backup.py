from __future__ import annotations

from pathlib import Path
import os
import zipfile
import shutil
from datetime import datetime

from .db import log_event

def create_local_backup(paths) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = paths.backup / f"financeplus_archive_backup_{stamp}.zip"
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for base in [paths.data, paths.reports]:
            if not base.exists():
                continue
            for p in base.rglob("*"):
                if p.is_file() and p != out:
                    z.write(p, p.relative_to(paths.root))
    log_event(paths.db, "BACKUP_LOCALE", f"Backup creato: {out.name}", data={"path": str(out)})
    return out

def copy_backup_to_folder(backup_path: str | Path, destination: str | Path) -> Path:
    dest = Path(destination)
    dest.mkdir(parents=True, exist_ok=True)
    return shutil.copy2(backup_path, dest / Path(backup_path).name)

def upload_pcloud_webdav(backup_path: str | Path, webdav_url: str, username: str, password: str) -> dict:
    """
    Predisposizione pCloud WebDAV.
    Richiede requests e credenziali WebDAV. Non viene eseguita se url/credenziali mancano.
    """
    if not webdav_url or not username or not password:
        return {"ok": False, "message": "Credenziali pCloud WebDAV mancanti."}
    try:
        import requests
        url = webdav_url.rstrip("/") + "/" + Path(backup_path).name
        with open(backup_path, "rb") as f:
            r = requests.put(url, data=f, auth=(username, password), timeout=120)
        return {"ok": r.status_code in (200, 201, 204), "status_code": r.status_code, "message": r.text[:300]}
    except Exception as e:
        return {"ok": False, "message": str(e)}

def rclone_copy_to_google_drive(backup_path: str | Path, remote: str = "gdrive:FinancePlus_Backup") -> dict:
    """
    Predisposizione Google Drive tramite rclone.
    Configurare prima: rclone config
    """
    import subprocess
    try:
        p = subprocess.run(["rclone", "copy", str(backup_path), remote, "-P"], capture_output=True, text=True, timeout=600)
        return {"ok": p.returncode == 0, "stdout": p.stdout[-1000:], "stderr": p.stderr[-1000:]}
    except FileNotFoundError:
        return {"ok": False, "message": "rclone non installato."}
    except Exception as e:
        return {"ok": False, "message": str(e)}
