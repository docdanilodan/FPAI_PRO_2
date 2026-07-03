from __future__ import annotations

import base64
import hashlib
import hmac
import os
from pathlib import Path

from .db import execute, query_one
from .utils import now_iso

def hash_password(password: str) -> str:
    salt = os.urandom(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 160_000)
    return base64.b64encode(salt + dk).decode("ascii")

def verify_password(password: str, stored: str) -> bool:
    try:
        raw = base64.b64decode(stored.encode("ascii"))
        salt, old = raw[:16], raw[16:]
        new = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 160_000)
        return hmac.compare_digest(old, new)
    except Exception:
        return False

def ensure_default_admin(db_path: str | Path) -> None:
    row = query_one(db_path, "SELECT id FROM users LIMIT 1")
    if not row:
        execute(
            db_path,
            "INSERT INTO users(username,password_hash,role,active,created_at) VALUES(?,?,?,?,?)",
            ("admin", hash_password("admin123"), "admin", 1, now_iso())
        )

def authenticate(db_path: str | Path, username: str, password: str) -> dict | None:
    user = query_one(db_path, "SELECT * FROM users WHERE username=? AND active=1", (username,))
    if user and verify_password(password, user["password_hash"]):
        return {"id": user["id"], "username": user["username"], "role": user["role"]}
    return None

def create_user(db_path: str | Path, username: str, password: str, role: str = "user") -> None:
    execute(
        db_path,
        "INSERT INTO users(username,password_hash,role,active,created_at) VALUES(?,?,?,?,?)",
        (username.strip(), hash_password(password), role, 1, now_iso())
    )

def is_admin(user: dict | None) -> bool:
    return bool(user and user.get("role") == "admin")
