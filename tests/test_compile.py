import py_compile
from pathlib import Path

root = Path(__file__).resolve().parents[1]
for path in [root / "app.py", root / "api_server.py", *list((root / "financeplus_idp").glob("*.py"))]:
    py_compile.compile(str(path), doraise=True)
