from __future__ import annotations

from pathlib import Path
import csv
import json
from datetime import datetime

from .db import query_all, query_one
from .utils import now_iso, human_bytes

def export_csv(db_path: str | Path, out_path: str | Path, table: str) -> Path:
    allowed = {"clients", "documents", "activity_log", "training_examples", "corrections"}
    if table not in allowed:
        raise ValueError("Tabella non esportabile")
    rows = query_all(db_path, f"SELECT * FROM {table}")
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8-sig") as f:
        if rows:
            writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            writer.writeheader()
            writer.writerows(rows)
        else:
            f.write("")
    return out

def export_excel(db_path: str | Path, out_path: str | Path) -> Path:
    import pandas as pd
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    tables = ["clients", "documents", "activity_log", "training_examples", "corrections"]
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        for t in tables:
            rows = query_all(db_path, f"SELECT * FROM {t}")
            pd.DataFrame(rows).to_excel(writer, sheet_name=t[:31], index=False)
    return out

def activity_pdf(db_path: str | Path, out_path: str | Path) -> Path:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(out), pagesize=A4, rightMargin=1.2*cm, leftMargin=1.2*cm, topMargin=1.2*cm, bottomMargin=1.2*cm)
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph("FinancePlus Archive AI IDP - Report attività", styles["Title"]))
    story.append(Paragraph(f"Generato il {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles["Normal"]))
    story.append(Spacer(1, 0.4*cm))

    metrics = {
        "Clienti": query_one(db_path, "SELECT COUNT(*) AS n FROM clients")["n"],
        "Documenti": query_one(db_path, "SELECT COUNT(*) AS n FROM documents")["n"],
        "Archiviati": query_one(db_path, "SELECT COUNT(*) AS n FROM documents WHERE status='archiviato'")["n"],
        "Da verificare": query_one(db_path, "SELECT COUNT(*) AS n FROM documents WHERE status='da_verificare'")["n"],
        "Esempi apprendimento": query_one(db_path, "SELECT COUNT(*) AS n FROM training_examples")["n"],
    }
    data = [["Indicatore", "Valore"]] + [[k, str(v)] for k, v in metrics.items()]
    tbl = Table(data, colWidths=[8*cm, 6*cm])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#123B63")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("GRID", (0,0), (-1,-1), 0.3, colors.grey),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F3F6FA")]),
    ]))
    story.append(tbl)
    story.append(Spacer(1, 0.5*cm))

    rows = query_all(db_path, "SELECT created_at, action, message, level FROM activity_log ORDER BY id DESC LIMIT 40")
    log_data = [["Data", "Azione", "Messaggio", "Livello"]]
    for r in rows:
        log_data.append([r.get("created_at",""), r.get("action",""), (r.get("message","") or "")[:80], r.get("level","")])
    if len(log_data) > 1:
        tbl2 = Table(log_data, colWidths=[3.2*cm, 3.2*cm, 8.2*cm, 2*cm])
        tbl2.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#8A5A2B")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("GRID", (0,0), (-1,-1), 0.25, colors.grey),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 7),
            ("VALIGN", (0,0), (-1,-1), "TOP"),
        ]))
        story.append(Paragraph("Ultime attività", styles["Heading2"]))
        story.append(tbl2)
    doc.build(story)
    return out
