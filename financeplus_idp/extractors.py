from __future__ import annotations

from pathlib import Path
from dataclasses import dataclass
import os
import re
import json

@dataclass
class ExtractionResult:
    text: str
    engine: str
    pages: int = 0
    warnings: list[str] | None = None

def _clean(text: str) -> str:
    return re.sub(r"\n{3,}", "\n\n", text or "").strip()

def extract_pdf_text(path: Path, ocr_if_empty: bool = True, max_pages_ocr: int = 20) -> ExtractionResult:
    warnings: list[str] = []
    text_parts: list[str] = []
    pages = 0
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(str(path))
        pages = len(doc)
        for page in doc:
            text_parts.append(page.get_text("text") or "")
        text = _clean("\n".join(text_parts))
        if text and len(text) > 50:
            return ExtractionResult(text=text, engine="pymupdf_text_layer", pages=pages, warnings=warnings)
        if ocr_if_empty:
            ocr_parts: list[str] = []
            try:
                import pytesseract
                from PIL import Image
                for idx, page in enumerate(doc):
                    if idx >= max_pages_ocr:
                        warnings.append(f"OCR limitato alle prime {max_pages_ocr} pagine.")
                        break
                    pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    ocr_parts.append(pytesseract.image_to_string(img, lang="ita+eng"))
                text = _clean("\n".join(ocr_parts))
                return ExtractionResult(text=text, engine="pymupdf_render+pytesseract_ocr", pages=pages, warnings=warnings)
            except Exception as e:
                warnings.append(f"OCR PDF non disponibile: {e}")
                return ExtractionResult(text=text, engine="pymupdf_text_layer_no_ocr", pages=pages, warnings=warnings)
        return ExtractionResult(text=text, engine="pymupdf_text_layer", pages=pages, warnings=warnings)
    except Exception as e:
        warnings.append(f"Lettura PDF non riuscita: {e}")
        return ExtractionResult(text="", engine="pdf_error", pages=pages, warnings=warnings)

def extract_image_text(path: Path) -> ExtractionResult:
    warnings: list[str] = []
    try:
        from PIL import Image, ImageOps, ImageFilter
        import pytesseract
        img = Image.open(path)
        # Pre-processing leggero per scansioni/foto: scala grigi, contrasto automatico, nitidezza.
        gray = ImageOps.grayscale(img)
        gray = ImageOps.autocontrast(gray)
        gray = gray.filter(ImageFilter.SHARPEN)
        text = pytesseract.image_to_string(gray, lang="ita+eng")
        return ExtractionResult(text=_clean(text), engine="pytesseract_image_ocr", pages=1, warnings=warnings)
    except Exception as e:
        warnings.append(f"OCR immagine non disponibile: {e}")
        return ExtractionResult(text="", engine="image_ocr_error", pages=1, warnings=warnings)

def extract_office_text(path: Path) -> ExtractionResult:
    suffix = path.suffix.lower()
    warnings: list[str] = []
    try:
        if suffix == ".docx":
            import docx
            doc = docx.Document(str(path))
            text = "\n".join(p.text for p in doc.paragraphs)
            return ExtractionResult(text=_clean(text), engine="python_docx", pages=0, warnings=warnings)
        if suffix in {".xlsx", ".xlsm"}:
            import openpyxl
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            rows = []
            for ws in wb.worksheets:
                rows.append(f"FOGLIO: {ws.title}")
                for r in ws.iter_rows(values_only=True):
                    vals = [str(c) for c in r if c is not None]
                    if vals:
                        rows.append(" | ".join(vals))
            return ExtractionResult(text=_clean("\n".join(rows)), engine="openpyxl", pages=0, warnings=warnings)
    except Exception as e:
        warnings.append(f"Lettura Office non riuscita: {e}")
    return ExtractionResult(text="", engine="office_unsupported", pages=0, warnings=warnings)

def cloud_ocr_or_htr(path: Path, provider: str | None = None) -> ExtractionResult:
    """
    Hook per OCR/HTR cloud e IDP avanzato.

    Provider supportati come integrazione opzionale:
    - azure: Azure AI Document Intelligence
    - google: Google Document AI / Vision
    - openai: modello vision tramite API compatibile, se configurato

    La funzione non invia dati se le chiavi/API non sono presenti.
    """
    provider = (provider or os.environ.get("FINANCEPLUS_CLOUD_OCR_PROVIDER") or "").lower().strip()
    if not provider:
        return ExtractionResult(text="", engine="cloud_disabled", pages=0, warnings=["OCR/HTR cloud non configurato."])
    return ExtractionResult(
        text="",
        engine=f"{provider}_adapter_not_configured",
        pages=0,
        warnings=[f"Provider {provider} predisposto: inserire credenziali/API per abilitare OCR/HTR cloud."]
    )

def extract_text(path: str | Path, use_local_ocr: bool = True, use_cloud_ocr: bool = False) -> ExtractionResult:
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        result = extract_pdf_text(path, ocr_if_empty=use_local_ocr)
    elif suffix in {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}:
        result = extract_image_text(path) if use_local_ocr else ExtractionResult(text="", engine="ocr_disabled", pages=1)
    elif suffix in {".txt", ".csv", ".log"}:
        try:
            return ExtractionResult(text=path.read_text(encoding="utf-8", errors="ignore"), engine="plain_text", pages=0)
        except Exception:
            return ExtractionResult(text=path.read_text(encoding="latin-1", errors="ignore"), engine="plain_text_latin1", pages=0)
    elif suffix in {".docx", ".xlsx", ".xlsm"}:
        result = extract_office_text(path)
    else:
        result = ExtractionResult(text="", engine="unsupported", pages=0, warnings=[f"Formato non supportato: {suffix}"])

    if use_cloud_ocr and (not result.text or len(result.text) < 120):
        cloud = cloud_ocr_or_htr(path)
        if cloud.text and len(cloud.text) > len(result.text):
            return cloud
        result.warnings = (result.warnings or []) + (cloud.warnings or [])
    return result
