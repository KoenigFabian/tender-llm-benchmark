# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl", "pymupdf"]
# ///
"""Step 1: merge all supplier documents into one review sheet. No model is called.

Reads
  <kriterien>                       sheet «Kriterien»: criteria, scoring logic, who scores the row
                                    (KI / Excel-Formel / Kontext / Überschrift); for the sample
                                    tender sample_source/Testdaten.xlsx
  <data>/suppliers/<Firma>.xlsx     sheet «Antworten» (Nr | Bereich | Kriterium | Antwort) and
                                    sheet «Angaben» (Firma, Ort, Person S2, Person S3, Person S4, ...)
  <data>/suppliers/<Firma> - *.pdf  the company profile; files with " - CV " in the name are CVs,
                                    matched to a level by the person's name in «Angaben»
  <data>/Soll_Bewertung.xlsx        optional: the answer key from step 0 (or written by hand)

Writes <data>/Zusammenfuehrung.xlsx (replaced on every run), one sheet «Zusammenfuehrung»:
  Index | Kriterium | Bewertungslogik | per company: Punkte (Soll) | Begründung (Soll) |
  Antwort Anbieter (Excel) | Zusatzinformation (PDF)

- Punkte and Begründung are copied from Soll_Bewertung.xlsx (empty without it).
- Zusatzinformation holds the company profile for company rows and the CV of the person offered
  at that level for S2/S3/S4 rows.
- Rows scored by «Excel-Formel» get the formula from «Kriterien» instead, with [4.1] replaced by
  this company's answer cell of index 4.1. Counting and thresholds stay in Excel; only rows that
  need reading go to a model (step 2).
- PDF pages without a text layer (scans) are read with OCR. This needs Tesseract:
  brew install tesseract tesseract-lang                        (macOS)
  sudo apt install tesseract-ocr tesseract-ocr-deu   (Linux/WSL)

<data> is sample_data/ and <kriterien> sample_source/Testdaten.xlsx unless config.toml or
--data / --kriterien say otherwise. Keep real tender data outside the repository.

Run:  uv run 01_prepare_data.py                      (synthetic sample data)
      uv run 01_prepare_data.py --data /path/to/tender
      add --dry-run to only list what was found
"""

import argparse
import re
from pathlib import Path

import pymupdf as fitz
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import settings

CONFIG = settings.load()
OUT_NAME = "Zusammenfuehrung.xlsx"
SOLL_NAME = "Soll_Bewertung.xlsx"
SUPPLIER_DIR = None   # set from --data in main()
SHEET_OUT = "Zusammenfuehrung"

# Which PDF fills the Zusatzinformation column, per «Bereich» of the criterion
BEREICH_PDF = {"Firma": "profil", "Referenz": "profil", "S2": "S2", "S3": "S3", "S4": "S4"}

OCR_LANGUAGES = "deu+eng"     # add +fra / +ita if those Tesseract languages are installed
OCR_DPI = 300
MIN_CHARS_PER_PAGE = 30       # fewer letters/digits on a page means "no text layer", so OCR
MAX_CHARS = 32000             # Excel allows 32,767 characters per cell

HEAD = PatternFill("solid", fgColor="D9E1F2")
SOLL = PatternFill("solid", fgColor="E2EFDA")
FORMEL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
BLOCK = ["Punkte (Soll)", "Begründung (Soll)", "Antwort Anbieter (Excel)", "Zusatzinformation (PDF)"]
WIDTHS = [10, 45, 50, 70]


def clean(text) -> str:
    text = ILLEGAL_CHARACTERS_RE.sub("", str(text))
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    if len(text) > MAX_CHARS:
        text = text[: MAX_CHARS - 40] + "\n[... Text gekürzt, Excel-Zelle voll ...]"
    return text


def norm_nr(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip() if v is not None else ""


# ---------- PDF ----------

def tessdata() -> str:
    import shutil, subprocess
    if not shutil.which("tesseract"):
        return ""
    out = subprocess.run(["tesseract", "--list-langs"], capture_output=True, text=True)
    m = re.search(r'"([^"]+)"', out.stdout + out.stderr)
    return m.group(1) if m else ""


TESSDATA = None


def pdf_text(path: Path):
    # Returns (text, note). Pages without text get OCR if possible.
    global TESSDATA
    teile, ocr_seiten, leer = [], [], []
    with fitz.open(path) as doc:
        for i, page in enumerate(doc, start=1):
            t = page.get_text("text", sort=True)
            if sum(c.isalnum() for c in t) < MIN_CHARS_PER_PAGE:
                if TESSDATA is None:
                    TESSDATA = tessdata()
                if TESSDATA:
                    pix = page.get_pixmap(dpi=OCR_DPI)
                    with fitz.open("pdf", pix.pdfocr_tobytes(language=OCR_LANGUAGES, tessdata=TESSDATA)) as o:
                        t = o[0].get_text("text", sort=True)
                    ocr_seiten.append(i)
                else:
                    leer.append(i)
            teile.append(f"--- Seite {i} ---\n{t}" if doc.page_count > 1 else t)
    note = []
    if ocr_seiten:
        note.append(f"OCR auf Seite {', '.join(map(str, ocr_seiten))}")
    if leer:
        note.append(f"OHNE TEXT: Seite {', '.join(map(str, leer))} (Tesseract fehlt, siehe Docstring)")
    return "\n".join(teile), "; ".join(note)


# ---------- suppliers ----------

def read_supplier(xlsx: Path) -> dict:
    wb = load_workbook(xlsx, data_only=True)
    if "Antworten" not in wb.sheetnames:
        raise SystemExit(f"{xlsx.name}: sheet «Antworten» missing")
    angaben = {}
    if "Angaben" in wb.sheetnames:
        for k, v in wb["Angaben"].iter_rows(min_row=1, max_col=2, values_only=True):
            if k:
                angaben[str(k).strip()] = "" if v is None else str(v).strip()
    firma = angaben.get("Firma") or xlsx.stem
    antworten = {}
    for row in wb["Antworten"].iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            v = row[3]
            antworten[norm_nr(row[0])] = v if isinstance(v, (int, float)) else ("" if v is None else str(v).strip())
    # PDFs: every PDF in the folder whose name starts with the Excel file name
    pdfs = {"profil": [], "cv": []}
    for p in sorted(SUPPLIER_DIR.glob(f"{xlsx.stem} - *.pdf")):
        pdfs["cv" if " - CV" in p.name else "profil"].append(p)
    # CV per level: the CV whose file name holds the person's name from «Angaben»
    for st in ("S2", "S3", "S4"):
        person = angaben.get(f"Person {st}", "")
        treffer = [p for p in pdfs["cv"] if person and person.lower() in p.name.lower()]
        pdfs[st] = treffer or (pdfs["cv"] if len(pdfs["cv"]) == 1 else [])
    return {"firma": firma, "datei": xlsx.name, "angaben": angaben, "antworten": antworten, "pdfs": pdfs}


def pdf_block(paths, cache) -> str:
    parts = []
    for p in paths:
        if p not in cache:
            text, note = pdf_text(p)
            cache[p] = (text, note)
            print(f"      {p.name}: {len(text):,} Zeichen" + (f", {note}" if note else ""))
        text, note = cache[p]
        parts.append(f"[{p.name}]" + (f" ({note})" if note else "") + "\n" + text)
    return clean("\n\n".join(parts)) if parts else ""


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--data", type=Path, default=settings.path(CONFIG, "data", "sample_data"), help="folder with suppliers/ and Soll_Bewertung.xlsx")
    ap.add_argument("--kriterien", type=Path, default=settings.path(CONFIG, "kriterien", "sample_source/Testdaten.xlsx"), help="Excel file with the sheet «Kriterien»")
    ap.add_argument("--dry-run", action="store_true", help="only list what was found, write nothing")
    args = ap.parse_args()
    dry_run = args.dry_run
    global SUPPLIER_DIR
    SUPPLIER_DIR = args.data / "suppliers"
    if not args.kriterien.exists():
        raise SystemExit(f"{args.kriterien} not found. It must hold the sheet «Kriterien».")
    kwb = load_workbook(args.kriterien, read_only=True)
    if "Kriterien" not in kwb.sheetnames:
        raise SystemExit(f"Sheet «Kriterien» missing in {args.kriterien.name}. Sheets: {kwb.sheetnames}")
    kriterien = [(norm_nr(r[0]), r[1], r[2], r[3], str(r[4] or "KI").strip(), r[5] or "")
                 for r in kwb["Kriterien"].iter_rows(min_row=2, max_col=6, values_only=True) if r[0] is not None]
    print(f"{len(kriterien)} Kriterien in «Kriterien» of {args.kriterien.name}.")
    soll = {}   # (Firma, Index) -> (points, reason)
    soll_path = args.data / SOLL_NAME
    if soll_path.exists():
        for r in load_workbook(soll_path, read_only=True)["Soll_Bewertung"].iter_rows(min_row=2, values_only=True):
            if r[0]:
                soll[(str(r[0]).strip(), norm_nr(r[1]))] = (r[2], r[3])
        print(f"Answer key: {soll_path.name}")
    else:
        print(f"No {soll_path.name}: the Soll columns stay empty.")

    files = sorted(p for p in SUPPLIER_DIR.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        raise SystemExit(f"No supplier Excel in {SUPPLIER_DIR}")
    suppliers = [read_supplier(f) for f in files]
    soll_firmen = {f for f, _ in soll}

    print(f"{len(suppliers)} Anbieter in {SUPPLIER_DIR.name}/:")
    for s in suppliers:
        fehlt = [k[0] for k in kriterien if k[4] != "Überschrift" and s["antworten"].get(k[0]) in (None, "")]
        ohne_cv = [st for st in ("S2", "S3", "S4") if not s["pdfs"][st]]
        print(f"  {s['firma']}: {len(s['antworten'])} Antworten, Profil {len(s['pdfs']['profil'])}, CV {len(s['pdfs']['cv'])}"
              + (f", kein CV für {', '.join(ohne_cv)}" if ohne_cv else "")
              + (f", leer: Index {', '.join(fehlt)}" if fehlt else "")
              + ("" if not soll or s["firma"] in soll_firmen else "  ! nicht in Soll_Bewertung"))
    if dry_run:
        print("\nDry run: nothing written.")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_OUT
    for c, h in enumerate(["Index", "Kriterium", "Bewertungslogik (wie Punkte vergeben werden)"], start=1):
        ws.cell(1, c, h)
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
    for c, w in zip("ABC", [7, 40, 50]):
        ws.column_dimensions[c].width = w

    zeile = {nr: r for r, (nr, *_) in enumerate(kriterien, start=3)}
    cache = {}
    print("\nPDFs lesen:")
    for i, s in enumerate(suppliers):
        first = 4 + 4 * i
        ws.cell(1, first, s["firma"])
        ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=first + 3)
        ws.cell(1, first).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for j, (h, w) in enumerate(zip(BLOCK, WIDTHS)):
            ws.cell(2, first + j, h)
            ws.column_dimensions[get_column_letter(first + j)].width = w
        antwort_col = get_column_letter(first + 2)
        for r, (nr, bereich, kriterium, logik, art, formel) in enumerate(kriterien, start=3):
            antwort = s["antworten"].get(nr, "")
            if art.lower().startswith("excel"):
                # [4.1] -> this company's answer cell in the row of index 4.1
                f = re.sub(r"\[([^\]]+)\]", lambda m: f"{antwort_col}{zeile[m.group(1).strip()]}", str(formel))
                ws.cell(r, first, f)
                ws.cell(r, first + 1, "Excel-Formel, keine KI (Formel aus «Kriterien»)")
            elif art == "Überschrift":
                ws.cell(r, first, "–")
            elif (s["firma"], nr) in soll:
                punkte, grund = soll[(s["firma"], nr)]
                ws.cell(r, first, punkte)
                ws.cell(r, first + 1, grund)
            ws.cell(r, first + 2, antwort if isinstance(antwort, (int, float)) else clean(antwort))
            if art.lower() in ("ki", "kontext"):
                ws.cell(r, first + 3, pdf_block(s["pdfs"][BEREICH_PDF.get(str(bereich), "profil")], cache))

    for r, (nr, bereich, kriterium, logik, art, formel) in enumerate(kriterien, start=3):
        ws.cell(r, 1, int(nr) if nr.isdigit() else nr)
        ws.cell(r, 2, kriterium)
        ws.cell(r, 3, logik)
        ws.row_dimensions[r].height = 220 if art.lower() in ("ki", "kontext") else 45
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for c in row:
            c.border = BOX
            if c.row > 2 or c.column < 4:
                c.alignment = WRAP
            if c.row <= 2:
                c.font = Font(bold=True)
                c.fill = HEAD
            elif c.column >= 4 and (c.column - 4) % 4 in (0, 1):
                art = kriterien[c.row - 3][4].lower()
                c.fill = FORMEL if art.startswith("excel") else SOLL
    ws.freeze_panes = "D3"
    wb.calculation.fullCalcOnLoad = True   # Excel calculates the head-count formulas when the file is opened
    out = args.data / OUT_NAME
    wb.save(out)
    print(f"\nWritten: {out} ({len(suppliers)} Anbieter, {len(kriterien)} Kriterien)")
    ohne_text = [p.name for p, (_, note) in cache.items() if "OHNE TEXT" in note]
    if ohne_text:
        print("\nWARNING: no text read from " + ", ".join(ohne_text)
              + ". Install Tesseract (see the top of this script) and run again,"
              " otherwise the models score these CVs as empty.")


if __name__ == "__main__":
    main()
