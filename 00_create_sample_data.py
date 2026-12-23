# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl", "pymupdf", "reportlab"]
# ///
"""Step 0: create the synthetic tender in sample_data/ from the plan in sample_source/.

Only needed to change or rebuild the sample data; sample_data/ is already in the repository.
For a real tender, skip this step: the suppliers' files take the place of its output.

Reads
  sample_source/Testdaten.xlsx
      «Kriterien»   criteria, checkpoints, scoring rules (copied unchanged to the workbook)
      «Anbieter»    per supplier: name, town, title of the company profile, the persons
                    offered for S2/S3/S4, and which level's CV is delivered as a scan
      «Antworten»   per supplier and index: the answer in the supplier's Excel; «Unsicher» = ja
                    marks a case that is open to interpretation
      «Prüfpunkte»  the plan: per supplier, index and checkpoint whether it is met, where the
                    evidence is (Excel, CV, Firmenprofil) and the quote or a remark
  sample_source/dokumente/*.md   company profiles and CVs, one Markdown file per PDF

Writes
  sample_data/suppliers/<Firma>.xlsx     sheets «Antworten» and «Angaben»
  sample_data/suppliers/<Firma> - *.pdf  every Markdown file as PDF; the CVs listed under
                                         «Gescannt» become image-only PDFs, like a scan
  sample_data/Zusammenfuehrung_und_Bewertung.xlsx
      «Kriterien» and «Soll_Bewertung» (the answer key). The points in the answer key are
      computed from «Prüfpunkte» with the rule in «Kriterien», the same rule step 2 uses.

The workbook is written new, so sheets added by steps 1 and 3 are removed; run step 1 again.

Run:  uv run 00_create_sample_data.py
"""

import argparse
import re
from collections import defaultdict
from pathlib import Path

import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from rules import parse_rule, points_for

HERE = Path(__file__).resolve().parent
WORKBOOK_NAME = "Zusammenfuehrung_und_Bewertung.xlsx"
SCAN_DPI = 110

HEAD = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


# ---------- read the source ----------

def rows(ws):
    head = [c.value for c in ws[1]]
    return [dict(zip(head, r)) for r in ws.iter_rows(min_row=2, values_only=True) if any(v is not None for v in r)]


def read_source(path):
    wb = load_workbook(path)
    kriterien = [list(r) for r in wb["Kriterien"].iter_rows(values_only=True)]
    anbieter = rows(wb["Anbieter"])
    antworten = defaultdict(dict)
    unsicher = set()
    for r in rows(wb["Antworten"]):
        antworten[r["Firma"]][r["Index"]] = "" if r["Antwort"] is None else r["Antwort"]
        if (r["Unsicher"] or "").strip().lower() == "ja":
            unsicher.add((r["Firma"], r["Index"]))
    pruefpunkte = defaultdict(list)   # (Firma, Index) -> [(id, met, Quelle, Beleg)], in sheet order
    for r in rows(wb["Prüfpunkte"]):
        pruefpunkte[(r["Firma"], r["Index"])].append(
            (r["Prüfpunkt"], r["Erfüllt"] == "ja", r["Quelle"] or "", r["Beleg / Bemerkung"] or ""))
    return kriterien, anbieter, antworten, unsicher, pruefpunkte


# ---------- PDFs ----------

def inline(text):
    # Markdown **bold** and *italic* to ReportLab markup
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    return re.sub(r"\*(.+?)\*", r"<i>\1</i>", text)


def markdown_to_pdf(md_path, pdf_path):
    # Supports what the sample documents use: # title, ## heading, paragraphs, - bullets, | tables |
    ss = getSampleStyleSheet()
    body = ss["BodyText"]
    bullet = ParagraphStyle("bullet", parent=body, leftIndent=12, bulletIndent=2)
    flow, table = [], []

    def end_table():
        if table:
            t = Table([[Paragraph(f"<b>{a}</b>", body), Paragraph(b, body)] for a, b in table],
                      colWidths=[4.5 * cm, 12 * cm])
            t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.3, colors.grey),
                                   ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EEF2F8")),
                                   ("VALIGN", (0, 0), (-1, -1), "TOP")]))
            flow.extend([t, Spacer(1, 6)])
            table.clear()

    for line in md_path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line.startswith("|"):
            cells = [inline(c.strip()) for c in line.strip("|").split("|")]
            if not all(set(c) <= set("-: ") for c in cells):   # skip the |---|---| line
                table.append(cells)
            continue
        end_table()
        if not line:
            continue
        if line.startswith("## "):
            flow.append(Paragraph(inline(line[3:]), ss["Heading2"]))
        elif line.startswith("# "):
            flow.extend([Paragraph(inline(line[2:]), ss["Title"]), Spacer(1, 6)])
        elif line.startswith("- "):
            flow.append(Paragraph(inline(line[2:]), bullet, bulletText="•"))
        else:
            flow.append(Paragraph(inline(line), body))
    end_table()
    SimpleDocTemplate(str(pdf_path), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
                      topMargin=2 * cm).build(flow)


def make_scan(pdf_path):
    # Replace a text PDF by grey page images without a text layer, like a scanned document
    with pymupdf.open(pdf_path) as src, pymupdf.open() as out:
        for page in src:
            pix = page.get_pixmap(dpi=SCAN_DPI, colorspace=pymupdf.csGRAY)
            new = out.new_page(width=page.rect.width, height=page.rect.height)
            new.insert_image(new.rect, stream=pix.tobytes("jpeg"))
        out.save(pdf_path.with_suffix(".tmp"))
    pdf_path.with_suffix(".tmp").replace(pdf_path)


# ---------- Excel ----------

def style(ws, widths):
    for col, w in zip("ABCDEFGH", widths):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows():
        for c in row:
            c.alignment, c.border = WRAP, BOX
    for c in ws[1]:
        c.font, c.fill = Font(bold=True), HEAD
    ws.freeze_panes = "A2"


def supplier_excel(path, a, kriterien, antworten, beilagen):
    wb = Workbook()
    ws = wb.active
    ws.title = "Antworten"
    ws.append(["Nr", "Bereich", "Kriterium", "Antwort"])
    for nr, bereich, kriterium, *_ in kriterien[1:]:
        ws.append([nr, bereich, kriterium, antworten[nr]])
    style(ws, [6, 10, 60, 90])
    ws.freeze_panes = None
    info = wb.create_sheet("Angaben")
    info.append(("Firma", a["Firma"]))
    info.append(("Ort", a["Ort"]))
    for st in ("S2", "S3", "S4"):
        info.append((f"Person {st}", a[f"Person {st}"]))
    info.append(("Beilagen", "; ".join(beilagen)))
    info.column_dimensions["A"].width = 20
    info.column_dimensions["B"].width = 90
    for c in info["A"]:
        c.font = Font(bold=True)
    wb.save(path)


def begruendung(checkpoints):
    out = []
    for cid, met, quelle, beleg in checkpoints:
        if met:
            out.append(f"{cid} erfüllt: {beleg} ({quelle})" if ";" in beleg else f"{cid} erfüllt: «{beleg}» ({quelle})")
        else:
            out.append(f"{cid} nicht erfüllt" + (f": {beleg}" if beleg else ""))
    return "\n".join(out)


def formula_points(formula, value):
    # "=IF([4.1]>=10,10,IF([4.1]>=6,7,...))" -> the points Excel will calculate for this value
    for threshold, points in re.findall(r">=(\d+),(\d+)", formula):
        if value >= int(threshold):
            return int(points)
    return 0


def answer_key_rows(firma, kriterien, antworten, unsicher, pruefpunkte):
    kontext_for = {str(r[7]): r[0] for r in kriterien[1:] if r[7]}
    out = []
    for nr, _, _, _, art, formel, regel, _ in kriterien[1:]:
        if art == "Kontext":
            out.append([firma, nr, "–", f"Kontext für Index {kontext_for.get(str(nr), '?')}, wird nicht bewertet.", ""])
        elif art == "Überschrift":
            out.append([firma, nr, "–", "Überschrift, keine eigene Bewertung.", ""])
        elif art == "Excel-Formel":
            n = antworten[nr]
            out.append([firma, nr, formula_points(formel, n),
                        f"Excel-Formel, keine KI: {n} Personen. Nur zur Kontrolle der Formel.", ""])
        else:
            cps = pruefpunkte[(firma, nr)]
            met = {cid for cid, ok, *_ in cps if ok}
            out.append([firma, nr, points_for(parse_rule(regel), met), begruendung(cps),
                        "ja" if (firma, nr) in unsicher else "",
                        " ".join(f"{cid}={'ja' if ok else 'nein'}" for cid, ok, *_ in cps)])
    return out


def answer_key_workbook(path, kriterien, soll_rows):
    wb = Workbook()
    k = wb.active
    k.title = "Kriterien"
    for r in kriterien:
        k.append(r)
    sk = wb.create_sheet("Soll_Bewertung")
    sk.append(["Schlüssel", "Firma", "Index", "Soll-Punkte", "Soll-Begründung", "Unsicher", "Soll-Prüfpunkte"])
    for i, r in enumerate(soll_rows, start=2):
        sk.append([f'=B{i}&"|"&C{i}'] + r)
    style(k, [7, 10, 55, 90, 14, 60, 40, 12])
    style(sk, [34, 28, 7, 11, 100, 9, 40])
    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("--source", default=str(HERE / "sample_source"))
    ap.add_argument("--out", default=str(HERE / "sample_data"))
    args = ap.parse_args()
    source, out = Path(args.source), Path(args.out)
    docs, suppliers = source / "dokumente", out / "suppliers"
    suppliers.mkdir(parents=True, exist_ok=True)
    for f in suppliers.iterdir():
        if f.suffix in (".xlsx", ".pdf"):
            f.unlink()

    kriterien, anbieter, antworten, unsicher, pruefpunkte = read_source(source / "Testdaten.xlsx")
    soll_rows = []
    for a in anbieter:
        firma = a["Firma"]
        profil = f"{firma} - {a['Titel Firmenprofil']}.pdf"
        cvs = {st: f"{firma} - CV {a[f'Person {st}']}.pdf" for st in ("S2", "S3", "S4")}
        gescannt = {s.strip() for s in (a["Gescannt (Stufe)"] or "").split(",") if s.strip()}
        for name in [profil, *cvs.values()]:
            markdown_to_pdf(docs / name.replace(".pdf", ".md"), suppliers / name)
        for st in gescannt:
            make_scan(suppliers / cvs[st])
        supplier_excel(suppliers / f"{firma}.xlsx", a, kriterien, antworten[firma], [profil, *cvs.values()])
        soll_rows += answer_key_rows(firma, kriterien, antworten[firma], unsicher, pruefpunkte)
        print(f"  {firma}: Excel, Firmenprofil, 3 CVs" + (f" (gescannt: {', '.join(sorted(gescannt))})" if gescannt else ""))
    answer_key_workbook(out / WORKBOOK_NAME, kriterien, soll_rows)
    print(f"\nWritten: {len(anbieter)} suppliers in {suppliers}, answer key in {out / WORKBOOK_NAME}")
    print("Next: uv run 01_prepare_data.py")


if __name__ == "__main__":
    main()
