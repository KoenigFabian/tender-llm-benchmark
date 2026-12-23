# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Step 3: the evaluation by the model you choose, as one Excel file.

Reads a benchmark run (<results>/<date>_details.jsonl from step 2), <data>/Zusammenfuehrung.xlsx
(companies, rows, head counts), <data>/Soll_Bewertung.xlsx and the sheet «Kriterien».

Writes <results>/<date>_Bewertung_<model>.xlsx: per company the model's points, its reasoning
(each checkpoint with the quoted evidence) and the expected points from the answer key. Rows
scored by an Excel formula show the formula result for the company's head count. A last row
adds up the points per company (unweighted). Cells where the model differs from the answer key
are red.

Run:
  uv run 03_write_scores.py                      lists the models in the newest run and their accuracy
  uv run 03_write_scores.py claude-sonnet-5-5    writes <date>_Bewertung_claude-sonnet-5-5.xlsx
Options: --run <file>_details.jsonl (default: newest in --results), --data, --kriterien, --results
"""

import argparse
import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import settings
from rules import formula_points

CONFIG = settings.load()

HEAD = PatternFill("solid", fgColor="D9E1F2")
WRONG = PatternFill("solid", fgColor="F8CBAD")
FORMULA = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
BLOCK = ["Punkte (KI)", "Begründung (KI)", "Punkte (Soll)"]
WIDTHS = [10, 60, 10]


def norm_nr(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v).strip()


def reasoning(row):
    if row.get("error"):
        return f"FEHLER: {row['error']}"
    lines = []
    for c in row["checkpoints"]:
        if c["ist"]:
            beleg = c.get("beleg") or ""
            lines.append(f"{c['id']} erfüllt" + (f": «{beleg}»" if beleg and beleg != "–" else ""))
        else:
            lines.append(f"{c['id']} nicht erfüllt")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("backend", nargs="?", help="the model whose scores to write, e.g. claude-sonnet-5-5")
    ap.add_argument("--run", type=Path, help="a *_details.jsonl file (default: the newest)")
    ap.add_argument("--data", type=Path, default=settings.path(CONFIG, "data", "sample_data"), help="folder with Zusammenfuehrung.xlsx and Soll_Bewertung.xlsx")
    ap.add_argument("--kriterien", type=Path, default=settings.path(CONFIG, "kriterien", "sample_source/Testdaten.xlsx"), help="Excel file with the sheet «Kriterien»")
    ap.add_argument("--results", type=Path, default=settings.path(CONFIG, "results", "sample_results"), help="folder with the benchmark runs")
    args = ap.parse_args()

    run = args.run or max(args.results.glob("*_details.jsonl"), default=None)
    if not run or not run.exists():
        raise SystemExit(f"No benchmark run found in {args.results}. Run 02_run_benchmark.py first.")
    rows = [json.loads(line) for line in run.read_text(encoding="utf-8").splitlines() if line.strip()]
    backends = list(dict.fromkeys(r["backend"] for r in rows))

    if args.backend not in backends:
        print(f"Run {run.name}. Models in it (exact points vs. answer key):")
        for b in backends:
            rs = [r for r in rows if r["backend"] == b]
            exact = sum(1 for r in rs if not r.get("error") and r["points"] == r["points_expected"])
            print(f"  {b:22} {exact}/{len(rs)}")
        if args.backend:
            raise SystemExit(f"\n{args.backend!r} is not in this run.")
        print("\nPick one:  uv run 03_write_scores.py <model>")
        return

    score = {(r["firma"], r["index"]): r for r in rows if r["backend"] == args.backend}
    zf = args.data / "Zusammenfuehrung.xlsx"
    if not zf.exists():
        raise SystemExit(f"{zf} not found. Run 01_prepare_data.py first.")
    src = load_workbook(zf, read_only=False)["Zusammenfuehrung"]
    kriterien = {norm_nr(r[0]): (str(r[4]).strip(), r[5] or "")
                 for r in load_workbook(args.kriterien, read_only=True)["Kriterien"].iter_rows(min_row=2, max_col=6, values_only=True)
                 if r[0] is not None}
    soll = {(r[0], norm_nr(r[1])): r[2]
            for r in load_workbook(args.data / "Soll_Bewertung.xlsx", read_only=True)["Soll_Bewertung"].iter_rows(min_row=2, values_only=True)
            if r[0]}
    firmen = [(c, src.cell(1, c).value) for c in range(4, src.max_column + 1, 4) if src.cell(1, c).value]
    last = src.max_row
    row_of = {norm_nr(src.cell(r, 1).value): r for r in range(3, last + 1)}

    wb = Workbook()
    ws = wb.active
    ws.title = args.backend[:31]
    for c, h in enumerate(["Index", "Kriterium"], start=1):
        ws.cell(1, c, h)
        ws.merge_cells(start_row=1, start_column=c, end_row=2, end_column=c)
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 40
    for r in range(3, last + 1):
        ws.cell(r, 1, src.cell(r, 1).value)
        ws.cell(r, 2, src.cell(r, 2).value)

    for i, (src_col, firma) in enumerate(firmen):
        first = 3 + 3 * i
        ws.cell(1, first, firma)
        ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=first + 2)
        ws.cell(1, first).alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        for j, (h, w) in enumerate(zip(BLOCK, WIDTHS)):
            ws.cell(2, first + j, h)
            ws.column_dimensions[get_column_letter(first + j)].width = w
        for r in range(3, last + 1):
            nr = norm_nr(src.cell(r, 1).value)
            kind, formel = kriterien.get(nr, ("", ""))
            ws.cell(r, first + 2, soll.get((firma, nr), ""))
            if kind.lower().startswith("excel"):
                ref = formel[formel.index("[") + 1:formel.index("]")]
                count = src.cell(row_of[ref], src_col + 2).value or 0
                ws.cell(r, first, formula_points(formel, count))
                ws.cell(r, first + 1, f"Excel-Formel, keine KI: {count} Personen")
                ws.cell(r, first).fill = FORMULA
            elif (firma, nr) in score:
                s = score[(firma, nr)]
                ws.cell(r, first, "Fehler" if s.get("error") else s["points"])
                ws.cell(r, first + 1, reasoning(s))
                if s.get("error") or s["points"] != s["points_expected"]:
                    ws.cell(r, first).fill = WRONG
            else:
                ws.cell(r, first, "–")
        total = last + 1
        for j in (0, 2):
            col = get_column_letter(first + j)
            ws.cell(total, first + j, f"=SUM({col}3:{col}{last})")
    ws.cell(last + 1, 2, "Total (ungewichtet)")

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for c in row:
            c.border = BOX
            if c.row > 2:
                c.alignment = WRAP
            if c.row <= 2 or c.row == last + 1:
                c.font = Font(bold=True)
            if c.row <= 2:
                c.fill = HEAD
    for r in range(3, last + 1):
        ws.row_dimensions[r].height = 75
    ws.freeze_panes = "C3"
    wb.calculation.fullCalcOnLoad = True
    out = run.parent / run.name.replace("_details.jsonl", f"_Bewertung_{args.backend}.xlsx")
    wb.save(out)
    print(f"Written: {out} ({len(firmen)} companies, run {run.name})")


if __name__ == "__main__":
    main()
