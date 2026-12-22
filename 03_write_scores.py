# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl"]
# ///
"""Step 3: write the scores of the model you choose back into the workbook.

Reads a benchmark run (<results>/<date>_details.jsonl from step 2) and writes one sheet
«KI_<backend>» into the workbook: per company the model's points, its reasoning (each
checkpoint with the quoted evidence) and the expected points from the answer key. Rows scored
by an Excel formula take the formula result from «Zusammenfuehrung». A last row adds up the
points per company (unweighted). Cells where the model differs from the answer key are red.

Run:
  uv run 03_write_scores.py                      lists the models in the newest run and their accuracy
  uv run 03_write_scores.py claude-sonnet-5-5    writes the sheet «KI_claude-sonnet-5-5»
Options: --run <file>_details.jsonl (default: newest in --results), --data, --results
Run it again for another model; each model gets its own sheet, an existing one is replaced.
"""

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
DEFAULT_DATA = HERE / "sample_data"
DEFAULT_RESULTS = HERE / "sample_results"
WORKBOOK_NAME = "Zusammenfuehrung_und_Bewertung.xlsx"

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
    ap.add_argument("--data", type=Path, default=DEFAULT_DATA, help="folder with the workbook")
    ap.add_argument("--results", type=Path, default=DEFAULT_RESULTS, help="folder with the benchmark runs")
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
    wb_path = args.data / WORKBOOK_NAME
    wb = load_workbook(wb_path)
    if "Zusammenfuehrung" not in wb.sheetnames:
        raise SystemExit("Sheet «Zusammenfuehrung» missing. Run 01_prepare_data.py first.")
    src = wb["Zusammenfuehrung"]
    art = {norm_nr(r[0]): str(r[4]).strip() for r in wb["Kriterien"].iter_rows(min_row=2, max_col=5, values_only=True)
           if r[0] is not None}
    firmen = [(c, src.cell(1, c).value) for c in range(4, src.max_column + 1, 4) if src.cell(1, c).value]
    last = src.max_row

    name = f"KI_{args.backend}"[:31]
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, 1)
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
        soll_col = get_column_letter(src_col)
        for r in range(3, last + 1):
            nr = norm_nr(src.cell(r, 1).value)
            kind = art.get(nr, "")
            ws.cell(r, first + 2, f"=Zusammenfuehrung!{soll_col}{r}")
            if kind.lower().startswith("excel"):
                ws.cell(r, first, f"=Zusammenfuehrung!{soll_col}{r}")
                ws.cell(r, first + 1, "Excel-Formel, keine KI")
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
    wb.save(wb_path)
    print(f"Written: sheet «{name}» in {wb_path.name} ({len(firmen)} companies, run {run.name})")


if __name__ == "__main__":
    main()
