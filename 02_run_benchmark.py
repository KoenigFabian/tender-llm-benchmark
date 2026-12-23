# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl", "anthropic"]
# ///
"""Step 2: let one or more models score the merged sheet and compare them with the answer key.

For every row that «Kriterien» marks as «KI» and every company, the model gets the criterion,
its checkpoints (Z = mandatory, E = required, V = level-specific responsibility) and the
supplier's text (Excel answer plus profile or CV). It only decides per checkpoint whether it
is met and quotes the evidence. The points (10/7/3/0) are then computed by this script from the
rule in «Kriterien», so the model never invents a score.

Rows scored by an Excel formula, context rows and headings are not sent to any model.

Backends
  lmstudio            a local model behind LM Studio's OpenAI-compatible server
  claude-haiku-5-5, claude-sonnet-5-5, claude-opus-5-5
  oracle              answers with the answer key; checks the pipeline and the scoring rules

Writes to <results>/ (sample_results/ by default), named after the start time:
  <date>_Benchmark.xlsx   the whole run in one workbook:
                          «Übersicht»  the figures per model and exact points per area
                          «Vergleich»  per supplier and criterion: Soll points and every model's points
                          one sheet per model: points, reasoning with quotes, false positives and
                          negatives marked, Soll points, total per supplier
  <date>_report.md        the same figures as text, plus every case that differs (for the README)
  <date>_details.jsonl    the raw answers of every model for every case

Measured per backend: checkpoint accuracy, false positives and negatives, exact points,
accuracy of the V checkpoints (does the model see the difference between S2, S3 and S4),
verbatim quotes, failures and retries, seconds per case, tokens and cost.

Settings (paths, LM Studio address and model, Claude key, effort) come from config.toml, which is
not committed; see config.example.toml. Without it: sample_data/, sample_source/Testdaten.xlsx,
sample_results/, LM Studio on localhost, and Claude credentials from `ant auth login` or
ANTHROPIC_API_KEY.

Run:
  uv run 02_run_benchmark.py oracle
  uv run 02_run_benchmark.py lmstudio --lmstudio-model google/gemma-3-27b
  uv run 02_run_benchmark.py claude-haiku-5-5 claude-sonnet-5-5 claude-opus-5-5
Options: --effort (Claude), --workers (parallel Claude requests), --only "Talwerk Consulting AG",
         --data, --kriterien, --results
"""

import argparse
import json
import re
import statistics
import time
import unicodedata
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import settings
from rules import formula_points, parse_rule, points_for

CONFIG = settings.load()
WORKBOOK = KRITERIEN = SOLL = RESULTS_DIR = None   # set from --data, --kriterien and --results in main()

LMSTUDIO_URL = settings.get(CONFIG, "lmstudio", "url", "http://localhost:1234/v1/chat/completions")
MAX_TOKENS = 8000
TIMEOUT_SECONDS = 600

# USD per million tokens (input, output), Claude API list prices
PRICES = {
    "claude-haiku-5-5": (0.10, 0.50),
    "claude-sonnet-5-5": (2.00, 10.00),
    "claude-opus-5-5": (4.00, 20.00),
}
FALLBACK_MODELS = {"claude-sonnet-5-5", "claude-opus-5-5"}   # server-side refusal fallback

PROMPT = """Du prüfst Angebote in einer Ausschreibung der öffentlichen Verwaltung.

KRITERIUM
{kriterium}{stufe}

PRÜFPUNKTE
{punkte}

AUFGABE
Entscheide für jeden Prüfpunkt, ob der Anbieter-Text ihn belegt.
- erfuellt = true nur, wenn der Text konkrete Erfahrung beschreibt, die zum Prüfpunkt passt.
  Allgemeine Aussagen, Absichten, Geplantes oder nur Angebotenes zählen nicht.
- Beispiele nach «z. B.» sind nicht abschliessend: ein eindeutig gleichwertiger Begriff zählt auch.
- V-Prüfpunkte verlangen eigene Verantwortung, wie im Prüfpunkt beschrieben. Mitarbeit,
  Unterstützung oder «gemeinsam mit» reicht dafür nicht.{kontext_regel}
- beleg: ein kurzes wörtliches Zitat aus dem Text (höchstens 15 Wörter). Wenn nicht erfüllt: «–».
- Der Text kann deutsch, französisch oder italienisch sein. Zitiere in der Sprache des Textes.
Vergib keine Punkte; die Punkte werden danach aus deinen Antworten berechnet."""

KONTEXT_REGEL = """
- Der Text hat zwei Teile: KONTEXT und ZU BEWERTEN. Nur ZU BEWERTEN zählt. Den KONTEXT brauchst
  du nur, um Verweise wie «dieses Projekt» zu verstehen. Zitate nur aus ZU BEWERTEN."""

RETRY_TEMPERATURES = [0.0, 0.2, 0.4]   # LM Studio: new attempt if the JSON is invalid or incomplete


# ---------- read the workbook ----------

def norm_nr(v):
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v).strip()


def load_cases(only):
    for f in (KRITERIEN, SOLL, WORKBOOK):
        if not f.exists():
            raise SystemExit(f"{f} not found. Run steps 0 and 1 first (or set the paths in config.toml).")
    kriterien, layout = [], {"rows": [], "firmen": [], "counts": {}, "soll": {}}
    for r in load_workbook(KRITERIEN, read_only=True)["Kriterien"].iter_rows(min_row=2, max_col=8, values_only=True):
        if r[0] is None:
            continue
        layout["rows"].append((norm_nr(r[0]), r[2], str(r[4]).strip(), r[5] or ""))
        if str(r[4]).strip() != "KI":
            continue
        logik = str(r[3])
        kriterien.append({
            "nr": norm_nr(r[0]), "bereich": r[1], "name": r[2],
            "stufe": next((l for l in logik.splitlines() if l.startswith("Stufe ")), ""),
            "punkte": dict(re.findall(r"^([ZEV]\d+) (.+)$", logik, flags=re.M)),
            "rule": parse_rule(r[6]), "kontext": norm_nr(r[7]),
        })
    key = {}
    for r in load_workbook(SOLL, read_only=True)["Soll_Bewertung"].iter_rows(min_row=2, values_only=True):
        if r[0]:
            layout["soll"][(r[0], norm_nr(r[1]))] = r[2]
        if r[0] and r[5]:
            key[(r[0], norm_nr(r[1]))] = {"punkte": r[2], "unsicher": r[4] == "ja",
                                          "pruefpunkte": {k: v == "ja" for k, v in (x.split("=") for x in r[5].split())}}
    ws = load_workbook(WORKBOOK)["Zusammenfuehrung"]
    row_of = {norm_nr(ws.cell(r, 1).value): r for r in range(3, ws.max_row + 1)}
    cases = []
    for col in range(4, ws.max_column + 1, 4):
        firma = ws.cell(1, col).value
        if not firma or (only and firma not in only):
            continue
        cell = lambda nr, off: str(ws.cell(row_of[nr], col + off).value or "").strip()
        layout["firmen"].append(firma)
        for nr in row_of:   # head counts for the rows scored by an Excel formula
            v = ws.cell(row_of[nr], col + 2).value
            if isinstance(v, (int, float)):
                layout["counts"][(firma, nr)] = v
        for k in kriterien:
            antwort, beilage = cell(k["nr"], 2), cell(k["nr"], 3)
            if k["kontext"]:
                text = f"KONTEXT:\n{cell(k['kontext'], 2)}\n\n{beilage}\n\nZU BEWERTEN:\n{antwort}"
                quellen = antwort
            else:
                text = f"ANTWORT IM FORMULAR:\n{antwort}\n\nBEILAGE:\n{beilage}"
                quellen = antwort + "\n" + beilage
            soll = key[(firma, k["nr"])]
            cases.append({"firma": firma, "krit": k, "text": text, "quellen": quellen, **soll})
    return cases, layout


# ---------- prompt and answer format ----------

def build_prompt(k):
    return PROMPT.format(
        kriterium=k["name"], stufe=f"\n{k['stufe']}" if k["stufe"] else "",
        punkte="\n".join(f"{cid}: {txt}" for cid, txt in k["punkte"].items()),
        kontext_regel=KONTEXT_REGEL if k["kontext"] else "")


def answer_schema(k):
    item = {"type": "object", "properties": {"beleg": {"type": "string"}, "erfuellt": {"type": "boolean"}},
            "required": ["beleg", "erfuellt"], "additionalProperties": False}
    ids = list(k["punkte"])
    return {"type": "object", "properties": {i: item for i in ids}, "required": ids, "additionalProperties": False}


# ---------- backends: each returns (answer, attempts, model that answered, tokens in, tokens out) ----------

def ask_lmstudio(model, case):
    k, last = case["krit"], None
    tin = tout = 0
    for attempt, temperature in enumerate(RETRY_TEMPERATURES, start=1):
        body = {"model": model, "temperature": temperature, "max_tokens": MAX_TOKENS,
                "messages": [{"role": "system", "content": build_prompt(k)},
                             {"role": "user", "content": case["text"]}],
                "response_format": {"type": "json_schema", "json_schema": {
                    "name": "pruefpunkte", "strict": True, "schema": answer_schema(k)}}}
        req = urllib.request.Request(LMSTUDIO_URL, data=json.dumps(body).encode("utf-8"),
                                     headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT_SECONDS) as resp:
                data = json.load(resp)
            usage = data.get("usage") or {}
            tin += usage.get("prompt_tokens", 0)
            tout += usage.get("completion_tokens", 0)
            choice = data["choices"][0]
            if choice.get("finish_reason") == "length":
                raise ValueError("answer cut off (max_tokens)")
            answer = json.loads(choice["message"]["content"])
            missing = [i for i in k["punkte"] if i not in answer]
            if missing:
                raise ValueError(f"checkpoints missing: {missing}")
            return answer, attempt, model, tin, tout
        except urllib.error.HTTPError as e:
            last = f"HTTP {e.code}: {e.read().decode('utf-8', 'replace')[:300]}"
        except urllib.error.URLError as e:
            raise SystemExit(f"LM Studio not reachable at {LMSTUDIO_URL} ({e}). Is the server running?")
        except (ValueError, json.JSONDecodeError) as e:
            last = str(e)
    raise RuntimeError(f"{len(RETRY_TEMPERATURES)} attempts failed: {last}")


_client = None


def ask_claude(model, effort, case):
    global _client
    import anthropic
    if _client is None:
        key = settings.get(CONFIG, "claude", "api_key")
        _client = anthropic.Anthropic(api_key=key) if key else anthropic.Anthropic()
    k = case["krit"]
    params = dict(model=model, max_tokens=MAX_TOKENS, system=build_prompt(k),
                  messages=[{"role": "user", "content": case["text"]}],
                  output_config={"effort": effort, "format": {"type": "json_schema", "schema": answer_schema(k)}})
    if model in FALLBACK_MODELS:
        resp = _client.beta.messages.create(betas=["server-side-fallback-2026-07-01"], fallbacks="default", **params)
    else:
        resp = _client.messages.create(**params)
    if resp.stop_reason == "refusal":
        raise RuntimeError(f"refusal ({getattr(resp, 'stop_details', None)})")
    if resp.stop_reason == "max_tokens":
        raise RuntimeError("answer cut off (max_tokens)")
    text = next(b.text for b in resp.content if b.type == "text")
    return json.loads(text), 1, resp.model, resp.usage.input_tokens, resp.usage.output_tokens


def ask_oracle(case):
    answer = {cid: {"erfuellt": met, "beleg": "–"} for cid, met in case["pruefpunkte"].items()}
    return answer, 1, "oracle", 0, 0


# ---------- evaluation ----------

def plain(s):
    s = unicodedata.normalize("NFKC", str(s)).lower()
    s = re.sub(r"[«»\"'“”„‚‘’]", "", s)
    s = re.sub(r"\s+", " ", s)
    return s.strip(" .,;:-–")


def quote_found(beleg, source):
    # True if every part of the quote ("a … b" counts as two parts) appears in the source text.
    parts = [p for p in re.split(r"\s*(?:\.\.\.|…)\s*", plain(beleg)) if p]
    return all(p in plain(source) for p in parts) if parts else None


def run_case(backend, args, case):
    t0 = time.monotonic()
    row = {"backend": backend, "firma": case["firma"], "index": case["krit"]["nr"],
           "bereich": case["krit"]["bereich"], "unsicher": case["unsicher"],
           "points_expected": case["punkte"], "error": None}
    try:
        if backend == "oracle":
            answer, attempts, served_by, tin, tout = ask_oracle(case)
        elif backend == "lmstudio":
            answer, attempts, served_by, tin, tout = ask_lmstudio(args.lmstudio_model, case)
        else:
            answer, attempts, served_by, tin, tout = ask_claude(backend, args.effort, case)
    except Exception as e:   # one failed case must not stop the run; it is counted as failed
        row.update(error=f"{type(e).__name__}: {e}", seconds=round(time.monotonic() - t0, 2),
                   attempts=0, served_by=None, input_tokens=0, output_tokens=0)
        return row
    checkpoints = []
    for cid, expected in case["pruefpunkte"].items():
        got = bool(answer[cid]["erfuellt"])
        beleg = answer[cid].get("beleg", "")
        checkpoints.append({"id": cid, "soll": expected, "ist": got, "beleg": beleg,
                            "beleg_ok": quote_found(beleg, case["quellen"]) if got and backend != "oracle" else None})
    row.update(seconds=round(time.monotonic() - t0, 2), attempts=attempts, served_by=served_by,
               input_tokens=tin, output_tokens=tout, checkpoints=checkpoints,
               points=points_for(case["krit"]["rule"], {c["id"] for c in checkpoints if c["ist"]}))
    return row


def summarize(rows, backend):
    done = [r for r in rows if r.get("checkpoints")]
    scored = [r for r in done if not r["unsicher"]]   # headline numbers leave out unsure cases
    cps = [c for r in scored for c in r["checkpoints"]]
    v = [c for c in cps if c["id"].startswith("V")]
    fp = sum(1 for c in cps if c["ist"] and not c["soll"])
    fn = sum(1 for c in cps if c["soll"] and not c["ist"])
    quotes = [c["beleg_ok"] for r in done for c in r["checkpoints"] if c["beleg_ok"] is not None]
    tin, tout = sum(r["input_tokens"] for r in rows), sum(r["output_tokens"] for r in rows)
    price = PRICES.get(backend)
    cost = (tin * price[0] + tout * price[1]) / 1e6 if price else None
    pct = lambda ok, n: f"{100 * ok / n:.1f} %" if n else "–"
    by_level = {}
    for level in ("Firma", "Referenz", "S2", "S3", "S4"):
        rs = [r for r in scored if r["bereich"] == level]
        by_level[level] = f"{sum(r['points'] == r['points_expected'] for r in rs)}/{len(rs)}"
    return {
        "backend": backend, "cases": len(rows), "failed": len(rows) - len(done),
        "retried": sum(1 for r in done if r["attempts"] > 1),
        "checkpoints": pct(len(cps) - fp - fn, len(cps)), "fp": fp, "fn": fn,
        "v_checkpoints": pct(sum(c["ist"] == c["soll"] for c in v), len(v)),
        "points_exact": f"{sum(r['points'] == r['points_expected'] for r in scored)}/{len(scored)}",
        "points_mae": round(statistics.mean(abs(r["points"] - r["points_expected"]) for r in scored), 2) if scored else "–",
        "by_level": by_level,
        "quotes": f"{sum(quotes)}/{len(quotes)}" if quotes else "–",
        "seconds": round(statistics.median(r["seconds"] for r in done), 1) if done else "–",
        "cost": f"{cost:.4f}" if cost is not None else "local",
        "cost_1000": f"{1000 * cost / len(rows):.2f}" if cost is not None and rows else "local",
        "fallback": sum(1 for r in done if backend.startswith("claude") and r["served_by"] != backend),
    }


# ---------- output ----------

def models_line(args):
    parts = []
    for b in args.backends:
        if b == "lmstudio":
            parts.append(f"lmstudio = {args.lmstudio_model}")
        elif b.startswith("claude"):
            parts.append(f"{b} (effort {args.effort})")
        else:
            parts.append(b)
    return ", ".join(parts)


def write_report(rows, summaries, stamp, args):
    lines = [f"# Benchmark, {stamp}", "",
             f"Data: {WORKBOOK.name}. Models: {models_line(args)}. "
             "Headline numbers leave out cases marked «unsicher» in the answer key.", "",
             "| Backend | Checkpoints correct | False pos. | False neg. | V checkpoints | Points exact | "
             "Mean abs. error | Quotes verbatim | Failed | Retries | s/case (median) | Cost USD | per 1000 cases |",
             "|---|---|---|---|---|---|---|---|---|---|---|---|---|"]
    for s in summaries:
        lines.append(f"| {s['backend']} | {s['checkpoints']} | {s['fp']} | {s['fn']} | {s['v_checkpoints']} | "
                     f"{s['points_exact']} | {s['points_mae']} | {s['quotes']} | {s['failed']} | {s['retried']} | "
                     f"{s['seconds']} | {s['cost']} | {s['cost_1000']} |")
    lines += ["", "Exact points per area:", "", "| Backend | " + " | ".join(summaries[0]["by_level"]) + " |",
              "|---|" + "---|" * len(summaries[0]["by_level"])]
    for s in summaries:
        lines.append(f"| {s['backend']} | " + " | ".join(s["by_level"].values()) + " |")
    lines += ["", "## Differences per case", ""]
    for r in rows:
        if r["error"]:
            lines.append(f"- {r['backend']} · {r['firma']} · {r['index']}: ERROR {r['error']}")
            continue
        wrong = [c for c in r["checkpoints"] if c["ist"] != c["soll"]]
        bad = [c for c in r["checkpoints"] if c["beleg_ok"] is False]
        if wrong or bad:
            parts = [f"{c['id']} {c['ist']} instead of {c['soll']} («{c['beleg']}»)" for c in wrong]
            parts += [f"{c['id']} quote not in text: «{c['beleg']}»" for c in bad if c not in wrong]
            lines.append(f"- {r['backend']} · {r['firma']} · {r['index']}{' (unsicher)' if r['unsicher'] else ''}: "
                         f"{'; '.join(parts)} → {r['points']} instead of {r['points_expected']} points")
    path = RESULTS_DIR / f"{stamp}_report.md"
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


HEAD = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", fgColor="F8CBAD")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
SUMMARY_COLUMNS = [("Backend", "backend"), ("Checkpoints correct", "checkpoints"), ("False pos.", "fp"),
                   ("False neg.", "fn"), ("V checkpoints", "v_checkpoints"), ("Points exact", "points_exact"),
                   ("Mean abs. error", "points_mae"), ("Quotes verbatim", "quotes"), ("Failed", "failed"),
                   ("Retries", "retried"), ("s/case (median)", "seconds"), ("Cost USD", "cost"),
                   ("per 1000 cases", "cost_1000")]


def header(ws, row):
    for c in ws[row]:
        c.font, c.fill, c.border, c.alignment = Font(bold=True), HEAD, BOX, WRAP


def reasoning(r):
    # one line per checkpoint, with the model's quote and what was wrong
    if r["error"]:
        return f"FEHLER: {r['error']}"
    lines = []
    for c in r["checkpoints"]:
        beleg = c.get("beleg") or ""
        line = f"{c['id']} erfüllt" + (f": «{beleg}»" if beleg and beleg != "–" else "") if c["ist"] else f"{c['id']} nicht erfüllt"
        if c["ist"] and not c["soll"]:
            line += "  → falsch positiv"
        elif c["soll"] and not c["ist"]:
            line += "  → falsch negativ"
        if c["beleg_ok"] is False:
            line += "  → Zitat nicht im Text"
        lines.append(line)
    return "\n".join(lines)


def model_sheet(wb, backend, rows, layout):
    # same rows as Zusammenfuehrung, per supplier: Punkte (KI) | Begründung (KI) | Punkte (Soll)
    score = {(r["firma"], r["index"]): r for r in rows if r["backend"] == backend}
    ws = wb.create_sheet(backend[:31])
    ws.append(["Index", "Kriterium"])
    ws.append(["", ""])
    for i, firma in enumerate(layout["firmen"]):
        first = 3 + 3 * i
        ws.cell(1, first, firma)
        ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=first + 2)
        for j, (h, w) in enumerate(zip(["Punkte (KI)", "Begründung (KI)", "Punkte (Soll)"], [10, 60, 10])):
            ws.cell(2, first + j, h)
            ws.column_dimensions[get_column_letter(first + j)].width = w
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 7, 40
    last = 2 + len(layout["rows"])
    for r_i, (nr, name, art, formel) in enumerate(layout["rows"], start=3):
        ws.cell(r_i, 1, int(nr) if nr.isdigit() else nr)
        ws.cell(r_i, 2, name)
        for i, firma in enumerate(layout["firmen"]):
            first = 3 + 3 * i
            ws.cell(r_i, first + 2, layout["soll"].get((firma, nr), ""))
            if art.lower().startswith("excel"):
                ref = formel[formel.index("[") + 1:formel.index("]")]
                n = layout["counts"].get((firma, ref), 0)
                ws.cell(r_i, first, formula_points(formel, n)).fill = YELLOW
                ws.cell(r_i, first + 1, f"Excel-Formel, keine KI: {n} Personen")
            elif (firma, nr) in score:
                s = score[(firma, nr)]
                ws.cell(r_i, first, "Fehler" if s["error"] else s["points"])
                ws.cell(r_i, first + 1, reasoning(s) + ("\n(unsicher, nicht in den Kennzahlen)" if s["unsicher"] else ""))
                if s["error"] or s["points"] != s["points_expected"]:
                    ws.cell(r_i, first).fill = RED
            else:
                ws.cell(r_i, first, "–")
    ws.cell(last + 1, 2, "Total (ungewichtet)")
    for i in range(len(layout["firmen"])):
        for j in (0, 2):
            col = get_column_letter(3 + 3 * i + j)
            ws.cell(last + 1, 3 + 3 * i + j, f"=SUM({col}3:{col}{last})")
    for row in ws.iter_rows(min_row=1, max_row=last + 1, max_col=ws.max_column):
        for c in row:
            c.border, c.alignment = BOX, WRAP
            if c.row <= 2 or c.row == last + 1:
                c.font = Font(bold=True)
            if c.row <= 2:
                c.fill = HEAD
    for r_i in range(3, last + 1):
        ws.row_dimensions[r_i].height = 75
    ws.freeze_panes = "C3"


def write_excel(rows, summaries, layout, stamp, args):
    wb = Workbook()
    ov = wb.active
    ov.title = "Übersicht"
    ov.append([f"Benchmark {stamp}"])
    ov["A1"].font = Font(bold=True, size=14)
    ov.append([f"Data: {WORKBOOK.name}. Models: {models_line(args)}."])
    ov.append(["Headline numbers leave out cases marked «unsicher» in the answer key. "
               "Details per case: sheet «Vergleich» and one sheet per model."])
    ov.append([])
    ov.append([h for h, _ in SUMMARY_COLUMNS])
    header(ov, ov.max_row)
    for s in summaries:
        ov.append([s[k] for _, k in SUMMARY_COLUMNS])
    ov.append([])
    ov.append(["Exact points per area", *summaries[0]["by_level"]])
    header(ov, ov.max_row)
    for s in summaries:
        ov.append([s["backend"], *s["by_level"].values()])
    ov.column_dimensions["A"].width = 24
    for col in "BCDEFGHIJKLM":
        ov.column_dimensions[col].width = 14

    vg = wb.create_sheet("Vergleich")
    backends = [s["backend"] for s in summaries]
    vg.append(["Firma", "Index", "Bereich", "Unsicher", "Soll", *backends])
    header(vg, 1)
    table = {}
    for r in rows:
        table.setdefault((r["firma"], r["index"], r["bereich"], r["unsicher"], r["points_expected"]), {})[r["backend"]] = \
            "Fehler" if r["error"] else r["points"]
    for (firma, index, bereich, unsicher, soll), got in table.items():
        vg.append([firma, int(index) if index.isdigit() else index, bereich, "ja" if unsicher else "", soll,
                   *[got.get(b, "") for b in backends]])
        for i, b in enumerate(backends):
            if got.get(b) != soll:
                vg.cell(vg.max_row, 6 + i).fill = RED
    vg.column_dimensions["A"].width = 30
    vg.freeze_panes = "F2"

    for b in backends:
        model_sheet(wb, b, rows, layout)
    wb.calculation.fullCalcOnLoad = True   # totals in the model sheets
    path = RESULTS_DIR / f"{stamp}_Benchmark.xlsx"
    wb.save(path)
    return path


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("backends", nargs="+", help="oracle, lmstudio and/or Claude model ids")
    ap.add_argument("--lmstudio-model", default=settings.get(CONFIG, "lmstudio", "model", ""),
                    help="model id as LM Studio shows it")
    ap.add_argument("--effort", default=settings.get(CONFIG, "claude", "effort", "medium"),
                    choices=["low", "medium", "high", "xhigh", "max"])
    ap.add_argument("--workers", type=int, default=settings.get(CONFIG, "claude", "workers", 4),
                    help="parallel requests for Claude")
    ap.add_argument("--only", default="", help="comma-separated company names")
    ap.add_argument("--data", type=Path, default=settings.path(CONFIG, "data", "sample_data"),
                    help="folder with Zusammenfuehrung.xlsx and Soll_Bewertung.xlsx")
    ap.add_argument("--kriterien", type=Path, default=settings.path(CONFIG, "kriterien", "sample_source/Testdaten.xlsx"),
                    help="Excel file with the sheet «Kriterien»")
    ap.add_argument("--results", type=Path, default=settings.path(CONFIG, "results", "sample_results"),
                    help="folder for the reports")
    args = ap.parse_args()
    global WORKBOOK, KRITERIEN, SOLL, RESULTS_DIR
    WORKBOOK, SOLL = args.data / "Zusammenfuehrung.xlsx", args.data / "Soll_Bewertung.xlsx"
    KRITERIEN, RESULTS_DIR = args.kriterien, args.results
    for b in args.backends:
        if b not in ("oracle", "lmstudio") and b not in PRICES:
            raise SystemExit(f"Unknown backend {b!r}. Use oracle, lmstudio or one of {', '.join(PRICES)}.")
    if "lmstudio" in args.backends and not args.lmstudio_model:
        raise SystemExit("Set the LM Studio model in config.toml ([lmstudio] model) or with --lmstudio-model.")

    cases, layout = load_cases({x.strip() for x in args.only.split(",") if x.strip()})
    print(f"{len(cases)} cases ({len({c['firma'] for c in cases})} companies). "
          "Rows scored by Excel formulas are not sent to a model.")
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    all_rows, summaries = [], []
    for b in args.backends:
        print(f"\n=== {b}")
        workers = args.workers if b.startswith("claude") else 1
        with ThreadPoolExecutor(max_workers=workers) as pool:
            rows = list(pool.map(lambda c: run_case(b, args, c), cases))
        for r in rows:
            status = r["error"] or f"{r['points']} (soll {r['points_expected']})"
            print(f"  {r['firma'][:28]:28} {r['index']:>3}: {status}  {r['seconds']}s")
        all_rows += rows
        summaries.append(summarize(rows, b))
    with open(RESULTS_DIR / f"{stamp}_details.jsonl", "w", encoding="utf-8") as f:
        for r in all_rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")
    report = write_report(all_rows, summaries, stamp, args)
    excel = write_excel(all_rows, summaries, layout, stamp, args)
    print("\n" + report.read_text(encoding="utf-8").split("## Differences")[0])
    print(f"Benchmark: {excel}\nReport:    {report}")


if __name__ == "__main__":
    main()
