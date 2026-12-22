# LLM scoring of public tender offers: local model vs. Claude

Public procurement teams read hundreds of pages of supplier answers, CVs and company profiles
and score them against published criteria. This repository is a small, reproducible benchmark
of one step of that work: **does a model find the evidence for each scoring checkpoint, and
does it see the difference between a junior, a senior and a lead profile?**

It compares a local model (served by LM Studio) with Claude models on the same synthetic
tender. All data is synthetic, and the answer key is known for every checkpoint.

## How it works

```
sample_data/suppliers/*.xlsx, *.pdf ►  01_prepare_data.py  ──►  sheet «Zusammenfuehrung»
(answers, company profiles, CVs)         merge + OCR              one row per criterion,
                                                                   four columns per company
                                                                          │
                                         02_run_benchmark.py  ◄───────────┘
                                         models check checkpoints,
                                         code computes points,
                                         compare with answer key  ──►  sample_results/
                                                                          │
                                         03_write_scores.py   ◄───────────┘
                                         chosen model's scores ──►  sheet «KI_<model>»
```

Design choices:

- **The model does not give points.** It only decides per checkpoint (Z = mandatory,
  E = required, V = level-specific responsibility) whether the text proves it, with a verbatim
  quote. The 10/7/3/0 points come from a rule in the workbook. That makes every score explainable
  and lets the benchmark tell *where* a model went wrong.
- **Same criteria for S2, S3 and S4.** Only the V checkpoint changes: S2 needs none, S3 needs own
  responsibility or guiding others, S4 additionally setting a standard. The same sentence
  (“supported the PO in prioritising with MoSCoW”) earns 7 points at S2, 10 at S3 only if the CV
  proves ownership, and 3 at S4.
- **Only use a model where reading is needed.** Head counts per level (index 4.1–4.3) are scored
  by an Excel formula, not by a model.
- **Evidence from attachments.** Many answers only say “see CV”. The PDFs are merged into the
  sheet, and a scanned CV without a text layer goes through OCR first.
- **Traps on purpose**: French and Italian answers, planned instead of obtained certificates, a
  Scrum Master certificate instead of a Product Owner one, “participated” instead of “owned”,
  experience that only appears under hobbies, and context that must not be scored.

## Run it

Requirements: [uv](https://docs.astral.sh/uv/) and, for the scanned CV, Tesseract
(`brew install tesseract tesseract-lang`).

```bash
uv run 01_prepare_data.py                    # builds the sheet «Zusammenfuehrung»
uv run 02_run_benchmark.py oracle            # checks the pipeline: must be 100 %
uv run 02_run_benchmark.py lmstudio claude-haiku-5-5 claude-sonnet-5-5 claude-opus-5-5 \
    --lmstudio-model <model id shown in LM Studio>   # all models in one report
uv run 03_write_scores.py                    # lists the models of the last run and their accuracy
uv run 03_write_scores.py claude-sonnet-5-5  # writes that model's scores into the workbook
```

For Claude, sign in once with `ant auth login` or set `ANTHROPIC_API_KEY`. For LM Studio, start
its local server and load a model; set `LMSTUDIO_URL` if it runs on another machine.

**Real data stays out of the repository.** The scripts read `sample_data/` and write to
`sample_results/` by default. For a real tender, keep the files elsewhere and run
`uv run 01_prepare_data.py --data /path/to/tender` and
`uv run 02_run_benchmark.py <backends> --data /path/to/tender --results /path/to/results`, then
`uv run 03_write_scores.py <model> --data /path/to/tender --results /path/to/results`.
`.gitignore` also blocks `data/` and `results/`, so nothing real is committed by accident.

Each benchmark run writes, for all models named in it: a Markdown report (accuracy, false positives and negatives,
V-checkpoint accuracy, exact points per level, verbatim quotes, retries, seconds per case,
cost per 1000 cases), a comparison workbook and the raw answers as JSON lines. Step 3 then puts
the model of your choice into the workbook as sheet `KI_<model>`: points, the checkpoints with
their quoted evidence, the expected points, and an unweighted total per company.

## What each step produces

| Step | Writes | What you see in it |
|---|---|---|
| `01_prepare_data.py` | sheet `Zusammenfuehrung` in `sample_data/Zusammenfuehrung_und_Bewertung.xlsx` (replaced on every run) | One row per criterion (index, question, scoring logic). Per company four columns: expected points and reason (looked up from `Soll_Bewertung`), the supplier's answer from its Excel file, and the text of the company profile or of the CV of the person offered at that level (OCR for scans). Rows 4.1–4.3 hold the Excel formula that scores the head counts. |
| `02_run_benchmark.py` | `sample_results/<date>_report.md` | Summary table with one row per model: checkpoints correct, false positives and negatives, V-checkpoint accuracy, exact points, mean deviation, verbatim quotes, failures, retries, seconds per case, cost and cost per 1000 cases. Then exact points per area (company, reference, S2, S3, S4) and a list of every case where a model disagreed with the answer key, with its quote. |
| | `sample_results/<date>_vergleich.xlsx` | One row per company and criterion: expected points, then one column per model. Red cells are mismatches. |
| | `sample_results/<date>_details.jsonl` | The raw answer of every model for every case: each checkpoint (expected, model), the quote and whether it is really in the text, tokens, seconds, which model answered. Step 3 reads this file. |
| `03_write_scores.py` | sheet `KI_<model>` in the same workbook (one per model, replaced when run again) | Laid out like `Zusammenfuehrung`. Per company: the model's points (red where they differ from the answer key, yellow for formula rows), its reasoning (each checkpoint met or not, with the quoted evidence), the expected points, and an unweighted total per company in the last row. |

The workbook starts with two sheets only: `Kriterien` (criteria, checkpoints, scoring rules,
who scores each row) and `Soll_Bewertung` (the answer key). Step 2 never changes the workbook.

## Results

<!-- Paste the summary table from sample_results/<date>_report.md here after your first full run. -->

## Repository layout

| Path | Content |
|---|---|
| `01_prepare_data.py` | Step 1: merge supplier Excel files and PDFs into one review sheet |
| `02_run_benchmark.py` | Step 2: score with one or more models, compare with the answer key |
| `03_write_scores.py` | Step 3: write the scores and reasoning of the model you pick into the workbook, next to the expected points |
| `sample_data/suppliers/` | 10 synthetic suppliers: answers (Excel), company profile and three CVs each (PDF) |
| `sample_data/Zusammenfuehrung_und_Bewertung.xlsx` | criteria and scoring rules (`Kriterien`), answer key (`Soll_Bewertung`); step 1 adds the merged sheet |
| `sample_results/` | benchmark reports on the synthetic data |

## About the data

All companies, people and projects are fictional and written for this test. Real public bodies
are named only to make the texts realistic; none of the projects took place. The criteria and
checkpoints were written for this benchmark and are not taken from any real tender.
