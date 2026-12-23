# LLM scoring of public tender offers: local model vs. Claude

Public procurement teams read hundreds of pages of supplier answers, CVs and company profiles
and score them against published criteria. This repository is a small, reproducible benchmark
of one step of that work: **does a model find the evidence for each scoring checkpoint, and
does it see the difference between a junior, a senior and a lead profile?**

It compares a local model (served by LM Studio) with Claude models on the same synthetic
tender. All data is synthetic, and the answer key is known for every checkpoint.

**Why this comparison.** Supplier offers are confidential, so a public body's first choice is a
model that runs on its own hardware. The question this benchmark answers with numbers: how much
accuracy and how much trustworthy evidence does that cost compared with a cloud model, and what
would the cloud model cost per tender? The model only prepares the evaluation; the scoring
decision stays with the evaluation team, which is why every point must come with a quote that
can be checked.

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
(macOS: `brew install tesseract tesseract-lang`; Linux/WSL:
`sudo apt install tesseract-ocr tesseract-ocr-deu`).
Without it, step 1 warns and the scanned CV stays empty.

Settings live in `config.toml`, which is in `.gitignore` and never committed:

```bash
cp config.example.toml config.toml   # then set the LM Studio model, and optionally URL, paths, Claude key
```

Every value is optional; a command-line option overrides it. For Claude, the simplest is to leave
`api_key` empty and sign in once with `ant auth login`; the key in `config.toml` or
`ANTHROPIC_API_KEY` works too.

```bash
uv run 01_prepare_data.py                    # builds the sheet «Zusammenfuehrung»
uv run 02_run_benchmark.py oracle            # checks the pipeline: must be 100 %
uv run 02_run_benchmark.py oracle lmstudio claude-haiku-5-5 claude-sonnet-5-5 claude-opus-5-5   # all in one report
uv run 02_run_benchmark.py lmstudio --lmstudio-model <name>   # later: another local model, own report
uv run 03_write_scores.py                    # lists the models of the last run and their accuracy
uv run 03_write_scores.py claude-sonnet-5-5  # writes that model's scores into the workbook
```

For LM Studio, load a model with at least 16k context and start its server.

**Real data stays out of the repository.** The scripts read `sample_data/` and write to
`sample_results/` by default. For a real tender, keep the files elsewhere and set `data` and
`results` in `config.toml` (or pass `--data` and `--results`). `.gitignore` also blocks
`config.toml`, `data/` and `results/`, so no keys and nothing real is committed by accident.

Each benchmark run writes, for all models named in it: a Markdown report (accuracy, false positives and negatives,
V-checkpoint accuracy, exact points per level, verbatim quotes, retries, seconds per case,
cost per 1000 cases), a comparison workbook and the raw answers as JSON lines. Step 3 then puts
the model of your choice into the workbook as sheet `KI_<model>`: points, the checkpoints with
their quoted evidence, the expected points, and an unweighted total per company.

## What each step does

The workbook `sample_data/Zusammenfuehrung_und_Bewertung.xlsx` starts with two sheets:
`Kriterien` (criteria, checkpoints, scoring rules, and whether a row is scored by a model or by
an Excel formula) and `Soll_Bewertung` (the answer key: per supplier and criterion, which checkpoints are met, the
resulting points and the reason).

How the answer key was made: for every supplier and criterion the checkpoints to be met were
decided first, then the answers, profiles and CVs were written to match, and the points were
computed from the checkpoints with the same rule the benchmark uses. The key was written by the
same author as the data and has not been reviewed independently; two cases that are open to
interpretation are marked «unsicher» and left out of the headline numbers. Where every model
disagrees with the key, read the case: the text may be ambiguous.

### Step 1 – `01_prepare_data.py`

Creates the sheet **`Zusammenfuehrung`** in the workbook (replaced on every run):

1. Columns A–C list every criterion: index, question, scoring logic (copied from `Kriterien`).
2. For every supplier Excel in `sample_data/suppliers/` it adds a block of **four columns**,
   with the supplier's name as heading.
3. It fills each criterion row of that block from **three sources**:
   - **Punkte (Soll)** and **Begründung (Soll)**: formulas that look up the answer key in
     `Soll_Bewertung`.
   - **Antwort Anbieter (Excel)**: the supplier's answer from its own Excel file.
   - **Zusatzinformation (PDF)**: the text of the company profile (for company and reference
     criteria) or of the CV of the person offered at that level (for S2, S3, S4 criteria). A
     scanned PDF is read with OCR first.
4. For the head-count rows 4.1–4.3 it writes an Excel formula instead of the lookup, so these
   points are calculated, not judged.

### Step 2 – `02_run_benchmark.py`

Reads `Zusammenfuehrung`, never changes the workbook. For every row marked «KI» and every
supplier, each model gets the criterion, its checkpoints and the supplier's answer plus PDF text,
and answers per checkpoint: met or not, with a quote. The script computes the points from the
rule and compares them with the answer key. It writes three files to `sample_results/`, each
holding all models of the run:

- **`<date>_report.md`**: one summary row per model (checkpoints correct, false positives and
  negatives, V-checkpoint accuracy, exact points, quotes really in the text, failures, retries,
  seconds per case, cost), exact points per area (company, reference, S2, S3, S4), and every
  case where a model disagreed with the answer key.
- **`<date>_vergleich.xlsx`**: one row per supplier and criterion, the Soll points, then one
  column per model; mismatches in red.
- **`<date>_details.jsonl`**: the raw answers of every model for every case.

### Step 3 – `03_write_scores.py`

Creates the sheet **`KI_<model>`** in the workbook for the model you choose (one sheet per
model, replaced when run again):

1. Columns A–B: index and criterion, same rows as `Zusammenfuehrung`.
2. For every supplier a block of **three columns**:
   - **Punkte (KI)**: the model's points from the run; red where they differ from the answer key,
     yellow for formula rows (taken from `Zusammenfuehrung`).
   - **Begründung (KI)**: each checkpoint met or not met, with the model's quote.
   - **Punkte (Soll)**: linked to the answer key, for comparison.
3. A last row with the unweighted total per supplier, for the model and for the answer key.

## Results

<!-- Paste the summary table from sample_results/<date>_report.md here after your first full run. -->

## Repository layout

| Path | Content |
|---|---|
| `01_prepare_data.py` | Step 1: merge supplier Excel files and PDFs into one review sheet |
| `02_run_benchmark.py` | Step 2: score with one or more models, compare with the answer key |
| `03_write_scores.py` | Step 3: write the scores and reasoning of the model you pick into the workbook, next to the expected points |
| `settings.py`, `config.example.toml` | reads your local `config.toml` (not committed); the example shows every setting |
| `sample_data/suppliers/` | 10 synthetic suppliers: answers (Excel), company profile and three CVs each (PDF) |
| `sample_data/Zusammenfuehrung_und_Bewertung.xlsx` | criteria and scoring rules (`Kriterien`), answer key (`Soll_Bewertung`); step 1 adds the merged sheet |
| `sample_results/` | benchmark reports on the synthetic data |

## About the data

All companies, people and projects are fictional and written for this test. Real public bodies
are named only to make the texts realistic; none of the projects took place. The criteria and
checkpoints were written for this benchmark and are not taken from any real tender.
