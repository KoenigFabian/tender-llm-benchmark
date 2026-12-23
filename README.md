# LLM scoring of public tender offers: local model vs. Claude

Public procurement teams read hundreds of pages of supplier answers, CVs and company profiles
and score them against published criteria. This repository is a small benchmark
of one step of that work: **which model does it best, at what cost?** The results are also broken down by area and level
(company, reference, S2, S3, S4).

It compares a local model (served by LM Studio) with Claude models on the same synthetic
tender. All data is synthetic, and the answer key is known for every checkpoint.

**Why this comparison.** Supplier offers are confidential, so a public body's first choice is a
model that runs on its own hardware. The question this benchmark answers with numbers: how much
accuracy and how much trustworthy evidence does that cost compared with a cloud model, and what
would the cloud model cost per tender? The model only prepares the evaluation; the scoring
decision stays with the evaluation team, which is why every point must come with a quote that
can be checked.

## How it works

Every step reads files and writes **new** files; no step changes a file that another step wrote.

| Step | Reads | Writes |
|---|---|---|
| `00_create_sample_data.py` *(sample only)* | `sample_source/Testdaten.xlsx`, `sample_source/dokumente/*.md` | `sample_data/suppliers/` (Excel + PDFs per supplier), `sample_data/Soll_Bewertung.xlsx` |
| `01_prepare_data.py` | `sample_data/suppliers/`, `Kriterien`, `Soll_Bewertung.xlsx` | `sample_data/Zusammenfuehrung.xlsx` |
| `02_run_benchmark.py` | `Zusammenfuehrung.xlsx`, `Kriterien`, `Soll_Bewertung.xlsx` | `sample_results/<date>_report.md`, `_vergleich.xlsx`, `_details.jsonl` |
| `03_write_scores.py` | a run from step 2, `Zusammenfuehrung.xlsx`, `Soll_Bewertung.xlsx` | `sample_results/<date>_Bewertung_<model>.xlsx` |

`Kriterien` is the sheet in `sample_source/Testdaten.xlsx`; for a real tender, point the
setting `kriterien` to your own file with that sheet.

Design choices:

- **The model does not give points.** It only decides per checkpoint (Z = mandatory,
  E = required, V = level-specific responsibility) whether the text proves it, with a quote
  that the benchmark checks against the source text. The 10/7/3/0 points come from a rule in the
  sheet `Kriterien` (see below). That makes every score explainable and lets the
  benchmark tell *where* a model went wrong.
- **Same criteria for S2, S3 and S4.** Only the V checkpoint changes: S2 needs none, S3 needs own
  responsibility or guiding others, S4 additionally setting a standard.
- **Evidence from attachments.** Many answers only say “see CV”. The PDFs are merged into the
  sheet, and a scanned CV without a text layer goes through OCR first.
- **Traps on purpose**: French and Italian answers, planned instead of obtained certificates, a
  Scrum Master certificate instead of a Product Owner one, “participated” instead of “owned”,
  experience that only appears under hobbies, and context that must not be scored.
- **Only use a model where reading is needed.** Head counts per level (index 4.1–4.3) are scored
  by an Excel formula, not by a model.

## How the synthetic data was made

Everything the sample tender is made of is in `sample_source/`, and `00_create_sample_data.py`
turns it into `sample_data/`:

- `sample_source/Testdaten.xlsx`: the criteria and rules (`Kriterien`), the suppliers and the
  persons they offer (`Anbieter`), every answer as it appears in the supplier's Excel
  (`Antworten`), and the plan (`Prüfpunkte`): per supplier, criterion and checkpoint whether it
  is met, where the evidence is and the quote.
- `sample_source/dokumente/*.md`: the company profiles and CVs as plain text, one file per PDF.

The data was made in three steps:

1. **Plan first.** For each supplier and criterion, the checkpoints to be met were decided
   first, for example Talwerk, S3, criterion A: `Z1=ja E1=ja E2=nein V1=ja`. The suppliers
   differ on purpose: Brunner is weak, Nordstern and Talwerk are strong, Grauholz's S3 CV is a
   scan, Lémanis and Ceresio answer in French and Italian.
2. **Then the text.** Answers, company profiles and CVs were written so that exactly those
   checkpoints are covered, with deliberate traps (an insurer is not public sector, a planned
   certificate is not a certificate, “participated” is not “owned”).
3. **Points from the rule.** The points are computed from the checkpoints with the same rule the
   benchmark uses, e.g. `10: z1 e2 v1 | 7: z1 e1 v1 ; z1 e2 | 3: z1 ; e1`. The oracle run
   reaching 100 % proves that this chain is consistent, not that the key is right.

**Where the answer key is kept:** the plan is the sheet `Prüfpunkte` in
`sample_source/Testdaten.xlsx`. Step 0 turns it into `sample_data/Soll_Bewertung.xlsx` (the
computed points, the reason and the checkpoints as `Z1=ja E1=nein …`). The key was written by the
same author as the data and has not been reviewed independently; two cases open to
interpretation are marked «unsicher» and left out of the headline numbers. Where every model
disagrees with the key, read the case: the text may be ambiguous.

To change the sample tender, edit `sample_source/` and run `uv run 00_create_sample_data.py`.
It rewrites the suppliers' files and the answer key, so run step 1 afterwards.

## Run it

Install the system tools once with `./install-mac.sh` or `./install-wsl.sh` (uv, Tesseract for
OCR, and the `ant` CLI). Python packages are installed by `uv run` automatically.

Settings live in `config.toml`, which is in `.gitignore` and never committed:

```bash
cp config.example.toml config.toml   # then set the LM Studio model, and optionally URL, paths, Claude key
```

Every value is optional; a command-line option overrides it. For Claude, the simplest is to leave
`api_key` empty and sign in once with `ant auth login`; the key in `config.toml` or
`ANTHROPIC_API_KEY` works too.

```bash
uv run 00_create_sample_data.py              # only to rebuild sample_data/ from sample_source/
uv run 01_prepare_data.py                    # writes Zusammenfuehrung.xlsx
uv run 02_run_benchmark.py oracle            # checks the pipeline: must be 100 %
uv run 02_run_benchmark.py oracle lmstudio claude-haiku-5-5 claude-sonnet-5-5 claude-opus-5-5   # all in one report
uv run 02_run_benchmark.py lmstudio --lmstudio-model <name>   # later: another local model, own report
uv run 03_write_scores.py                    # lists the models of the last run and their accuracy
uv run 03_write_scores.py claude-sonnet-5-5  # writes <date>_Bewertung_claude-sonnet-5-5.xlsx
```

For LM Studio, load a model with at least 16k context and start its server.

**Real data stays out of the repository.** For a real tender, keep the files elsewhere and set
`data`, `kriterien` and `results` in `config.toml` (or pass `--data`, `--kriterien` and
`--results`). Step 0 is not used: the suppliers deliver the files in `suppliers/`.
`Soll_Bewertung.xlsx` is optional for step 1; without it there is nothing to compare, so step 2
needs it. `.gitignore` also blocks `config.toml`, `data/` and `results/`, so no keys and nothing
real is committed by accident.

## What each step does

**Where the scoring rules are:** in the sheet `Kriterien` of `sample_source/Testdaten.xlsx`.
Column D (“Bewertungslogik”) describes the checkpoints in words, column G (“Regel”) holds the
machine-readable rule, and column F the Excel formula for rows scored without a model. A rule
lists, from the top, the minimum number of met checkpoints per score; `;` means “or”.
Criterion 1, `10: z2 e1 | 7: z2 ; z1 e1 | 3: z1`, reads: 10 points for two Z and one E
checkpoint, 7 for two Z or for one Z and one E, 3 for one Z, otherwise 0.

### Step 0 – `00_create_sample_data.py` (sample data only)

Reads `sample_source/` (and changes nothing there). Writes:

1. **`sample_data/suppliers/<Firma>.xlsx`**, what a supplier hands in: sheets `Antworten`
   (index, criterion, answer) and `Angaben` (company, town, the persons offered for S2, S3, S4,
   attachments).
2. **`sample_data/suppliers/<Firma> - *.pdf`**: every Markdown file in `sample_source/dokumente/`
   as a PDF. CVs marked as scanned in `Anbieter` become image-only PDFs, so step 1 has to use OCR.
3. **`sample_data/Soll_Bewertung.xlsx`**, the answer key: one row per supplier and criterion with
   the points computed from `Prüfpunkte` by the rule in `Kriterien` (`rules.py`, the same code
   step 2 uses), the reason with the quotes, the «unsicher» flag and the checkpoints.

### Step 1 – `01_prepare_data.py`

Writes **`sample_data/Zusammenfuehrung.xlsx`** (replaced on every run), one sheet:

1. Columns A–C list every criterion: index, question, scoring logic (from `Kriterien`).
2. For every supplier Excel in `sample_data/suppliers/` it adds a block of **four columns**,
   with the supplier's name as heading.
3. It fills each criterion row of that block from **three sources**:
   - **Punkte (Soll)** and **Begründung (Soll)**: copied from `Soll_Bewertung.xlsx`.
   - **Antwort Anbieter (Excel)**: the supplier's answer from its own Excel file.
   - **Zusatzinformation (PDF)**: the text of the company profile (for company and reference
     criteria) or of the CV of the person offered at that level (for S2, S3, S4 criteria). A
     scanned PDF is read with OCR first.
4. For the head-count rows 4.1–4.3 it writes the Excel formula from `Kriterien` with the
   supplier's number, so these points are calculated, not judged.

### Step 2 – `02_run_benchmark.py`

For every row marked «KI» and every supplier, each model gets the criterion, its checkpoints
and the supplier's answer plus PDF text from `Zusammenfuehrung.xlsx`, and answers per
checkpoint: met or not, with a quote. The script computes the points from the rule and compares
them with `Soll_Bewertung.xlsx`. It writes three files to `sample_results/`, each holding all
models of the run:

- **`<date>_report.md`**: one summary row per model (checkpoints correct, false positives and
  negatives, V-checkpoint accuracy, exact points, quotes really in the text, failures, retries,
  seconds per case, cost), exact points per area (company, reference, S2, S3, S4), and every
  case where a model disagreed with the answer key.
- **`<date>_vergleich.xlsx`**: one row per supplier and criterion, the Soll points, then one
  column per model; mismatches in red.
- **`<date>_details.jsonl`**: the raw answers of every model for every case.

### Step 3 – `03_write_scores.py`

Writes **`sample_results/<date>_Bewertung_<model>.xlsx`** for the model you choose, the
evaluation as a team would read it:

1. Columns A–B: index and criterion, same rows as `Zusammenfuehrung.xlsx`.
2. For every supplier a block of **three columns**:
   - **Punkte (KI)**: the model's points from the run; red where they differ from the answer key,
     yellow for formula rows (calculated from the head count).
   - **Begründung (KI)**: each checkpoint met or not met, with the model's quote.
   - **Punkte (Soll)**: from `Soll_Bewertung.xlsx`, for comparison.
3. A last row with the unweighted total per supplier, for the model and for the answer key.

## Results

<!-- Paste the summary table from sample_results/<date>_report.md here after your first full run. -->

## Repository layout

| Path | Content |
|---|---|
| `00_create_sample_data.py` | Step 0, sample data only: build `sample_data/` from `sample_source/` |
| `01_prepare_data.py` | Step 1: merge supplier Excel files and PDFs into one review sheet |
| `02_run_benchmark.py` | Step 2: score with one or more models, compare with the answer key |
| `03_write_scores.py` | Step 3: the evaluation by the model you pick, as one Excel file |
| `install-mac.sh`, `install-wsl.sh` | one-time install of the system tools |
| `rules.py` | the scoring rule (checkpoints to points), shared by steps 0, 2 and 3 |
| `settings.py`, `config.example.toml` | reads your local `config.toml` (not committed); the example shows every setting |
| `sample_source/Testdaten.xlsx` | the source of the synthetic tender: criteria and rules, suppliers, answers, checkpoints |
| `sample_source/dokumente/` | company profiles and CVs as Markdown, one file per PDF |
| `sample_data/suppliers/` | 10 synthetic suppliers: answers (Excel), company profile and three CVs each (PDF) |
| `sample_data/Soll_Bewertung.xlsx` | the answer key (step 0) |
| `sample_data/Zusammenfuehrung.xlsx` | the merged review sheet (step 1) |
| `sample_results/` | benchmark reports (step 2) and model evaluations (step 3) on the synthetic data |

## About the data

All companies, people and projects are fictional and written for this test. Real public bodies
are named only to make the texts realistic; none of the projects took place. The criteria and
checkpoints were written for this benchmark and are not taken from any real tender.
