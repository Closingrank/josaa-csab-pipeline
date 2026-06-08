# JoSAA + CSAB OR-CR Pipeline

An open-source Python pipeline for downloading official JoSAA and CSAB Special
opening/closing rank data, normalizing it, validating it, and exporting Excel
workbooks that students and researchers can use.

The repository contains the pipeline only. It intentionally does not ship the
generated Excel files, PDFs, raw HTML snapshots, processed CSVs, or validation
downloads. Running the commands below recreates those files locally.

## What It Builds

- JoSAA workbook: `output/josaa_orcr_2016_2025_wide.xlsx`
- CSAB Special workbook: `output/csab_special_orcr_2021_2025_wide.xlsx`
- Validation reports under `output/`
- Raw snapshots under `data/raw/`
- Normalized CSVs under `data/processed/`

## Data Sources

- JoSAA archive, 2016-2024: `https://josaa.admissions.nic.in/applicant/seatmatrix/OpeningClosingRankArchieve.aspx`
- JoSAA current, 2025: `https://josaa.admissions.nic.in/Applicant/seatallotmentresult/currentorcr.aspx`
- CSAB Special archive, 2021-2024: `https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/openingclosingrankarchieve.aspx`
- CSAB Special current, 2025: `https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/currentorcr.aspx`

Always verify important admission decisions with the official JoSAA/CSAB
websites. This project is an extraction and analysis tool, not an official data
publisher.

## Quick Start

```powershell
git clone https://github.com/your-username/josaa-csab-orcr-pipeline.git
cd josaa-csab-orcr-pipeline
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -e .[dev]
python -m playwright install chromium
```

On macOS/Linux, activate the environment with:

```bash
source .venv/bin/activate
```

Run the full JoSAA pipeline:

```bash
josaa-csab run-josaa
```

Run the full CSAB Special pipeline:

```bash
josaa-csab run-csab
```

Use `--workdir` to write `data/` and `output/` somewhere else:

```bash
josaa-csab run-josaa --workdir ./my-run
```

## Common Commands

Run only a few years:

```bash
josaa-csab run-josaa --years 2024 2025
josaa-csab run-csab --years 2024 2025
```

Resume an interrupted run by running the same command again. Force a fresh
download with:

```bash
josaa-csab run-josaa --force
```

Run individual stages:

```bash
josaa-csab fetch-josaa --years 2025
josaa-csab normalize-josaa --workers 4
josaa-csab build-josaa-excel
josaa-csab validate-josaa

josaa-csab fetch-csab --years 2025
josaa-csab normalize-csab --workers 2
josaa-csab build-csab-excel
josaa-csab validate-csab
```

The original script entry points still work for contributors:

```bash
python scripts/run_pipeline.py
python scripts/run_csab_pipeline.py
```

## Output Schema

The normalized CSVs use this canonical schema:

| Column | Meaning |
| --- | --- |
| `year` | Counselling year |
| `round` | Round number |
| `institute_type` | Derived institute type such as IIT, NIT, IIIT, IIEST, or GFTI |
| `institute` | Normalized institute name |
| `academic_program` | Normalized program name |
| `quota` | Quota code such as AI, HS, OS, JK, LA, GO, AP |
| `seat_type` | Seat category such as OPEN, EWS, OBC-NCL, SC, ST, including PwD variants |
| `gender` | Gender-Neutral or Female-only including Supernumerary |
| `opening_rank` | Parsed integer opening rank |
| `closing_rank` | Parsed integer closing rank |
| `rank_suffix` | `P` for preparatory ranks, otherwise blank |
| `opening_rank_raw` | Original opening rank text |
| `closing_rank_raw` | Original closing rank text |
| `source_url` | Official page URL |
| `downloaded_at` | Snapshot timestamp |

The Excel files include a wide sheet with one row per
`(Institute, Academic Program Name, Quota, Seat Type, Gender)` combination and
paired `<YEAR>_R<round>_Opening` / `<YEAR>_R<round>_Closing` columns.

## Repository Layout

```text
src/josaa_csab_pipeline/   Installable CLI package
scripts/                   Pipeline implementation modules
docs/                      User and contributor documentation
tests/                     Lightweight tests and fixtures
data/                      Generated raw and processed data, ignored by Git
output/                    Generated Excel and validation reports, ignored by Git
```

## Documentation

- [Installation](docs/installation.md)
- [Usage](docs/usage.md)
- [Data Sources](docs/data-sources.md)
- [Output Schema](docs/output-schema.md)
- [Troubleshooting](docs/troubleshooting.md)
- [Development](docs/development.md)

## License

Code in this repository is released under the [MIT License](LICENSE).

The official counselling data is published by its respective official sources.
This project does not claim ownership of that data and does not redistribute the
generated datasets by default.
# JoSAA OR-CR Pipeline (2016-2025)

End-to-end pipeline that downloads JoSAA Opening/Closing Rank (OR-CR) data
for every year from 2016 through 2025 inclusive and every round JoSAA exposes,
normalizes it into a strict canonical schema, and ships a wide combination-row
Excel workbook plus an auditable validation report.

All work happens inside this folder only. The pipeline does not read or write
anywhere else on the machine.

## Sources

- 2016-2024: `https://josaa.admissions.nic.in/applicant/seatmatrix/OpeningClosingRankArchieve.aspx`
- 2025: `https://josaa.admissions.nic.in/Applicant/seatallotmentresult/currentorcr.aspx`
- Cross-check (validation only): `PardhavMaradani/josaa-sql-interface` on GitHub.

## Setup

```powershell
python -m pip install -r requirements.txt
```

Tested on Python 3.14 (Windows).

## Run

```powershell
# 1. Download every (year, round) freshly from JoSAA. Resumable.
python scripts\fetch_josaa.py

# 2. Normalize the per-(year, round) CSVs into a single canonical CSV.
python scripts\normalize_josaa.py

# 3. Build the wide combination-row Excel workbook.
python scripts\build_excel.py

# 4. Validate and produce the audit report (downloads cross-check data fresh).
python scripts\validate_josaa.py
```

Or run the full pipeline with `python scripts\run_pipeline.py` (convenience
wrapper that chains 1-4).

## Outputs

- `data/raw/official/<year>/r<round>/page.html` and `rows.csv`
  - Raw HTML snapshot for each (year, round) fetch and the parsed table.
- `data/raw/official/_logs/manifest.json`
  - Resumable manifest listing every (year, round), source URL, fetch time,
    row count, and whether parse succeeded.
- `data/raw/official/_logs/fetch.log` / `normalize.log` / `build_excel.log` / `validate.log`
  - Human-readable logs.
- `data/processed/josaa_orcr_normalized.csv`
  - Canonical long-form table powering both the Excel build and validation.
- `data/processed/josaa_orcr_dropped.csv`
  - Rows that failed strict normalization with reasons.
- `data/raw/crosscheck/`
  - Freshly-downloaded reference CSVs used only for validation comparisons.
- `output/josaa_orcr_2016_2025_wide.xlsx`
  - **Primary deliverable.** Main sheet `Wide_ORCR` has one row per
    `(Institute, Academic Program Name, Quota, Seat Type, Gender)` combination,
    with paired `<YEAR>_R<round>_Opening` / `<YEAR>_R<round>_Closing` columns
    for every discovered (year, round). Blanks where JoSAA had no row for that
    combination in that (year, round).
- `output/validation_report.xlsx`
  - Coverage, duplicate detection, rank-quirk catalog, cross-check mismatches,
    and spot-check rows.

## Data Model

Canonical schema in `data/processed/josaa_orcr_normalized.csv`:

| column            | description                                                |
|-------------------|------------------------------------------------------------|
| year              | 2016-2025                                                  |
| round             | 1-7 depending on year                                      |
| institute_type    | IIT / NIT / IIIT / IIEST / GFTI (derived from name)        |
| institute         | Whitespace-normalized institute name                       |
| academic_program  | Whitespace-normalized program text                         |
| quota             | AI, HS, OS, JK, LA, GO, AP, etc                            |
| seat_type         | OPEN, EWS, OBC-NCL, SC, ST (with optional `(PwD)`)         |
| gender            | Gender-Neutral or Female-only (including Supernumerary)    |
| opening_rank      | integer opening rank                                       |
| closing_rank      | integer closing rank                                       |
| rank_suffix       | `P` if either rank is preparatory, else empty              |
| opening_rank_raw  | original JoSAA text for opening rank (preserved verbatim)  |
| closing_rank_raw  | original JoSAA text for closing rank (preserved verbatim)  |
| source_url        | exact URL the row came from                                |
| downloaded_at     | ISO timestamp of the fresh download                        |

## Quirks Handled

- **Gender = "NA" in 2016/2017.** JoSAA introduced the female-supernumerary
  system in 2018; before that, every row's gender is `NA`. The pipeline maps
  pre-2018 `NA` to `Gender-Neutral` so combinations are stable across years.
- **Preparatory ranks.** JoSAA appends `P` to ranks that come from the
  Preparatory rank list. The pipeline preserves the suffix in `rank_suffix`
  and keeps the numeric value in `opening_rank` / `closing_rank`. In the
  wide Excel sheet, the suffix is appended to the rank string (e.g. `238P`).
- **Decimal ranks (legacy 2016/2017 quirk).** Some rows show ranks like
  `650.1`. The integer part is treated as the rank; the `.N` tie-breaker is
  preserved in `opening_rank_raw`.
- **Scientific notation (legacy 2016/2017 quirk).** Some rows show very large
  ranks as `1.02614e+006`. The pipeline expands to the integer `1026140`
  and preserves the original in `*_raw`.
- **Double spaces in institute names.** JoSAA's archive page sometimes returns
  `Indian Institute  of Technology Bombay` with a double space. The pipeline
  collapses internal whitespace.

## Re-running and Resuming

The fetch step is resumable. If interrupted, just rerun
`python scripts\fetch_josaa.py` and it will skip (year, round) pairs already
present in `manifest.json`. Pass `--force` to refetch.

`python scripts\fetch_josaa.py --years 2024 2025` lets you target specific
years (useful for refreshing 2025 as JoSAA publishes new rounds).

## Performance

The fetch and build steps both support parallelism. Output bytes are
identical regardless of worker count: ordering is preserved by sorting
results by `(year, round)` before writing, the manifest schema is unchanged,
and Excel sheet names and column order are byte-stable.

### `fetch_josaa.py --workers N`

Years are independent (each year opens its own ASP.NET WebForms session),
so the downloader runs **years in parallel** while keeping rounds inside
a year sequential (rounds share session state). Each worker process owns
its own Playwright browser; the shared `manifest.json` is updated under a
`multiprocessing.Manager` lock after every round.

```powershell
# Default: 4 workers, 1.5 s + jitter sleep between rounds inside a year.
python scripts\fetch_josaa.py

# Refresh just 2024 + 2025 in parallel (one browser per year):
python scripts\fetch_josaa.py --workers 6 --force --years 2024 2025

# Single-process fallback (old behaviour):
python scripts\fetch_josaa.py --workers 1
```

Bounds:

- Hard cap: 10 workers.
- Soft cap: 6 workers (silently clamped above this to avoid JoSAA
  rate-limiting / IP block).
- Effective workers is `min(--workers, years_to_fetch, 6)`.

Measured wall-clock on this machine (Python 3.14, Windows):

| Workload                         | Serial (`--workers 1`) | Parallel (`--workers 6`) |
| -------------------------------- | ---------------------: | -----------------------: |
| `--years 2024 2025` (10 rounds)  |                ~5 min |                  **3.5 min** (2 year-workers) |
| full 2016-2025 (62 rounds)       |               ~26 min |                  **~6 min** (6 year-workers, est.) |
| `normalize_josaa.py` (62 snaps)  |                ~6.7 min |                  **~2.3 min** (`--workers 4`) |
| `build_excel.py` (523k raw rows) |                ~4.3 min |                  **~1.7 min** (write-only) |

Pick `--workers 1` when debugging, `--workers 4` (default) on a 4-core
machine, and `--workers 6` to cap the throughput JoSAA will tolerate.
Higher values are silently clamped to 6.

## CSAB Special OR-CR Pipeline (2021-2025)

A second, independent pipeline downloads the CSAB Special counselling
opening/closing ranks for every year CSAB exposes (2021-2025). It
produces its **own** workbook so JoSAA outputs are never modified.

### Sources

- 2021-2024 archive: `https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/openingclosingrankarchieve.aspx`
- 2025 current: `https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/currentorcr.aspx`

### Run

```powershell
# End-to-end (fetch -> normalize -> excel -> validate). Resumable.
python scripts\run_csab_pipeline.py

# Or each step individually:
python scripts\fetch_csab.py          # downloads 11 (year, round) snapshots
python scripts\normalize_csab.py      # -> data/processed/csab_special_orcr_normalized.csv
python scripts\build_csab_excel.py    # -> output/csab_special_orcr_2021_2025_wide.xlsx
python scripts\validate_csab.py       # -> output/csab_validation_report.xlsx
```

### Outputs

- `data/raw/csab_official/<year>/R<n>/all.html` -- raw GridView HTML snapshot.
- `data/raw/csab_official/manifest.json` -- resumable fetch manifest.
- `data/raw/csab_official/_logs/*.log` -- per-step logs.
- `data/processed/csab_special_orcr_normalized.csv` -- canonical long-form
  table (47,066 rows across the 11 published (year, round) pairs).
- `data/processed/csab_special_orcr_dropped.csv` -- rows that failed strict
  parsing (zero on the current snapshots).
- `output/csab_special_orcr_2021_2025_wide.xlsx` -- **primary CSAB deliverable.**
  - `Wide_ORCR` -- one row per `(Institute, Academic Program Name, Quota,
    Seat Type, Gender)` combination with paired `<YEAR>_R<N>_Opening` /
    `<YEAR>_R<N>_Closing` columns for every (year, round) discovered.
  - `Source_Log`, `Validation_Summary`, `Missing_Flag`, `Raw_Normalized`
    supporting sheets mirroring the JoSAA workbook layout.
- `output/csab_validation_report.xlsx` -- schema checks, round completeness,
  row counts by year/round/institute-type, category/quota audits, duplicate
  identity check, dropped rows, workbook structural self-audit, and a
  random spot-check sample.

### Coverage

| Year | Round | Rows parsed |
|------|-------|-------------|
| 2021 | 1, 2  | 3 965 + 2 626 = 6 591 |
| 2022 | 1, 2  | 5 006 + 3 087 = 8 093 |
| 2023 | 1, 2  | 5 352 + 3 415 = 8 767 |
| 2024 | 1, 2  | 6 076 + 3 658 = 9 734 |
| 2025 | 1, 2, 3 | 6 753 + 3 791 + 3 337 = 13 881 |
| **Total** | **11 (year, round) pairs** | **47 066** |

The wide workbook collapses these to 9 171 unique
`(Institute, Academic Program, Quota, Seat Type, Gender)` combinations
across all five years.

### CSAB-Specific Quirks Handled

- **No `Seat Type` / `Gender` dropdowns.** CSAB Special exposes only Year
  (archive), Round, Institute Type, Institute, and Branch. Every Seat
  Type / Gender row arrives in the same GridView, so the fetcher does
  not set those filters.
- **2025 long-form Quota labels.** The 2025 `currentorcr.aspx` page
  renders Quota as the full human label ("All India", "Home State",
  "Jammu & Kashmir (UT)", "Home State for Goa", "Ladakh (UT)") whereas
  the 2021-2024 archive uses JoSAA-style short codes ("AI", "HS", "JK",
  "GO", "LA"). The normalizer maps the 2025 labels to the same short
  codes so identity keys join cleanly across years.
- **Merged DASA + CSAB-Special page in 2025.** The 2025 GridView includes
  DASA (Direct Admission of Students Abroad) rows alongside CSAB-Special
  rows. They are preserved verbatim with canonical `DASA-CIWG` and
  `DASA-NCIWG` quota codes.
- **CSAB year range.** Only 2021-2025 is supported. The CSAB archive
  page does not publish 2016-2020 data (use the JoSAA pipeline for those
  years).

### `normalize_josaa.py --workers N`

HTML parsing is CPU-bound (each snapshot is ~14 MB of GridView markup).
Pass `--workers 4` to parse snapshots in parallel; the resulting
`josaa_orcr_normalized.csv` is byte-equivalent to the sequential build
because results are reassembled in canonical `(year, round)` order before
writing. Default is 1 to keep the old behaviour exactly. Speedup is
roughly proportional to the number of cores up to ~4 workers.

### `build_excel.py`

The workbook is now written with openpyxl's `write_only=True` streaming
mode, which cuts total build time roughly in half on this machine (measured
~4.3 min -> ~1.7 min for 523k `Raw_Normalized` rows). Sheet names, column
ordering, and identity-row ordering are unchanged.
