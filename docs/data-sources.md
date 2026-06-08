# Data Sources

The pipeline downloads data from official public counselling pages and stores a
raw HTML snapshot before parsing. This makes the transformation auditable and
allows interrupted runs to resume.

## JoSAA

- Archive years: 2016-2024
- Current year endpoint: 2025
- Raw snapshots: `data/raw/official/<year>/R<round>/all.html`
- Manifest: `data/raw/official/manifest.json`
- Normalized CSV: `data/processed/josaa_orcr_normalized.csv`

## CSAB Special

- Archive years: 2021-2024
- Current year endpoint: 2025
- Raw snapshots: `data/raw/csab_official/<year>/R<round>/all.html`
- Manifest: `data/raw/csab_official/manifest.json`
- Normalized CSV: `data/processed/csab_special_orcr_normalized.csv`

## Important Notes

- The project is not affiliated with JoSAA, CSAB, NIC, or any counselling body.
- The MIT license applies to this code, not to official source data.
- Official websites can change markup or rate-limit requests. If a scraper
  fails, check the troubleshooting guide and verify the source page manually.
