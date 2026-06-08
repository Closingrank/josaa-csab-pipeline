# Output Schema

## Normalized CSVs

The normalized CSV files are the long-form source for the Excel workbooks:

- `data/processed/josaa_orcr_normalized.csv`
- `data/processed/csab_special_orcr_normalized.csv`

Core columns:

- `year`
- `round`
- `institute_type`
- `institute`
- `academic_program`
- `quota`
- `seat_type`
- `gender`
- `opening_rank`
- `closing_rank`
- `rank_suffix`
- `opening_rank_raw`
- `closing_rank_raw`
- `source_url`
- `downloaded_at`

Dropped or unparseable rows are written separately:

- `data/processed/josaa_orcr_dropped.csv`
- `data/processed/csab_special_orcr_dropped.csv`

## Excel Workbooks

Primary outputs:

- `output/josaa_orcr_2016_2025_wide.xlsx`
- `output/csab_special_orcr_2021_2025_wide.xlsx`

Workbook sheets:

- `Wide_ORCR`: one row per institute/program/quota/category/gender combination.
- `Source_Log`: source URLs and snapshot metadata.
- `Validation_Summary`: high-level counts and consistency checks.
- `Missing_Flag`: explains blank values in the wide sheet.
- `Raw_Normalized`: long-form rows used to create the workbook.

Preparatory ranks preserve their `P` suffix in display columns while retaining
the numeric portion in normalized rank columns.
