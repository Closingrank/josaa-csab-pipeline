# Usage

## Full Pipelines

Run JoSAA 2016-2025:

```bash
josaa-csab run-josaa
```

Run CSAB Special 2021-2025:

```bash
josaa-csab run-csab
```

Both commands create `data/` and `output/` in the current directory by default.
Use `--workdir` to keep generated files somewhere else:

```bash
josaa-csab run-josaa --workdir ./runs/josaa
josaa-csab run-csab --workdir ./runs/csab
```

## Partial Runs

Fetch only recent years:

```bash
josaa-csab run-josaa --years 2024 2025
josaa-csab run-csab --years 2024 2025
```

Skip downloading and rebuild from existing snapshots:

```bash
josaa-csab run-josaa --skip-fetch
josaa-csab run-csab --skip-fetch
```

Force a clean refetch:

```bash
josaa-csab run-josaa --force
josaa-csab run-csab --force
```

## Individual Stages

JoSAA:

```bash
josaa-csab fetch-josaa --years 2025
josaa-csab normalize-josaa --workers 4
josaa-csab build-josaa-excel
josaa-csab validate-josaa
```

CSAB Special:

```bash
josaa-csab fetch-csab --years 2025
josaa-csab normalize-csab --workers 2
josaa-csab build-csab-excel
josaa-csab validate-csab
```

## Outputs

- `output/josaa_orcr_2016_2025_wide.xlsx`
- `output/csab_special_orcr_2021_2025_wide.xlsx`
- `output/validation_report.xlsx`
- `output/csab_validation_report.xlsx`

Generated artifacts are ignored by Git so the repository stays lightweight.
