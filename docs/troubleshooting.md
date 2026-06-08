# Troubleshooting

## `Executable doesn't exist` From Playwright

Install the browser binary:

```bash
python -m playwright install chromium
```

## Website Timeout Or Empty Table

Official counselling pages can be slow or temporarily unavailable. Retry with a
lower worker count:

```bash
josaa-csab run-josaa --workers 1
josaa-csab run-csab --workers 1
```

If the page structure changed, open the official site manually and compare the
dropdowns/table with the scraper code.

## Interrupted Run

Run the same command again. Fetch steps use manifests and skip snapshots that
were already downloaded successfully.

## Force Fresh Data

```bash
josaa-csab run-josaa --force
josaa-csab run-csab --force
```

## Large Excel Files

The JoSAA workbook is large. Close Excel before rebuilding, and make sure the
machine has enough free disk space. The builder uses streaming writes to reduce
memory usage.

## PowerShell Activation Error

If PowerShell blocks virtualenv activation, either use `cmd.exe`, Git Bash, or
adjust the execution policy for the current user:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```
