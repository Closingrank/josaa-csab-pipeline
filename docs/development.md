# Development

## Setup

```bash
python -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -e .[dev]
python -m playwright install chromium
```

On Windows PowerShell, activate with:

```powershell
.\.venv\Scripts\Activate.ps1
```

## Checks

```bash
python -m pytest
python -m ruff check .
python -m build
```

## Development Principles

- Do not commit generated data, Excel files, PDFs, or raw snapshots.
- Keep JoSAA and CSAB source-specific parsing rules separate unless the logic is
  truly shared.
- Prefer small fixtures in `tests/fixtures/` over live website calls in tests.
- Do not run live scraping in CI.
- Preserve output filenames and schemas unless a release note explains the
  change.

## Release Checklist

1. Run tests and linting.
2. Run at least one local smoke test, such as `josaa-csab --help`.
3. Update `CHANGELOG.md`.
4. Confirm `data/`, `output/`, `.venv/`, and generated spreadsheets are not
   staged for commit.
