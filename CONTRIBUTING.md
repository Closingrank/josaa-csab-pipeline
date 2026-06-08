# Contributing

Thanks for helping improve this project.

## Local Setup

```bash
python -m venv .venv
python -m pip install -e .[dev]
python -m playwright install chromium
```

## Before Opening A Pull Request

Run:

```bash
python -m pytest
python -m ruff check .
```

Do not commit generated files from `data/`, `output/`, Excel files, PDFs, local
virtual environments, or logs.

## Pull Request Guidelines

- Explain what changed and why.
- Mention whether output schemas or filenames changed.
- Add or update tests for parsing and normalization changes.
- Avoid live website calls in tests; use small fixtures instead.
