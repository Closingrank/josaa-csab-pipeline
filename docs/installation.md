# Installation

## Requirements

- Python 3.10 or newer
- A stable internet connection for official JoSAA/CSAB pages
- Chromium installed through Playwright

## From GitHub

```bash
git clone https://github.com/your-username/josaa-csab-orcr-pipeline.git
cd josaa-csab-orcr-pipeline
python -m venv .venv
```

Activate the environment.

Windows PowerShell:

```powershell
.\.venv\Scripts\Activate.ps1
```

macOS/Linux:

```bash
source .venv/bin/activate
```

Install the package:

```bash
python -m pip install --upgrade pip
python -m pip install -e .[dev]
python -m playwright install chromium
```

## User Install

After the project is published on GitHub, users can install directly from the
repository:

```bash
python -m pip install "git+https://github.com/your-username/josaa-csab-orcr-pipeline.git"
python -m playwright install chromium
```

## Verify Installation

```bash
josaa-csab --help
josaa-csab run-josaa --help
josaa-csab run-csab --help
```
