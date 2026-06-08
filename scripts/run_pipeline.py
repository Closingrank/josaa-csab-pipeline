"""Run the full JoSAA OR-CR pipeline end-to-end (fetch -> normalize -> excel -> validate)."""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
PY = Path(sys.executable)


def run(script: str, *args: str) -> None:
    cmd = [str(PY), str(ROOT / "scripts" / script), *args]
    print(">>", " ".join(cmd), flush=True)
    subprocess.run(cmd, cwd=ROOT, check=True)


def main() -> int:
    run("fetch_josaa.py", "--years", "2016-2025")
    run("normalize_josaa.py")
    run("build_excel.py")
    run("validate_josaa.py")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
