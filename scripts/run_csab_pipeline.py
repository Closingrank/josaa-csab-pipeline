"""Run the full CSAB Special OR-CR pipeline end-to-end.

Chain: fetch_csab -> normalize_csab -> build_csab_excel -> validate_csab.

This wrapper does **not** touch the JoSAA artifacts. All CSAB outputs live
under their own dedicated paths:

* ``data/raw/csab_official/``           -- raw snapshots + manifest + logs
* ``data/processed/csab_special_orcr_normalized.csv``
* ``data/processed/csab_special_orcr_dropped.csv``
* ``output/csab_special_orcr_2021_2025_wide.xlsx`` (primary deliverable)
* ``output/csab_validation_report.xlsx``
"""

from __future__ import annotations

import argparse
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
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--years", nargs="+", default=["2021-2025"],
                    help="Years to fetch (default 2021-2025).")
    ap.add_argument("--workers", type=int, default=3,
                    help="Parallel year workers for fetch (default 3).")
    ap.add_argument("--parse-workers", type=int, default=2,
                    help="Parallel snapshot parsers for normalize (default 2).")
    ap.add_argument("--force", action="store_true",
                    help="Force re-fetch of all (year, round) snapshots.")
    ap.add_argument("--skip-fetch", action="store_true",
                    help="Skip the fetch step (use existing snapshots).")
    ap.add_argument("--skip-validate", action="store_true",
                    help="Skip the validation step.")
    args = ap.parse_args()

    if not args.skip_fetch:
        fetch_args = ["--years", *args.years,
                      "--workers", str(args.workers)]
        if args.force:
            fetch_args.append("--force")
        run("fetch_csab.py", *fetch_args)

    run("normalize_csab.py", "--workers", str(args.parse_workers))
    run("build_csab_excel.py")
    if not args.skip_validate:
        run("validate_csab.py")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
