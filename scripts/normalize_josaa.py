"""Normalize raw JoSAA OR-CR HTML snapshots into one canonical CSV.

Reads every snapshot recorded in ``data/raw/official/manifest.json``,
parses its GridView, and writes:

* ``data/processed/josaa_orcr_normalized.csv`` -- one row per
  ``(year, round, institute, academic_program, quota, seat_type, gender)``.
* ``data/processed/josaa_orcr_dropped.csv`` -- every odd / unparseable row
  with a reason and the source URL, so nothing is silently lost.

The expected GridView header is::

    Institute | Academic Program Name | Quota | Seat Type | Gender |
    Opening Rank | Closing Rank

Performance
-----------
HTML parsing is CPU-bound (each snapshot is ~14 MB of generated GridView
markup). When ``--workers > 1`` the per-(year, round) parse step runs in
a ``ProcessPoolExecutor``; results are still concatenated in deterministic
``(year, round)`` order so the canonical CSV is byte-stable. Default is 1
to keep behaviour identical to the original single-process implementation;
pass ``--workers 4`` to halve the wall time on a typical 8-core machine.
"""

from __future__ import annotations

import argparse
import csv
import json
import logging
import os
import re
import sys
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

import pandas as pd
from bs4 import BeautifulSoup

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
RAW = ROOT / "data" / "raw" / "official"
LOG_DIR = RAW / "_logs"
MANIFEST_PATH = RAW / "manifest.json"
PROCESSED_DIR = ROOT / "data" / "processed"
NORMALIZED_CSV = PROCESSED_DIR / "josaa_orcr_normalized.csv"
DROPPED_CSV = PROCESSED_DIR / "josaa_orcr_dropped.csv"

GRID_ID = "ctl00_ContentPlaceHolder1_GridView1"
NO_DATA_ID = "ctl00_ContentPlaceHolder1_lblerror"

EXPECTED_HEADER = [
    "Institute",
    "Academic Program Name",
    "Quota",
    "Seat Type",
    "Gender",
    "Opening Rank",
    "Closing Rank",
]


def _setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("normalize_josaa")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    fh = logging.FileHandler(LOG_DIR / "normalize.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


log = _setup_logger()


# --------------------------------------------------------------------------- #
# Parsing helpers
# --------------------------------------------------------------------------- #


_WS = re.compile(r"\s+")


def _clean(s: str) -> str:
    """Collapse internal whitespace and trim, matching what JoSAA renders."""
    return _WS.sub(" ", s).strip()


_RANK_RE = re.compile(
    r"^\s*(\d+)(?:\.(\d+))?\s*(P?)\s*$", re.IGNORECASE
)


def parse_rank(value: str) -> tuple[int | None, str]:
    """Return ``(numeric, suffix)``.

    JoSAA encodes preparatory ranks as e.g. ``"238P"``. Decimal ranks such
    as ``650.1`` (seen in 2016-2017) keep the fractional part in
    ``rank_suffix`` (``.1``) while the integer portion goes to
    ``opening_rank`` / ``closing_rank``.
    """
    if value is None:
        return None, ""
    s = str(value).strip()
    if not s or s.upper() in {"N/A", "--", "-"}:
        return None, ""
    # Scientific notation occasionally appears in very large ranks.
    if re.search(r"[eE]", s):
        try:
            return int(float(s)), ""
        except ValueError:
            return None, ""
    m = _RANK_RE.match(s)
    if not m:
        return None, ""
    base = int(m.group(1))
    frac = m.group(2) or ""
    p = (m.group(3) or "").upper()
    suffix = p or (f".{frac}" if frac else "")
    return base, suffix


def classify_institute(name: str) -> str:
    """Guess JoSAA's institute-type bucket from the institute name.

    JoSAA uses 4 broad buckets in its dropdown:
    ``IIT``, ``NIT``, ``IIIT`` (3IT in the form), and ``Other-GFTI`` (CFI).
    The result table never carries this column, so we infer it.
    """
    n = name.lower()
    if "indian institute of technology" in n:
        return "IIT"
    if "indian institute of information technology" in n:
        return "IIIT"
    if "national institute of technology" in n:
        return "NIT"
    if (
        "indian institute of engineering science and technology" in n
        or n.startswith("iiest")
    ):
        return "IIEST"
    return "Other-GFTI"


def extract_rows(html: str) -> tuple[list[dict], list[dict]]:
    """Return ``(good, dropped)`` rows parsed from a single HTML snapshot."""
    soup = BeautifulSoup(html, "lxml")
    grid = soup.find(id=GRID_ID)
    good: list[dict] = []
    dropped: list[dict] = []
    if grid is None:
        err = soup.find(id=NO_DATA_ID)
        msg = _clean(err.get_text()) if err else "no grid and no lblerror"
        dropped.append({"reason": "no-grid", "raw": msg[:200]})
        return good, dropped

    trs = grid.find_all("tr")
    if not trs:
        dropped.append({"reason": "empty-grid", "raw": ""})
        return good, dropped

    header_cells = [_clean(td.get_text()) for td in trs[0].find_all(["th", "td"])]
    if header_cells != EXPECTED_HEADER:
        dropped.append({
            "reason": "unexpected-header",
            "raw": " | ".join(header_cells)[:400],
        })
        return good, dropped

    for tr in trs[1:]:
        cells = [_clean(td.get_text()) for td in tr.find_all(["th", "td"])]
        if not cells or all(c == "" for c in cells):
            continue
        if len(cells) != 7:
            dropped.append({
                "reason": "wrong-col-count",
                "raw": " | ".join(cells)[:400],
            })
            continue
        inst, prog, quota, seat, gender, op, cl = cells
        # Older years (2016-2017) use ``NA`` when gender was not split.
        if not gender or gender.upper() == "NA":
            gender = "NA"
        op_num, op_sfx = parse_rank(op)
        cl_num, cl_sfx = parse_rank(cl)
        if op_num is None and op:
            dropped.append({
                "reason": "bad-opening-rank",
                "raw": f"opening='{op}' row='{cells}'",
            })
            continue
        if cl_num is None and cl:
            dropped.append({
                "reason": "bad-closing-rank",
                "raw": f"closing='{cl}' row='{cells}'",
            })
            continue
        suffix = op_sfx or cl_sfx
        good.append({
            "institute_type": classify_institute(inst),
            "institute": inst,
            "academic_program": prog,
            "quota": quota,
            "seat_type": seat,
            "gender": gender,
            "opening_rank": op_num,
            "closing_rank": cl_num,
            "rank_suffix": suffix,
        })
    return good, dropped


# --------------------------------------------------------------------------- #
# Worker (parallel parse path)
# --------------------------------------------------------------------------- #


def _parse_one(task: dict) -> dict:
    """Parse one (year, round) snapshot. Returns rows ready to append.

    Designed to be picklable: takes/returns plain dicts/lists.
    """
    snap_abs = Path(task["snap_abs"])
    year = int(task["year"])
    round_ = int(task["round"])
    if not snap_abs.exists():
        return {
            "key": task["key"],
            "year": year,
            "round": round_,
            "good": [],
            "dropped": [],
            "missing": True,
        }
    html = snap_abs.read_text(encoding="utf-8")
    good, dropped = extract_rows(html)
    return {
        "key": task["key"],
        "year": year,
        "round": round_,
        "snapshot": task["snap_rel"],
        "source_url": task.get("source_url") or "",
        "downloaded_at": task.get("fetched_at") or "",
        "good": good,
        "dropped": dropped,
        "missing": False,
    }


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def _collect_tasks(entries: dict) -> list[dict]:
    """Build the ordered task list from the manifest (only OK entries)."""
    keys = sorted(entries.keys(), key=lambda k: (
        int(entries[k].get("year", 0)),
        int(entries[k].get("round", 0)),
    ))
    out = []
    for k in keys:
        e = entries[k]
        if e.get("status") not in ("done", "empty"):
            log.info("skip %s status=%s", k, e.get("status"))
            continue
        snap_rel = e.get("snapshot")
        if not snap_rel:
            continue
        out.append({
            "key": k,
            "year": int(e["year"]),
            "round": int(e["round"]),
            "snap_rel": snap_rel,
            "snap_abs": str(RAW / snap_rel),
            "source_url": e.get("source_url"),
            "fetched_at": e.get("fetched_at"),
        })
    return out


def _run(workers: int) -> int:
    if not MANIFEST_PATH.exists():
        log.error("manifest %s does not exist -- run fetch_josaa.py first", MANIFEST_PATH)
        return 2
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    entries = manifest.get("entries", {})

    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)

    tasks = _collect_tasks(entries)
    if not tasks:
        log.error("no done/empty entries to parse")
        return 0

    log.info("parsing %d snapshots with workers=%d", len(tasks), workers)
    results: dict[tuple[int, int], dict] = {}

    if workers <= 1:
        # Sequential path -- byte-identical to the original behaviour.
        for t in tasks:
            res = _parse_one(t)
            if res.get("missing"):
                log.warning("snapshot missing for %s: %s", t["key"], t["snap_abs"])
                continue
            log.info("%s -> good=%d dropped=%d",
                     t["key"], len(res["good"]), len(res["dropped"]))
            results[(res["year"], res["round"])] = res
    else:
        # Parallel parse, but **deterministic concatenation**: workers may
        # finish in any order; we key by (year, round) and walk that key
        # space in sorted order when assembling the final lists. This is
        # what guarantees the output CSV stays byte-equivalent to the
        # sequential build.
        with ProcessPoolExecutor(max_workers=workers) as ex:
            futures = {ex.submit(_parse_one, t): t for t in tasks}
            for fut in as_completed(futures):
                t = futures[fut]
                try:
                    res = fut.result()
                except Exception as e:
                    log.exception("parse failed for %s: %s", t["key"], e)
                    continue
                if res.get("missing"):
                    log.warning("snapshot missing for %s: %s", t["key"], t["snap_abs"])
                    continue
                log.info("%s -> good=%d dropped=%d",
                         t["key"], len(res["good"]), len(res["dropped"]))
                results[(res["year"], res["round"])] = res

    # Assemble in canonical (year, round) order regardless of worker order.
    good_rows: list[dict] = []
    dropped_rows: list[dict] = []
    for key_yr in sorted(results.keys()):
        res = results[key_yr]
        for row in res["good"]:
            row["year"] = res["year"]
            row["round"] = res["round"]
            row["source_url"] = res["source_url"]
            row["downloaded_at"] = res["downloaded_at"]
            good_rows.append(row)
        for d in res["dropped"]:
            d["year"] = res["year"]
            d["round"] = res["round"]
            d["snapshot"] = res["snapshot"]
            d["source_url"] = res["source_url"]
            dropped_rows.append(d)

    if not good_rows:
        log.error("no rows parsed -- normalized CSV will be empty")

    columns = [
        "year", "round", "institute_type", "institute", "academic_program",
        "quota", "seat_type", "gender", "opening_rank", "closing_rank",
        "rank_suffix", "source_url", "downloaded_at",
    ]
    df = pd.DataFrame(good_rows, columns=columns)
    df["gender"] = df["gender"].astype(str)
    df["opening_rank"] = pd.to_numeric(df["opening_rank"], errors="coerce").astype("Int64")
    df["closing_rank"] = pd.to_numeric(df["closing_rank"], errors="coerce").astype("Int64")
    # Write with quoting so literal ``NA`` gender values are not read back as
    # missing by pandas (default na_values includes "NA").
    df.to_csv(
        NORMALIZED_CSV,
        index=False,
        encoding="utf-8",
        quoting=csv.QUOTE_NONNUMERIC,
    )
    log.info("wrote %s (%d rows)", NORMALIZED_CSV, len(df))

    drop_df = pd.DataFrame(dropped_rows)
    drop_df.to_csv(DROPPED_CSV, index=False, encoding="utf-8")
    log.info("wrote %s (%d dropped rows)", DROPPED_CSV, len(drop_df))

    log.info("rows by year:")
    for year, group in df.groupby("year"):
        log.info("  %d: %d rows  (%s)", year, len(group),
                 ", ".join(f"R{r}={c}" for r, c in group["round"].value_counts().sort_index().items()))
    return 0


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument(
        "--workers", type=int, default=1,
        help=(
            "Parallel snapshot parsers (default 1 = original sequential "
            "behaviour). Output ordering is preserved by sorting results by "
            "(year, round) before writing, so any --workers value produces "
            "byte-identical CSV output."
        ),
    )
    args = ap.parse_args()
    workers = max(1, args.workers)
    return _run(workers)


if __name__ == "__main__":
    raise SystemExit(main())
