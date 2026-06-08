"""Build the wide JoSAA OR-CR Excel workbook.

Pivots ``data/processed/josaa_orcr_normalized.csv`` into one row per
combination key ``(institute, academic_program, quota, seat_type, gender)``
with paired ``<YEAR>_R<N>_Opening`` / ``<YEAR>_R<N>_Closing`` columns for
every (year, round) discovered.

Writes ``output/josaa_orcr_2016_2025_wide.xlsx`` with the following sheets:

* ``Wide_ORCR``           -- the main pivot (combination rows).
* ``Source_Log``          -- one row per (year, round) snapshot + URL.
* ``Validation_Summary``  -- row counts, distinct combinations, suffix counts.
* ``Missing_Flag``        -- explains blank cells in ``Wide_ORCR``.
* ``Raw_Normalized``      -- the underlying long-form CSV (~520k rows).

Performance
-----------
The workbook is written using openpyxl's ``write_only=True`` mode. That
mode trades random-access cell editing for a streaming row writer, which
gives us a roughly 5-10x speedup on the very large ``Raw_Normalized`` sheet
(523k rows) while keeping the smaller sheets perfectly readable in Excel.
"""

from __future__ import annotations

import json
import logging
import os
import sys
import time
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
RAW = ROOT / "data" / "raw" / "official"
MANIFEST_PATH = RAW / "manifest.json"
PROCESSED = ROOT / "data" / "processed"
NORMALIZED_CSV = PROCESSED / "josaa_orcr_normalized.csv"
OUTPUT_DIR = ROOT / "output"
EXCEL_PATH = OUTPUT_DIR / "josaa_orcr_2016_2025_wide.xlsx"
LOG_DIR = RAW / "_logs"

IDENT_COLS = ["Institute", "Academic Program Name", "Quota", "Seat Type", "Gender"]


def _setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("build_excel")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    fh = logging.FileHandler(LOG_DIR / "build_excel.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


log = _setup_logger()


def _rank_to_str(value, suffix: str) -> str:
    """Format a rank for Excel: ``123`` -> ``"123"``, ``123 + 'P'`` -> ``"123P"``.

    Returns an empty string when the rank is missing.
    """
    if pd.isna(value):
        return ""
    try:
        v = int(value)
    except (TypeError, ValueError):
        return ""
    return f"{v}{suffix or ''}"


def _df_to_ws(
    ws,
    df: pd.DataFrame,
    *,
    chunk_rows: int = 50_000,
) -> None:
    """Stream a DataFrame into a write-only worksheet, header row first.

    The hot path that matters here is ``Raw_Normalized`` (~523k rows,
    13 cols, mixed dtypes). The fastest portable recipe we found:

    1. Convert the frame to ``object`` numpy once, replacing every
       pandas missing-value flavour (NaN / NaT / pd.NA) with Python
       ``None`` so openpyxl emits an empty cell without further checks.
    2. Iterate the resulting 2D ndarray with ``ndarray.tolist()`` which
       materialises Python list rows much faster than ``itertuples``.

    The chunking keeps peak memory bounded for very wide frames; the
    533k-row Raw sheet only needs ~150 MB transiently per chunk.
    """
    cols = [str(c) for c in df.columns]
    ws.append(cols)
    n = len(df)
    if n == 0:
        return
    start = 0
    while start < n:
        end = min(start + chunk_rows, n)
        chunk = df.iloc[start:end]
        # ``where(notna, None)`` turns NaN/NaT/pd.NA into Python None inside
        # an object array, which openpyxl writes as an empty cell. This is
        # significantly faster than calling pd.isna() per cell in Python.
        arr = chunk.astype(object).where(chunk.notna(), None).to_numpy()
        for row in arr.tolist():
            ws.append(row)
        start = end


def main() -> int:
    if not NORMALIZED_CSV.exists():
        log.error("%s missing -- run normalize_josaa.py first", NORMALIZED_CSV)
        return 2

    df = pd.read_csv(
        NORMALIZED_CSV,
        dtype={"rank_suffix": str, "gender": str},
        keep_default_na=False,
        na_values=[""],
    )
    if df.empty:
        log.error("normalized CSV is empty")
        return 3

    df["rank_suffix"] = df["rank_suffix"].fillna("")
    # Format opening/closing including P suffix when present.
    df["opening_value"] = df.apply(
        lambda r: _rank_to_str(r["opening_rank"], r["rank_suffix"]), axis=1
    )
    df["closing_value"] = df.apply(
        lambda r: _rank_to_str(r["closing_rank"], r["rank_suffix"]), axis=1
    )

    df["year_round"] = df["year"].astype(int).astype(str) + "_R" + df["round"].astype(int).astype(str)

    # The combination key uses official wording verbatim.
    df_rename = df.rename(columns={
        "institute": "Institute",
        "academic_program": "Academic Program Name",
        "quota": "Quota",
        "seat_type": "Seat Type",
        "gender": "Gender",
    })

    # Build year-round ordering -- by (year, round).
    yr_order = (
        df.assign(_y=df["year"].astype(int), _r=df["round"].astype(int))
          .drop_duplicates(["_y", "_r"])
          .sort_values(["_y", "_r"])
        ["year_round"].tolist()
    )

    # Pivot Opening
    log.info("pivoting opening ranks (%d unique year-rounds)...", len(yr_order))
    open_pivot = df_rename.pivot_table(
        index=IDENT_COLS,
        columns="year_round",
        values="opening_value",
        aggfunc="first",
    ).reindex(columns=yr_order)
    open_pivot.columns = [f"{c}_Opening" for c in open_pivot.columns]

    log.info("pivoting closing ranks...")
    close_pivot = df_rename.pivot_table(
        index=IDENT_COLS,
        columns="year_round",
        values="closing_value",
        aggfunc="first",
    ).reindex(columns=yr_order)
    close_pivot.columns = [f"{c}_Closing" for c in close_pivot.columns]

    # Interleave columns: 2016_R1_Opening, 2016_R1_Closing, 2016_R2_Opening, ...
    interleaved: list[str] = []
    for yr in yr_order:
        interleaved.extend([f"{yr}_Opening", f"{yr}_Closing"])

    wide = pd.concat([open_pivot, close_pivot], axis=1)[interleaved].reset_index()
    # Fill NA blanks with empty string so the workbook reads cleanly.
    for col in interleaved:
        if col in wide.columns:
            wide[col] = wide[col].fillna("")

    log.info("wide sheet: %d combination rows, %d (year, round) pairs",
             len(wide), len(yr_order))

    # --- supporting sheets -----------------------------------------------------
    manifest = {}
    if MANIFEST_PATH.exists():
        manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    source_rows = []
    for k, e in sorted(manifest.get("entries", {}).items()):
        source_rows.append({
            "Key": k,
            "Year": e.get("year"),
            "Round": e.get("round"),
            "Status": e.get("status"),
            "Rows_Estimate": e.get("rows_estimate"),
            "Snapshot": e.get("snapshot"),
            "Source_URL": e.get("source_url"),
            "Fetched_At": e.get("fetched_at"),
            "Error": e.get("error"),
        })
    source_log = pd.DataFrame(source_rows)

    val_rows = []
    val_rows.append({"Metric": "Combination rows", "Value": len(wide)})
    val_rows.append({"Metric": "(Year, Round) column pairs", "Value": len(yr_order)})
    val_rows.append({"Metric": "Underlying normalized rows", "Value": len(df)})
    val_rows.append({"Metric": "Distinct institutes", "Value": df["institute"].nunique()})
    val_rows.append({"Metric": "Distinct academic programs", "Value": df["academic_program"].nunique()})
    val_rows.append({"Metric": "Rows with preparatory (P) rank", "Value": int((df["rank_suffix"] == "P").sum())})
    for y in sorted(df["year"].unique()):
        sub = df[df["year"] == y]
        val_rows.append({"Metric": f"Year {y} rows", "Value": len(sub)})
    summary = pd.DataFrame(val_rows)

    missing_rows = []
    for yr in yr_order:
        op_col = f"{yr}_Opening"
        cl_col = f"{yr}_Closing"
        if op_col not in wide.columns:
            continue
        missing_rows.append({
            "Year_Round": yr,
            "Opening_blanks": int((wide[op_col] == "").sum()),
            "Closing_blanks": int((wide[cl_col] == "").sum()),
            "Combinations_with_data": int((wide[op_col] != "").sum()),
        })
    missing = pd.DataFrame(missing_rows)

    # Raw_Normalized: include the underlying long-form for traceability.
    raw_norm_cols = [
        "year", "round", "institute_type", "institute", "academic_program",
        "quota", "seat_type", "gender",
        "opening_rank", "closing_rank", "rank_suffix",
        "source_url", "downloaded_at",
    ]
    raw_norm = df[raw_norm_cols]

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    log.info("writing %s ...", EXCEL_PATH)
    t0 = time.time()

    # The whole workbook is built in write-only mode. The smaller sheets cost
    # only a few rows each, so write-only is fine for them too, and using one
    # consistent code path means a single ``wb.save`` produces a single valid
    # xlsx file. Sheet names and order must stay byte-identical with the
    # previous (pandas ExcelWriter) build:
    #   1. Wide_ORCR
    #   2. Source_Log
    #   3. Validation_Summary
    #   4. Missing_Flag
    #   5. Raw_Normalized  (potentially + Raw_Normalized_Note if truncated)
    wb = Workbook(write_only=True)

    ws_wide = wb.create_sheet("Wide_ORCR")
    _df_to_ws(ws_wide, wide)
    t_wide = time.time()
    log.info("  Wide_ORCR streamed in %.2fs", t_wide - t0)

    ws_src = wb.create_sheet("Source_Log")
    _df_to_ws(ws_src, source_log)

    ws_sum = wb.create_sheet("Validation_Summary")
    _df_to_ws(ws_sum, summary)

    ws_miss = wb.create_sheet("Missing_Flag")
    _df_to_ws(ws_miss, missing)

    # Excel cell limit is 1,048,576 rows (incl. header). Truncate
    # Raw_Normalized if it ever crosses that line.
    excel_limit = 1_048_575  # minus header
    if len(raw_norm) > excel_limit:
        log.warning(
            "Raw_Normalized has %d rows; truncating to %d for Excel",
            len(raw_norm), excel_limit,
        )
        ws_raw = wb.create_sheet("Raw_Normalized")
        _df_to_ws(ws_raw, raw_norm.iloc[:excel_limit])
        ws_note = wb.create_sheet("Raw_Normalized_Note")
        _df_to_ws(ws_note, pd.DataFrame([{
            "Note": (
                f"Raw_Normalized truncated to {excel_limit:,} rows "
                f"out of {len(raw_norm):,}; see "
                "data/processed/josaa_orcr_normalized.csv for the full data."
            )
        }]))
    else:
        ws_raw = wb.create_sheet("Raw_Normalized")
        t_raw_start = time.time()
        _df_to_ws(ws_raw, raw_norm)
        log.info(
            "  Raw_Normalized (%d rows) streamed in %.2fs",
            len(raw_norm), time.time() - t_raw_start,
        )

    t_save_start = time.time()
    wb.save(EXCEL_PATH)
    log.info("  workbook saved in %.2fs", time.time() - t_save_start)

    log.info("done -> %s (total %.2fs)", EXCEL_PATH, time.time() - t0)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
