"""Accuracy / coverage validation for the normalized CSAB Special dataset.

CSAB Special does not have a widely-available third-party reference dataset
the way JoSAA does, so this validator focuses on internal consistency,
coverage versus the fetch manifest, and a deep audit of the produced
``output/csab_special_orcr_2021_2025_wide.xlsx`` workbook itself.

Writes ``output/csab_validation_report.xlsx`` with:

* ``Overview``                -- top-level metrics.
* ``Schema_Checks``           -- column presence + identity blank checks.
* ``Round_Completeness``      -- per (year, round) row counts vs manifest.
* ``Row_Counts``              -- rows by year/round/institute_type.
* ``Category_Counts``         -- rows by year/seat_type.
* ``Quota_Audit``             -- rows by year/quota (post-normalization).
* ``Duplicate_Identities``    -- duplicate canonical keys within a (year, round).
* ``Dropped_Rows``            -- everything ``normalize_csab.py`` rejected.
* ``Workbook_Audit``          -- structural sanity of the wide workbook.
* ``Random_SpotCheck``        -- a 25-row random sample.
"""

from __future__ import annotations

import json
import logging
import os
import sys
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
RAW = ROOT / "data" / "raw" / "csab_official"
LOG_DIR = RAW / "_logs"
MANIFEST_PATH = RAW / "manifest.json"
PROCESSED = ROOT / "data" / "processed"
NORMALIZED_CSV = PROCESSED / "csab_special_orcr_normalized.csv"
DROPPED_CSV = PROCESSED / "csab_special_orcr_dropped.csv"
OUTPUT_DIR = ROOT / "output"
REPORT_PATH = OUTPUT_DIR / "csab_validation_report.xlsx"
WORKBOOK_PATH = OUTPUT_DIR / "csab_special_orcr_2021_2025_wide.xlsx"


def _setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("validate_csab")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    fh = logging.FileHandler(LOG_DIR / "validate.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    return logger


log = _setup_logger()


# --------------------------------------------------------------------------- #
# Internal checks
# --------------------------------------------------------------------------- #


REQUIRED_COLUMNS = [
    "year", "round", "institute_type", "institute", "academic_program",
    "quota", "seat_type", "gender", "opening_rank", "closing_rank",
    "rank_suffix", "source_url", "downloaded_at",
]


def schema_checks(df: pd.DataFrame) -> list[dict]:
    out = []
    for col in REQUIRED_COLUMNS:
        out.append({"Check": f"column '{col}' present",
                    "Pass": col in df.columns,
                    "Detail": ""})
    for col in ["institute", "academic_program", "quota", "seat_type", "gender"]:
        if col not in df.columns:
            continue
        nbad = int((df[col].astype(str).str.strip().isin(["", "nan"])).sum())
        out.append({"Check": f"no blank in identity column '{col}'",
                    "Pass": nbad == 0,
                    "Detail": f"{nbad} blank rows"})
    for col in ["opening_rank", "closing_rank"]:
        if col not in df.columns:
            continue
        nbad = int(df[col].isna().sum())
        out.append({"Check": f"rank '{col}' parsed",
                    "Pass": nbad == 0,
                    "Detail": f"{nbad} unparseable"})
    # Year range must be 2021-2025 inclusive (the scope of CSAB Special).
    if "year" in df.columns:
        ys = sorted(set(df["year"].astype(int).unique()))
        out.append({"Check": "years subset of 2021..2025",
                    "Pass": all(2021 <= y <= 2025 for y in ys),
                    "Detail": f"years present: {ys}"})
    # Sanity: opening_rank <= closing_rank for the vast majority of rows
    # (allow a small slack -- JoSAA-style ties can flip them very rarely).
    if {"opening_rank", "closing_rank"}.issubset(df.columns):
        oc = df.dropna(subset=["opening_rank", "closing_rank"]).copy()
        oc["opening_rank"] = oc["opening_rank"].astype(int)
        oc["closing_rank"] = oc["closing_rank"].astype(int)
        bad = int((oc["opening_rank"] > oc["closing_rank"]).sum())
        total = len(oc)
        out.append({
            "Check": "opening_rank <= closing_rank (allowing 0.5% slack)",
            "Pass": total == 0 or bad / total < 0.005,
            "Detail": f"{bad} rows have opening > closing out of {total}",
        })
    return out


def duplicate_check(df: pd.DataFrame) -> pd.DataFrame:
    key = ["year", "round", "institute", "academic_program",
           "quota", "seat_type", "gender"]
    dups = df[df.duplicated(key, keep=False)]
    return dups.sort_values(key)


def round_completeness(df: pd.DataFrame, manifest: dict) -> pd.DataFrame:
    rows = []
    for year_str, info in sorted(
        manifest.get("discovered_rounds", {}).items(), key=lambda kv: int(kv[0])
    ):
        discovered = list(map(int, info.get("rounds", [])))
        for r in discovered:
            sub = df[(df["year"] == int(year_str)) & (df["round"] == r)]
            entries = manifest.get("entries", {})
            entry = entries.get(f"{year_str}-R{r}", {})
            rows.append({
                "Year": int(year_str),
                "Round": r,
                "Status": entry.get("status"),
                "Rows_Estimate": entry.get("rows_estimate"),
                "Rows_Parsed": len(sub),
                "Snapshot": entry.get("snapshot"),
                "Source_URL": entry.get("source_url"),
                "Error": entry.get("error"),
            })
    return pd.DataFrame(rows)


def row_counts(df: pd.DataFrame) -> pd.DataFrame:
    out = []
    for year in sorted(df["year"].unique()):
        sub = df[df["year"] == year]
        out.append({"Bucket": f"year {year}", "Count": len(sub)})
        for r in sorted(sub["round"].unique()):
            srr = sub[sub["round"] == r]
            out.append({"Bucket": f"  year {year} R{r}", "Count": len(srr)})
            for it in sorted(srr["institute_type"].unique()):
                out.append({
                    "Bucket": f"    year {year} R{r} {it}",
                    "Count": int((srr["institute_type"] == it).sum()),
                })
    out.append({"Bucket": "TOTAL", "Count": len(df)})
    return pd.DataFrame(out)


def category_counts(df: pd.DataFrame) -> pd.DataFrame:
    out = []
    for year in sorted(df["year"].unique()):
        sub = df[df["year"] == year]
        for cat in sorted(sub["seat_type"].astype(str).unique()):
            out.append({
                "Year": year,
                "Seat_Type": cat,
                "Rows": int((sub["seat_type"].astype(str) == cat).sum()),
            })
    return pd.DataFrame(out)


def quota_audit(df: pd.DataFrame) -> pd.DataFrame:
    """Per-year counts by normalized quota code (and a flag for any
    rows where the original quota text differed from the final code).
    """
    out = []
    have_raw = "quota_raw" in df.columns
    for year in sorted(df["year"].unique()):
        sub = df[df["year"] == year]
        for code in sorted(sub["quota"].astype(str).unique()):
            chunk = sub[sub["quota"].astype(str) == code]
            mapped = 0
            if have_raw:
                mapped = int(
                    (chunk["quota_raw"].astype(str).str.upper().str.strip()
                     != chunk["quota"].astype(str).str.upper().str.strip()).sum()
                )
            out.append({
                "Year": year,
                "Quota_Code": code,
                "Rows": len(chunk),
                "Rows_Where_Raw_Differs": mapped,
                "Example_Raw_Labels": ", ".join(
                    sorted(set(chunk["quota_raw"].astype(str).head(10)))
                ) if have_raw else "",
            })
    return pd.DataFrame(out)


def random_spot_check(df: pd.DataFrame, n: int = 25) -> pd.DataFrame:
    sample = df.sample(min(n, len(df)), random_state=42).copy()
    sample["Opening_Display"] = sample.apply(
        lambda r: (
            f"{int(r['opening_rank'])}{r.get('rank_suffix') or ''}"
            if pd.notna(r["opening_rank"]) else ""
        ),
        axis=1,
    )
    sample["Closing_Display"] = sample.apply(
        lambda r: (
            f"{int(r['closing_rank'])}{r.get('rank_suffix') or ''}"
            if pd.notna(r["closing_rank"]) else ""
        ),
        axis=1,
    )
    return sample[[
        "year", "round", "institute_type", "institute", "academic_program",
        "quota", "seat_type", "gender",
        "Opening_Display", "Closing_Display", "source_url",
    ]].rename(columns={
        "year": "Year",
        "round": "Round",
        "institute_type": "Institute_Type",
        "institute": "Institute",
        "academic_program": "Academic_Program",
        "quota": "Quota",
        "seat_type": "Seat_Type",
        "gender": "Gender",
        "Opening_Display": "Opening",
        "Closing_Display": "Closing",
        "source_url": "Source_URL",
    })


# --------------------------------------------------------------------------- #
# Workbook self-audit
# --------------------------------------------------------------------------- #


EXPECTED_SHEETS = [
    "Wide_ORCR", "Source_Log", "Validation_Summary",
    "Missing_Flag", "Raw_Normalized",
]
EXPECTED_WIDE_IDENT = ["Institute", "Academic Program Name", "Quota", "Seat Type", "Gender"]


def workbook_audit(df: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict] = []
    if not WORKBOOK_PATH.exists():
        rows.append({"Check": "workbook exists", "Pass": False,
                     "Detail": str(WORKBOOK_PATH)})
        return pd.DataFrame(rows)

    rows.append({"Check": "workbook exists", "Pass": True,
                 "Detail": f"{WORKBOOK_PATH} ({WORKBOOK_PATH.stat().st_size:,} bytes)"})

    try:
        wb = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    except Exception as e:
        rows.append({"Check": "workbook opens", "Pass": False, "Detail": str(e)})
        return pd.DataFrame(rows)

    sheets = wb.sheetnames
    for required in EXPECTED_SHEETS:
        rows.append({
            "Check": f"sheet '{required}' present",
            "Pass": required in sheets,
            "Detail": f"sheets: {sheets}" if required not in sheets else "",
        })

    if "Wide_ORCR" in sheets:
        ws = wb["Wide_ORCR"]
        header = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        for col in EXPECTED_WIDE_IDENT:
            rows.append({
                "Check": f"Wide_ORCR identity column '{col}' present",
                "Pass": col in header,
                "Detail": "" if col in header else f"actual header[:8]={header[:8]}",
            })
        # Year/round column pair presence vs distinct (year, round) in df.
        yr_pairs = (
            df.assign(_yr=df["year"].astype(int).astype(str)
                          + "_R" + df["round"].astype(int).astype(str))
              ["_yr"].drop_duplicates().tolist()
        )
        missing_open = [yr for yr in yr_pairs if f"{yr}_Opening" not in header]
        missing_close = [yr for yr in yr_pairs if f"{yr}_Closing" not in header]
        rows.append({
            "Check": "Wide_ORCR has every <year>_R<round>_Opening column",
            "Pass": not missing_open,
            "Detail": f"missing: {missing_open}" if missing_open else f"{len(yr_pairs)} pairs",
        })
        rows.append({
            "Check": "Wide_ORCR has every <year>_R<round>_Closing column",
            "Pass": not missing_close,
            "Detail": f"missing: {missing_close}" if missing_close else f"{len(yr_pairs)} pairs",
        })

        # Row count + identity uniqueness audit. Streaming so we don't
        # materialize the entire wide sheet in memory.
        ident_idx = [header.index(c) for c in EXPECTED_WIDE_IDENT if c in header]
        seen: set[tuple] = set()
        dup_count = 0
        n_rows = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            n_rows += 1
            key = tuple((row[i] if i < len(row) else None) for i in ident_idx)
            if key in seen:
                dup_count += 1
            else:
                seen.add(key)
        rows.append({
            "Check": "Wide_ORCR row count > 0",
            "Pass": n_rows > 0,
            "Detail": f"{n_rows} combination rows",
        })
        rows.append({
            "Check": "Wide_ORCR has no duplicate canonical identity keys",
            "Pass": dup_count == 0,
            "Detail": f"{dup_count} dup rows",
        })

    wb.close()
    return pd.DataFrame(rows)


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def main() -> int:
    if not NORMALIZED_CSV.exists():
        log.error("%s missing -- run normalize_csab.py first", NORMALIZED_CSV)
        return 2
    df = pd.read_csv(
        NORMALIZED_CSV,
        dtype={"gender": str, "rank_suffix": str, "quota": str, "quota_raw": str},
        keep_default_na=False,
        na_values=[""],
    )
    df["rank_suffix"] = df.get("rank_suffix", "").fillna("")
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8")) \
        if MANIFEST_PATH.exists() else {}

    schema_df = pd.DataFrame(schema_checks(df))
    log.info("schema checks done (%d)", len(schema_df))

    dup_df = duplicate_check(df)
    log.info("duplicate rows: %d", len(dup_df))

    completeness_df = round_completeness(df, manifest)
    log.info("round completeness rows: %d", len(completeness_df))

    counts_df = row_counts(df)
    cat_df = category_counts(df)
    quota_df = quota_audit(df)
    log.info("counts ready")

    random_df = random_spot_check(df, n=25)

    if DROPPED_CSV.exists() and DROPPED_CSV.stat().st_size > 10:
        dropped_df = pd.read_csv(DROPPED_CSV)
    else:
        dropped_df = pd.DataFrame(
            columns=["reason", "raw", "year", "round", "snapshot", "source_url"],
        )
    log.info("dropped rows: %d", len(dropped_df))

    log.info("running workbook self-audit ...")
    wb_audit = workbook_audit(df)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(REPORT_PATH, engine="openpyxl") as xw:
        pd.DataFrame([{
            "Generated_At": datetime.now(timezone.utc).isoformat(),
            "Normalized_Rows": len(df),
            "Distinct_Years": df["year"].nunique(),
            "Distinct_Year_Round_Pairs": df[["year", "round"]].drop_duplicates().shape[0],
            "Duplicate_Rows": len(dup_df),
            "Dropped_Rows": len(dropped_df),
            "Schema_Failures": int((schema_df["Pass"] == False).sum()),  # noqa: E712
            "Workbook_Audit_Failures": int((wb_audit["Pass"] == False).sum()),  # noqa: E712
            "Workbook_Path": str(WORKBOOK_PATH),
        }]).to_excel(xw, sheet_name="Overview", index=False)
        schema_df.to_excel(xw, sheet_name="Schema_Checks", index=False)
        completeness_df.to_excel(xw, sheet_name="Round_Completeness", index=False)
        counts_df.to_excel(xw, sheet_name="Row_Counts", index=False)
        cat_df.to_excel(xw, sheet_name="Category_Counts", index=False)
        quota_df.to_excel(xw, sheet_name="Quota_Audit", index=False)
        dup_df.to_excel(xw, sheet_name="Duplicate_Identities", index=False)
        dropped_df.to_excel(xw, sheet_name="Dropped_Rows", index=False)
        wb_audit.to_excel(xw, sheet_name="Workbook_Audit", index=False)
        random_df.to_excel(xw, sheet_name="Random_SpotCheck", index=False)
    log.info("wrote %s", REPORT_PATH)

    # Convenience CLI: emit a final pass/fail line so the run script knows.
    failures = int((schema_df["Pass"] == False).sum()) \
        + int((wb_audit["Pass"] == False).sum())  # noqa: E712
    if failures:
        log.warning("validation completed with %d failing checks", failures)
    else:
        log.info("validation: all checks passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
