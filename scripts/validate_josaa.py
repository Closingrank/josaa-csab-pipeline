"""Accuracy / cross-source validation for the normalized JoSAA dataset.

Loads ``data/processed/josaa_orcr_normalized.csv`` and the fetch manifest,
runs a battery of checks, downloads fresh reference data from
``PardhavMaradani/josaa-sql-interface`` for cross-checking, and writes
``output/validation_report.xlsx``.

The validation report is the **only** place where dropped or mismatching
rows are surfaced -- the official normalized dataset is never overwritten
based on third-party data.
"""

from __future__ import annotations

import json
import logging
import os
import sys
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
RAW = ROOT / "data" / "raw" / "official"
LOG_DIR = RAW / "_logs"
MANIFEST_PATH = RAW / "manifest.json"
PROCESSED = ROOT / "data" / "processed"
NORMALIZED_CSV = PROCESSED / "josaa_orcr_normalized.csv"
DROPPED_CSV = PROCESSED / "josaa_orcr_dropped.csv"
OUTPUT_DIR = ROOT / "output"
REPORT_PATH = OUTPUT_DIR / "validation_report.xlsx"
CROSSCHECK_DIR = ROOT / "data" / "raw" / "crosscheck"

REF_API = (
    "https://api.github.com/repos/PardhavMaradani/josaa-sql-interface/contents/csv"
)
REF_RAW_TPL = (
    "https://raw.githubusercontent.com/PardhavMaradani/"
    "josaa-sql-interface/main/csv/{name}"
)


def _setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("validate_josaa")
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
# Reference download
# --------------------------------------------------------------------------- #


def fetch_reference_index() -> list[dict]:
    """List CSV files available in the cross-check repo."""
    r = requests.get(REF_API, timeout=30)
    r.raise_for_status()
    entries = r.json()
    return [e for e in entries if e["name"].endswith(".csv")]


def fetch_reference_csv(name: str) -> Path:
    """Download (fresh) one reference CSV into ``data/raw/crosscheck/``."""
    CROSSCHECK_DIR.mkdir(parents=True, exist_ok=True)
    path = CROSSCHECK_DIR / name
    if path.exists() and path.stat().st_size > 1024:
        log.info("reference cached: %s (%d bytes)", name, path.stat().st_size)
        return path
    url = REF_RAW_TPL.format(name=name)
    log.info("download reference %s", url)
    r = requests.get(url, timeout=60)
    r.raise_for_status()
    path.write_bytes(r.content)
    return path


def parse_reference_filename(name: str) -> tuple[int, int] | None:
    """Convert ``josaa-2023-r6-all.csv`` -> (2023, 6)."""
    stem = name.replace(".csv", "").lower()
    try:
        parts = stem.split("-")
        year = int(parts[1])
        round_ = int(parts[2].lstrip("r"))
        return year, round_
    except Exception:
        return None


def load_reference(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, dtype=str)
    df.columns = [c.lower().strip() for c in df.columns]
    rename = {"orank": "opening_rank", "crank": "closing_rank",
              "type": "institute_type", "program": "academic_program",
              "category": "seat_type"}
    df = df.rename(columns=rename)
    return df


# --------------------------------------------------------------------------- #
# Validation pieces
# --------------------------------------------------------------------------- #


SPOTCHECK_COMBOS = [
    {
        "Institute": "Indian Institute of Technology Bhubaneswar",
        "Academic Program Name": "Civil Engineering (4 Years, Bachelor of Technology)",
        "Quota": "AI",
        "Seat Type": "OPEN",
        "Gender": "Gender-Neutral",
        "Notes": "Screenshot example #1",
    },
    {
        "Institute": "Indian Institute of Technology Bhubaneswar",
        "Academic Program Name": "Civil Engineering (4 Years, Bachelor of Technology)",
        "Quota": "AI",
        "Seat Type": "OPEN",
        "Gender": "Female-only (including Supernumerary)",
        "Notes": "Screenshot example #2",
    },
    {
        "Institute": "Indian Institute of Technology Bhubaneswar",
        "Academic Program Name": "Civil Engineering (4 Years, Bachelor of Technology)",
        "Quota": "AI",
        "Seat Type": "EWS",
        "Gender": "Gender-Neutral",
        "Notes": "Screenshot example #3",
    },
]


def schema_checks(df: pd.DataFrame) -> list[dict]:
    out = []
    required = [
        "year", "round", "institute_type", "institute", "academic_program",
        "quota", "seat_type", "gender", "opening_rank", "closing_rank",
        "rank_suffix", "source_url", "downloaded_at",
    ]
    for col in required:
        out.append({"Check": f"column '{col}' present",
                    "Pass": col in df.columns,
                    "Detail": ""})
    # No NaN in identity columns.
    for col in ["institute", "academic_program", "quota", "seat_type", "gender"]:
        if col not in df.columns:
            continue
        nbad = (df[col].astype(str).str.strip().isin(["", "nan"])).sum()
        out.append({"Check": f"no blank in identity column '{col}'",
                    "Pass": nbad == 0,
                    "Detail": f"{nbad} blank rows"})
    # Both ranks parseable.
    for col in ["opening_rank", "closing_rank"]:
        nbad = df[col].isna().sum()
        out.append({"Check": f"rank '{col}' parsed",
                    "Pass": nbad == 0,
                    "Detail": f"{nbad} unparseable"})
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
        for cat in sorted(sub["seat_type"].unique()):
            out.append({
                "Year": year,
                "Seat_Type": cat,
                "Rows": int((sub["seat_type"] == cat).sum()),
            })
    return pd.DataFrame(out)


def spot_check(df: pd.DataFrame) -> pd.DataFrame:
    out_rows = []
    for combo in SPOTCHECK_COMBOS:
        sub = df[
            (df["institute"] == combo["Institute"])
            & (df["academic_program"] == combo["Academic Program Name"])
            & (df["quota"] == combo["Quota"])
            & (df["seat_type"] == combo["Seat Type"])
            & (df["gender"] == combo["Gender"])
        ]
        if sub.empty:
            out_rows.append({**combo, "Year": None, "Round": None,
                             "Opening": None, "Closing": None,
                             "Source_URL": None, "Found": False})
            continue
        for _, r in sub.sort_values(["year", "round"]).iterrows():
            out_rows.append({
                **combo,
                "Year": int(r["year"]),
                "Round": int(r["round"]),
                "Opening": (
                    f"{int(r['opening_rank'])}{r.get('rank_suffix') or ''}"
                    if pd.notna(r["opening_rank"]) else None
                ),
                "Closing": (
                    f"{int(r['closing_rank'])}{r.get('rank_suffix') or ''}"
                    if pd.notna(r["closing_rank"]) else None
                ),
                "Source_URL": r.get("source_url"),
                "Found": True,
            })
    return pd.DataFrame(out_rows)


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


def crosscheck_with_reference(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    summary_rows = []
    mismatch_rows = []
    try:
        index = fetch_reference_index()
    except Exception as e:
        log.exception("reference index fetch failed: %s", e)
        return (
            pd.DataFrame([{"Note": f"reference index unavailable: {e}"}]),
            pd.DataFrame(),
        )

    for ref in index:
        name = ref["name"]
        meta = parse_reference_filename(name)
        if meta is None:
            continue
        year, round_ = meta
        try:
            path = fetch_reference_csv(name)
            ref_df = load_reference(path)
        except Exception as e:
            log.warning("could not fetch reference %s: %s", name, e)
            summary_rows.append({
                "Reference_File": name,
                "Year": year,
                "Round": round_,
                "Reference_Rows": None,
                "Official_Rows": None,
                "Overlap_Combinations": None,
                "Note": f"download failed: {e}",
            })
            continue
        ours = df[(df["year"] == year) & (df["round"] == round_)]
        # Build overlap key on identity columns (Institute, Program, Quota, Seat, Gender).
        ours_keys = set(zip(
            ours["institute"], ours["academic_program"], ours["quota"],
            ours["seat_type"], ours["gender"], strict=False,
        ))
        # Reference may not carry gender column for older years; coerce safely.
        if "gender" not in ref_df.columns:
            ref_df["gender"] = ""
        # In the reference, 'NA' encodes "no gender split". Treat as
        # Gender-Neutral so the overlap is meaningful, but flag it.
        ref_df["gender_norm"] = ref_df["gender"].where(
            ref_df["gender"].str.upper() != "NA", "Gender-Neutral"
        )
        ref_keys = set(zip(
            ref_df["institute"], ref_df["academic_program"], ref_df["quota"],
            ref_df["seat_type"], ref_df["gender_norm"], strict=False,
        ))
        overlap = ours_keys & ref_keys
        only_ours = len(ours_keys - ref_keys)
        only_ref = len(ref_keys - ours_keys)

        # Compare ranks for a sample of overlapping keys.
        compare_n = 0
        rank_mismatches = 0
        # Build lookup tables for fast comparison.
        ours_idx = ours.set_index(
            ["institute", "academic_program", "quota", "seat_type", "gender"]
        )
        ours_idx = ours_idx[~ours_idx.index.duplicated(keep="first")]
        ref_idx = ref_df.set_index(
            ["institute", "academic_program", "quota", "seat_type", "gender_norm"]
        )
        ref_idx = ref_idx[~ref_idx.index.duplicated(keep="first")]
        for k in list(overlap)[:500]:
            try:
                a = ours_idx.loc[k]
                b = ref_idx.loc[k]
            except KeyError:
                continue
            compare_n += 1
            a_open = a["opening_rank"]
            a_close = a["closing_rank"]
            b_open = b["opening_rank"]
            b_close = b["closing_rank"]
            try:
                if int(float(a_open)) != int(float(b_open)) or \
                   int(float(a_close)) != int(float(b_close)):
                    rank_mismatches += 1
                    if len(mismatch_rows) < 200:
                        mismatch_rows.append({
                            "Year": year, "Round": round_,
                            "Institute": k[0],
                            "Academic_Program": k[1],
                            "Quota": k[2], "Seat_Type": k[3], "Gender": k[4],
                            "Our_Opening": a_open, "Our_Closing": a_close,
                            "Ref_Opening": b_open, "Ref_Closing": b_close,
                        })
            except (ValueError, TypeError):
                # Could not numerically compare -- record as mismatch detail.
                rank_mismatches += 1
                if len(mismatch_rows) < 200:
                    mismatch_rows.append({
                        "Year": year, "Round": round_,
                        "Institute": k[0],
                        "Academic_Program": k[1],
                        "Quota": k[2], "Seat_Type": k[3], "Gender": k[4],
                        "Our_Opening": a_open, "Our_Closing": a_close,
                        "Ref_Opening": b_open, "Ref_Closing": b_close,
                    })

        summary_rows.append({
            "Reference_File": name,
            "Year": year,
            "Round": round_,
            "Reference_Rows": len(ref_df),
            "Official_Rows": len(ours),
            "Overlap_Combinations": len(overlap),
            "Only_Official": only_ours,
            "Only_Reference": only_ref,
            "Compared_Ranks": compare_n,
            "Rank_Mismatches": rank_mismatches,
            "Note": "ok",
        })
    return pd.DataFrame(summary_rows), pd.DataFrame(mismatch_rows)


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def main() -> int:
    if not NORMALIZED_CSV.exists():
        log.error("%s missing -- run normalize_josaa.py first", NORMALIZED_CSV)
        return 2
    df = pd.read_csv(
        NORMALIZED_CSV,
        dtype={"gender": str, "rank_suffix": str},
        keep_default_na=False,
        na_values=[""],
    )
    df["rank_suffix"] = df.get("rank_suffix", "").fillna("")
    manifest = json.loads(MANIFEST_PATH.read_text(encoding="utf-8")) \
        if MANIFEST_PATH.exists() else {}

    schema_df = pd.DataFrame(schema_checks(df))
    log.info("schema checks done")

    dup_df = duplicate_check(df)
    log.info("duplicate rows: %d", len(dup_df))

    completeness_df = round_completeness(df, manifest)
    log.info("round completeness rows: %d", len(completeness_df))

    counts_df = row_counts(df)
    cat_df = category_counts(df)
    log.info("counts ready")

    spot_df = spot_check(df)
    log.info("spot check rows: %d", len(spot_df))

    random_df = random_spot_check(df, n=25)

    if DROPPED_CSV.exists() and DROPPED_CSV.stat().st_size > 10:
        dropped_df = pd.read_csv(DROPPED_CSV)
    else:
        dropped_df = pd.DataFrame(columns=["reason", "raw", "year", "round", "snapshot", "source_url"])
    log.info("dropped rows: %d", len(dropped_df))

    log.info("running cross-check vs PardhavMaradani reference ...")
    cross_summary, cross_mismatch = crosscheck_with_reference(df)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(REPORT_PATH, engine="openpyxl") as xw:
        schema_df.to_excel(xw, sheet_name="Schema_Checks", index=False)
        completeness_df.to_excel(xw, sheet_name="Round_Completeness", index=False)
        counts_df.to_excel(xw, sheet_name="Row_Counts", index=False)
        cat_df.to_excel(xw, sheet_name="Category_Counts", index=False)
        spot_df.to_excel(xw, sheet_name="Screenshot_SpotCheck", index=False)
        random_df.to_excel(xw, sheet_name="Random_SpotCheck", index=False)
        dup_df.to_excel(xw, sheet_name="Duplicate_Identities", index=False)
        dropped_df.to_excel(xw, sheet_name="Dropped_Rows", index=False)
        cross_summary.to_excel(xw, sheet_name="Crosscheck_Summary", index=False)
        cross_mismatch.to_excel(xw, sheet_name="Crosscheck_Mismatches", index=False)
        pd.DataFrame([{
            "Generated_At": datetime.now(timezone.utc).isoformat(),
            "Normalized_Rows": len(df),
            "Distinct_Years": df["year"].nunique(),
            "Distinct_Rounds_Total": df[["year", "round"]].drop_duplicates().shape[0],
            "Duplicate_Rows": len(dup_df),
            "Dropped_Rows": len(dropped_df),
            "Schema_Failures": int((~schema_df["Pass"]).sum()),
        }]).to_excel(xw, sheet_name="Overview", index=False)
    log.info("wrote %s", REPORT_PATH)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
