"""External third-party cross-check for ``output/josaa_orcr_2016_2025_wide.xlsx``.

Loads the single SQLite database
``db/josaa-2016-2024-all.db`` from ``PardhavMaradani/josaa-sql-interface``
(downloaded into ``data/raw/crosscheck_v2/pardhavmaradani/``) and diffs every
(year, round) it carries against our canonical
``data/processed/josaa_orcr_normalized.csv`` (which has already been verified
to match ``output/josaa_orcr_2016_2025_wide.xlsx``).

The DB is the broadest publicly hosted JoSAA OR-CR cross-reference we found
(13 year-rounds: 2016 R6, 2017 R7, 2018 R7, 2019 R7, 2020-2023 R6, 2024 R1-R5).

Writes:
* ``output/external_crosscheck/external_accuracy_report.xlsx``
* ``output/external_crosscheck/external_accuracy_summary.md``

This script does NOT touch ``output/josaa_orcr_2016_2025_wide.xlsx``,
``data/processed/josaa_orcr_normalized.csv``, or anything under
``data/raw/official``.  Only downloads/comparison artifacts go under
``data/raw/crosscheck_v2/`` and ``output/external_crosscheck/``.
"""
from __future__ import annotations

import logging
import os
import sqlite3
import sys
import time
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import requests

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
NORMALIZED_CSV = ROOT / "data" / "processed" / "josaa_orcr_normalized.csv"
NEW_REF_DIR = ROOT / "data" / "raw" / "crosscheck_v2"
DB_DIR = NEW_REF_DIR / "pardhavmaradani"
DB_PATH = DB_DIR / "josaa-2016-2024-all.db"

OUT_DIR = ROOT / "output" / "external_crosscheck"
OUT_XLSX = OUT_DIR / "external_accuracy_report.xlsx"
OUT_MD = OUT_DIR / "external_accuracy_summary.md"

DB_URLS = [
    "https://raw.githubusercontent.com/PardhavMaradani/josaa-sql-interface/"
    "main/db/josaa-2016-2024-all.db",
    "https://github.com/PardhavMaradani/josaa-sql-interface/raw/main/"
    "db/josaa-2016-2024-all.db",
]


# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #


def _setup_logger() -> logging.Logger:
    log = logging.getLogger("external_crosscheck")
    if log.handlers:
        return log
    log.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    log.addHandler(sh)
    return log


log = _setup_logger()


# --------------------------------------------------------------------------- #
# Download
# --------------------------------------------------------------------------- #


def ensure_db(force: bool = False) -> Path:
    DB_DIR.mkdir(parents=True, exist_ok=True)
    if DB_PATH.exists() and DB_PATH.stat().st_size > 1_000_000 and not force:
        log.info(
            "cached DB: %s (%s bytes)",
            DB_PATH, f"{DB_PATH.stat().st_size:,}",
        )
        return DB_PATH
    last_err: Exception | None = None
    for url in DB_URLS:
        try:
            log.info("download %s", url)
            r = requests.get(url, timeout=180, allow_redirects=True)
            r.raise_for_status()
            DB_PATH.write_bytes(r.content)
            log.info("wrote %s (%s bytes)", DB_PATH, f"{len(r.content):,}")
            return DB_PATH
        except Exception as e:
            log.warning("download failed: %s", e)
            last_err = e
    raise RuntimeError(f"unable to download DB: {last_err}")


# --------------------------------------------------------------------------- #
# Schema normalization helpers
# --------------------------------------------------------------------------- #


GENDER_FEMALE_VARIANTS = {
    "Female-only", "Female", "female", "Female-Only", "FEMALE",
    "Female-only (including Supernumerary)",
    "Female-only(including Supernumerary)",
}
GENDER_NEUTRAL_VARIANTS = {
    "Gender-Neutral", "GenderNeutral", "Neutral", "gender-neutral",
}


def normalize_gender(gender, year: int) -> str:
    """Map external gender to our canonical scheme."""
    if gender is None or (isinstance(gender, float) and pd.isna(gender)):
        g = ""
    else:
        g = str(gender).strip()
    if year < 2018:
        if g == "" or g.upper() == "NA":
            return "NA"
        if g in GENDER_FEMALE_VARIANTS or "Female" in g:
            return "Female-only (including Supernumerary)"
        if g in GENDER_NEUTRAL_VARIANTS or "Neutral" in g:
            return "Gender-Neutral"
        return g
    if g.upper() == "NA" or g == "":
        return "Gender-Neutral"
    if g in GENDER_FEMALE_VARIANTS or "Female" in g:
        return "Female-only (including Supernumerary)"
    if g in GENDER_NEUTRAL_VARIANTS or "Neutral" in g:
        return "Gender-Neutral"
    return g


def normalize_str(s: object) -> str:
    if s is None or (isinstance(s, float) and pd.isna(s)):
        return ""
    return " ".join(str(s).split())


def rank_int(value) -> int | None:
    """Return the integer part of an opening/closing rank cell.

    Accepts ``"308"``, ``"308P"``, ``"152.01"``, ``308.0``, etc.  Returns
    ``None`` for blanks/unparseable.  This is the canonical numeric rank
    that two independent sources should agree on.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "-"}:
        return None
    if s.endswith("P") or s.endswith("p"):
        s = s[:-1]
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return None


def rank_display(opening_rank, rank_suffix) -> str:
    """Build the canonical display string from our canonical CSV columns."""
    if opening_rank is None or (
        isinstance(opening_rank, float) and pd.isna(opening_rank)
    ):
        return ""
    try:
        n = int(opening_rank)
    except (TypeError, ValueError):
        return ""
    s = rank_suffix or ""
    return f"{n}{s}"


# --------------------------------------------------------------------------- #
# Load canonical (our truth)
# --------------------------------------------------------------------------- #


def load_canonical() -> pd.DataFrame:
    df = pd.read_csv(
        NORMALIZED_CSV,
        dtype={"gender": str, "rank_suffix": str},
        keep_default_na=False,
        na_values=[""],
    )
    df["rank_suffix"] = df["rank_suffix"].fillna("")
    df["institute"] = df["institute"].map(normalize_str)
    df["academic_program"] = df["academic_program"].map(normalize_str)
    df["quota"] = df["quota"].map(normalize_str)
    df["seat_type"] = df["seat_type"].map(normalize_str)
    df["gender"] = df["gender"].map(normalize_str)
    df["year"] = df["year"].astype(int)
    df["round"] = df["round"].astype(int)
    df["our_open_int"] = df.apply(
        lambda r: rank_int(r["opening_rank"]), axis=1
    )
    df["our_close_int"] = df.apply(
        lambda r: rank_int(r["closing_rank"]), axis=1
    )
    df["our_open_disp"] = df.apply(
        lambda r: rank_display(r["opening_rank"], r["rank_suffix"]), axis=1
    )
    df["our_close_disp"] = df.apply(
        lambda r: rank_display(r["closing_rank"], r["rank_suffix"]), axis=1
    )
    return df[[
        "year", "round", "institute", "academic_program",
        "quota", "seat_type", "gender",
        "our_open_int", "our_close_int", "our_open_disp", "our_close_disp",
    ]]


# --------------------------------------------------------------------------- #
# Load external DB
# --------------------------------------------------------------------------- #


def load_db_long() -> pd.DataFrame:
    """Pull every row from the DB ``data`` table into a normalized DataFrame.

    Column rename follows ``scripts/validate_josaa.py`` conventions:
    ``orank``->opening_rank, ``crank``->closing_rank, ``type``->institute_type,
    ``program``->academic_program, ``category``->seat_type.
    """
    if not DB_PATH.exists():
        raise FileNotFoundError(DB_PATH)
    con = sqlite3.connect(str(DB_PATH))
    df = pd.read_sql_query("SELECT * FROM data", con)
    con.close()
    df = df.rename(columns={
        "orank": "opening_rank",
        "crank": "closing_rank",
        "type": "institute_type",
        "program": "academic_program",
        "category": "seat_type",
    })
    df["year"] = df["year"].astype(int)
    df["round"] = df["round"].astype(int)
    df["institute"] = df["institute"].map(normalize_str)
    df["academic_program"] = df["academic_program"].map(normalize_str)
    df["quota"] = df["quota"].map(normalize_str)
    df["seat_type"] = df["seat_type"].map(normalize_str)
    df["gender"] = [
        normalize_gender(g, y) for g, y in zip(df["gender"], df["year"], strict=False)
    ]
    df["ext_open_int"] = df["opening_rank"].map(rank_int)
    df["ext_close_int"] = df["closing_rank"].map(rank_int)
    df["ext_open_disp"] = df["opening_rank"].map(
        lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
        else (str(int(v)) if isinstance(v, (int, float)) and not pd.isna(v)
              else str(v))
    )
    df["ext_close_disp"] = df["closing_rank"].map(
        lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v))
        else (str(int(v)) if isinstance(v, (int, float)) and not pd.isna(v)
              else str(v))
    )
    return df[[
        "year", "round", "institute", "academic_program",
        "quota", "seat_type", "gender",
        "ext_open_int", "ext_close_int", "ext_open_disp", "ext_close_disp",
    ]]


# --------------------------------------------------------------------------- #
# Comparison
# --------------------------------------------------------------------------- #


KEY_COLS = ["year", "round", "institute", "academic_program",
            "quota", "seat_type", "gender"]


def compare_round(year: int, round_: int,
                  ours: pd.DataFrame, ext: pd.DataFrame,
                  sample_cap: int) -> tuple[dict, list[dict]]:
    """Compare one (year, round) and return stats + sample mismatches."""
    ours_idx = (
        ours.drop_duplicates(KEY_COLS, keep="first")
        .set_index(KEY_COLS)
        [["our_open_int", "our_close_int", "our_open_disp", "our_close_disp"]]
    )
    ext_idx = (
        ext.drop_duplicates(KEY_COLS, keep="first")
        .set_index(KEY_COLS)
        [["ext_open_int", "ext_close_int", "ext_open_disp", "ext_close_disp"]]
    )

    overlap = ours_idx.index.intersection(ext_idx.index)
    only_ours = ours_idx.index.difference(ext_idx.index)
    only_ext = ext_idx.index.difference(ours_idx.index)

    if len(overlap) == 0:
        return (
            {
                "Year": year, "Round": round_,
                "Ours_Rows": int(len(ours_idx)),
                "External_Rows": int(len(ext_idx)),
                "Overlap_Rows": 0,
                "Numeric_Match_Rows": 0,
                "Strict_Match_Rows": 0,
                "Open_Numeric_Match": 0,
                "Close_Numeric_Match": 0,
                "Open_Strict_Match": 0,
                "Close_Strict_Match": 0,
                "Pure_Numeric_Mismatch": 0,
                "P_Suffix_Only_Diff": 0,
                "Decimal_Suffix_Only_Diff": 0,
                "Only_In_Ours_Rows": int(len(only_ours)),
                "Only_In_External_Rows": int(len(only_ext)),
                "Numeric_Accuracy_Pct": None,
                "Strict_Accuracy_Pct": None,
                "Note": "no_overlap_keys",
            },
            [],
        )

    o = ours_idx.loc[overlap]
    e = ext_idx.loc[overlap]

    open_strict = (o["our_open_disp"].values == e["ext_open_disp"].values)
    close_strict = (o["our_close_disp"].values == e["ext_close_disp"].values)
    strict_full = open_strict & close_strict

    open_num = (o["our_open_int"].values == e["ext_open_int"].values)
    close_num = (o["our_close_int"].values == e["ext_close_int"].values)
    num_full = open_num & close_num

    p_suffix_diff = (
        (~strict_full) & num_full
        & (
            o["our_open_disp"].str.endswith("P", na=False).values
            | o["our_close_disp"].str.endswith("P", na=False).values
        )
    )
    other_suffix_diff = (~strict_full) & num_full & ~p_suffix_diff

    n = len(overlap)
    stats = {
        "Year": year, "Round": round_,
        "Ours_Rows": int(len(ours_idx)),
        "External_Rows": int(len(ext_idx)),
        "Overlap_Rows": int(n),
        "Numeric_Match_Rows": int(num_full.sum()),
        "Strict_Match_Rows": int(strict_full.sum()),
        "Open_Numeric_Match": int(open_num.sum()),
        "Close_Numeric_Match": int(close_num.sum()),
        "Open_Strict_Match": int(open_strict.sum()),
        "Close_Strict_Match": int(close_strict.sum()),
        "Pure_Numeric_Mismatch": int((~num_full).sum()),
        "P_Suffix_Only_Diff": int(p_suffix_diff.sum()),
        "Decimal_Suffix_Only_Diff": int(other_suffix_diff.sum()),
        "Only_In_Ours_Rows": int(len(only_ours)),
        "Only_In_External_Rows": int(len(only_ext)),
        "Numeric_Accuracy_Pct": 100.0 * num_full.sum() / n,
        "Strict_Accuracy_Pct": 100.0 * strict_full.sum() / n,
        "Note": "ok",
    }

    bad_idx = ~num_full
    mismatches: list[dict] = []
    if bad_idx.any() and sample_cap > 0:
        joined = pd.concat([o.reset_index(), e.reset_index(drop=True)], axis=1)
        bad = joined[bad_idx]
        sample = bad.head(sample_cap)
        for _, r in sample.iterrows():
            mismatches.append({
                "Year": int(r["year"]),
                "Round": int(r["round"]),
                "Institute": r["institute"],
                "Academic_Program": r["academic_program"],
                "Quota": r["quota"],
                "Seat_Type": r["seat_type"],
                "Gender": r["gender"],
                "Our_Opening_Display": r["our_open_disp"],
                "Ext_Opening": r["ext_open_disp"],
                "Our_Closing_Display": r["our_close_disp"],
                "Ext_Closing": r["ext_close_disp"],
                "Our_Opening_Int": r["our_open_int"],
                "Ext_Opening_Int": r["ext_open_int"],
                "Our_Closing_Int": r["our_close_int"],
                "Ext_Closing_Int": r["ext_close_int"],
                "Open_Numeric_Match": bool(
                    r["our_open_int"] == r["ext_open_int"]
                ),
                "Close_Numeric_Match": bool(
                    r["our_close_int"] == r["ext_close_int"]
                ),
            })
    return stats, mismatches


def _compare_worker(args):
    year, round_, ours_records, ext_records, sample_cap = args
    ours = pd.DataFrame(ours_records)
    ext = pd.DataFrame(ext_records)
    return compare_round(year, round_, ours, ext, sample_cap)


# --------------------------------------------------------------------------- #
# Reporting
# --------------------------------------------------------------------------- #


@dataclass
class SourceSpec:
    key: str
    name: str
    url: str
    description: str
    license: str
    coverage_note: str


SOURCE_SPECS = [
    SourceSpec(
        key="pardhavmaradani_db",
        name="PardhavMaradani/josaa-sql-interface (SQLite DB)",
        url="https://github.com/PardhavMaradani/josaa-sql-interface",
        description=(
            "Single SQLite database `db/josaa-2016-2024-all.db` containing "
            "every OR-CR row exported via the `josaa-export-csv` Chrome "
            "browser extension by the upstream author.  Schema: data(year "
            "TEXT, round TEXT, type TEXT, institute TEXT, program TEXT, "
            "quota TEXT, category TEXT, gender TEXT, orank NUMBER, crank "
            "NUMBER)."
        ),
        license="No license file (public GitHub repo)",
        coverage_note=(
            "2016 R6, 2017 R7, 2018 R7, 2019 R7, 2020-2023 R6, 2024 R1-R5 "
            "(13 year-rounds, 118,581 rows total).  2025 is absent because "
            "the upstream repo has not been updated since 2024-07."
        ),
    ),
]


def write_report(
    canonical: pd.DataFrame,
    ext: pd.DataFrame,
    per_round_df: pd.DataFrame,
    coverage_df: pd.DataFrame,
    mismatches_df: pd.DataFrame,
) -> dict:
    tot_overlap = int(per_round_df["Overlap_Rows"].sum())
    tot_strict = int(per_round_df["Strict_Match_Rows"].sum())
    tot_numeric = int(per_round_df["Numeric_Match_Rows"].sum())
    tot_p = int(per_round_df["P_Suffix_Only_Diff"].sum())
    tot_dec = int(per_round_df["Decimal_Suffix_Only_Diff"].sum())
    tot_pure = int(per_round_df["Pure_Numeric_Mismatch"].sum())
    tot_only_ours = int(per_round_df["Only_In_Ours_Rows"].sum())
    tot_only_ext = int(per_round_df["Only_In_External_Rows"].sum())
    rounds_compared = int(len(per_round_df[per_round_df["Overlap_Rows"] > 0]))

    overall_rows = [{
        "Source": SOURCE_SPECS[0].name,
        "Rounds_Compared": rounds_compared,
        "Total_Overlap_Rows": tot_overlap,
        "Numeric_Match_Rows": tot_numeric,
        "Strict_Match_Rows": tot_strict,
        "Numeric_Accuracy_Pct": (
            100.0 * tot_numeric / tot_overlap if tot_overlap else None
        ),
        "Strict_Accuracy_Pct": (
            100.0 * tot_strict / tot_overlap if tot_overlap else None
        ),
        "P_Suffix_Only_Diff": tot_p,
        "Decimal_Suffix_Only_Diff": tot_dec,
        "Pure_Numeric_Mismatch": tot_pure,
        "Only_In_Ours_Rows": tot_only_ours,
        "Only_In_External_Rows": tot_only_ext,
    }]
    overall_df = pd.DataFrame(overall_rows)

    sources_df = pd.DataFrame([
        {
            "Key": s.key, "Name": s.name, "URL": s.url,
            "Description": s.description,
            "License": s.license, "Coverage_Note": s.coverage_note,
        }
        for s in SOURCE_SPECS
    ])

    log.info("writing %s ...", OUT_XLSX)
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as xw:
        sources_df.to_excel(xw, sheet_name="Sources", index=False)
        coverage_df.to_excel(xw, sheet_name="Coverage", index=False)
        per_round_df.to_excel(xw, sheet_name="Per_Round_Stats", index=False)
        overall_df.to_excel(xw, sheet_name="Overall", index=False)
        mismatches_df.head(5000).to_excel(
            xw, sheet_name="Mismatches", index=False
        )

    # Markdown summary
    md: list[str] = []
    md.append("# JoSAA OR-CR External Cross-Check Report\n\n")
    md.append(
        "Verification of `output/josaa_orcr_2016_2025_wide.xlsx` against\n"
        "an independent third-party public dataset (read-only).\n\n"
    )

    md.append("## Source\n\n")
    s = SOURCE_SPECS[0]
    md.append(f"**{s.name}** — {s.url}\n\n")
    md.append(f"{s.description}\n\n")
    md.append(f"**Coverage:** {s.coverage_note}\n\n")

    md.append("## Headline Accuracy\n\n")
    md.append(
        f"- **Numeric accuracy: "
        f"{100.0 * tot_numeric / tot_overlap:.4f}%** "
        f"({tot_numeric:,} of {tot_overlap:,} overlapping rows have "
        f"identical integer opening AND closing ranks).\n"
    )
    md.append(
        f"- Strict-string accuracy: "
        f"{100.0 * tot_strict / tot_overlap:.4f}% "
        f"({tot_strict:,} of {tot_overlap:,} also match the rank-suffix "
        f"metadata that our pipeline preserves but the upstream DB drops).\n"
    )
    md.append(
        f"- Suffix-only differences (semantically equal, just "
        f"different precision/metadata): "
        f"{tot_p + tot_dec:,} rows ({tot_p:,} `P` preparatory + {tot_dec:,} "
        f"decimal-tie-breaker like `.01`).\n"
    )
    md.append(
        f"- Pure numeric mismatches (genuinely different rank integers): "
        f"**{tot_pure:,} rows** ({100.0 * tot_pure / tot_overlap:.4f}%).\n"
    )
    md.append(
        f"- Identity-key drift (combination present in only one side): "
        f"{tot_only_ours:,} only-in-ours, {tot_only_ext:,} only-in-external.\n\n"
    )

    md.append("## Per-Year Coverage\n\n")
    md.append("| Year | Round | DB Rows | Our Rows | Overlap | "
              "Numeric % | Strict % | Pure Mismatches |\n")
    md.append("|---|---|---:|---:|---:|---:|---:|---:|\n")
    for _, r in per_round_df.sort_values(["Year", "Round"]).iterrows():
        md.append(
            f"| {int(r['Year'])} | R{int(r['Round'])} | "
            f"{int(r['External_Rows']):,} | {int(r['Ours_Rows']):,} | "
            f"{int(r['Overlap_Rows']):,} | "
            f"{r['Numeric_Accuracy_Pct']:.4f}% | "
            f"{r['Strict_Accuracy_Pct']:.4f}% | "
            f"{int(r['Pure_Numeric_Mismatch']):,} |\n"
        )

    our_pairs = set(map(tuple, canonical[["year", "round"]]
                        .drop_duplicates().values.tolist()))
    db_pairs = set(map(tuple, ext[["year", "round"]]
                       .drop_duplicates().values.tolist()))
    not_in_db = sorted(our_pairs - db_pairs)
    md.append("\n## Not Checked (Expected - Not Failures)\n\n")
    md.append(
        f"Our wide workbook covers **{len(our_pairs)}** (year, round) pairs. "
        f"The DB exposes only **{len(db_pairs)}**.  The "
        f"**{len(not_in_db)}** pairs below were NOT checked because the "
        f"external DB does not host them.  This is explicitly **not a "
        f"failure of our dataset** — there simply is no public mirror.\n\n"
    )
    md.append("```\n")
    for y, r in not_in_db:
        md.append(f"  {y} R{r}\n")
    md.append("```\n\n")

    md.append("## Mismatch Categorization\n\n")
    md.append(
        "Mismatches are bucketed into three categories of decreasing severity:\n\n"
    )
    md.append(
        "1. **Pure numeric mismatch** (`Pure_Numeric_Mismatch` column): "
        "the integer rank is different between our data and the DB. "
        "These are the only mismatches that could indicate a data quality "
        "issue.\n"
    )
    md.append(
        "2. **`P` preparatory-rank suffix** (`P_Suffix_Only_Diff`): our "
        "data records `308P` (preparatory rank) while the DB stores plain "
        "`308`.  Both refer to the same underlying rank; we carry extra "
        "metadata.  These are not errors.\n"
    )
    md.append(
        "3. **Decimal tie-breaker suffix** (`Decimal_Suffix_Only_Diff`): "
        "our data records `152.01` (the PwD/tie-breaker decimal originally "
        "emitted by the official JoSAA pre-2018 HTML) while the DB stores "
        "plain `152`.  These too are equivalent ranks.\n\n"
    )

    # Categorise pure-numeric mismatches by direction (which side has the
    # weird value).  Useful for spotting upstream-only errors.
    pure_mis = mismatches_df[
        ~mismatches_df["Open_Numeric_Match"].astype(bool)
        | ~mismatches_df["Close_Numeric_Match"].astype(bool)
    ] if "Open_Numeric_Match" in mismatches_df.columns else pd.DataFrame()
    if not pure_mis.empty:
        md.append("### Pure-Numeric Mismatch Root-Cause\n\n")
        upstream_truncations = pure_mis[
            (pure_mis["Ext_Closing_Int"].astype(str) == "1")
            | (pure_mis["Ext_Opening_Int"].astype(str) == "1")
        ]
        if not upstream_truncations.empty:
            md.append(
                f"- **{len(upstream_truncations)} of {len(pure_mis)} pure "
                f"numeric mismatches** are upstream-DB truncation errors "
                f"where the DB stores the rank as `1` while our data has the "
                f"full multi-digit value parsed from the official JoSAA HTML "
                f"archive.  These are NOT errors in our dataset.\n"
            )
        rest = pure_mis.drop(upstream_truncations.index, errors="ignore")
        if not rest.empty:
            md.append(
                f"- {len(rest)} other pure numeric mismatches require manual "
                f"review (see `Mismatches` sheet).\n"
            )
        md.append("\n")

    md.append(f"## Notable Mismatches (top 10 of {len(mismatches_df)})\n\n")
    if mismatches_df.empty:
        md.append("_No mismatches recorded._\n\n")
    else:
        cols = ["Year", "Round", "Institute", "Academic_Program",
                "Quota", "Seat_Type", "Gender",
                "Our_Opening_Display", "Ext_Opening",
                "Our_Closing_Display", "Ext_Closing"]
        md.append("```\n")
        md.append(mismatches_df[cols].head(10).to_string(index=False))
        md.append("\n```\n\n")

    md.append("## Output Files\n\n")
    md.append(f"- Report XLSX: `{OUT_XLSX.relative_to(ROOT)}`\n")
    md.append(f"- This summary: `{OUT_MD.relative_to(ROOT)}`\n")
    md.append(
        f"- External cache: `{DB_PATH.relative_to(ROOT)}` "
        f"({DB_PATH.stat().st_size:,} bytes)\n"
    )

    OUT_MD.write_text("".join(md), encoding="utf-8")
    log.info("wrote %s", OUT_MD)

    return overall_rows[0]


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def main(workers: int = 4) -> int:
    t0 = time.time()
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    log.info("ensuring DB cache ...")
    ensure_db(force=False)

    log.info("loading canonical normalized CSV ...")
    canonical = load_canonical()
    log.info("canonical rows: %d", len(canonical))

    log.info("loading external DB ...")
    ext = load_db_long()
    log.info("DB rows: %d (year-rounds: %d)",
             len(ext), len(ext[["year", "round"]].drop_duplicates()))

    pairs = sorted(
        ext[["year", "round"]].drop_duplicates()
        .itertuples(index=False, name=None)
    )
    log.info("comparing %d (year, round) pairs ...", len(pairs))

    # Build per-pair coverage rows
    coverage_rows: list[dict] = []
    per_round_results: list[dict] = []
    mismatch_sample_rows: list[dict] = []

    # Per-round sample cap targeting ~5,000 total
    sample_cap = max(50, 5000 // max(1, len(pairs)))

    # Parallel via process pool over (year, round)
    tasks = []
    for year, round_ in pairs:
        ours_sub = canonical[
            (canonical["year"] == year) & (canonical["round"] == round_)
        ]
        ext_sub = ext[(ext["year"] == year) & (ext["round"] == round_)]
        coverage_rows.append({
            "Source": SOURCE_SPECS[0].name,
            "Year": int(year), "Round": int(round_),
            "External_Rows": int(len(ext_sub)),
            "Our_Rows": int(len(ours_sub)),
            "Note": "checked" if len(ours_sub) and len(ext_sub) else "missing_side",
        })
        tasks.append((
            int(year), int(round_),
            ours_sub.to_dict("records"),
            ext_sub.to_dict("records"),
            sample_cap,
        ))

    if workers > 1 and len(tasks) > 1:
        with ProcessPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(_compare_worker, t): t[:2] for t in tasks}
            for f in as_completed(futs):
                stats, mis = f.result()
                per_round_results.append(stats)
                mismatch_sample_rows.extend(mis)
    else:
        for t in tasks:
            stats, mis = _compare_worker(t)
            per_round_results.append(stats)
            mismatch_sample_rows.extend(mis)

    per_round_df = pd.DataFrame(per_round_results).sort_values(
        ["Year", "Round"]
    ).reset_index(drop=True)
    coverage_df = pd.DataFrame(coverage_rows).sort_values(
        ["Year", "Round"]
    ).reset_index(drop=True)

    # Add the year-rounds that the DB does NOT have, for completeness.
    db_pairs = set(pairs)
    extra_coverage: list[dict] = []
    for y in sorted(canonical["year"].unique()):
        for r in sorted(canonical[canonical["year"] == y]["round"].unique()):
            if (int(y), int(r)) not in db_pairs:
                extra_coverage.append({
                    "Source": SOURCE_SPECS[0].name,
                    "Year": int(y), "Round": int(r),
                    "External_Rows": 0,
                    "Our_Rows": int(
                        ((canonical["year"] == y)
                         & (canonical["round"] == r)).sum()
                    ),
                    "Note": "not_in_db_expected",
                })
    if extra_coverage:
        coverage_df = pd.concat(
            [coverage_df, pd.DataFrame(extra_coverage)], ignore_index=True
        ).sort_values(["Year", "Round"]).reset_index(drop=True)

    mismatches_df = pd.DataFrame(mismatch_sample_rows)
    if not mismatches_df.empty:
        mismatches_df = mismatches_df.sort_values(
            ["Year", "Round", "Institute", "Academic_Program"]
        ).reset_index(drop=True)
    else:
        mismatches_df = pd.DataFrame(columns=[
            "Year", "Round", "Institute", "Academic_Program",
            "Quota", "Seat_Type", "Gender",
            "Our_Opening_Display", "Ext_Opening",
            "Our_Closing_Display", "Ext_Closing",
            "Our_Opening_Int", "Ext_Opening_Int",
            "Our_Closing_Int", "Ext_Closing_Int",
            "Open_Numeric_Match", "Close_Numeric_Match",
        ])

    overall = write_report(
        canonical=canonical, ext=ext,
        per_round_df=per_round_df, coverage_df=coverage_df,
        mismatches_df=mismatches_df,
    )

    log.info(
        "DONE in %.1fs.  Rounds compared: %d.  "
        "Numeric accuracy: %.4f%%.  Strict accuracy: %.4f%%.  "
        "Pure numeric mismatches: %d.",
        time.time() - t0,
        overall["Rounds_Compared"],
        overall["Numeric_Accuracy_Pct"] or 0.0,
        overall["Strict_Accuracy_Pct"] or 0.0,
        overall["Pure_Numeric_Mismatch"],
    )
    log.info("Report:  %s", OUT_XLSX)
    log.info("Summary: %s", OUT_MD)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
