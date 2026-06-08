"""Fresh, resumable CSAB Special OR-CR downloader (2021-2025 inclusive).

Counterpart of :mod:`fetch_josaa` for the CSAB Special counselling. The
official CSAB pages are dynamic ASP.NET WebForms (same chosen.js dropdown
style as JoSAA) but expose a slightly different form:

* No ``ddlSeatType`` dropdown -- CSAB returns every seat type in one shot.
* No ``ddlGender`` dropdown either.
* The archive page only goes back to 2021. The 2025 round is exposed only
  on ``currentorcr.aspx`` (no year dropdown there).

For every (year, round) the script:

1. Opens the right form (archive or current).
2. Selects Year (archive only) -> Round;
3. Sets Institute Type = ALL, Institute = ALL, Branch = ALL;
4. Clicks Submit and writes the rendered HTML to
   ``data/raw/csab_official/<year>/R<n>/all.html``.

The downloader is fully resumable via
``data/raw/csab_official/manifest.json``. A successful run leaves one
HTML snapshot per (year, round) discovered on the live CSAB dropdowns --
no hard-coded round counts.
"""

from __future__ import annotations

import argparse
import json
import logging
import logging.handlers
import os
import random
import re
import sys
import time
from collections.abc import Iterable
from concurrent.futures import ProcessPoolExecutor, as_completed
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from multiprocessing import Manager
from pathlib import Path

from playwright.sync_api import (
    Browser,
    Page,
    sync_playwright,
)
from playwright.sync_api import (
    TimeoutError as PWTimeout,
)

# --------------------------------------------------------------------------- #
# Paths / constants
# --------------------------------------------------------------------------- #

ROOT = Path(os.environ.get("JOSAA_CSAB_PIPELINE_ROOT", Path(__file__).resolve().parent.parent)).resolve()
RAW = ROOT / "data" / "raw" / "csab_official"
LOG_DIR = RAW / "_logs"
MANIFEST_PATH = RAW / "manifest.json"

ARCHIVE_URL = (
    "https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/"
    "openingclosingrankarchieve.aspx"
)
CURRENT_URL = (
    "https://admissions.nic.in/csabspl/Applicant/seatallotmentresult/"
    "currentorcr.aspx"
)

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/127.0.0.0 Safari/537.36"
)

# Form element ids (verified live during scaffolding).
YEAR_ID = "ctl00_ContentPlaceHolder1_ddlYear"
ROUND_ID = "ctl00_ContentPlaceHolder1_ddlroundno"
INSTYPE_ID = "ctl00_ContentPlaceHolder1_ddlInstype"
INSTITUTE_ID = "ctl00_ContentPlaceHolder1_ddlInstitute"
BRANCH_ID = "ctl00_ContentPlaceHolder1_ddlBranch"
SUBMIT_ID = "ctl00_ContentPlaceHolder1_btnSubmit"
GRID_ID = "ctl00_ContentPlaceHolder1_GridView1"

# CSAB Special only publishes 5 years of data. 2025 is on currentorcr.aspx
# (no year selector); 2021-2024 live on the archive page.
ARCHIVE_YEARS = {2021, 2022, 2023, 2024}
CURRENT_YEARS = {2025}

MAX_WORKERS_HARD = 8
SOFT_WORKER_CAP = 5

# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #

LOG_FORMAT = "%(asctime)s %(levelname)s %(message)s"


def _setup_local_logger() -> logging.Logger:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("fetch_csab")
    if logger.handlers:
        return logger
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter(LOG_FORMAT)
    fh = logging.FileHandler(LOG_DIR / "fetch.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(fh)
    logger.addHandler(sh)
    logger.propagate = False
    return logger


log = _setup_local_logger()


# --------------------------------------------------------------------------- #
# Manifest
# --------------------------------------------------------------------------- #


@dataclass
class ManifestEntry:
    year: int
    round: int
    status: str          # 'done' | 'failed' | 'empty'
    snapshot: str | None = None
    rows_estimate: int | None = None
    error: str | None = None
    fetched_at: str | None = None
    source_url: str | None = None


def _load_manifest() -> dict:
    if MANIFEST_PATH.exists():
        try:
            return json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            log.warning("manifest is corrupt; starting fresh")
    return {
        "started_at": datetime.now(timezone.utc).isoformat(),
        "entries": {},
        "discovered_rounds": {},
    }


def _save_manifest(m: dict) -> None:
    MANIFEST_PATH.parent.mkdir(parents=True, exist_ok=True)
    m["updated_at"] = datetime.now(timezone.utc).isoformat()
    tmp = MANIFEST_PATH.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(m, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp.replace(MANIFEST_PATH)


def _key(year: int, round_: int) -> str:
    return f"{year}-R{round_}"


def _merge_manifest_locked(
    lock,
    *,
    entries: dict[str, dict] | None = None,
    discovered: tuple[int, dict] | None = None,
) -> None:
    if lock is None:
        m = _load_manifest()
        if entries:
            m.setdefault("entries", {}).update(entries)
        if discovered is not None:
            y, info = discovered
            m.setdefault("discovered_rounds", {})[str(y)] = info
        _save_manifest(m)
        return
    with lock:
        m = _load_manifest()
        if entries:
            m.setdefault("entries", {}).update(entries)
        if discovered is not None:
            y, info = discovered
            m.setdefault("discovered_rounds", {})[str(y)] = info
        _save_manifest(m)


# --------------------------------------------------------------------------- #
# Playwright helpers (same shape as fetch_josaa)
# --------------------------------------------------------------------------- #

JS_GET_OPTIONS = """
(id) => {
  const sel = document.getElementById(id);
  if (!sel) return null;
  return Array.from(sel.options).map(o => ({
    value: o.value, text: o.text.trim()
  }));
}
"""

JS_GET_OPTION_COUNT = """
(id) => { const s = document.getElementById(id); return s ? s.options.length : -1; }
"""

JS_SET_AND_POSTBACK = """
({id, val}) => {
  const sel = document.getElementById(id);
  if (!sel) throw new Error('no select: ' + id);
  sel.value = val;
  if (typeof __doPostBack === 'function') {
    __doPostBack(sel.name, '');
  } else {
    sel.dispatchEvent(new Event('change', {bubbles: true}));
  }
}
"""

JS_SET_NO_POSTBACK = """
({id, val}) => {
  const sel = document.getElementById(id);
  if (!sel) throw new Error('no select: ' + id);
  sel.value = val;
}
"""


def _wait_settled(page: Page) -> None:
    try:
        page.wait_for_load_state("domcontentloaded", timeout=45_000)
    except Exception:
        pass
    try:
        page.wait_for_load_state("networkidle", timeout=20_000)
    except Exception:
        pass


def get_options(page: Page, sel_id: str) -> list[dict]:
    return page.evaluate(JS_GET_OPTIONS, sel_id) or []


def select_with_postback(
    page: Page,
    sel_id: str,
    value: str,
    wait_for_id: str | None = None,
    timeout: float = 30.0,
) -> None:
    page.evaluate(JS_SET_AND_POSTBACK, {"id": sel_id, "val": value})
    _wait_settled(page)
    if not wait_for_id:
        return
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            n = page.evaluate(JS_GET_OPTION_COUNT, wait_for_id)
        except Exception:
            time.sleep(0.25)
            continue
        if n and n > 1:
            return
        time.sleep(0.25)
    raise RuntimeError(
        f"dropdown {wait_for_id} did not populate after {sel_id}={value}"
    )


def select_no_postback(page: Page, sel_id: str, value: str) -> None:
    page.evaluate(JS_SET_NO_POSTBACK, {"id": sel_id, "val": value})


def goto_with_retry(page: Page, url: str, attempts: int = 4) -> None:
    last: Exception | None = None
    for i in range(attempts):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60_000)
            _wait_settled(page)
            return
        except Exception as e:
            last = e
            log.warning("goto %s attempt %d failed: %s", url, i + 1, e)
            time.sleep(3 + i * 2)
    raise RuntimeError(f"goto {url} failed: {last}")


# --------------------------------------------------------------------------- #
# CSAB-specific orchestration
# --------------------------------------------------------------------------- #


def _open_form(page: Page, year: int) -> str:
    """Open the right form for ``year``. Returns the source URL used."""
    if year in CURRENT_YEARS:
        goto_with_retry(page, CURRENT_URL)
        return CURRENT_URL
    if year in ARCHIVE_YEARS:
        goto_with_retry(page, ARCHIVE_URL)
        return ARCHIVE_URL
    raise ValueError(f"unsupported CSAB year: {year}")


def discover_rounds(page: Page, year: int) -> list[str]:
    _open_form(page, year)
    if year in ARCHIVE_YEARS:
        select_with_postback(page, YEAR_ID, str(year), ROUND_ID)
    opts = get_options(page, ROUND_ID)
    rounds = [o["value"] for o in opts if o["value"] not in ("0", "")]
    log.info("year=%d discovered rounds=%s", year, rounds)
    return rounds


def fetch_combo(page: Page, year: int, round_: str, snapshot_path: Path) -> dict:
    """Fetch one (year, round) snapshot with all-types/all-institutes/all-branches.

    Unlike JoSAA, CSAB Special exposes neither a Seat Type nor a Gender
    dropdown -- every seat type/gender comes back in the one GridView.
    """
    url = _open_form(page, year)
    if year in ARCHIVE_YEARS:
        select_with_postback(page, YEAR_ID, str(year), ROUND_ID)
    select_with_postback(page, ROUND_ID, round_, INSTYPE_ID)
    select_with_postback(page, INSTYPE_ID, "ALL", INSTITUTE_ID)
    select_with_postback(page, INSTITUTE_ID, "ALL", BRANCH_ID)
    select_no_postback(page, BRANCH_ID, "ALL")

    page.click(f"#{SUBMIT_ID}")
    _wait_settled(page)
    try:
        page.wait_for_selector(f"#{GRID_ID}", timeout=60_000)
    except PWTimeout:
        log.warning("no grid visible after submit for %d/R%s", year, round_)

    html = page.content()
    snapshot_path.parent.mkdir(parents=True, exist_ok=True)
    snapshot_path.write_text(html, encoding="utf-8")

    rows = max(0, len(re.findall(r"<tr[\s>]", html)) - 1)
    return {
        "url": url,
        "rows_estimate": rows,
        "fetched_at": datetime.now(timezone.utc).isoformat(),
    }


# --------------------------------------------------------------------------- #
# Per-year worker
# --------------------------------------------------------------------------- #

_WORKER_LOG_QUEUE = None  # type: ignore[var-annotated]
_WORKER_LOCK = None       # type: ignore[var-annotated]


def _worker_init(log_queue, manifest_lock) -> None:
    global _WORKER_LOG_QUEUE, _WORKER_LOCK
    _WORKER_LOG_QUEUE = log_queue
    _WORKER_LOCK = manifest_lock

    qh = logging.handlers.QueueHandler(log_queue)
    root = logging.getLogger()
    root.handlers = []
    root.setLevel(logging.INFO)
    root.addHandler(qh)

    global log
    log = logging.getLogger(f"fetch_csab.worker.pid{os.getpid()}")
    log.setLevel(logging.INFO)
    log.propagate = True
    log.handlers = []


def _is_done(entry: dict | None) -> bool:
    if not entry:
        return False
    if entry.get("status") not in ("done", "empty"):
        return False
    snap = entry.get("snapshot")
    return bool(snap and (RAW / snap).exists())


class _NullCM:
    def __enter__(self):
        return None

    def __exit__(self, *_exc):
        return False


def _process_year(
    year: int,
    rate_sleep: float,
    headless: bool,
    force: bool,
) -> dict:
    tag = f"[{year}]"
    summary = {"year": year, "ok": 0, "fail": 0, "skipped": 0, "rounds": []}
    log.info("%s === year %d ===", tag, year)
    try:
        with sync_playwright() as p:
            browser: Browser = p.chromium.launch(headless=headless)
            try:
                ctx = browser.new_context(user_agent=USER_AGENT)
                page = ctx.new_page()
                page.set_default_timeout(90_000)

                try:
                    rounds = discover_rounds(page, year)
                except Exception as e:
                    log.exception("%s rounds discovery failed: %s", tag, e)
                    _merge_manifest_locked(
                        _WORKER_LOCK,
                        discovered=(year, {"rounds": [], "error": str(e)}),
                    )
                    return summary

                _merge_manifest_locked(
                    _WORKER_LOCK,
                    discovered=(year, {"rounds": rounds}),
                )

                for r in rounds:
                    k = _key(year, int(r))
                    with (_WORKER_LOCK if _WORKER_LOCK is not None else _NullCM()):
                        m = _load_manifest()
                        entry = m.get("entries", {}).get(k)

                    if not force and _is_done(entry):
                        log.info("%s skip (already done) %s", tag, k)
                        summary["skipped"] += 1
                        continue

                    snap_rel = f"{year}/R{r}/all.html"
                    snap_abs = RAW / snap_rel
                    log.info("%s FETCH %s -> %s", tag, k, snap_rel)
                    try:
                        info = fetch_combo(page, year, r, snap_abs)
                        status = "done" if info["rows_estimate"] > 5 else "empty"
                        entry_dict = asdict(ManifestEntry(
                            year=year,
                            round=int(r),
                            status=status,
                            snapshot=snap_rel,
                            rows_estimate=info["rows_estimate"],
                            source_url=info["url"],
                            fetched_at=info["fetched_at"],
                        ))
                        _merge_manifest_locked(_WORKER_LOCK, entries={k: entry_dict})
                        log.info(
                            "%s   rows~%d (status=%s) %s",
                            tag, info["rows_estimate"], status, k,
                        )
                        summary["ok"] += 1
                    except Exception as e:
                        log.exception("%s FAIL %s: %s", tag, k, e)
                        entry_dict = asdict(ManifestEntry(
                            year=year,
                            round=int(r),
                            status="failed",
                            error=str(e),
                            fetched_at=datetime.now(timezone.utc).isoformat(),
                        ))
                        _merge_manifest_locked(_WORKER_LOCK, entries={k: entry_dict})
                        summary["fail"] += 1

                    summary["rounds"].append(int(r))
                    time.sleep(rate_sleep + random.uniform(0, 0.4))
            finally:
                try:
                    browser.close()
                except Exception:
                    pass
    except Exception as e:
        log.exception("%s worker top-level crash: %s", tag, e)

    log.info(
        "%s year complete: ok=%d fail=%d skipped=%d",
        tag, summary["ok"], summary["fail"], summary["skipped"],
    )
    return summary


# --------------------------------------------------------------------------- #
# Parent-side log queue listener (used when --workers > 1)
# --------------------------------------------------------------------------- #


def _start_queue_listener(log_queue) -> tuple[logging.handlers.QueueListener, list]:
    fmt = logging.Formatter(LOG_FORMAT)
    fh = logging.FileHandler(LOG_DIR / "fetch.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    listener = logging.handlers.QueueListener(
        log_queue, fh, sh, respect_handler_level=False
    )
    listener.start()

    parent_logger = logging.getLogger("fetch_csab")
    saved = list(parent_logger.handlers)
    parent_logger.handlers = []
    qh = logging.handlers.QueueHandler(log_queue)
    parent_logger.addHandler(qh)
    parent_logger.propagate = False
    return listener, saved


def _stop_queue_listener(listener: logging.handlers.QueueListener, saved_handlers: list) -> None:
    listener.stop()
    parent_logger = logging.getLogger("fetch_csab")
    parent_logger.handlers = []
    for h in saved_handlers:
        parent_logger.addHandler(h)


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def parse_year_arg(spec) -> list[int]:
    if isinstance(spec, (list, tuple)):
        spec = ",".join(str(s) for s in spec)
    years: set[int] = set()
    for chunk in str(spec).split(","):
        chunk = chunk.strip()
        if not chunk:
            continue
        if "-" in chunk:
            a, b = chunk.split("-", 1)
            years.update(range(int(a), int(b) + 1))
        else:
            years.add(int(chunk))
    return sorted(years)


def _resolve_workers(requested: int, n_years: int) -> int:
    if requested < 1:
        requested = 1
    if requested > MAX_WORKERS_HARD:
        log.warning(
            "--workers=%d exceeds hard cap %d; clamping to %d",
            requested, MAX_WORKERS_HARD, MAX_WORKERS_HARD,
        )
        requested = MAX_WORKERS_HARD
    if requested > SOFT_WORKER_CAP:
        log.warning(
            "--workers=%d exceeds soft cap %d (CSAB rate-limit safety); "
            "clamping to %d.",
            requested, SOFT_WORKER_CAP, SOFT_WORKER_CAP,
        )
        requested = SOFT_WORKER_CAP
    return max(1, min(requested, n_years))


def run_serial(
    years: Iterable[int],
    rate_sleep: float,
    headless: bool,
    force: bool,
) -> None:
    manifest = _load_manifest()
    with sync_playwright() as p:
        browser: Browser = p.chromium.launch(headless=headless)
        ctx = browser.new_context(user_agent=USER_AGENT)
        page = ctx.new_page()
        page.set_default_timeout(90_000)

        for year in years:
            log.info("=== year %d ===", year)
            try:
                rounds = discover_rounds(page, year)
            except Exception as e:
                log.exception("rounds discovery failed for %d: %s", year, e)
                manifest.setdefault("discovered_rounds", {})[str(year)] = {
                    "rounds": [],
                    "error": str(e),
                }
                _save_manifest(manifest)
                continue
            manifest.setdefault("discovered_rounds", {})[str(year)] = {"rounds": rounds}
            _save_manifest(manifest)

            for r in rounds:
                k = _key(year, int(r))
                entry = manifest.setdefault("entries", {}).get(k)
                if not force and _is_done(entry):
                    log.info("skip (already done) %s", k)
                    continue
                snap_rel = f"{year}/R{r}/all.html"
                snap_abs = RAW / snap_rel
                log.info("FETCH %s -> %s", k, snap_rel)
                try:
                    info = fetch_combo(page, year, r, snap_abs)
                    status = "done" if info["rows_estimate"] > 5 else "empty"
                    manifest["entries"][k] = asdict(ManifestEntry(
                        year=year,
                        round=int(r),
                        status=status,
                        snapshot=snap_rel,
                        rows_estimate=info["rows_estimate"],
                        source_url=info["url"],
                        fetched_at=info["fetched_at"],
                    ))
                    log.info("  rows~%d (status=%s)", info["rows_estimate"], status)
                except Exception as e:
                    log.exception("FAIL %s: %s", k, e)
                    manifest["entries"][k] = asdict(ManifestEntry(
                        year=year,
                        round=int(r),
                        status="failed",
                        error=str(e),
                        fetched_at=datetime.now(timezone.utc).isoformat(),
                    ))
                _save_manifest(manifest)
                time.sleep(rate_sleep + random.uniform(0, 0.4))

        browser.close()


def run_parallel(
    years: list[int],
    rate_sleep: float,
    headless: bool,
    force: bool,
    workers: int,
) -> None:
    with Manager() as mgr:
        log_queue = mgr.Queue(-1)
        manifest_lock = mgr.Lock()

        listener, saved = _start_queue_listener(log_queue)
        try:
            log.info(
                "parallel fetch: years=%s workers=%d rate=%.2fs force=%s",
                years, workers, rate_sleep, force,
            )
            t0 = time.time()
            with ProcessPoolExecutor(
                max_workers=workers,
                initializer=_worker_init,
                initargs=(log_queue, manifest_lock),
            ) as ex:
                futures = {
                    ex.submit(_process_year, y, rate_sleep, headless, force): y
                    for y in years
                }
                for fut in as_completed(futures):
                    y = futures[fut]
                    try:
                        s = fut.result()
                        log.info(
                            "[%d] result: ok=%d fail=%d skipped=%d",
                            y, s["ok"], s["fail"], s["skipped"],
                        )
                    except Exception as e:
                        log.exception("[%d] worker raised: %s", y, e)
            log.info("all years complete in %.1fs", time.time() - t0)
        finally:
            _stop_queue_listener(listener, saved)


def _reconfigure_stdio_utf8() -> None:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
        except (AttributeError, OSError):
            pass


def main() -> int:
    global RAW, LOG_DIR, MANIFEST_PATH
    _reconfigure_stdio_utf8()
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--years", nargs="+", default=["2021-2025"],
                    help="Year ranges (default 2021-2025). "
                         "Accepts `--years 2024 2025` or `--years 2021-2025`.")
    ap.add_argument("--rate", type=float, default=1.5,
                    help="Sleep between rounds inside a year (default 1.5s).")
    ap.add_argument("--headed", action="store_true",
                    help="Run Chromium with a visible window (debugging).")
    ap.add_argument("--force", action="store_true",
                    help="Re-fetch entries even when manifest says they are done.")
    ap.add_argument("--workers", type=int, default=3,
                    help="Parallel year workers (default 3). Hard cap 8, "
                         "soft cap 5 to avoid CSAB rate-limiting.")
    ap.add_argument(
        "--raw-dir", type=Path, default=None,
        help="Override data/raw/csab_official root.",
    )
    args = ap.parse_args()

    if args.raw_dir is not None:
        RAW = args.raw_dir.resolve()
        LOG_DIR = RAW / "_logs"
        MANIFEST_PATH = RAW / "manifest.json"
        RAW.mkdir(parents=True, exist_ok=True)
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        log.info("using alternate raw dir: %s", RAW)

    years = parse_year_arg(args.years)
    if not years:
        log.error("no years to fetch")
        return 2

    # Restrict to supported years; warn about anything else.
    supported = ARCHIVE_YEARS | CURRENT_YEARS
    unsupported = [y for y in years if y not in supported]
    if unsupported:
        log.warning("ignoring unsupported CSAB years: %s", unsupported)
        years = [y for y in years if y in supported]
    if not years:
        log.error("no supported CSAB years remain (supported: %s)", sorted(supported))
        return 2

    workers = _resolve_workers(args.workers, len(years))
    log.info(
        "years=%s rate=%.2fs force=%s requested_workers=%d effective_workers=%d",
        years, args.rate, args.force, args.workers, workers,
    )

    if workers <= 1:
        log.info("running serial (single browser)")
        run_serial(years, args.rate, not args.headed, args.force)
    else:
        log.info("running parallel (one browser per year-worker)")
        run_parallel(years, args.rate, not args.headed, args.force, workers)

    log.info("fetch complete")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
