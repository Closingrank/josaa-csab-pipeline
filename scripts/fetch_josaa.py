"""Fresh, resumable JoSAA OR-CR downloader (2016-2025 inclusive).

The official JoSAA pages are dynamic ASP.NET WebForms whose dropdowns are
hidden behind chosen.js. We drive them directly via JavaScript (set the
underlying ``<select>`` value and invoke ``__doPostBack``).

For every (year, round) pair the script:

1. Selects Year (archive only) -> Round;
2. Sets Institute Type = ALL, Institute = ALL, Branch = ALL, Seat Type = ALL;
3. Clicks Submit and saves the rendered HTML to
   ``data/raw/official/<year>/R<n>/all.html``.

The downloader is fully resumable via ``data/raw/official/manifest.json``.
A run that finishes successfully will leave one HTML snapshot per
(year, round) discovered on the live JoSAA dropdowns -- no hard-coded round
counts.

Performance
-----------
The downloader can run **years in parallel** via ``--workers N`` (default 4,
hard-capped at 10, soft-capped at 6 to avoid JoSAA rate-limiting). Each
worker process owns its own Playwright browser (i.e. its own ASP.NET
session). Rounds inside a single year still run sequentially in the worker
that owns that year, because rounds share the WebForms session state.
Manifest updates are serialised through a ``multiprocessing.Manager`` lock.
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
RAW = ROOT / "data" / "raw" / "official"
LOG_DIR = RAW / "_logs"
MANIFEST_PATH = RAW / "manifest.json"

ARCHIVE_URL = (
    "https://josaa.admissions.nic.in/applicant/seatmatrix/"
    "OpeningClosingRankArchieve.aspx"
)
CURRENT_URL = (
    "https://josaa.admissions.nic.in/Applicant/seatallotmentresult/"
    "currentorcr.aspx"
)

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/127.0.0.0 Safari/537.36"
)

# Form element ids (verified against the live JoSAA pages during scaffolding).
YEAR_ID = "ctl00_ContentPlaceHolder1_ddlYear"
ROUND_ID = "ctl00_ContentPlaceHolder1_ddlroundno"
INSTYPE_ID = "ctl00_ContentPlaceHolder1_ddlInstype"
INSTITUTE_ID = "ctl00_ContentPlaceHolder1_ddlInstitute"
BRANCH_ID = "ctl00_ContentPlaceHolder1_ddlBranch"
SEATTYPE_ID_ARCHIVE = "ctl00_ContentPlaceHolder1_ddlSeatType"
SEATTYPE_ID_CURRENT = "ctl00_ContentPlaceHolder1_ddlSeattype"
SUBMIT_ID = "ctl00_ContentPlaceHolder1_btnSubmit"
GRID_ID = "ctl00_ContentPlaceHolder1_GridView1"
NO_DATA_ID = "ctl00_ContentPlaceHolder1_lblerror"

# Concurrency caps.
MAX_WORKERS_HARD = 10   # absolute upper bound -- never exceed this.
SOFT_WORKER_CAP = 6     # default safety cap to avoid JoSAA rate-limiting.

# --------------------------------------------------------------------------- #
# Logging
# --------------------------------------------------------------------------- #

LOG_FORMAT = "%(asctime)s %(levelname)s %(message)s"


def _setup_local_logger() -> logging.Logger:
    """Configure a logger that writes to ``fetch.log`` and stdout.

    Used by the parent process when running single-worker, and as the fallback
    when no log-queue is attached.
    """
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("fetch_josaa")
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
    """Read-modify-write manifest.json under ``lock``.

    ``entries`` is merged into ``m["entries"]`` (existing keys overwritten).
    ``discovered = (year, info)`` updates ``m["discovered_rounds"][str(year)]``.
    Either may be ``None``.
    """
    if lock is None:
        # Single-process path: no concurrent writers, but still use a real R/W.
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
# Playwright helpers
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
# JoSAA-specific orchestration
# --------------------------------------------------------------------------- #


def _open_form(page: Page, year: int) -> tuple[str, str]:
    """Open the right form for ``year``. Returns ``(url, seat_type_id)``."""
    if year == 2025:
        goto_with_retry(page, CURRENT_URL)
        return CURRENT_URL, SEATTYPE_ID_CURRENT
    goto_with_retry(page, ARCHIVE_URL)
    return ARCHIVE_URL, SEATTYPE_ID_ARCHIVE


def discover_rounds(page: Page, year: int) -> list[str]:
    _open_form(page, year)
    if year != 2025:
        select_with_postback(page, YEAR_ID, str(year), ROUND_ID)
    opts = get_options(page, ROUND_ID)
    rounds = [o["value"] for o in opts if o["value"] not in ("0", "")]
    log.info("year=%d discovered rounds=%s", year, rounds)
    return rounds


def fetch_combo(page: Page, year: int, round_: str, snapshot_path: Path) -> dict:
    """Fetch one (year, round) snapshot with all-types/all-institutes/all-branches/all-seat-types."""
    url, seat_id = _open_form(page, year)
    if year != 2025:
        select_with_postback(page, YEAR_ID, str(year), ROUND_ID)
    select_with_postback(page, ROUND_ID, round_, INSTYPE_ID)
    select_with_postback(page, INSTYPE_ID, "ALL", INSTITUTE_ID)
    select_with_postback(page, INSTITUTE_ID, "ALL", BRANCH_ID)
    select_with_postback(page, BRANCH_ID, "ALL", seat_id)
    select_no_postback(page, seat_id, "ALL")

    page.click(f"#{SUBMIT_ID}")
    _wait_settled(page)
    try:
        page.wait_for_selector(
            f"#{GRID_ID}, #{NO_DATA_ID}", timeout=60_000
        )
    except PWTimeout:
        log.warning("no grid/error visible after submit for %d/R%s", year, round_)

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
# Per-year worker (runs in a child process when ``--workers > 1``)
# --------------------------------------------------------------------------- #


# Globals populated by ``_worker_init``.
_WORKER_LOG_QUEUE = None  # type: ignore[var-annotated]
_WORKER_LOCK = None       # type: ignore[var-annotated]


def _worker_init(log_queue, manifest_lock) -> None:
    """Initializer for ProcessPoolExecutor workers.

    Routes the worker's root logger into ``log_queue`` (which the parent's
    ``QueueListener`` drains to ``fetch.log`` and stdout). Stores a handle to
    the cross-process ``manifest_lock`` for use by ``_merge_manifest_locked``.
    """
    global _WORKER_LOG_QUEUE, _WORKER_LOCK
    _WORKER_LOG_QUEUE = log_queue
    _WORKER_LOCK = manifest_lock

    qh = logging.handlers.QueueHandler(log_queue)
    root = logging.getLogger()
    # Drop any pre-existing handlers (esp. ones inherited from import-time
    # ``_setup_local_logger``) so we don't double-log.
    root.handlers = []
    root.setLevel(logging.INFO)
    root.addHandler(qh)

    # Rebind the module-level ``log`` so existing call sites send to the queue.
    global log
    log = logging.getLogger(f"fetch_josaa.worker.pid{os.getpid()}")
    log.setLevel(logging.INFO)
    log.propagate = True
    # Make sure the worker-local logger does not have its own handlers --
    # everything must flow through the root QueueHandler.
    log.handlers = []


def _is_done(entry: dict | None) -> bool:
    if not entry:
        return False
    if entry.get("status") not in ("done", "empty"):
        return False
    snap = entry.get("snapshot")
    return bool(snap and (RAW / snap).exists())


def _process_year(
    year: int,
    rate_sleep: float,
    headless: bool,
    force: bool,
) -> dict:
    """Fetch every round for ``year`` inside this process.

    Each call owns its own Playwright browser. The browser is recycled across
    rounds for the same year (rounds share ASP.NET session state, which is
    desirable). The lock protecting ``manifest.json`` is the module-global
    ``_WORKER_LOCK`` set by ``_worker_init``.
    """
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
                    # Re-read manifest under lock to honour --force flag and
                    # avoid duplicate work if a previous run completed this
                    # pair already.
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
                    # JoSAA is happy with ~1.5s + jitter between round
                    # submissions; this lives *inside* the per-year session
                    # so we do not flood the same ASP.NET endpoint.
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


class _NullCM:
    """No-op context manager used when no lock is available (single-process)."""

    def __enter__(self):
        return None

    def __exit__(self, *_exc):
        return False


# --------------------------------------------------------------------------- #
# Parent-side log queue listener (used when --workers > 1)
# --------------------------------------------------------------------------- #


def _start_queue_listener(log_queue) -> tuple[logging.handlers.QueueListener, list]:
    """Start a QueueListener on the parent process draining records emitted by
    worker processes.

    Returns ``(listener, handlers)`` so the caller can ``stop()`` later.
    """
    fmt = logging.Formatter(LOG_FORMAT)
    fh = logging.FileHandler(LOG_DIR / "fetch.log", encoding="utf-8")
    fh.setFormatter(fmt)
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    listener = logging.handlers.QueueListener(
        log_queue, fh, sh, respect_handler_level=False
    )
    listener.start()

    # Drop the parent logger's local file/stream handlers while the listener
    # is active, otherwise parent-emitted records hit fetch.log twice (once
    # via the local handlers, once via the queue -> listener handlers).
    parent_logger = logging.getLogger("fetch_josaa")
    saved = list(parent_logger.handlers)
    parent_logger.handlers = []
    qh = logging.handlers.QueueHandler(log_queue)
    parent_logger.addHandler(qh)
    parent_logger.propagate = False
    return listener, saved


def _stop_queue_listener(listener: logging.handlers.QueueListener, saved_handlers: list) -> None:
    listener.stop()
    parent_logger = logging.getLogger("fetch_josaa")
    parent_logger.handlers = []
    for h in saved_handlers:
        parent_logger.addHandler(h)


# --------------------------------------------------------------------------- #
# Driver
# --------------------------------------------------------------------------- #


def parse_year_arg(spec) -> list[int]:
    """Parse a ``--years`` argument into a sorted list of int years.

    Accepts both the legacy comma-and-dash string form
    (``"2016-2018,2020"``) and the space-separated multi-arg form
    (``--years 2024 2025``). When argparse uses ``nargs="+"``, ``spec``
    arrives as a list of strings -- we join them with commas and reuse
    the same parser.
    """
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
    """Clamp ``requested`` against the hard/soft caps and the number of years.

    - Always >= 1.
    - Never > ``MAX_WORKERS_HARD`` (10).
    - Defaults silently respect ``SOFT_WORKER_CAP`` (6) when the caller asks
      for more than that.
    - Never more workers than years to process.
    """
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
            "--workers=%d exceeds soft cap %d (JoSAA rate-limit safety); "
            "clamping to %d. Re-run with explicit '--workers %d --i-know' to "
            "force higher concurrency.",
            requested, SOFT_WORKER_CAP, SOFT_WORKER_CAP, requested,
        )
        # We don't expose --i-know here because the soft cap exists to keep
        # users from being shadow-banned by JoSAA mid-pipeline.
        requested = SOFT_WORKER_CAP
    return max(1, min(requested, n_years))


def run_serial(
    years: Iterable[int],
    rate_sleep: float,
    headless: bool,
    force: bool,
) -> None:
    """Original single-process driver (one Playwright browser, all years)."""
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
    """Parallel-year driver. One ProcessPool worker per active year slot."""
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
    """Make stdout/stderr forgiving of non-ASCII payloads.

    Playwright error messages contain Unicode box-drawing characters; on a
    plain Windows console (``cp1252``) those would otherwise raise a
    ``UnicodeEncodeError`` inside the logging stream handler and obscure
    the actual failure.
    """
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[union-attr]
        except (AttributeError, OSError):
            pass


def main() -> int:
    global RAW, LOG_DIR, MANIFEST_PATH
    _reconfigure_stdio_utf8()
    ap = argparse.ArgumentParser()
    ap.add_argument("--years", nargs="+", default=["2016-2025"],
                    help=(
                        "Year ranges. Accepts either space-separated tokens "
                        "(`--years 2024 2025`) or the legacy single-string "
                        "form (`--years 2016-2025` or `--years 2016,2020`). "
                        "Both can be mixed: `--years 2016-2018 2020 2024`."
                    ))
    ap.add_argument("--rate", type=float, default=1.5,
                    help="Sleep between rounds inside a year, in seconds "
                         "(default 1.5; jitter up to +0.4s is added).")
    ap.add_argument("--headed", action="store_true",
                    help="Run Chromium with a visible window (debugging).")
    ap.add_argument("--force", action="store_true",
                    help="Re-fetch entries even when manifest says they are done.")
    ap.add_argument("--workers", type=int, default=4,
                    help=(
                        "Parallel year workers (default 4). Each worker owns "
                        "its own Playwright browser. Hard cap 10, soft cap 6 "
                        "to avoid JoSAA rate-limiting. Rounds inside a year "
                        "are always sequential."
                    ))
    ap.add_argument(
        "--raw-dir",
        type=Path,
        default=None,
        help=(
            "Override data/raw/official root (for isolated verification "
            "fetches without touching the main cache)."
        ),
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
