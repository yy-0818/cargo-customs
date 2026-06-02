"""
pipeline.py
==========
Unified end-to-end pipeline for the cargo.customs.uz crawler.

Runs the following steps in order:
  1. Scrape   — fetch declarations from the portal (Playwright + PFX auth)
  2. Dedup    — merge with existing declarations.xlsx, avoid re-scraping duplicates
  3. Parse    — extract Invoice PDF data (pdfplumber → InvoiceData sheet)
  4. Archive  — save date-suffixed snapshots under output/by_month/

Usage:
  python pipeline.py              # full pipeline (all 4 steps)
  python pipeline.py --scrape     # scrape only
  python pipeline.py --parse      # parse only (requires declarations.xlsx)
  python pipeline.py --scrape --parse --no-archive
"""

import argparse
import logging
import shutil
import sys
from datetime import datetime as _datetime
from pathlib import Path
from typing import Optional

# ── Logging ────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

SCRIPT_DIR = Path(__file__).parent.resolve()
BASE_OUTPUT_DIR = SCRIPT_DIR / "output"
RUNS_DIR = BASE_OUTPUT_DIR / "runs"
MASTER_DIR = BASE_OUTPUT_DIR / "master"
MASTER_DECLARATIONS = MASTER_DIR / "declarations.xlsx"


# ══════════════════════════════════════════════════════════════════════════════
# Step 1 – Scrape
# ══════════════════════════════════════════════════════════════════════════════

def step_scrape(
    run_dir: Path,
    date_from: str = None,
    date_to: str = None,
    limit: int = None,
):
    """Launch browser, authenticate with PFX, scrape declarations table."""
    log.info("=" * 60)
    log.info("STEP 1/4  SCRAPE")
    log.info("=" * 60)

    from playwright.sync_api import sync_playwright

    # Load config
    sys.path.insert(0, str(SCRIPT_DIR))
    import config

    cert_pem = str(SCRIPT_DIR / "pem" / "cert.pem")
    key_pem  = str(SCRIPT_DIR / "pem" / "key.pem")

    dflt_from = date_from if date_from else config.DATE_FROM
    dflt_to   = date_to   if date_to   else config.DATE_TO
    log.info("  Date range  : %s  →  %s", dflt_from, dflt_to)
    log.info("  Row limit   : %s", limit if limit else "ALL")
    log.info("  Run dir     : %s", run_dir)
    log.info("  Cert exists : %s (%s)", Path(cert_pem).exists(), cert_pem)

    run_dir.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        from auth import login_with_pfx
        from scraper import scrape_declarations

        # Force per-run output isolation for scraper.py.
        config.OUTPUT_DIR = str(run_dir)
        config.DOWNLOADS_DIR = str(run_dir / "downloads")

        browser_type = p.chromium
        log.info("  Browser    : Chromium (headless=%s)", config.HEADLESS)

        try:
            page, context = login_with_pfx(browser_type, cert_pem, key_pem)
        except Exception as exc:
            log.error("Authentication failed: %s", exc)
            raise

        try:
            df = scrape_declarations(
                page, context,
                date_from=dflt_from,
                date_to=dflt_to,
                max_rows=limit,
            )
        except Exception as exc:
            log.error("Scraping failed: %s", exc)
            raise

        log.info("  Declarations scraped: %d", len(df))
        log.info("  Excel saved: %s", run_dir / "declarations.xlsx")
        log.info("  Downloads  : %s/", run_dir / "downloads")
        context.close()

    return run_dir / "declarations.xlsx"


# ══════════════════════════════════════════════════════════════════════════════
# Step 2 – Dedup / Merge
# ══════════════════════════════════════════════════════════════════════════════

def step_dedup(new_excel: Path, run_dir: Path) -> Path:
    """
    Load new_excel, merge with the persistent master declarations.xlsx,
    keeping the most recent data for each Declaration Number, and copying
    any new PDFs into this run's embedded_files/.

    Returns the path to the merged run file (run_dir/declarations.xlsx).
    """
    log.info("=" * 60)
    log.info("STEP 2/4  DEDUPLICATE & MERGE")
    log.info("=" * 60)

    sys.path.insert(0, str(SCRIPT_DIR))
    import pandas as pd

    MASTER_DIR.mkdir(parents=True, exist_ok=True)

    run_merged = run_dir / "declarations.xlsx"
    existing = MASTER_DECLARATIONS
    if not existing.exists():
        log.info("  No master file found — promoting this run as baseline.")
        if new_excel != run_merged:
            shutil.copy2(new_excel, run_merged)
        shutil.copy2(new_excel, existing)
        return run_merged

    log.info("  Master file   : %s", existing)
    log.info("  New run file  : %s", new_excel)

    df_new = pd.read_excel(new_excel)
    df_old = pd.read_excel(existing)

    log.info("  Old rows: %d   New rows: %d", len(df_old), len(df_new))

    # Normalise column names
    decl_col = "Declaration Number"

    # Keep old rows whose Declaration Number is not in new
    old_only = df_old[~df_old[decl_col].isin(df_new[decl_col])].copy()

    merged = pd.concat([old_only, df_new], ignore_index=True)
    log.info("  Merged rows: %d  (old kept: %d, new: %d)",
             len(merged), len(old_only), len(df_new))

    # Write merged result to both run output and master baseline.
    merged.to_excel(run_merged, index=False, engine="openpyxl")
    merged.to_excel(existing, index=False, engine="openpyxl")
    log.info("  Merged run file saved  : %s", run_merged)
    log.info("  Master file updated    : %s", existing)

    # Copy PDFs into this run's embedded_files/
    embedded_dir = run_dir / "embedded_files"
    embedded_dir.mkdir(exist_ok=True)

    # Read the merged file's PDF columns to copy new files
    df_merged = pd.read_excel(run_merged)
    for col in ("CCD", "Invoice", "Single Account"):
        if col not in df_merged.columns:
            continue
        for cell_val in df_merged[col].dropna():
            src = Path(str(cell_val))
            if src.exists() and src.parent != embedded_dir:
                dst = embedded_dir / src.name
                if not dst.exists():
                    shutil.copy2(src, dst)
                    log.info("  Copied PDF: %s → %s", src.name, embedded_dir)

    return run_merged


# ══════════════════════════════════════════════════════════════════════════════
# Step 3 – Parse Invoices
# ══════════════════════════════════════════════════════════════════════════════

def step_parse(declarations_xlsx: Path, run_dir: Path):
    """Run build_shareable_excel.py --parse on the declarations file."""
    log.info("=" * 60)
    log.info("STEP 3/4  PARSE INVOICE PDFs")
    log.info("=" * 60)

    sys.path.insert(0, str(SCRIPT_DIR))
    import config as _cfg
    import build_shareable_excel as bse

    # Detect actual date range from the data
    actual_from, actual_to = bse._actual_date_range(declarations_xlsx)
    if actual_from and actual_to:
        date_from, date_to = actual_from, actual_to
        log.info("  Date range (from data): %s → %s", date_from, date_to)
    else:
        date_from, date_to = _cfg.DATE_FROM, _cfg.DATE_TO
        log.info("  Date range (from config): %s → %s", date_from, date_to)

    # Build the output filename with the actual date range
    parsed_out = run_dir / bse._dated_parsed_name_for(date_from, date_to)

    # Copy declarations.xlsx → date-suffixed parsed file
    if parsed_out.exists():
        log.info("  Removing existing: %s", parsed_out)
        parsed_out.unlink()

    shutil.copy2(declarations_xlsx, parsed_out)
    log.info("  Source: %s  →  %s", declarations_xlsx, parsed_out)

    # Set the date range so InvoiceData sheet header reflects it
    bse.ACTUAL_DATE_FROM = date_from
    bse.ACTUAL_DATE_TO   = date_to
    bse.OUT_PARSED       = parsed_out

    count = bse.parse_invoices_and_write(parsed_out, run_dir / "embedded_files")
    log.info("  Parsed %d invoice lines → %s", count, parsed_out)
    return parsed_out


# ══════════════════════════════════════════════════════════════════════════════
# Step 4 – Archive by Month
# ══════════════════════════════════════════════════════════════════════════════

def _parse_date(date_str: str) -> _datetime:
    """Parse DD.MM.YYYY string to datetime."""
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%Y/%m/%d", "%d.%m.%Y %H:%M", "%Y-%m-%d %H:%M:%S"):
        try:
            return _datetime.strptime(date_str.strip(), fmt)
        except (ValueError, AttributeError):
            pass
    return None


def _month_bucket(date_str: str) -> str:
    """
    Given a date string, return a folder name like '2026-05'.
    Falls back to 'unknown' if parsing fails.
    """
    dt = _parse_date(date_str)
    if dt:
        return dt.strftime("%Y-%m")
    return "unknown"


def step_archive(
    declarations_xlsx: Path,
    run_dir: Path,
    parsed_xlsx: Optional[Path] = None,
):
    """
    Copy both the main declarations.xlsx and parsed xlsx into
    output/by_month/YYYY-MM/ using the Date and Time column
    to determine the correct month bucket.
    """
    log.info("=" * 60)
    log.info("STEP 4/4  ARCHIVE BY MONTH")
    log.info("=" * 60)

    sys.path.insert(0, str(SCRIPT_DIR))
    import pandas as pd

    by_month_dir = run_dir / "by_month"
    by_month_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(declarations_xlsx)

    if "Date and Time" in df.columns:
        df["_month"] = df["Date and Time"].apply(
            lambda v: _month_bucket(str(v)) if v else "unknown"
        )
    else:
        df["_month"] = "unknown"

    months = df["_month"].unique()
    log.info("  Detected month buckets: %s", sorted(months))

    for month in sorted(months):
        month_dir = by_month_dir / month
        month_dir.mkdir(parents=True, exist_ok=True)

        # Filter rows for this month
        month_df = df[df["_month"] == month].drop(columns=["_month"])

        # Write declarations snapshot
        decl_out = month_dir / "declarations.xlsx"
        month_df.to_excel(decl_out, index=False, engine="openpyxl")

        # Copy embedded files for this month
        embedded_dir = month_dir / "embedded_files"
        embedded_dir.mkdir(exist_ok=True)
        for col in ("CCD", "Invoice", "Single Account"):
            if col not in month_df.columns:
                continue
            for cell_val in month_df[col].dropna():
                src = Path(str(cell_val))
                if src.exists():
                    dst = embedded_dir / src.name
                    if not dst.exists():
                        shutil.copy2(src, dst)

        # Copy parsed xlsx if available
        if parsed_xlsx and parsed_xlsx.exists():
            dst_parsed = month_dir / parsed_xlsx.name
            shutil.copy2(parsed_xlsx, dst_parsed)

        log.info("  %s  →  %s/ (%d rows)", month, month_dir.name, len(month_df))

    log.info("  Archive root: %s", by_month_dir)


# ══════════════════════════════════════════════════════════════════════════════
# Main
# ══════════════════════════════════════════════════════════════════════════════

def main():
    p = argparse.ArgumentParser(
        description="Cargo Customs Crawler — Unified Pipeline",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument("--scrape",   action="store_true", help="Run scrape step")
    p.add_argument("--dedup",    action="store_true", help="Run dedup step (default: auto when --scrape)")
    p.add_argument("--parse",    action="store_true", help="Run parse step")
    p.add_argument("--archive",  action="store_true", help="Run monthly archive step (default: auto)")
    p.add_argument("--no-dedup", dest="skip_dedup", action="store_true",
                   help="Skip dedup/merge step")
    p.add_argument("--no-archive", dest="skip_archive", action="store_true",
                   help="Skip monthly archive step")
    p.add_argument("--date-from", metavar="YYYY-MM-DD",
                   help="Override start date for scraping (default: 30 days ago)")
    p.add_argument("--date-to", metavar="YYYY-MM-DD",
                   help="Override end date for scraping (default: today)")
    p.add_argument("--limit", type=int, metavar="N",
                   help="Limit number of rows to scrape (default: all)")
    p.add_argument("--run-label", metavar="LABEL",
                   help="Optional custom run folder name (default: YYYYMMDD_HHMMSS)")
    args = p.parse_args()

    # Default: run everything
    run_scrape  = args.scrape   or not any([args.scrape, args.parse])
    run_dedup   = (args.scrape or args.dedup) and not args.skip_dedup
    run_parse   = args.parse    or not any([args.scrape, args.parse])
    run_archive = args.archive   and not args.skip_archive

    run_label = args.run_label or _datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_run_label = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in run_label)
    run_dir = RUNS_DIR / safe_run_label
    run_dir.mkdir(parents=True, exist_ok=True)

    declarations_path = run_dir / "declarations.xlsx"
    parsed_path       = None

    # ── Step 1: Scrape ────────────────────────────────────────────────
    if run_scrape:
        declarations_path = step_scrape(
            run_dir=run_dir,
            date_from=args.date_from,
            date_to=args.date_to,
            limit=args.limit,
        )

    # ── Step 2: Dedup ────────────────────────────────────────────────
    if run_dedup and declarations_path.exists():
        declarations_path = step_dedup(declarations_path, run_dir=run_dir)

    # ── Step 3: Parse ────────────────────────────────────────────────
    if run_parse and declarations_path.exists():
        parsed_path = step_parse(declarations_path, run_dir=run_dir)

    # ── Step 4: Archive ──────────────────────────────────────────────
    if run_archive and declarations_path.exists():
        step_archive(declarations_path, run_dir=run_dir, parsed_xlsx=parsed_path)

    # ── Create / update latest symlink ──────────────────────────────────
    latest_link = RUNS_DIR / "latest"
    if latest_link.is_symlink() or latest_link.exists():
        if latest_link.is_symlink():
            latest_link.unlink()
        elif latest_link.is_dir():
            shutil.rmtree(latest_link)
    try:
        latest_link.symlink_to(run_dir)
        log.info("  Latest symlink: %s → %s", latest_link, run_dir.name)
    except OSError as exc:
        log.warning("  Could not create latest symlink: %s", exc)

    log.info("=" * 60)
    log.info("PIPELINE COMPLETE")
    log.info("=" * 60)
    if declarations_path.exists():
        log.info("  Main file    : %s", declarations_path)
    if parsed_path and parsed_path.exists():
        log.info("  Parsed file  : %s", parsed_path)
    log.info("  Run dir      : %s", run_dir)
    log.info("  Latest       : %s", latest_link)
    log.info("  Master file  : %s", MASTER_DECLARATIONS)
    log.info("  Embedded PDFs: %s", run_dir / "embedded_files")


if __name__ == "__main__":
    main()
