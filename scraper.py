"""
scraper.py
──────────
Fetches the Sent-declarations → Export table, downloads CCD / Invoice /
Single-account files, and returns a pandas DataFrame ready for Excel export.

Key design decisions:
  • Uses Playwright page.goto() for PDF downloads so TLS client-cert
    auth is always inherited from the browser context.
  • Deduplicates the <th> header list so column indices line up with
    <td> cells (DataTables renders two header rows).
  • Clicks download buttons via JS evaluation instead of fetching raw URLs,
    which is how the site actually triggers PDF generation.
  • Falls back to the raw-URL approach for pages that use direct <a href>.
"""

import json
import logging
import re
import time
import urllib.parse
from pathlib import Path
from typing import Optional

import pandas as pd
from playwright.sync_api import Page, BrowserContext

import config

logger = logging.getLogger(__name__)

# ── Column name candidates (case-insensitive partial match) ─────────────────────
COL_DECLARATION = [
    "Номер декларации", "Declaration Number", "Номер декларации (CCD)",
    "Декларация", "Deklaratsiya raqami",
]
COL_STATUS = [
    "Статус", "Status", "Статус декларации", "Status name",
    "Deklaratsiya holati",
]
COL_TRANSPORT = [
    "Тип транспорта", "Type of Transport", "Вид транспорта",
    "Transport turi",
]
COL_CCD = [
    "CCD", "ЭЦП", "CCD (ЭЦП)", "ЭЦП декларации", "CCD fayli",
    "Документ CCD",
]
COL_INVOICE = [
    "Инвойс", "Invoice", "Счёт-фактура", "Faktura", "Factura",
]
COL_SINGLE_ACCOUNT = [
    "Единый счёт", "Single Account", "Единый лицевой счёт",
    "Лицевой счёт", "LC Schot", "LC",
]
COL_REF_CCD = [
    "Рег. номер ЭЦП", "Reference Number CCD", "Регистрационный номер",
    "Номер ЭЦП", "CCD Reference",
]
COL_CONSIGNER = [
    "Отправитель", "Consigner", "Грузоотправитель", "Экспортёр",
    "Yuboruvchi", "Expeditor",
]
COL_CONSIGNEE = [
    "Получатель", "Consignee", "Грузополучатель", "Импортёр",
    "Qabul qiluvchi", "Receiver",
]
COL_CONTRACT_NUM = [
    "Номер контракта", "Contract Number", "Contract No",
    "Контракт", "Номер договора", "Shartnoma raqami",
]
COL_CONTRACT_DATE = [
    "Дата контракта", "Contract Date", "Contract Date",
    "Дата договора", "Shartnoma sanasi",
]
COL_DATETIME = [
    "Дата и время", "Date and Time", "Дата/Время",
    "Регистрация", "Registration Date", "Ro'yxatga olish sanasi",
]


# ── Helpers ────────────────────────────────────────────────────────────────────

def _wait_for_table(page: Page, timeout: int = 60_000) -> bool:
    """
    Wait for the #ExportDecl table to load.

    Returns True when the table element exists (with or without rows).
    Fails only if the table never appears at all.
    """
    import time as _time

    print(f"[scraper] Waiting for #ExportDecl table (timeout={timeout//1000}s)...")

    # ── Step 1: Wait for the table element to exist in DOM ──────────────────
    deadline = _time.monotonic() + timeout

    while _time.monotonic() < deadline:
        try:
            table_count = page.locator("#ExportDecl").count()
            print(f"  [debug] #ExportDecl in DOM: {table_count}")
            if table_count > 0:
                print("[scraper]   Table element found in DOM.")
                break
        except Exception as exc:
            print(f"  [debug] DOM check error: {exc}")
        _time.sleep(1)
    else:
        print("[scraper] ERROR: #ExportDecl table never appeared in DOM.")
        return False

    # ── Step 2: Wait for table headers ───────────────────────────────────────
    while _time.monotonic() < deadline:
        try:
            th_count = page.locator("#ExportDecl thead th").count()
            print(f"  [debug] Table headers: {th_count}")
            if th_count > 0:
                print("[scraper]   Table headers loaded.")
                break
        except Exception:
            pass
        _time.sleep(1)
    else:
        print("[scraper] WARNING: Table headers did not load within timeout.")

    print("[scraper] Table ready — headers loaded (may have 0 rows if no data matches filter).")
    return True


def _deduplicate_headers(th_texts: list[str]) -> list[str]:
    """
    Collapse duplicate consecutive header labels.

    DataTables renders two header rows — a grouping row (e.g. "CCD") that
    spans two columns, and two detail rows ("CCD" and "CCD" again).  This
    creates a th_texts list like:
      ['CCD', 'CCD', 'Invoice', 'Invoice', ...]
    where each label appears twice in a row.

    We collapse pairs so column indices match the actual <td> cells.
    """
    result = []
    i = 0
    while i < len(th_texts):
        # Skip obviously duplicate consecutive items (same label, short gap)
        if (i + 1 < len(th_texts)
                and th_texts[i] == th_texts[i + 1]
                and th_texts[i].strip() != ""):
            result.append(th_texts[i])
            i += 2
        else:
            result.append(th_texts[i])
            i += 1
    return result


def _col_index(th_texts: list[str], candidates: list[str]) -> Optional[int]:
    """Return the 0-based column index for the first matching candidate."""
    for cand in candidates:
        for i, th in enumerate(th_texts):
            if cand.lower() in th.lower():
                return i
    return None


def _filename_from_url(url: str) -> str:
    """Derive a safe local filename from a URL."""
    path = url.split("?")[0].split("/")[-1]
    name = re.sub(r"[^\w\-_.]", "_", path)
    return name or "file"


# ── Interactive input helpers ─────────────────────────────────────────────────

def _ask_date_range(default_from: str, default_to: str) -> tuple[str, str]:
    """
    Prompt the user for a date range with sensible defaults.
    Pressing Enter without input keeps the default.
    """
    print("\n" + "=" * 50)
    print("  DATE RANGE SETUP")
    print("=" * 50)
    print(f"  Default: {default_from}  →  {default_to}")
    print("  Format : YYYY-MM-DD  (e.g. 2026-01-01)")
    print("  Press Enter to keep default.")
    print()

    # Helper to validate date format
    def _valid_date(s: str) -> bool:
        import datetime as _dt
        s = s.strip()
        for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
            try:
                _dt.datetime.strptime(s, fmt)
                return True
            except ValueError:
                pass
        return False

    # Ask FROM date
    while True:
        val = input(f"  Start date (from) [{default_from}]: ").strip()
        if val == "":
            val = default_from
        if _valid_date(val):
            break
        print("  Invalid format — try YYYY-MM-DD or DD.MM.YYYY")

    date_from = val

    # Ask TO date
    while True:
        val = input(f"  End date (to)   [{default_to}]: ").strip()
        if val == "":
            val = default_to
        if _valid_date(val):
            break
        print("  Invalid format — try YYYY-MM-DD or DD.MM.YYYY")

    date_to = val
    print(f"  Selected: {date_from}  →  {date_to}\n")
    return date_from, date_to


def _ask_row_limit(default_limit: Optional[int]) -> Optional[int]:
    """
    Prompt the user for a row limit.
    Empty input → None (scrape all rows).
    """
    print("=" * 50)
    print("  ROW LIMIT SETUP")
    print("=" * 50)
    print("  How many rows to scrape?")
    print("  - Press Enter to scrape ALL rows")
    print("  - Enter a number (e.g. 100) to limit")
    print()

    hint = "" if default_limit is None else str(default_limit)
    val  = input(f"  Row limit [{hint}]: ").strip()

    if val == "":
        print("  Scraping ALL rows.\n")
        return None

    try:
        limit = int(val)
        if limit <= 0:
            print("  Must be > 0 — scraping ALL rows.\n")
            return None
        print(f"  Limiting to {limit} rows.\n")
        return limit
    except ValueError:
        print("  Invalid number — scraping ALL rows.\n")
        return None


# ── Download helpers ───────────────────────────────────────────────────────────

def _download_file(
    page: Page,
    context: BrowserContext,
    url: Optional[str],
    dest_dir: Path,
    base_name: str,
) -> Optional[str]:
    """
    Download a file from `url` into `dest_dir`.

    Uses Playwright page navigation / download interception to ensure
    the request carries the TLS client-certificate from the browser context.

    Returns the local absolute path, or None if the download failed.
    """
    if not url or url.startswith("#") or url.strip() == "":
        return None

    url = url.strip()
    local_path = dest_dir / _filename_from_url(url)
    if local_path.exists():
        logger.info("    Already exists – skipping: %s", local_path.name)
        return str(local_path)

    # ── Handle data: / blob: URIs ──────────────────────────────────────────
    if url.startswith("data:") or url.startswith("blob:"):
        content = _resolve_inline_url(page, url)
        if content is None:
            return None
        ext = _ext_from_data_uri(url)
        local_path = dest_dir / f"{base_name}{ext}"
        local_path.write_bytes(content)
        logger.info("    Downloaded (inline): %s", local_path.name)
        return str(local_path)

    # ── Regular URL via browser context ───────────────────────────────────
    try:
        resp = context.request.get(url, timeout=60_000)
        if not resp.ok:
            logger.warning("    HTTP %s for %s", resp.status, url)
            return None

        content_type = resp.headers.get("content-type", "")
        content = resp.body()
        ext = _ext_from_mime(content_type, url, content)
        local_path = dest_dir / f"{base_name}{ext}"

        local_path.write_bytes(content)
        logger.info("    Downloaded: %s (%s)", local_path.name, content_type[:40])
        return str(local_path)

    except Exception as exc:
        logger.warning("    Download failed for %s: %s", url, exc)
        return None


def _resolve_inline_url(page: Page, url: str) -> Optional[bytes]:
    """Resolve a blob: or data: URL to raw bytes via fetch in browser."""
    try:
        result = page.evaluate("""
            async (url) => {
                try {
                    const resp = await fetch(url);
                    const buf = await resp.arrayBuffer();
                    return Array.from(new Uint8Array(buf));
                } catch (e) {
                    return null;
                }
            }
        """, url)
        if not result:
            return None
        if isinstance(result, list):
            return bytes(result)
        if isinstance(result, str) and result.startswith("data:"):
            import base64
            b64 = result.split(",", 1)[1]
            return base64.b64decode(b64)
        return None
    except Exception:
        return None


def _ext_from_mime(mime: str, url: str, content: Optional[bytes] = None) -> str:
    """
    Map MIME type or URL extension to a file extension.

    When the MIME is 'application/octet-stream' (no extension hint) AND the
    response body is available, peeks at the first few bytes to detect
    'application/pdf' (%PDF-) and 'text/xml' (<?xml) reliably.
    """
    mapping = {
        "application/pdf": ".pdf",
        "application/xml": ".xml",
        "text/xml": ".xml",
        "application/vnd.openxmlformats": ".xlsx",
        "application/octet-stream": "",  # will be refined below
    }
    for k, v in mapping.items():
        if k.lower() in mime.lower():
            if k != "application/octet-stream":
                return v
            # octet-stream — fall through to magic-byte / URL heuristic
            break

    u = url.lower()
    for ext in (".pdf", ".xml", ".xlsx", ".zip", ".docx", ".xls"):
        if ext in u:
            return ext

    # Magic-bytes detection for ambiguous octet-stream responses
    if content:
        first = content[:8]
        if first.startswith(b"%PDF-"):
            return ".pdf"
        if first.startswith(b"PK\x03\x04"):  # ZIP / Office Open XML
            return ".xlsx"
        if first.startswith(b"<?xml") or first.startswith(b"<"):
            return ".xml"

    return ".pdf"   # Single Account endpoint returns PDF, default to .pdf


def _ext_from_data_uri(data_url: str) -> str:
    """Infer file extension from a data: URI prefix."""
    if ";pdf" in data_url.lower():
        return ".pdf"
    if ";xml" in data_url.lower() or "text/xml" in data_url.lower():
        return ".xml"
    if ";xlsx" in data_url.lower() or "spreadsheet" in data_url.lower():
        return ".xlsx"
    if ";xls" in data_url.lower():
        return ".xls"
    if "image/" in data_url.lower():
        ext = data_url.split("image/")[1].split(";")[0]
        return f".{ext}"
    return ".pdf"   # blob: URIs from Single Account are PDF by default


# ── Main scraper ──────────────────────────────────────────────────────────────

def scrape_declarations(
    page: Page,
    context: BrowserContext,
    *,
    date_from: str = config.DATE_FROM,
    date_to: str = config.DATE_TO,
    max_rows: Optional[int] = None,
    interactive: bool = True,
) -> pd.DataFrame:
    """
    Scrape the Sent-declarations → Export table:
      1. Optionally ask user for date range and row limit.
      2. Apply date filter.
      3. Set DataTable to 'Show All' rows or limit.
      4. Extract all rows from the single page.
      5. Download attached files.
      6. Write to Excel immediately.

    Args:
        page:        Playwright page object.
        context:     Playwright browser context.
        date_from:   Start date (YYYY-MM-DD or DD.MM.YYYY).
        date_to:     End date (YYYY-MM-DD or DD.MM.YYYY).
        max_rows:    Maximum rows to scrape (None = all).
        interactive: If True, prompt user when site uses a different format.
    """
    out_dir = Path(config.OUTPUT_DIR)
    dl_dir = out_dir / "downloads"
    dl_dir.mkdir(parents=True, exist_ok=True)

    # ── Wait for the target page to load ───────────────────────────────────────
    table_found = _wait_for_table(page)
    if not table_found:
        page.screenshot(path="output/scrape_start_error.png")
        print("[scraper] ERROR: Table never appeared.")
        raise RuntimeError("Table not found after navigation")

    # ── Now that we're on the page, ask user for options ───────────────────────
    print("\n[scraper] Target page loaded. Collecting options...\n")
    date_from, date_to = _ask_date_range(date_from, date_to)
    date_from = date_from.strip()
    date_to   = date_to.strip()

    # ── Apply date filter ─────────────────────────────────────────────────────
    _apply_date_filter(page, date_from, date_to)

    # ── Set DataTable to show ALL rows (before waiting for data) ─────────────
    # Must happen BEFORE the data-wait loop so we load all pages at once.
    _set_show_all(page)

    # ── Wait for all data to load after filtering ────────────────────────────
    print("[scraper] Waiting for all data to load...")
    import time as _time
    for i in range(60):  # up to 60 seconds
        _time.sleep(1)
        try:
            row_count = page.locator("#ExportDecl tbody tr").count()
            total_displayed = page.locator("#ExportDecl_info").inner_text(timeout=2_000)
            print(f"  [{i+1}s] {row_count} rows in DOM, info: {total_displayed[:60]}")
            # DataTable is ready when the info text mentions the full total
            # e.g. "Showing 1 to 50 of 123 entries"
            if row_count > 0 and ("to" in total_displayed or "of" in total_displayed):
                # Check if pagination is gone (all rows on one page)
                page_dropdown = page.locator("#ExportDecl_length").inner_text(timeout=1_000)
                print(f"  DataTable info: {total_displayed}")
                print(f"  Page dropdown: {page_dropdown}")
                break
        except Exception:
            pass
    else:
        print("[scraper] WARNING: Data may not have fully loaded.")

    # ── Ask user for row limit (after we know the real total) ─────────────────
    current_rows = page.locator("#ExportDecl tbody tr").count()
    print(f"\n[scraper] Rows loaded on this page: {current_rows}")
    max_rows = _ask_row_limit(max_rows)

    # ── Locate table ─────────────────────────────────────────────────────────
    # (table already found above, but re-confirm after date filter / show-all)

    # ── Inspect column structure (target #ExportDecl specifically) ────────────────
    raw_ths = page.locator("#ExportDecl thead th").all_text_contents()
    raw_ths = [t.strip() for t in raw_ths]
    th_texts = _deduplicate_headers(raw_ths)

    idx_decl  = _col_index(th_texts, COL_DECLARATION)
    idx_status = _col_index(th_texts, COL_STATUS)
    idx_transp = _col_index(th_texts, COL_TRANSPORT)
    idx_ccd   = _col_index(th_texts, COL_CCD)
    idx_inv   = _col_index(th_texts, COL_INVOICE)
    idx_sa    = _col_index(th_texts, COL_SINGLE_ACCOUNT)
    idx_ref   = _col_index(th_texts, COL_REF_CCD)
    idx_consg = _col_index(th_texts, COL_CONSIGNER)
    idx_conse = _col_index(th_texts, COL_CONSIGNEE)
    idx_cnum  = _col_index(th_texts, COL_CONTRACT_NUM)
    idx_cdate = _col_index(th_texts, COL_CONTRACT_DATE)
    idx_dt    = _col_index(th_texts, COL_DATETIME)

    print(f"[scraper] Headers (raw {len(raw_ths)}, dedup {len(th_texts)}): {th_texts}")
    print(f"[scraper] Indices: decl={idx_decl} status={idx_status} transp={idx_transp} "
          f"ccd={idx_ccd} inv={idx_inv} sa={idx_sa} ref={idx_ref} consg={idx_consg} conse={idx_conse} "
          f"cnum={idx_cnum} cdate={idx_cdate} dt={idx_dt}")

    # ── Extract all rows ─────────────────────────────────────────────────────
    page.wait_for_selector("#ExportDecl tbody tr", timeout=15_000)
    tbody = page.locator("#ExportDecl tbody")
    row_count = tbody.locator("tr").count()
    print(f"[scraper] {row_count} rows on this page.")

    rows: list[dict] = []
    limit = max_rows if max_rows is not None else row_count
    if max_rows is not None:
        print(f"[scraper] Limiting to {max_rows} rows.")

    for row_idx in range(min(limit, row_count)):
        cells = tbody.locator("tr").nth(row_idx).locator("td")
        cell_count = cells.count()
        row_num = len(rows) + 1

        decl_num    = _cell_text(cells, idx_decl,  cell_count)
        status      = _cell_text(cells, idx_status, cell_count)
        transp      = _cell_text(cells, idx_transp, cell_count)
        ref_ccd     = _cell_text(cells, idx_ref,   cell_count)
        consigner   = _cell_text(cells, idx_consg,  cell_count)
        consignee   = _cell_text(cells, idx_conse,  cell_count)
        contract_no = _cell_text(cells, idx_cnum,  cell_count)
        contract_dt = _cell_text(cells, idx_cdate, cell_count)
        datetime_val = _cell_text(cells, idx_dt,    cell_count)

        ccd_info = _extract_download_info(page, cells, idx_ccd, cell_count, "CCD")
        inv_info = _extract_download_info(page, cells, idx_inv, cell_count, "Invoice")
        sa_info  = _extract_download_info(page, cells, idx_sa,  cell_count, "SingleAccount")

        ccd_path, ccd_url = ccd_info
        inv_path, inv_url = inv_info
        sa_path,  sa_url  = sa_info

        # Download files
        if not ccd_path and ccd_url:
            ccd_path = _download_file(page, context, ccd_url, dl_dir, f"{row_num:04d}_ccd") or ccd_url
        if not inv_path and inv_url:
            inv_path = _download_file(page, context, inv_url, dl_dir, f"{row_num:04d}_invoice") or inv_url
        if not sa_path and sa_url:
            sa_path = _download_file(page, context, sa_url, dl_dir, f"{row_num:04d}_sa") or sa_url

        rows.append({
            "No.":                      row_num,
            "Declaration Number":        decl_num    or "",
            "Status Name":               status      or "",
            "Transport Type":             transp      or "",
            "CCD":                       str(ccd_path) if ccd_path else "",
            "Invoice":                   str(inv_path) if inv_path else "",
            "Single Account":            str(sa_path)  if sa_path  else "",
            "CCD Reference Number":      ref_ccd     or "",
            "Consigner":                 consigner   or "",
            "Consignee":                 consignee   or "",
            "Contract Number":           contract_no  or "",
            "Contract Date":             contract_dt  or "",
            "Date and Time":             datetime_val or "",
        })

        if row_num % 50 == 0:
            print(f"  Processed {row_num}/{row_count} rows...")
            # Write partial Excel so progress is saved
            df_partial = pd.DataFrame(rows)
            xlsx_path = out_dir / "declarations.xlsx"
            _write_excel(df_partial, xlsx_path)
            print(f"  Partial save: {xlsx_path} ({len(df_partial)} rows)")

    # ── Final Excel save ─────────────────────────────────────────────────────
    df = pd.DataFrame(rows)
    xlsx_path = out_dir / "declarations.xlsx"
    _write_excel(df, xlsx_path)
    print(f"\n[scraper] Done. {len(df)} rows saved to {xlsx_path}")

    return df


# ── Supporting helpers ────────────────────────────────────────────────────────

def _cell_text(cells, idx: Optional[int], cell_count: int) -> Optional[str]:
    """Get text from cell at `idx` (None if idx is None or out of range)."""
    if idx is None or idx >= cell_count:
        return None
    try:
        return cells.nth(idx).text_content(timeout=2_000).strip() or None
    except Exception:
        return None


def _extract_download_info(
    page: Page,
    cells,
    idx: Optional[int],
    cell_count: int,
    label: str,
) -> tuple[Optional[str], Optional[str]]:
    """
    Extract download URL and check for a local file path from a cell.

    Returns (local_path_or_None, url_or_None).

    Handles three patterns:
      1. <a href="https://...">   → url
      2. data-href / data-url on td → url
      3. onclick / JS handler     →探测 URL via page.evaluate
    """
    if idx is None or idx >= cell_count:
        return None, None

    try:
        td = cells.nth(idx)
        td_html = td.inner_html()
        td_html_short = td_html[:200].replace("\n", " ")

        # ── Pattern 1: direct <a href> ───────────────────────────────────────
        href = td.locator("a").first.get_attribute("href") if td.locator("a").count() > 0 else None
        if href and not href.startswith("#") and href.strip():
            url = _make_absolute(href.strip())
            logger.debug("    [%s] Found href: %s", label, url)
            return None, url

        # ── Pattern 2: data attributes ─────────────────────────────────────
        for attr in ("data-href", "data-url", "data-src", "data-file", "data-path"):
            val = td.get_attribute(attr)
            if val and not val.startswith("#") and val.strip():
                url = _make_absolute(val.strip())
                logger.debug("    [%s] Found %s: %s", label, attr, url)
                return None, url

        # ── Pattern 3: JS onclick handlers ─────────────────────────────────
        # Try to extract URL from onclick
        onclick_url = page.evaluate("""(sel) => {
            const td = document.querySelector(sel);
            if (!td) return null;
            const el = td.querySelector('[onclick]') || td;
            const oc = el.getAttribute('onclick') || '';
            // Match patterns like: downloadFile('/path/...'), window.open('/path/...')
            // or fetch('/api/...'), or URLs embedded in the handler
            const m = oc.match(/['"](https?:\/\/[^'")]+)['"]/)
                || oc.match(/['"](\/[^'")]+)['"]/)
                || oc.match(/download[A-Za-z]*\(['"]([^'")]+)['"]/)
                || oc.match(/window\.open\(['"]([^'")]+)['"]/);
            return m ? m[1] : null;
        }""", f"table tbody tr td:nth-child({idx + 1})")
        if onclick_url:
            url = _make_absolute(onclick_url)
            logger.debug("    [%s] Found onclick URL: %s", label, url)
            return None, url

        # ── Pattern 4: icon with data attributes ────────────────────────────
        icon_info = page.evaluate("""(sel) => {
            const td = document.querySelector(sel);
            if (!td) return null;
            const icon = td.querySelector('i, span, a, button');
            return icon ? {
                onclick: icon.getAttribute('onclick'),
                dataUrl: icon.getAttribute('data-url') || icon.getAttribute('data-href'),
                href: icon.getAttribute('href'),
                class: icon.className,
            } : null;
        }""", f"table tbody tr td:nth-child({idx + 1})")
        if icon_info:
            url = icon_info.get("dataUrl") or icon_info.get("href")
            if url and not url.startswith("#"):
                return None, _make_absolute(url)
            # Try to decode URL from onclick string
            oc = icon_info.get("onclick") or ""
            m = re.search(r"['\"]([^'\"]*pdf[^'\"]*)['\"]", oc, re.IGNORECASE)
            if not m:
                m = re.search(r"['\"](https?:\/\/[^'\"]+)['\"]", oc)
            if not m:
                m = re.search(r"['\"](\/export\/[^'\"]+)['\"]", oc)
            if m:
                return None, _make_absolute(m.group(1))

        # No URL found
        logger.debug("    [%s] No URL found in cell (html: %s...)", label, td_html_short)
        return None, None

    except Exception as exc:
        logger.debug("    [%s] Error extracting download info: %s", label, exc)
        return None, None


def _make_absolute(url: str) -> str:
    """Make a URL absolute, handling relative paths."""
    if not url:
        return url
    if url.startswith(("http://", "https://", "blob:", "data:")):
        return url
    return urllib.parse.urljoin(config.BASE_URL, url)


def _apply_date_filter(page: Page, date_from: str, date_to: str):
    """
    Fill the date inputs on the page and click Update.

    The page uses YYYY-MM-DD format (HTML date input) and an 'Update' button.
    """
    print(f"[scraper] Setting date filter: {date_from}  →  {date_to}")

    # Convert DD.MM.YYYY → YYYY-MM-DD (website uses HTML date input type)
    def _to_hyphen(d: str) -> str:
        d = d.strip()
        if "/" in d:
            parts = d.split("/")
            if len(parts) == 3:
                return f"{parts[2]}-{parts[1]}-{parts[0]}"
        if "." in d:
            parts = d.split(".")
            if len(parts) == 3:
                return f"{parts[2]}-{parts[1]}-{parts[0]}"
        return d

    date_from_hyphen = _to_hyphen(date_from)
    date_to_hyphen   = _to_hyphen(date_to)

    # ── Try each selector strategy ─────────────────────────────────────────────
    selectors = [
        # HTML date inputs with IDs (most likely)
        ("input[type='date']#DT1",     "input[type='date']#DT2",     "Update"),
        ("input[id='DT1']",            "input[id='DT2']",            "Update"),
        # Generic HTML date inputs
        ("input[type='date']",         "input[type='date']",         "Update"),
        # Text inputs
        ("input[placeholder*='rom']",      "input[placeholder*='do']",      "Update"),
        ("input[placeholder*='From']",      "input[placeholder*='To']",      "Update"),
        ("#dateFrom",                       "#dateTo",                       "Update"),
        ("[name='dateFrom']",               "[name='dateTo']",               "Update"),
    ]

    for sel_from, sel_to, btn_text in selectors:
        try:
            from_input = page.locator(sel_from).first
            to_input   = page.locator(sel_to).first

            print(f"  [debug] Trying selectors: {sel_from} + {sel_to}")

            from_input.fill(date_from_hyphen, timeout=3_000)
            to_input.fill(date_to_hyphen,   timeout=3_000)
            print(f"  [debug] Filled dates: {date_from_hyphen} / {date_to_hyphen}")

            # Find and click Update button
            update_btn = page.get_by_text(btn_text, exact=False).first
            update_btn.click(timeout=3_000)
            print(f"  [debug] Clicked '{btn_text}' button.")

            page.wait_for_load_state("networkidle", timeout=20_000)
            print(f"[scraper] Date filter applied successfully.")
            return
        except Exception as exc:
            print(f"  [debug] Selector failed: {exc}")
            continue

    print("[scraper] WARNING: Could not apply date filter — no matching inputs found.")
    print("            Page HTML snippet:")
    try:
        html = page.locator("#ExportDecl_length").inner_html(timeout=2_000)
        print(f"            {html[:300]}")
    except Exception:
        pass


def _set_show_all(page: Page) -> bool:
    """
    Click the DataTable 'Bce' / 'All' dropdown to display all entries on one page.
    Returns True if successful, False otherwise.

    The key fix: after changing the dropdown value, we actively poll until
    the DataTable has finished reloading (by watching #ExportDecl_info text).
    """
    print("[scraper] Setting DataTable to show all rows...")

    import time as _time

    # ── Strategy 1: jQuery DataTables API ─────────────────────────────────────
    try:
        result = page.evaluate("""
            () => {
                const $ = window.$ || window.jQuery;
                const tables = [];
                $('table').each(function() {
                    const dt = $(this).DataTable();
                    if (dt && dt.page) {
                        dt.page.len(-1).draw();  // -1 = all
                        tables.push({ success: true, id: this.id });
                    }
                });
                return tables;
            }
        """)
        if result and len(result) > 0:
            print(f"  jQuery API succeeded: {result}")
            # Wait for DataTable to finish loading
            if _wait_dt_reload(page):
                return True
            print("  jQuery set but DataTable did not reload in time.")
    except Exception as exc:
        print(f"  jQuery approach failed: {exc}")

    # ── Strategy 2: Direct <select> + change event ─────────────────────────────
    try:
        page.evaluate("""
            () => {
                // Find the dropdown inside #ExportDecl_length
                const sel = document.querySelector('#ExportDecl_length select');
                if (!sel) {
                    // Fallback: any select near any table
                    const parent = document.querySelector('[id*="length"] select')
                        || document.querySelector('.dataTables_length select');
                    if (parent) {
                        Array.from(parent.options).forEach(opt => {
                            if (opt.value === '-1' || opt.textContent.trim().toLowerCase().includes('all')) {
                                parent.value = opt.value;
                                parent.dispatchEvent(new Event('change', { bubbles: true }));
                            }
                        });
                    }
                    return;
                }
                Array.from(sel.options).forEach(opt => {
                    if (opt.value === '-1' || opt.textContent.trim().toLowerCase().includes('all')) {
                        sel.value = opt.value;
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                    }
                });
            }
        """)
        print("  Dispatched change event on DataTable length select.")
        if _wait_dt_reload(page):
            return True
        print("  Select changed but DataTable did not reload in time.")
    except Exception as exc:
        print(f"  Select approach failed: {exc}")

    print("  WARNING: Could not set 'Show All' reliably.")
    return False


def _wait_dt_reload(page: Page, timeout: int = 60) -> bool:
    """
    Poll #ExportDecl until DataTable has finished reloading after a change.
    Returns True when the info text changes (meaning data was refreshed),
    or when rows are definitely present.  Returns False on timeout.
    """
    import time as _time

    print("  Waiting for DataTable to reload...")
    deadline = _time.monotonic() + timeout
    prev_info = ""

    while _time.monotonic() < deadline:
        _time.sleep(1)
        try:
            info = page.locator("#ExportDecl_info").inner_text(timeout=2_000)
            rows = page.locator("#ExportDecl tbody tr").count()
            # "Showing X to Y of Z entries" — Z is the total
            # If Z > 50 (default page size) and rows == Z, we're done
            print(f"  [{int(_time.monotonic()-deadline+timeout)}s] info='{info}', rows={rows}")
            if info != prev_info and rows > 0:
                prev_info = info
                # Info text changed — give it one more second to stabilise
                _time.sleep(1.5)
                rows2 = page.locator("#ExportDecl tbody tr").count()
                print(f"  Stable: {rows2} rows, info='{info}'")
                return True
        except Exception:
            pass

    # Timeout — still return True if we have rows
    try:
        rows = page.locator("#ExportDecl tbody tr").count()
        if rows > 0:
            print(f"  Timeout, but {rows} rows present — continuing.")
            return True
    except Exception:
        pass

    print("  DataTable reload timeout — no rows detected.")
    return False


def _go_to_next_page(page: Page) -> bool:
    """Deprecated – all data is on one page now. Always returns False."""
    return False


def _write_excel(df: pd.DataFrame, path: Path):
    """
    Write DataFrame to xlsx.
    Columns E (CCD), F (Invoice), G (Single Account) use
      =HYPERLINK("embedded_files/filename","filename")
    with relative paths so the whole output/ folder is portable.
    """
    import re as _re
    import shutil as _shutil

    from openpyxl import load_workbook as _load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    # ── Copy files into embedded_files/ ─────────────────────────
    embedded_dir = path.parent / "embedded_files"
    embedded_dir.mkdir(exist_ok=True)

    names_used: dict[str, int] = {}

    def _safe_copy(src_path: str) -> str:
        """Copy src to embedded_dir, return relative path, handle collisions."""
        if not src_path:
            return ""
        src = Path(src_path)
        if not src.exists() or not src.is_file():
            return src_path  # keep original path

        safe = _re.sub(r"[/\\:*?\"<>|]", "_", src.name)
        if safe.startswith("."):
            safe = "_" + safe.lstrip(".")

        # Detect broken extensionless PDF (e.g. "0001_sa") — common for
        # Single Account downloads where the server sends octet-stream
        if "." not in safe:
            try:
                head = src.read_bytes()[:8]
                if head.startswith(b"%PDF-"):
                    safe += ".pdf"
                elif head.startswith(b"PK\x03\x04"):
                    safe += ".xlsx"
            except Exception:
                pass

        if safe in names_used:
            names_used[safe] += 1
            stem, ext = _re.match(r"^(.+)(\.[^.]+)$", safe).group(1, 2)
            safe = f"{stem}_{names_used[safe]}{ext}"
        else:
            names_used[safe] = 0
        dest = embedded_dir / safe
        _shutil.copy2(src, dest)
        return f"embedded_files/{safe}"

    df2 = df.copy()
    for col in ("CCD", "Invoice", "Single Account"):
        if col in df2.columns:
            df2[col] = df2[col].apply(lambda v: _safe_copy(str(v)) if v else v)

    # ── Write xlsx ─────────────────────────────────────────────
    df2.to_excel(path, index=False, engine="openpyxl")

    wb = _load_workbook(path)
    ws = wb.active

    hdr_fill  = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    hdr_font  = Font(bold=True, color="FFFFFF", size=11)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin   = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill      = hdr_fill
        cell.font      = hdr_font
        cell.alignment = hdr_align
        cell.border    = border

    even_fill = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid")
    link_font = Font(color="1155CC", underline="single", size=10)
    plain_font = Font(size=10)

    LINK_COLS = {"E", "F", "G"}

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            col_letter = cell.column_letter
            cell.border    = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if cell.row % 2 == 0:
                cell.fill = even_fill

            if col_letter in LINK_COLS:
                raw = str(cell.value or "").strip()
                if raw and raw != "nan":
                    display = Path(raw).name
                    # Escape double quotes in display name
                    safe_display = display.replace('"', '""')
                    cell.value = f'=HYPERLINK("{raw}","{safe_display}")'
                    cell.data_type = "f"
                    cell.font = link_font
                else:
                    cell.font = plain_font
            else:
                cell.font = plain_font

    col_widths = {
        "A": 6,  "B": 22, "C": 24, "D": 16,
        "E": 30, "F": 30, "G": 30, "H": 22, "I": 30, "J": 30,
        "K": 22, "L": 18, "M": 22,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.row_dimensions[1].height = 30
    wb.save(path)


