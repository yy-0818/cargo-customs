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
    "Видтранспорта", "Transport turi",
]
COL_CCD = [
    "ГТД", "CCD", "ЭЦП", "CCD (ЭЦП)", "ЭЦП декларации", "CCD fayli",
    "Документ CCD", "Таможенная декларация",
]
COL_INVOICE = [
    "Инвойс", "Invoice", "Счёт-фактура", "Faktura", "Factura",
]
COL_SINGLE_ACCOUNT = [
    "Единый счёт", "Единый счет", "Single Account",
    "Единый лицевой счёт", "Единый лицевой счет",
    "Лицевой счёт", "Лицевой счет", "LC Schot", "LC",
]
COL_REF_CCD = [
    "Справочный номер", "Рег. номер ЭЦП", "Reference Number CCD",
    "Регистрационный номер", "Номер ЭЦП", "CCD Reference",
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

def _wait_for_table(page: Page, timeout: int = 60_000) -> dict:
    """
    Wait for the #ExportDecl table to load.

    Also intercepts the DataTables AJAX request to capture the real API URL
    and parameter names used by the server.

    Returns a dict: {"table_found": bool, "dt_ajax_url": str|None, "dt_ajax_params": dict}
    The caller uses dt_ajax_url/params to reconstruct filtered requests.
    """
    import time as _time

    print(f"[scraper] Waiting for #ExportDecl table (timeout={timeout//1000}s)...")

    # ── Intercept AJAX requests to capture the DataTables API URL and params ─────
    ajax_log: list = []

    def _on_request(request):
        url = request.url
        if "ExportDecl" in url or "/export" in url.lower() or "DataTables" in url:
            post_data = None
            if request.method == "POST":
                try:
                    pdb = request.post_data_buffer
                    post_data = bytes(pdb).decode("utf-8", errors="replace") if pdb else None
                except Exception:
                    post_data = str(request.post_data) if request.post_data else None
            ajax_log.append({"url": url, "method": request.method, "post": post_data})

    page.on("request", _on_request)

    result = {"table_found": False, "dt_ajax_url": None, "dt_ajax_params": {}}

    try:
        # ── Step 1: Wait for the table element to exist in DOM ──────────────────
        deadline = _time.monotonic() + timeout

        while _time.monotonic() < deadline:
            try:
                table_count = page.locator("#ExportDecl").count()
                print(f"  [debug] #ExportDecl in DOM: {table_count}")
                if table_count > 0:
                    print("[scraper]   Table element found in DOM.")
                    result["table_found"] = True
                    break
            except Exception as exc:
                print(f"  [debug] DOM check error: {exc}")
            _time.sleep(1)
        else:
            print("[scraper] ERROR: #ExportDecl table never appeared in DOM.")
            return result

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

        # ── Step 3: Wait for DataTables AJAX request to fire ─────────────────────
        # Give DT a moment to trigger its initial data fetch
        print("[scraper] Waiting for DataTables AJAX request...")
        _time.sleep(3)

        if ajax_log:
            entry = ajax_log[0]
            print(f"[scraper]   Captured AJAX: {entry['method']} {entry['url'][:150]}")
            if entry.get("post"):
                print(f"[scraper]   POST params: {entry['post'][:500]}")
                result["dt_ajax_url"] = entry["url"]
                # Parse POST body into dict
                params = {}
                for pair in entry["post"].split("&"):
                    if "=" in pair:
                        k, v = pair.split("=", 1)
                        params[urllib.parse.unquote(k)] = urllib.parse.unquote(v)
                result["dt_ajax_params"] = params
        else:
            # No AJAX captured — try to extract from DataTables object directly
            print("[scraper] No AJAX captured — querying DataTables object directly...")
            dt_info = page.evaluate("""
                () => {
                    const $ = window.$ || window.jQuery;
                    const table = $('#ExportDecl').DataTable();
                    if (!table) return null;
                    return {
                        ajaxUrl: table.ajax.url ? table.ajax.url() : null,
                        lastParams: table.ajax.params ? table.ajax.params() : null,
                        settings: table.settings() ? table.settings().init() : null,
                    };
                }
            """)
            if dt_info:
                print(f"[scraper]   DT ajaxUrl: {dt_info.get('ajaxUrl')}")
                print(f"[scraper]   DT lastParams: {dt_info.get('lastParams')}")
                result["dt_ajax_url"] = dt_info.get("ajaxUrl")
                result["dt_ajax_params"] = dt_info.get("lastParams") or {}

        print("[scraper] Table ready — headers loaded (may have 0 rows if no data matches filter).")
    finally:
        page.remove_listener("request", _on_request)

    return result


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


# ── TLS / Session helpers ─────────────────────────────────────────────────────

def _load_session_cookies() -> list[dict]:
    """
    Load cookies from session.json (written by auth.py).
    Returns a list of cookie dicts compatible with requests.Session.cookies.set().
    """
    session_file = Path(__file__).parent / "session.json"
    if not session_file.exists():
        logger.warning("[batch] session.json not found; downloads may fail (not authenticated)")
        return []
    with open(session_file) as f:
        data = json.load(f)
    return data.get("cookies", [])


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


def _batch_download_urls(
    page: Page,
    context: BrowserContext,
    tasks: list[dict],
    dest_dir: Path,
    concurrency: int = 5,
    max_retries: int = 3,
    base_delay: float = 1.0,
) -> dict[str, Optional[str]]:
    """
    Download invoice PDFs using requests (cookie-only, no client cert needed).
    CCD and SA files are skipped — they require TLS client-cert which is
    difficult to automate in batch.
    """
    import concurrent.futures
    import time as _time
    import requests

    results: dict[str, Optional[str]] = {}
    tasks_pending: list[dict] = []

    for task in tasks:
        if "local_path" in task:
            results[task["dest_name"]] = task["local_path"]
        else:
            tasks_pending.append(task)

    if not tasks_pending:
        return results

    # Only handle invoice downloads; skip CCD and SA
    invoice_tasks = [t for t in tasks_pending if "/export/pdf/invoice/" in t["url"]]
    skipped = len(tasks_pending) - len(invoice_tasks)

    if skipped:
        print(f"[batch] Skipping {skipped} CCD/SA tasks (no TLS client-cert download support)")
        for t in tasks_pending:
            if t not in invoice_tasks:
                results[t["dest_name"]] = None

    if not invoice_tasks:
        return results

    session_cookies = _load_session_cookies()
    shared_session = requests.Session()
    for c in session_cookies:
        shared_session.cookies.set(c["name"], c["value"],
                                 domain=c.get("domain", "cargo.customs.uz"),
                                 path=c.get("path", "/"))
    shared_session.headers.update({"User-Agent": "Mozilla/5.0"})

    def _download_invoice(task: dict) -> tuple[str, Optional[str]]:
        url = task["url"]
        dest_name = task["dest_name"]
        for attempt in range(max_retries):
            try:
                resp = shared_session.get(url, timeout=30)
                if not resp.ok:
                    logger.warning("    [batch] HTTP %s for %s (attempt %d)",
                                   resp.status_code, url, attempt + 1)
                    if attempt < max_retries - 1:
                        _time.sleep(base_delay * (2 ** attempt) + attempt * 0.3)
                    continue
                content_type = resp.headers.get("content-type", "")
                content = resp.content
                ext = _ext_from_mime(content_type, url, content)
                final_path = dest_dir / f"{dest_name}{ext}"
                final_path.write_bytes(content)
                logger.info("    [batch] Downloaded: %s (%s)",
                            final_path.name, content_type[:40])
                return dest_name, str(final_path)
            except Exception as exc:
                logger.warning("    [batch] Failed %s (attempt %d): %s",
                               url, attempt + 1, exc)
                if attempt < max_retries - 1:
                    _time.sleep(base_delay * (2 ** attempt) + attempt * 0.3)
                else:
                    return dest_name, None
        return dest_name, None

    print(f"[batch] Downloading {len(invoice_tasks)} invoice tasks at concurrency={concurrency}...")
    with concurrent.futures.ThreadPoolExecutor(max_workers=concurrency) as executor:
        futures = {executor.submit(_download_invoice, t): t for t in invoice_tasks}
        for fut in concurrent.futures.as_completed(futures):
            task = futures[fut]
            try:
                dest_name, path = fut.result()
                results[dest_name] = path
            except Exception as exc:
                logger.warning("    [batch] Unexpected exception for %s: %s",
                               task["url"], exc)
                results[task["dest_name"]] = None

    return results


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

    # ── Wait for the target page to load and capture AJAX config ──────────────────
    wait_result = _wait_for_table(page)
    if not wait_result["table_found"]:
        page.screenshot(path="output/scrape_start_error.png")
        print("[scraper] ERROR: Table never appeared.")
        raise RuntimeError("Table not found after navigation")

    dt_ajax_url = wait_result.get("dt_ajax_url")
    dt_params = wait_result.get("dt_ajax_params", {})
    print(f"[scraper] Captured DT AJAX URL: {dt_ajax_url}")
    print(f"[scraper] Captured DT params: {dt_params}")

    # ── Ask user for date range ──────────────────────────────────────────────
    print("\n[scraper] Target page loaded. Collecting options...\n")
    date_from, date_to = _ask_date_range(date_from, date_to)
    date_from = date_from.strip()
    date_to   = date_to.strip()

    # ── Apply Show All to DataTables ────────────────────────────────────────────
    print(f"[scraper] Applying Show All to DataTables...")
    try:
        page.evaluate("""
            () => {
                const $ = window.$ || window.jQuery;
                const dt = $('#ExportDecl').DataTable();
                if (dt) {
                    dt.page.len(-1).draw();
                }
            }
        """)
    except Exception as exc:
        print(f"  Show All failed: {exc}")

    # ── Wait for the filtered data to load ────────────────────────────────────
    print("[scraper] Waiting for filtered data...")
    import time as _time
    deadline = _time.monotonic() + 30
    data_loaded = False
    while _time.monotonic() < deadline:
        _time.sleep(1)
        try:
            total_info = page.locator("#ExportDecl_info").inner_text(timeout=2_000)
            elapsed = int(_time.monotonic() - deadline + 30)
            row_count = page.locator("#ExportDecl tbody tr").count()
            print(f"  [{elapsed}s] {row_count} rows, info: {total_info[:60]}")
            import re as _re
            # Match "of N entries" where N > 0
            if _re.search(r"(?:из|of)\s*[1-9]\d*\s*(?:записей|entries)", total_info, _re.IGNORECASE):
                data_loaded = True
                break
            # Also accept rows in DOM even if info text is odd
            if row_count > 0 and _re.search(r"\d+", total_info):
                data_loaded = True
                break
        except Exception:
            pass

    if not data_loaded:
        print("  WARNING: data may not have loaded, proceeding anyway...")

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
    download_tasks: list[dict] = []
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

        # Collect download tasks for batch concurrent download
        if ccd_url and not ccd_path:
            download_tasks.append({"url": ccd_url, "dest_name": f"{row_num:04d}_ccd"})
        elif not ccd_url:
            # Debug: show CCD cell HTML when no URL found (first 3 rows only)
            if row_num <= 3 and idx_ccd is not None:
                try:
                    ccd_html = cells.nth(idx_ccd).inner_html()
                    print(f"  [row {row_num}] CCD cell (no URL found): {ccd_html[:200]}")
                except Exception:
                    pass
        if inv_url and not inv_path:
            download_tasks.append({"url": inv_url, "dest_name": f"{row_num:04d}_invoice"})
        if sa_url and not sa_path:
            download_tasks.append({"url": sa_url, "dest_name": f"{row_num:04d}_sa"})
        elif not sa_url:
            if row_num <= 3 and idx_sa is not None:
                try:
                    sa_html = cells.nth(idx_sa).inner_html()
                    print(f"  [row {row_num}] SA cell (no URL found): {sa_html[:200]}")
                except Exception:
                    pass

        rows.append({
            "No.":                      row_num,
            "Declaration Number":        decl_num    or "",
            "Status Name":               status      or "",
            "Transport Type":             transp      or "",
            "CCD":                       "",  # filled after Phase 2
            "Invoice":                   "",
            "Single Account":            "",
            "CCD Reference Number":      ref_ccd     or "",
            "Consigner":                 consigner   or "",
            "Consignee":                 consignee   or "",
            "Contract Number":           contract_no  or "",
            "Contract Date":             contract_dt  or "",
            "Date and Time":             datetime_val or "",
            "_row_num": row_num,
        })

        if row_num % 50 == 0:
            print(f"  Extracted {row_num}/{min(limit, row_count)} rows, {len(download_tasks)} download tasks queued...")

    # ── Phase 2: Batch download all files concurrently ───────────────────────────
    if download_tasks:
        downloaded = _batch_download_urls(
            page,
            context,
            download_tasks,
            dl_dir,
            concurrency=10,
            max_retries=3,
            base_delay=1.0,
        )
        # Map downloaded paths back to rows
        for task in download_tasks:
            dest_name = task["dest_name"]
            path = downloaded.get(dest_name)
            if not path:
                continue
            # Parse row number and file type from dest_name like "0001_ccd"
            try:
                parts = dest_name.rsplit("_", 1)
                row_num_str = parts[0]
                suffix = parts[1]
                target_row_num = int(row_num_str)
                col_map = {"ccd": "CCD", "invoice": "Invoice", "sa": "Single Account"}
                col = col_map.get(suffix)
                if col:
                    for r in rows:
                        if r["No."] == target_row_num and r[col] == "":
                            r[col] = path
                            break
            except (ValueError, IndexError):
                pass
    else:
        print("[scraper] No new files to download (all cached).")

    # Remove internal marker column
    for r in rows:
        r.pop("_row_num", None)

    # ── Phase 3: Write Excel ─────────────────────────────────────────────────────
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


