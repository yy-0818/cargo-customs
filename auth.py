"""
auth.py
───────
Manages authentication for cargo.customs.uz.

Two modes:
  1. PROFILE (default):  cookies are persisted in browser_profile/ by Chromium's
     persistent-context mechanism.  First run triggers interactive login; all
     subsequent runs reuse the same profile silently (headless).
  2. FORCE_LOGIN=1 :    force a fresh interactive login (e.g. session expired).

Usage:
    python main.py             # reuse saved profile if valid, else interactive
    FORCE_LOGIN=1 python main.py   # force interactive login
"""

import os
import sys
import time
from pathlib import Path

from playwright.sync_api import Page

import config

SESSION_DIR = Path(__file__).parent.resolve() / "browser_profile"


# ── Helpers ───────────────────────────────────────────────────────────────────

def _load_session(browser_type, headless: bool, cert_args: list):
    """
    Reopen the persistent browser profile where the interactive login saved cookies.
    Returns (page, context) if a valid session is found, None otherwise.
    """
    if not SESSION_DIR.exists() or not any(SESSION_DIR.iterdir()):
        return None

    print(f"[auth] Reopening saved profile: {SESSION_DIR}")
    try:
        context = browser_type.launch_persistent_context(
            user_data_dir=str(SESSION_DIR),
            headless=headless,
            args=cert_args,
            ignore_https_errors=True,
            accept_downloads=True,
        )
        page = context.new_page()
        page.goto(config.BASE_URL, wait_until="networkidle", timeout=20_000)
        if "/auth/" in page.url:
            print("[auth] Session expired – falling back to interactive login.")
            context.close()
            return None
        print(f"[auth] Session valid. URL: {page.url}")
        return page, context
    except Exception as exc:
        print(f"[auth] Session restore failed: {exc}")
        return None


def _do_interactive_login(browser_type, cert_args: list):
    """
    Launch visible Chromium, wait for the user to log in manually.
    On detection of a logged-in state, save the session.
    """
    print("=" * 60)
    print("  INTERACTIVE LOGIN MODE")
    print("  1. A browser window will open (do NOT close it).")
    print("  2. Click the PFX / РҚАЛИ КИРИШ button if prompted.")
    print("  3. Enter your PIN / certificate password when asked.")
    print("  4. Wait until you see the dashboard sidebar.")
    print("  5. Press ENTER in this terminal when done.")
    print("=" * 60)
    print()

    SESSION_DIR.mkdir(parents=True, exist_ok=True)
    context = browser_type.launch_persistent_context(
        user_data_dir=str(SESSION_DIR),
        headless=False,
        args=cert_args,
        ignore_https_errors=True,
        accept_downloads=True,
    )
    page = context.new_page()

    # Go to the auth page
    page.goto(config.AUTH_URL, wait_until="domcontentloaded", timeout=30_000)

    # Prompt user to press Enter
    input("\n  ▶  Log in manually, then press ENTER here...")

    print("[auth] Session saved in browser profile. Browser will remain open for scraping.\n")
    return page, context


def _detect_login(page: Page) -> bool:
    """Return True if the page looks logged in (has sidebar / cabinet URL)."""
    url = page.url
    if any(kw in url for kw in ("/user/", "/cabinet", "/dashboard", "/#!/")):
        return True
    # Fallback: check for sidebar text
    try:
        page.get_by_text("Отправленные", exact=False).wait(timeout=3_000)
        return True
    except Exception:
        pass
    return False


# ── Public API ───────────────────────────────────────────────────────────────

def login_with_pfx(browser_type, cert_pem: str, key_pem: str):
    """
    Main entry point.  Determines which auth strategy to use:

      • Session file exists + FORCE_LOGIN != "1"  →  try to restore
      • Otherwise                                         →  interactive
    """
    # ── Cert paths ──────────────────────────────────────────────────────────
    cert_path = Path(cert_pem)
    key_path  = Path(key_pem)

    if not cert_path.exists():
        print(f"[auth] ERROR: Certificate not found: {cert_pem}")
        print("         Run 'python extract_pem.py' first.")
        sys.exit(1)

    cert_size = cert_path.stat().st_size
    key_size  = key_path.stat().st_size if key_path.exists() else 0

    print(f"[auth] Certificate : {cert_pem}  ({cert_size} bytes)")
    print(f"[auth] Private key: {key_pem}  ({key_size} bytes)")

    cert_args = [
        "--ignore-certificate-errors",
        "--allow-insecure-localhost",
        "--ssl-client-certificate-file=" + cert_pem,
        "--ssl-client-certificate-private-key-file=" + key_pem,
    ]

    headless = config.HEADLESS and os.environ.get("FORCE_LOGIN") != "1"

    # ── Try session restore ───────────────────────────────────────────────────
    if os.environ.get("FORCE_LOGIN") != "1":
        result = _load_session(browser_type, headless=True, cert_args=cert_args)
        if result is not None:
            page, context = result
            if _detect_login(page):
                print("[auth] Using saved session (headless).")
                # ── Navigate to Export even on session restore ──────────────────
                _navigate_to_export(page)
                return page, context
            # session invalid – fall through to interactive

    # ── Interactive login ─────────────────────────────────────────────────────
    # When interactive is needed (first run, expired session, or FORCE_LOGIN),
    # the browser must be visible so the user can click the PFX button.
    page, context = _do_interactive_login(browser_type, cert_args)

    # ── Navigate to Export ───────────────────────────────────────────────────
    _navigate_to_export(page)

    return page, context


def _navigate_to_export(page):
    """
    Navigate to Sent Declarations → Export → Export (Step 3) page.

    The sidebar is a 3-level pcoded-hasmenu hierarchy:
      Level 1: Sent declarations
      Level 2: Export
      Level 3: Export (Step 3)  ←  this calls javascript:Main(702,2)

    Strategy:
      1. Directly execute Main(702, 2) via page.evaluate()
         (the href in the HTML is literally "javascript:Main(702,2)")
      2. If that fails, try clicking through the 3-level menu
      3. If still not there, try direct URL
    """
    print("[auth] Navigating to Sent declarations → Export → Export (Step 3)...")

    # ── Strategy 1: Direct JS call (most reliable for this site) ───────────────
    try:
        print("[auth]   Trying page.evaluate('Main(702, 2)')...")
        page.evaluate("Main(702, 2)")
        page.wait_for_load_state("networkidle", timeout=20_000)
        page.wait_for_timeout(3_000)
        if page.locator("#ExportDecl").count() > 0:
            print("[auth]   Main(702, 2) succeeded — #ExportDecl table found.")
            print(f"[auth]   URL: {page.url}")
            return
        print("[auth]   Main(702, 2) executed but table not found yet.")
    except Exception as exc:
        print(f"[auth]   Main(702, 2) error: {exc}")

    # ── Strategy 2: Click through the 3-level sidebar menu ────────────────────
    #    Level 1 → Level 2 → Level 3
    print("[auth]   Trying 3-level sidebar clicks...")

    # Click "Sent declarations" (Level 1) — only if not already expanded
    try:
        sent_el = page.locator("li.nav-item.pcoded-hasmenu a span.pcoded-mtext").filter(has_text="Sent declarations").first
        if sent_el.count() > 0:
            sent_el.click(timeout=3_000)
            print("[auth]     Clicked 'Sent declarations'")
            page.wait_for_timeout(1_000)
    except Exception as exc:
        print(f"[auth]     'Sent declarations' click: {exc}")

    # Click "Export" (Level 2) inside the Sent declarations submenu
    try:
        # The Export <li> is inside a pcoded-submenu, under the Sent declarations section
        export_link = page.locator(
            "li.nav-item.pcoded-hasmenu li.pcoded-hasmenu a span.pcoded-mtext"
        ).filter(has_text="Export").first
        if export_link.count() > 0:
            export_link.click(timeout=3_000)
            print("[auth]     Clicked 'Export' submenu")
            page.wait_for_timeout(1_000)
    except Exception as exc:
        print(f"[auth]     'Export' click: {exc}")

    # Click "Export (Step 3)" (Level 3) inside the Export submenu
    try:
        step3_link = page.locator(
            "li.nav-item.pcoded-hasmenu li.pcoded-hasmenu li.pcoded-hasmenu a"
        ).filter(has_text="Export (Step 3)").first
        if step3_link.count() > 0:
            step3_link.click(timeout=3_000)
            print("[auth]     Clicked 'Export (Step 3)'")
            page.wait_for_load_state("networkidle", timeout=20_000)
            page.wait_for_timeout(2_000)
            if page.locator("#ExportDecl").count() > 0:
                print("[auth]   Sidebar click succeeded — #ExportDecl table found.")
                return
        else:
            print("[auth]     'Export (Step 3)' link not found by text filter")
    except Exception as exc:
        print(f"[auth]     'Export (Step 3)' click: {exc}")

    # ── Strategy 3: Direct URL ────────────────────────────────────────────────
    print("[auth]   Trying direct URL fallback...")
    for url_suffix in [
        "listExport/lists/ListExport3StepDecl2",
        "listExport/lists/ListExport3StepDecl1",
    ]:
        try:
            page.goto(f"{config.BASE_URL}/{url_suffix}",
                      wait_until="networkidle", timeout=30_000)
            page.wait_for_timeout(2_000)
            if page.locator("#ExportDecl").count() > 0:
                print(f"[auth]   Direct URL succeeded: {url_suffix}")
                return
        except Exception as exc:
            print(f"[auth]   URL {url_suffix} failed: {exc}")
            continue

    # ── Give up ───────────────────────────────────────────────────────────────
    print("[auth] ERROR: Could not reach Export (Step 3) page.")
    page.screenshot(path="output/nav_export_error.png")
    print(f"[auth]   Screenshot: output/nav_export_error.png")
    print(f"[auth]   Final URL: {page.url}")


