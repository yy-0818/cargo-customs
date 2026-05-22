"""
config.example.py
─────────────────
Copy this file to config.py and fill in your own values.
DO NOT commit config.py to version control.
"""

import datetime as _dt

# ── Date helpers ──────────────────────────────────────────────────────────────
_TODAY = _dt.date.today()
_DEFAULT_DAYS = 30
DATE_FROM  = (_TODAY - _dt.timedelta(days=_DEFAULT_DAYS)).strftime("%Y-%m-%d")
DATE_TO    = _TODAY.strftime("%Y-%m-%d")
CONTRACT_DATE_FROM = DATE_FROM
del _dt, _TODAY, _DEFAULT_DAYS

# ── Certificate ──────────────────────────────────────────────────────────────
# Path to your PFX certificate file (local path or volume mount)
PFX_PATH = "/Volumes/DSKEYS/DS3103714750011.pfx"
PFX_PASSWORD = "YOUR_PFX_PASSWORD_HERE"

# ── Output ───────────────────────────────────────────────────────────────────
OUTPUT_DIR = "output"
DOWNLOADS_DIR = "output/downloads"

def date_suffix() -> str:
    return f"{DATE_FROM}_to_{DATE_TO}"

def date_suffix_contract() -> str:
    return f"{CONTRACT_DATE_FROM}_to_{DATE_TO}"

def dated_excel_name(prefix: str = "declarations") -> str:
    return f"{prefix}_{date_suffix()}.xlsx"

def dated_parsed_name(prefix: str = "declarations_parsed") -> str:
    return f"{prefix}_{date_suffix()}.xlsx"

# ── Target URL ───────────────────────────────────────────────────────────────
BASE_URL = "https://cargo.customs.uz"
AUTH_URL = "https://cargo.customs.uz/auth/authToken"

# ── Pagination / Scraping ────────────────────────────────────────────────────
PAGE_SIZE = 50
MAX_RETRIES = 3
HEADLESS = True
