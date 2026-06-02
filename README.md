# cargo-customs – Declaration Crawler

Automates login (PFX certificate) and data extraction from the
**Sent Declarations → Export** section of the Uzbekistan customs portal
(cargo.customs.uz).

---

## Features

- **Browser automation** via Playwright — no manual login required
- **Client-certificate (PFX) auth** — certificate stored in macOS Keychain
- **Declarations scraping** — fetches all rows with CCD / Invoice / Single Account files
- **PDF parsing** — extracts Invoice and CCD data into structured Excel sheets
- **Monthly archiving** — auto-sorts output by declaration date

---

## Prerequisites

| Tool | Version / Notes |
|------|---------------|
| Python | ≥ 3.9 |
| Playwright | `pip install playwright && playwright install chromium` |
| macOS | Required for Keychain-based certificate auth |
| PFX certificate | Issued by cargo.customs.uz |

---

## Setup

### 1. Clone the repo

```bash
git clone https://github.com/yy-0818/cargo-customs.git
cd cargo-customs
```

### 2. Create and activate a virtual environment

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### 3. Configure

```bash
cp config.example.py config.py
# Edit config.py and fill in your values:
#   PFX_PATH     — path to your .pfx certificate
#   PFX_PASSWORD — certificate password
```

### 4. Import PFX into macOS Keychain

The PFX file uses a proprietary key format that `security import` cannot handle.
Use the macOS GUI:

1. Open **Keychain Access** (`Cmd + Space` → "Keychain Access")
2. **File → Import Items…**
3. Navigate to your `.pfx` file, enter the password, click **Open**
4. The certificate should appear in **Login → My Certificates**

> If you get "Unknown format", double-click the `.pfx` file in Finder instead.

---

## Usage

```bash
# 完整流程（自动创建 output/runs/<timestamp>/）
python pipeline.py

# 只爬取
python pipeline.py --scrape --date-from 2026-01-01 --date-to 2026-06-30

# 解析已有数据（默认读 latest，也可 --run <label> 指定）
python build_shareable_excel.py --embed --parse
python build_shareable_excel.py --parse --run 20260602_170000
python build_shareable_excel.py --parse --run master
```

---

## Output Files

| File | Description |
|------|-------------|
| `output/runs/<run_id>/declarations.xlsx` | This run's merged declaration rows |
| `output/runs/<run_id>/downloads/` | This run's downloaded CCD / Invoice / Single Account PDFs |
| `output/runs/<run_id>/embedded_files/` | This run's copied/linked PDF files |
| `output/runs/<run_id>/declarations_parsed_<from>_to_<to>.xlsx` | This run's parsed workbook with InvoiceData / CCDData sheets |
| `output/runs/<run_id>/by_month/YYYY-MM/` | This run's snapshots archived by declaration month |
| `output/runs/latest/` | Symlink → most recent run folder (convenient for downstream scripts) |
| `output/master/declarations.xlsx` | Persistent master dataset used for cross-run dedup/merge |

---

## Project Structure

```
crawler/
├── auth.py                  # PFX + Keychain authentication
├── build_shareable_excel.py # PDF embedding & Invoice/CCD parsing
├── config.example.py        # Template for config.py
├── extract_pem.py           # Extract cert/key from Keychain → PEM
├── pipeline.py              # Full end-to-end pipeline
├── scraper.py               # Playwright scraping logic
├── requirements.txt         # Python dependencies
├── output/                  # Scraped data (gitignored)
└── venv/                    # Virtual environment (gitignored)
```

---

## Configuration Reference

All settings are in `config.py`:

```python
PFX_PATH      = "/Volumes/DSKEYS/DS3103714750011.pfx"  # your .pfx path
PFX_PASSWORD  = "123123123"                            # your password
DATE_FROM     = "2026-01-01"   # scrape start date (YYYY-MM-DD)
DATE_TO       = "2026-05-20"   # scrape end date   (YYYY-MM-DD)
HEADLESS      = True           # set False to watch the browser
PAGE_SIZE     = 50             # rows per page
```

---

## Troubleshooting

| Symptom | Fix |
|---------|-----|
| "Unknown format" in Keychain | Double-click the `.pfx` in Finder instead of importing |
| Certificate not found | Ensure it's in the **Login** keychain, not System |
| Date filter not applied | Use `YYYY-MM-DD` format in `DATE_FROM` / `DATE_TO` |
| Table not found | Check `output/runs/latest/nav_error.png` for a page screenshot |
