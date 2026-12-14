# Creatures of Sonaria Trading Log & Analytics (`for-baldfi`)

A clean, portable, AI-agent-ready portfolio tracking system for **Creatures of Sonaria** stand traders — built to work identically in **Microsoft Excel (`.xlsx`)**, **LibreOffice Calc**, and **Google Sheets**, and packaged for instant handoff to **Claude** (Claude Code, Claude Desktop, or Claude.ai Projects).

## Key Features
- **100% Excel + Google Sheets Universal Formulas:** Uses only standard functions (`SUMIFS`, `COUNTIFS`, `INDEX/MATCH`, `AVERAGEIF`, `IFERROR`, `MAX`). Zero Google-Sheets-only functions (`QUERY`, `SPARKLINE`, `REGEXEXTRACT`), so opening in Excel never shows `#NAME?` errors.
- **7-Tab Workbook Architecture:**
  1. `Analytics` — Live Account Summary, Slot P&L Summary, Sorted Active Stand Table, **Decoupled Daily Average Breakdown** (`Full Mission Unlock Tokens` and `Held Inventory` separated cleanly from `Other`), Daily End-of-Day Profit History with running ATH/Drawdown, and 3 native charts.
  2. `Trading Log` — Chronological check-in ledger (`Stock 1`, `Stock 2`, ...) with auto-freezing of prior rows.
  3. `Stand Sell Log` — Itemized stand listings per check-in.
  4. `Buy Orders & Inv` — Off-stand Held Inventory + Stand Buy Orders log.
  5. `Slots` — Owned Creature Slots (with Paper Gain) + Past Sold/Swapped History (with Realized Profit & Win/BE %).
  6. `Item Totals` — Auto-maintained unique item catalog with latest qty/price and historical average price.
  7. `Guide` — In-workbook reference guide.
- **Dual-Mode Unified CLI (`scripts/tracker.py`):**
  - **Local Excel Mode (`--xlsx`):** Works 100% offline with `openpyxl`.
  - **Live Google Sheets Mode (`--gsheet`):** Syncs directly to Google Sheets via `gspread`.
  - Deterministic subcommands (`init`, `sync`, `slot`, `inv`, `liquid`, `audit`) so Claude never breaks formulas.
- **Claude-Ready Handoff:** Includes `HANDOFF.md` (full agent specification + Claude.ai Project prompt), `CLAUDE.md` (auto-loaded by Claude Code), and `.claude/skills/trading-log-sync/SKILL.md`.

---

## Quick Start (2 Minutes)

### 1. Install Dependencies
```bash
git clone https://github.com/TunaTuskW/for-baldfi.git
cd for-baldfi
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Create Your Own Trading Log Workbook
Ready-made starter files are already in `templates/`:
- `templates/trading_log_blank.xlsx` — Clean blank workbook (starts at Stock 1)
- `templates/trading_log_demo.xlsx` — Pre-filled 5-day synthetic demo workbook so you can preview charts and formulas immediately

Or generate a fresh copy anytime:
```bash
python3 scripts/tracker.py init --out my_trading_log.xlsx
```

### 3. Log Your First Stand Check-In
```bash
python3 scripts/tracker.py --xlsx my_trading_log.xlsx sync \
  --liquid 2500000 \
  --item "Revive Token=500@2100" \
  --item "Max Growth Token=800@1250" \
  --item "Partial Growth Token=1000@550" \
  --apply
```

### 4. Using with Google Sheets (Two Easy Ways)
- **Zero-Setup Import:** Upload `my_trading_log.xlsx` (or `templates/trading_log_blank.xlsx`) directly to Google Drive and choose **Open with Google Sheets** — all 7 tabs, formulas, formatting, and charts import cleanly.
- **Live Cloud Sync (`--gsheet`):**
  1. Upload `templates/trading_log_blank.xlsx` to Google Drive and convert to a Google Sheet; copy its Spreadsheet ID from the URL.
  2. Create a Google Cloud Service Account JSON key (or run `gspread` OAuth) and share the Sheet with the service account email as **Editor**.
  3. Copy `.env.example` to `.env`, set `GOOGLE_SHEET_ID` and `GOOGLE_APPLICATION_CREDENTIALS`, and run:
     ```bash
     python3 scripts/tracker.py --gsheet "$GOOGLE_SHEET_ID" sync --liquid 2500000 --item "Revive=500@2100" --apply
     ```

### 5. Manual Filling (No Python / No AI Needed)
Want to fill the spreadsheet by hand in Excel or Google Sheets? Read **[MANUAL_GUIDE.md](MANUAL_GUIDE.md)** for step-by-step instructions and worked examples (and open `templates/trading_log_demo.xlsx` to see a full 5-day example).

### 6. Handing Off to Claude
- **Claude Code:** Open this repository folder in Claude Code — `CLAUDE.md` and `.claude/skills/trading-log-sync/SKILL.md` load automatically. Just paste your stand screenshots!
- **Claude Desktop / Claude.ai Projects:** Create a Project, upload `HANDOFF.md` + your `.xlsx` file (and `cos_tracker/` + `scripts/tracker.py`), and paste the Project System Prompt from **Section 6 of `HANDOFF.md`**.

---

## Running Tests
```bash
pytest -v
```

## License
MIT License — see [LICENSE](LICENSE).
