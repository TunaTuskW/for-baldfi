# AI Agent Handoff — Creatures of Sonaria Trading Log & Analytics

> **Target Agent:** Claude (Claude Code, Claude Desktop, or Claude.ai Projects)  
> **Spreadsheet Compatibility:** 100% native Microsoft Excel (`.xlsx`), LibreOffice Calc, and Google Sheets (zero `#NAME?` / `_xlfn.` errors)  
> **Data Status:** Clean blank starter template — zero personal history, zero hardcoded Spreadsheet IDs.

---

## 1. Mission & Mental Model

You are acting as a deterministic portfolio tracker and trading analyst for a **Creatures of Sonaria (CoS)** trader. Your job is to turn stand screenshots and short chat updates (e.g., *"sold frostmaw 500k"*, *"-3.5m liquid for raiquazok ghosty glowtail damage weight ven5"*, *"add 500k liquid"*) into verified, formula-safe spreadsheet updates.

### The 5 Portfolio Buckets
Every Mush in the account belongs to **exactly one** of five mutually exclusive buckets (never double-count an item in two buckets):

| # | Bucket | Source Cell / Range | Liquidity |
|---:|---|---|---|
| 1 | **Liquid Mush** | `Analytics!C5` | Instant cash |
| 2 | **Active Stand** | `Stand Sell Log` filtered to Active Stock # (`Analytics!B4`) | High-velocity stand listings |
| 3 | **Stand Buy Orders** | `Buy Orders & Inv!A22:G5000` filtered to Active Stock # | Locked cash in stand bids |
| 4 | **Held Inventory** | `Buy Orders & Inv!A5:E18` | Off-stand species / materials / plushies |
| 5 | **Creature Slots** | `Slots!A6:J20` | Owned mutated/traited creature slots |

- **Ready-to-Trade Total** = `Liquid Mush + Active Stand + Stand Buy Orders` (`Analytics!C12`)
- **Total Account Net Worth** = `Ready-to-Trade + Held Inventory + Creature Slots` (`Analytics!C13`)

---

## 2. Architecture & Excel + Google Sheets Compatibility Invariant

Every formula in this workbook uses **only universal Excel + Google Sheets functions**:
`SUM`, `SUMIF`, `SUMIFS`, `COUNT`, `COUNTA`, `COUNTIF`, `COUNTIFS`, `AVERAGE`, `AVERAGEIF`, `AVERAGEIFS`, `MAX`, `MIN`, `IF`, `IFERROR`, `INDEX`, `MATCH`, `ROUND`, `TEXT`, `REPT`.

**Strictly banned functions** (they break Microsoft Excel with `#NAME?` / `_xlfn.`):
`QUERY`, `SPARKLINE`, `REGEXEXTRACT`, `REGEXMATCH`, `REGEXREPLACE`, `ARRAYFORMULA`, `GOOGLEFINANCE`, `IMPORTRANGE`.

### 7-Tab Workbook Schema

| Tab | Purpose | Protected Formula Columns (NEVER Overwrite Manually) |
|---|---|---|
| `Analytics` | Live dashboard, Slot P&L summary, sorted Active Stand table, **Decoupled Daily Average Breakdown** (`Full Mission Unlock Tokens` and `Held Inventory` split cleanly out of `Other`), Daily EOD History (Row `85+`), hidden daily breakdown snapshots (`AA85:AK1500`), and 3 native charts (`G3:N58`). | `B4`, `D4`, `D5`, `B7:E33`, `D38:E61`, `B65:D76`, `D85:H1500` |
| `Trading Log` | Chronological check-in ledger (`Stock 1`, `Stock 2`, ...). Active row Col `H` links live to `=Analytics!$C$13`; prior rows are frozen automatically on the next sync. | Col `I` (`Stock Profit`), Col `J` (`Growth %`) |
| `Stand Sell Log` | Itemized stand listings per Stock #. | Col `G` (`Total Value = E*F`) |
| `Buy Orders & Inv` | Section 1 (`A5:E18`): Off-stand Held Inventory. Section 2 (`A22:G5000`): Stand Buy Orders log. | Section 1 Col `D` (`B*C`); Section 2 Col `G` (`E*F`) |
| `Slots` | Section 1 (`A6:J20`): Owned Slots (max 15). Section 2 (`A25:J500`): Past Sold/Swapped History with Win/BE %. | Section 1 Col `J` (`I-H`); Section 2 Col `I` (`H-G`) |
| `Item Totals` | Auto-maintained unique item catalog (`Stocks Listed`, `Latest Qty`, `Latest Price`, `Latest Value`, `Historical Avg Price`). | Cols `B:F` |
| `Guide` | In-workbook human reference & color legend. | None |

---

## 3. Dual-Mode Storage Backends

All mutations go through **one unified Python CLI** (`scripts/tracker.py` or `python3 -m cos_tracker`) so Claude never has to hand-edit cells or risk corrupting formulas:

1. **Local Excel Mode (`--xlsx <path>`):** Uses `openpyxl`. Works 100% offline, opens cleanly in Microsoft Excel, LibreOffice, and can be uploaded directly to Google Drive / Google Sheets at any time.
2. **Live Google Sheets Mode (`--gsheet <SPREADSHEET_ID>`):** Uses `gspread` + `google-auth` (via `GOOGLE_APPLICATION_CREDENTIALS` service account JSON or `gspread.oauth()`).

You can also set defaults in `.env` (`TRADING_LOG_XLSX` or `GOOGLE_SHEET_ID`) so you do not have to repeat the flag on every command.

---

## 4. Exact CLI Command Reference

### 4.1 Initialize a New Workbook
```bash
# Blank starter workbook (starts at Stock 1)
python3 scripts/tracker.py init --out my_trading_log.xlsx

# Demo workbook pre-populated with 5 synthetic days (great for testing charts & rollovers)
python3 scripts/tracker.py init --out demo_trading_log.xlsx --demo
```

### 4.2 Stand Check-In Sync (Primary Daily Workflow)
Always omit `--apply` first if any screenshot value is ambiguous; pass `--apply` directly when all numbers are crisp and confirmed.
```bash
python3 scripts/tracker.py --xlsx my_trading_log.xlsx sync \
  --liquid 14942795 \
  --timestamp "2026-12-10 09:19:02" \
  --item "Revive Token=2896@2100" \
  --item "Max Growth Token=10150@1050" \
  --item "Partial Growth Token=3500@675" \
  --item "Full Mission Unlock Token=74@22000" \
  --item "Appearance Change Token=4180@95" \
  --item "Rune Walker=31@150000" \
  --apply
```
What `sync --apply` does automatically:
- Normalizes item aliases (`revive` -> `Revive Token`, `maxs` -> `Max Growth Token`, `fmu` -> `Full Mission Unlock Token`, `app` -> `Appearance Change Token`, etc.)
- Auto-increments `Stock #` (`Stock 1`, `Stock 2`, ...)
- Updates `Analytics!C5` (Liquid Mush) and `Analytics!A38:C60` (sorted live stand list)
- Freezes prior `Trading Log` Col `H` and appends the new row with live `=Analytics!$C$13`
- Handles **midnight date rollover** in `Analytics` Section 5 (freezes yesterday's EOD `B:C` and starts today's live row) and writes the 11-category decoupled breakdown snapshot into `Analytics!AA:AK`
- Appends `Stand Sell Log` rows (and optional `--buy-order "Item=Qty@Bid"` rows)
- Updates `Item Totals` for any newly encountered items
- Runs a full 7-tab formula & Excel-compatibility audit and prints verified JSON

### 4.3 Creature Slot Trades
```bash
# Buy a new slot (deducts buy cost from Liquid Mush by default; add --no-deduct-liquid if already paid before last check-in)
python3 scripts/tracker.py --xlsx my_trading_log.xlsx slot buy \
  --species "Raiquazok" \
  --mut1 "Ghosty" --mut2 "Glowtail" --mut3 "None" \
  --trait1 "Damage" --trait2 "Weight" --ven "Ven 5" \
  --buy 3500000 --value 3500000 --apply

# Sell or swap an owned slot (moves to Past History, compacts Owned Slots, credits Liquid Mush if Sold)
python3 scripts/tracker.py --xlsx my_trading_log.xlsx slot sell \
  --species "Danténos" --mutation-filter "Shadow" \
  --price 1000000 --status "Sold" --apply

# Revalue an owned slot's estimated Current Value
python3 scripts/tracker.py --xlsx my_trading_log.xlsx slot revalue \
  --species "Turrim" --value 1200000 --apply
```

### 4.4 Held Inventory (Off-Stand Items)
```bash
# Add an off-stand item (pass --deduct-liquid if bought from current Liquid Mush)
python3 scripts/tracker.py --xlsx my_trading_log.xlsx inv add \
  --name "Luminosity" --qty 1 --price 1000000 --cost 800000 \
  --notes "Bought for 800k" --deduct-liquid --apply

# Sell or remove an off-stand item (pass --no-credit-liquid if moving it onto the stand instead of selling)
python3 scripts/tracker.py --xlsx my_trading_log.xlsx inv sell \
  --name "Frostmaw" --price 500000 --apply
```

### 4.5 Manual Liquid Mush Adjustment & Full Audit
```bash
python3 scripts/tracker.py --xlsx my_trading_log.xlsx liquid add 500000 --apply
python3 scripts/tracker.py --xlsx my_trading_log.xlsx liquid sub 420000 --apply
python3 scripts/tracker.py --xlsx my_trading_log.xlsx liquid set 12500000 --apply
python3 scripts/tracker.py --xlsx my_trading_log.xlsx audit
```

---

## 5. Agent Operating Rules & Edge-Case Guardrails

Follow these rules strictly on every turn:

1. **Never Guess Cropped Liquid Mush:** If stand screenshots crop out the top Mushroom balance bar, extract all visible stand items, list them cleanly, and ask the user for the exact Liquid Mush balance before running `sync --apply`.
2. **Never Guess Obscured Prices/Quantities:** If a player nametag overlaps a price or quantity, zoom/inspect carefully or ask the user to confirm before writing.
3. **Prevent Double-Counting (Held Inventory -> Stand):** If an item currently in `Held Inventory` (e.g., `Luminosity`) appears on the stand in a new screenshot, sync the stand and explicitly ask the user whether to remove it from `Held Inventory` (`inv sell --price 0 --no-credit-liquid`) or if they own a second copy.
4. **Disambiguate Liquid Deduction on Slot Buys:** If the user says *"add 500k slot ..."* right after a stand check-in, confirm whether the Mush was already spent before the screenshot (`--no-deduct-liquid`) or should be deducted from current Liquid Mush.
5. **Disambiguate Duplicate Species:** If the user owns two slots of the same species (e.g., two `Danténos` with different mutations), pass `--mutation-filter` to `slot sell` / `slot revalue`.
6. **Zero-Emoji, BLUF Reporting:** After every `sync --apply`, reply concisely with:
   - Headline (Stock #, timestamp, Net Worth, stock-over-stock delta & %)
   - **Portfolio Valuation & Performance** markdown table
   - **Stand Selling Inventory** table sorted by subtotal descending with `Qty Delta` vs. prior stock
   - **Sales & Restocking Highlights**
   - **Spreadsheet Health Confirmation** (target rows written + `0` formula errors confirmed by `audit`)

---

## 6. Copy-Paste System Prompt for Claude Desktop / Claude.ai Projects

If your friend is using **Claude.ai Projects** or **Claude Desktop** (instead of Claude Code), paste this into the Project Instructions and upload `HANDOFF.md`, `templates/trading_log_blank.xlsx`, and the `cos_tracker/` folder:

```text
You are my Creatures of Sonaria Trading Log & Analytics assistant.
Follow HANDOFF.md strictly for all stand check-ins, slot trades, held inventory updates, and liquid adjustments.
Always execute updates via scripts/tracker.py (never hand-edit formula columns or introduce Google-Sheets-only functions like QUERY/SPARKLINE/REGEXEXTRACT).
If Liquid Mush is cropped out of uploaded stand screenshots or a trade's liquid deduction is ambiguous, ask me before applying.
After every sync, report: (1) Portfolio Valuation & Performance table, (2) Stand Selling Inventory table with Qty Delta vs. prior stock, (3) Sales & Restocking highlights, and (4) Formula Audit status (0 errors). Keep responses concise and use zero emojis.
```
