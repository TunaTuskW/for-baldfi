---
name: trading-log-sync
description: >-
  Fast one-command Excel (.xlsx) and Google Sheets synchronization for Creatures of Sonaria
  stand check-ins, creature slot trades, held inventory, and liquid Mush adjustments.
  Use whenever the user uploads stand screenshots or reports a stand/slot/inventory/liquid update.
---

# Creatures of Sonaria Trading Log Sync Skill

Use this skill whenever the user uploads Creatures of Sonaria stand screenshots or reports a slot, held inventory, or Liquid Mush update.

## Workflow: Stand Check-In Screenshots

1. **Extract values from screenshots:**
   - Read the exact **Liquid Mush** balance from the top Mushroom pill. If cropped out in all screenshots, list the parsed stand items and **ask the user for Liquid Mush before applying**.
   - Read every visible stand card's **Item Name**, **Quantity** (`x...`), and **Selling Price**.
   - Format local timestamp as `YYYY-MM-DD HH:MM:SS`.

2. **Execute one-command sync:**
   ```bash
   python3 scripts/tracker.py --xlsx <WORKBOOK.xlsx> sync \
     --liquid <LIQUID_MUSH> \
     --timestamp "<YYYY-MM-DD HH:MM:SS>" \
     --item "<Item 1>=<Qty>@<Price>" \
     --item "<Item 2>=<Qty>@<Price>" \
     --apply
   ```
   *(Swap `--xlsx <WORKBOOK.xlsx>` for `--gsheet <SPREADSHEET_ID>` when syncing live Google Sheets.)*

3. **Report verified results (zero emojis):**
   - Headline with Stock #, timestamp, Net Worth, and Stock-over-Stock delta
   - Portfolio Valuation & Performance table
   - Stand Selling Inventory table (sorted by subtotal descending, including Qty Delta vs. prior stock)
   - Sales & Restocking highlights
   - Audit confirmation (`0` formula errors, `0` Excel compatibility warnings)

## Workflow: Slot, Held Inventory & Liquid Updates

- **Buy Slot:** `python3 scripts/tracker.py --xlsx <FILE> slot buy --species "<Name>" --mut1 ... --mut2 ... --mut3 ... --trait1 ... --trait2 ... --ven "Ven 5" --buy <Cost> --value <Est> --apply` (add `--no-deduct-liquid` if already paid before last check-in)
- **Sell / Swap Slot:** `python3 scripts/tracker.py --xlsx <FILE> slot sell --species "<Name>" --price <Amount> --status Sold --apply` (add `--mutation-filter "<Mut>"` if multiple slots share the same species)
- **Add Held Item:** `python3 scripts/tracker.py --xlsx <FILE> inv add --name "<Item>" --qty <N> --price <Est> --notes "..." --apply` (add `--deduct-liquid` if paid from current Liquid Mush)
- **Sell / Remove Held Item:** `python3 scripts/tracker.py --xlsx <FILE> inv sell --name "<Item>" --price <Proceeds> --apply`
- **Adjust Liquid:** `python3 scripts/tracker.py --xlsx <FILE> liquid <add|sub|set> <Amount> --apply`
- **Audit Workbook:** `python3 scripts/tracker.py --xlsx <FILE> audit`
