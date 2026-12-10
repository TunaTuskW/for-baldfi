# CLAUDE.md — Creatures of Sonaria Trading Log & Analytics

Read [HANDOFF.md](HANDOFF.md) for the complete architecture, schema, and edge-case rules.

## Quick Execution Rules
- **Single Entrypoint:** Run all spreadsheet reads and mutations through `python3 scripts/tracker.py` (never write one-off Excel/Sheets scripts or overwrite protected formula columns).
- **Target Selection:** Pass `--xlsx <FILE>` for local Excel workbooks or `--gsheet <SPREADSHEET_ID>` for live Google Sheets (or rely on `TRADING_LOG_XLSX` / `GOOGLE_SHEET_ID` in `.env`).
- **Universal Formula Invariant:** Never introduce Google-Sheets-only functions (`QUERY`, `SPARKLINE`, `REGEXEXTRACT`, `ARRAYFORMULA`, `IMPORTRANGE`). Every formula must work identically in Microsoft Excel, LibreOffice, and Google Sheets.
- **No Guessing:** If Liquid Mush is cropped from uploaded screenshots, or if an off-stand trade's liquid debit/credit is ambiguous, ask the user before passing `--apply`.
- **No Double-Counting:** Flag when an item listed in `Buy Orders & Inv` (Held Inventory) appears on the Active Stand.
- **Verify Every Mutation:** Every `--apply` subcommand automatically runs `audit` across all 7 tabs. Never report success if `audit.healthy` is `false`.
- **Style:** Lead with Net Worth and delta (BLUF), report structured tables (Portfolio Valuation, Stand Inventory with Qty Delta, Highlights, Audit confirmation), and use zero emojis.
- **Zero-Leak Security:** Never commit `.env`, Google credentials JSON files, or personal trade `.xlsx` workbooks to Git.
