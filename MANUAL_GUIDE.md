# Manual Spreadsheet Filling Guide & Worked Examples

Use this guide if you want to fill out `trading_log_blank.xlsx` (in **Microsoft Excel**, **LibreOffice Calc**, or **Google Sheets**) **completely by hand** — no Python, no CLI, and no AI agent required.

> **Tip:** Open [`templates/trading_log_demo.xlsx`](templates/trading_log_demo.xlsx) side-by-side while reading this guide — it is a live 5-day worked example showing every tab populated and all 3 charts working.

---

## 1. Golden Rules (Read First — Prevents Broken Formulas)

1. **Color Code:**
   - **Blue cell (`Analytics!C5`):** Always safe to type your Liquid Mush balance directly.
   - **White cells:** Your manual entry areas (dates, item names, quantities, prices, slot details).
   - **Gray / Gold cells & auto-calculated columns:** Contain formulas — **NEVER overwrite them**.
2. **Protected Formula Columns (Do NOT Type Over These):**
   - `Analytics`: `B4`, `D4`, `D5`, `B7:E33`, `D38:E61`, `B65:D76`, `D85:H1500`
   - `Trading Log`: Col `I` (`Stock Profit`), Col `J` (`Growth %`)
   - `Stand Sell Log`: Col `G` (`Total Value`)
   - `Buy Orders & Inv`: Section 1 Col `D` (`Total Value`); Section 2 Col `G` (`Locked Mush`)
   - `Slots`: Section 1 Col `J` (`Paper Gain`); Section 2 Col `I` (`Realized Profit`)
   - `Item Totals`: Cols `B:F`
3. **Never Double-Count:** Every Mush or item belongs in **one** bucket only (`Liquid`, `Active Stand`, `Buy Orders`, `Held Inventory`, or `Slots`). If you move an item from Held Inventory onto your stand, delete it from `Buy Orders & Inv`!

---

## 2. Step-by-Step: Your First Stand Check-In (`Stock 1`)

Suppose on **2026-01-01 at 10:00:00**, you have:
- **Liquid Mush:** `1,500,000`
- **On your stand:**
  - `Revive Token`: `800` @ `2,200`
  - `Max Growth Token`: `900` @ `1,200`
  - `Partial Growth Token`: `1,200` @ `550`
  - `Full Mission Unlock Token`: `20` @ `22,000`

### Step A — Update Liquid Mush (`Analytics` tab)
1. Click blue cell **`Analytics!C5`**.
2. Type `1500000` and press Enter.

### Step B — Log Each Stand Item (`Stand Sell Log` tab)
Start at **Row 5** and fill **Cols A–F** (one row per item on your stand). Copy the formula in Col `G` (`=IF(D5="","",E5*F5)`) down to each new row:

| Row | A (Date) | B (Time) | C (Stock #) | D (Item Name) | E (Quantity) | F (Price Each) | G (Total Value — Formula) |
|---:|---|---|---|---|---:|---:|---:|
| 5 | `2026-01-01` | `10:00:00` | `Stock 1` | `Revive Token` | `800` | `2200` | `=IF(D5="","",E5*F5)` -> `1,760,000` |
| 6 | `2026-01-01` | `10:00:00` | `Stock 1` | `Max Growth Token` | `900` | `1200` | `=IF(D6="","",E6*F6)` -> `1,080,000` |
| 7 | `2026-01-01` | `10:00:00` | `Stock 1` | `Partial Growth Token` | `1200` | `550` | `=IF(D7="","",E7*F7)` -> `660,000` |
| 8 | `2026-01-01` | `10:00:00` | `Stock 1` | `Full Mission Unlock Token` | `20` | `22000` | `=IF(D8="","",E8*F8)` -> `440,000` |

### Step C — Log the Check-In Row (`Trading Log` tab)
Go to **Row 3** and fill **Cols A–H** (Cols `I` and `J` calculate automatically; for Row 3, put `0` in `I3` and `J3`):

| Col | Header | What to Enter for Stock 1 |
|---|---|---|
| `A3` | Date | `2026-01-01` |
| `B3` | Time | `10:00:00` |
| `C3` | Stock # | `Stock 1` *(must match `Stand Sell Log` Col C exactly!)* |
| `D3` | Max Growth | `900/1200/1` *(format: `Qty/Price/1`)* |
| `E3` | Partial Growth | `1200/550/1` |
| `F3` | Revive | `800/2200/1` |
| `G3` | Other Items & Balances | `Full Mission Unlock Token: 20/22000/1 & Liquid Balance: 1/1500000/1` |
| `H3` | Net Worth | `=Analytics!$C$13` *(live link for your latest stock!)* |

### Step D — Update Live Stand Table (`Analytics` Section 3, Rows 38–60)
Copy your active stand items (Name, Qty, Price) into **`Analytics!A38:C41`** (leave `D38:E41` untouched — they auto-calculate Total Value and `% of Account`).

### Step E — Start Day 1 in EOD History (`Analytics` Section 5, Row 85)
On **Row 85** of `Analytics`, enter:
- `A85`: `2026-01-01`
- `B85`: `=C13` *(live Full Net Worth)*
- `C85`: `=C13-Slots!F3` *(live Net Worth excluding Slots)*
- `D85`: `0` | `E85`: `0` | `F85`: `=IF(B85="","",B85-$B$85)` | `G85`: `=IF(B85="","",B85)` | `H85`: `0`

Your **Analytics** dashboard now shows **5,440,000** Total Account Net Worth (`1,500,000` Liquid + `3,940,000` Stand)!

---

## 3. Step-by-Step: Your Second Check-In (`Stock 2`) & Midnight Rollover

### Same-Day Check-In (`2026-01-01 18:00:00`)
1. **Freeze Stock 1's Net Worth first:** In `Trading Log!H3`, replace `=Analytics!$C$13` with its current number (e.g., `5440000`) — copy `H3` and **Paste Values Only** (`Ctrl+Shift+V` / `Cmd+Shift+V`).
2. Update **`Analytics!C5`** with your new Liquid Mush.
3. Append your new `Stock 2` rows in **`Stand Sell Log`** (Rows `9+`) with `Stock 2` in Col `C`.
4. Add **`Trading Log` Row 4** with `Stock 2`, `=Analytics!$C$13` in `H4`, and formulas in `I4` (`=IF(H4="","",H4-H3)`) and `J4` (`=IF(H4="","",IF(H3>0,(H4-H3)/H3,0))`).
5. Update **`Analytics!A38:C60`** with your new stand items (clear any old leftover rows below your new items).
6. **Do NOT add a new EOD row** — because it's still `2026-01-01`, Row `85` updates live automatically!

### Next-Day Check-In (`2026-01-02 14:30:00` — Midnight Rollover)
Do Steps 1–5 above, PLUS roll over **`Analytics` Section 5**:
1. **Freeze yesterday (`Row 85`):** Copy `Analytics!B85:C85` and **Paste Values Only** so `2026-01-01` locks in its final EOD Net Worth forever.
2. **Start today (`Row 86`):**
   - `A86`: `2026-01-02`
   - `B86`: `=C13`
   - `C86`: `=C13-Slots!F3`
   - `D86`: `=IF(B86="","",B86-B85)`
   - `E86`: `=IF(B86="","",IF(B85>0,(B86-B85)/B85,0))`
   - `F86`: `=IF(B86="","",B86-$B$85)`
   - `G86`: `=IF(B86="","",MAX(G85,B86))`
   - `H86`: `=IF(B86="","",IF(G86>0,(B86-G86)/G86,0))`

---

## 4. Worked Example: Buying & Selling a Creature Slot (`Slots` Tab)

### Buying a Slot
Suppose you buy a **Turrim** (`Shimmer, Glowtail | Weight, Health | Ven 5`) for **`600,000`** Mush and estimate its market value at **`900,000`**:
1. Go to the first empty row in **`Slots` Section 1 (`Rows 6–20`)**, e.g., **Row 6**.
2. Fill **Cols A–I only** (NEVER touch Col `J`, it auto-computes `+300,000` Paper Gain!):

| A (Species) | B (Mut 1) | C (Mut 2) | D (Mut 3) | E (Trait 1) | F (Trait 2) | G (Ven) | H (Buy Cost) | I (Current Value) | J (Paper Gain — Formula) |
|---|---|---|---|---|---|---|---:|---:|---:|
| `Turrim` | `Shimmer` | `Glowtail` | `None` | `Weight` | `Health` | `Ven 5` | `600000` | `900000` | `=IF(A6="","",I6-H6)` -> `+300,000` |

3. If you paid from your current Liquid Mush, subtract `600,000` from **`Analytics!C5`**.

### Selling a Slot
Suppose on **2026-01-04** you sell that **Turrim** for **`950,000`** Mush:
1. Go to the first empty row in **`Slots` Section 2 (`Rows 25–500`)**, e.g., **Row 25**.
2. Fill **Cols A–H** and **Col J** (NEVER touch Col `I`, it auto-computes `+350,000` Realized Profit!):

| A (Date) | B (Stock #) | C (Species) | D (Mutations) | E (Traits) | F (Ven) | G (Buy Cost) | H (Sold Value) | I (Profit — Formula) | J (Status) |
|---|---|---|---|---|---|---:|---:|---:|---|
| `2026-01-04` | `Stock 4` | `Turrim` | `Shimmer, Glowtail, None` | `Weight, Health` | `Ven 5` | `600000` | `950000` | `=IF(C25="","",H25-G25)` -> `+350,000` | `Sold` |

   *(Valid Status values in Col `J`: `Sold`, `Swapped`, or `Removed (Uncounted)`.)*
3. **Clear `Slots!A6:I6`** (do NOT delete Col `J`'s formula!).
4. Add `950,000` to **`Analytics!C5`** (Liquid Mush).

---

## 5. Worked Example: Held Inventory (`Buy Orders & Inv` Tab)

Use **Section 1 (`Rows 5–18`)** for high-value items sitting in your inventory off-stand (e.g., `Luminosity`, `Dark Seraphim`, rare plushies).

- **Adding an item (Row 5):** Fill **Cols A–C** and **Col E** (NEVER touch Col `D`!):
  - `A5`: `Luminosity` | `B5`: `1` | `C5`: `750000` | `D5`: *(auto: `750,000`)* | `E5`: `Bought for 600k`
- **Selling an item:** Clear `A5:C5` and `E5` (leave `D5` formula!), and add your sale proceeds to **`Analytics!C5`**.
- **Moving an item onto your stand:** Clear `A5:C5` and `E5` (do NOT add to Liquid Mush), and include it in your next `Stand Sell Log` check-in.

---

## 6. Optional: Tracking the Decoupled Daily Breakdown (`Analytics!AA85:AK1500`)

Section 4 of `Analytics` (`Daily Average Breakdown`) automatically averages 11 hidden columns (**`AA:AK`**) on each EOD row (`Row 85+`).
- If you use the CLI (`scripts/tracker.py sync --apply`), `AA:AK` fills automatically.
- If you fill manually and want Section 4's daily averages populated, unhide columns `AA:AK` on `Analytics` and enter your EOD Mush totals for that day:
  `AA=Liquid`, `AB=Slots`, `AC=Revive`, `AD=Max Growth`, `AE=Partial Growth`, `AF=Full Mission Unlock`, `AG=Buy Orders`, `AH=Held Inventory`, `AI=Appearance Change`, `AJ=Death Gacha`, `AK=Other Stand Items`.

---

## 7. Quick Pre-Save Checklist (Manual Edits)
- [ ] `Analytics!C5` matches your in-game Liquid Mush.
- [ ] `Trading Log` latest row Col `C` (`Stock #`) matches `Stand Sell Log` Col `C` exactly.
- [ ] Prior `Trading Log` Col `H` was pasted as a value before linking the new row to `=Analytics!$C$13`.
- [ ] Zero `#REF!`, `#VALUE!`, `#NAME?`, or `#DIV/0!` errors on `Analytics`.
