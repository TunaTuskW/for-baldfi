"""Universal Excel + Google Sheets formula builders (zero Sheets-only functions)."""

from typing import Dict, List, Tuple

from .schema import (
    ANALYTICS_EOD_MAX_ROW,
    ANALYTICS_EOD_START_ROW,
    BUY_ORDERS_MAX_ROW,
    BUY_ORDERS_START_ROW,
    DEDICATED_COLS,
    STAND_SELL_MAX_ROW,
    STAND_SELL_START_ROW,
    TRADING_LOG_MAX_ROW,
    TRADING_LOG_START_ROW,
)


def trading_log_row_formulas(row: int) -> Tuple[str, str]:
    """Return (Stock Profit, Growth %) formulas for Trading Log row."""
    if row <= TRADING_LOG_START_ROW:
        return ("=0", "=0")
    prev = row - 1
    profit = f'=IF(H{row}="","",H{row}-H{prev})'
    pct = f'=IF(H{row}="","",IF(H{prev}>0,(H{row}-H{prev})/H{prev},0))'
    return (profit, pct)


def stand_sell_total_formula(row: int) -> str:
    """Return Total Value formula for Stand Sell Log Col G."""
    return f'=IF(D{row}="","",E{row}*F{row})'


def held_inv_total_formula(row: int) -> str:
    """Return Total Value formula for Buy Orders & Inv Section 1 Col D."""
    return f'=IF(A{row}="","",B{row}*C{row})'


def buy_order_total_formula(row: int) -> str:
    """Return Locked Mush formula for Buy Orders & Inv Section 2 Col G."""
    return f'=IF(D{row}="","",E{row}*F{row})'


def slot_owned_gain_formula(row: int) -> str:
    """Return Paper Gain formula for Slots Section 1 Col J."""
    return f'=IF(A{row}="","",I{row}-H{row})'


def slot_history_profit_formula(row: int) -> str:
    """Return Realized Profit formula for Slots Section 2 Col I."""
    return f'=IF(C{row}="","",H{row}-G{row})'


def eod_row_formulas(row: int, is_first_day: bool = False) -> List[str]:
    """Return formulas for Analytics Section 5 cols D:H (Profit, Growth %, Cumul, Peak, Drawdown)."""
    first = ANALYTICS_EOD_START_ROW
    if is_first_day or row == first:
        return [
            "=0",
            "=0",
            f'=IF(B{row}="","",B{row}-$B${first})',
            f'=IF(B{row}="","",B{row})',
            "=0",
        ]
    prev = row - 1
    return [
        f'=IF(B{row}="","",B{row}-B{prev})',
        f'=IF(B{row}="","",IF(B{prev}>0,(B{row}-B{prev})/B{prev},0))',
        f'=IF(B{row}="","",B{row}-$B${first})',
        f'=IF(B{row}="","",MAX(G{prev},B{row}))',
        f'=IF(B{row}="","",IF(G{row}>0,(B{row}-G{row})/G{row},0))',
    ]


def build_trading_log_summary_cells(
    date_s: str,
    time_s: str,
    stock_label: str,
    items: List[Tuple[str, int, int]],
    slots_val: int,
    liquid: int,
    held_inv_val: int = 0,
    buy_orders_val: int = 0,
) -> List:
    """Build Trading Log Cols A:H for a new stock entry."""
    by_name = {name: (qty, price) for name, qty, price in items}

    def fmt_token(token_name: str) -> str:
        if token_name in by_name and by_name[token_name][0] > 0:
            q, p = by_name[token_name]
            return f"{q}/{p}/1"
        return ""

    col_d = fmt_token("Max Growth Token")
    col_e = fmt_token("Partial Growth Token")
    col_f = fmt_token("Revive Token")

    other_parts: List[str] = []
    for name, qty, price in items:
        if name not in DEDICATED_COLS and qty > 0:
            other_parts.append(f"{name}: {qty}/{price}/1")
    if slots_val > 0:
        other_parts.append(f"Slots: 1/{slots_val}/1")
    other_parts.append(f"Liquid Balance: 1/{liquid}/1")
    if held_inv_val > 0:
        other_parts.append(f"Held Inv: 1/{held_inv_val}/1")
    if buy_orders_val > 0:
        other_parts.append(f"Buy Orders: 1/{buy_orders_val}/1")
    col_g = " & ".join(other_parts)

    return [date_s, time_s, stock_label, col_d, col_e, col_f, col_g, "=Analytics!$C$13"]


def compute_category_breakdown(
    liquid: int,
    slots_val: int,
    items: List[Tuple[str, int, int]],
    buy_orders_val: int,
    held_inv_val: int,
) -> List[int]:
    """Compute the 11 decoupled breakdown buckets in exact Analytics!AA:AK order."""
    by_name: Dict[str, int] = {}
    for name, qty, price in items:
        by_name[name] = by_name.get(name, 0) + qty * price

    revive = by_name.get("Revive Token", 0)
    max_g = by_name.get("Max Growth Token", 0)
    partial_g = by_name.get("Partial Growth Token", 0)
    fmu = by_name.get("Full Mission Unlock Token", 0)
    app_change = by_name.get("Appearance Change Token", 0)
    death_gacha = by_name.get("Death Gacha Token", 0)

    tracked_stand = revive + max_g + partial_g + fmu + app_change + death_gacha
    total_stand = sum(by_name.values())
    other_stand = max(0, total_stand - tracked_stand)

    return [
        liquid,       # AA: Liquid Balance
        slots_val,    # AB: Slots
        revive,       # AC: Revive Tokens
        max_g,        # AD: Max Growth Tokens
        partial_g,    # AE: Partial Growth Tokens
        fmu,          # AF: Full Mission Unlock Tokens (Decoupled)
        buy_orders_val,  # AG: Buy Orders
        held_inv_val,    # AH: Held Inventory (Decoupled)
        app_change,   # AI: Appearance Change Tokens
        death_gacha,  # AJ: Death Gacha Tokens
        other_stand,  # AK: Other (Materials, Plushies, Species & Misc)
    ]


def item_totals_row_formulas(row: int, item_name: str) -> List:
    """Return row cells A:F for Item Totals using 100% universal Excel+Sheets formulas."""
    s0 = STAND_SELL_START_ROW
    s1 = STAND_SELL_MAX_ROW
    return [
        item_name,
        f'=COUNTIF(\'Stand Sell Log\'!$D${s0}:$D${s1},A{row})',
        f'=SUMIFS(\'Stand Sell Log\'!$E${s0}:$E${s1},\'Stand Sell Log\'!$D${s0}:$D${s1},A{row},\'Stand Sell Log\'!$C${s0}:$C${s1},Analytics!$B$4)',
        f'=IF(C{row}=0,0,IFERROR(E{row}/C{row},0))',
        f'=SUMIFS(\'Stand Sell Log\'!$G${s0}:$G${s1},\'Stand Sell Log\'!$D${s0}:$D${s1},A{row},\'Stand Sell Log\'!$C${s0}:$C${s1},Analytics!$B$4)',
        f'=IFERROR(AVERAGEIF(\'Stand Sell Log\'!$D${s0}:$D${s1},A{row},\'Stand Sell Log\'!$F${s0}:$F${s1}),0)',
    ]


def analytics_live_summary_formulas() -> Dict[str, str]:
    """Return cell -> universal formula mapping for Analytics Section 1."""
    t0, t1 = TRADING_LOG_START_ROW, TRADING_LOG_MAX_ROW
    s0, s1 = STAND_SELL_START_ROW, STAND_SELL_MAX_ROW
    b0, b1 = BUY_ORDERS_START_ROW, BUY_ORDERS_MAX_ROW
    e0, e1 = ANALYTICS_EOD_START_ROW, ANALYTICS_EOD_MAX_ROW
    e_next = e0 + 1
    return {
        "B4": f'=IF(COUNTA(\'Trading Log\'!C{t0}:C{t1})=0,"Stock 0",INDEX(\'Trading Log\'!C{t0}:C{t1},COUNTA(\'Trading Log\'!C{t0}:C{t1})))',
        "D4": f'=IF(COUNTA(\'Trading Log\'!A{t0}:A{t1})=0,"—",INDEX(\'Trading Log\'!A{t0}:A{t1},COUNTA(\'Trading Log\'!C{t0}:C{t1})))',
        "D5": "=IFERROR(C5/$C$13,0)",
        "C7": "=C5",
        "D7": "=IFERROR(C7/$C$13,0)",
        "B8": f"=COUNTIF('Stand Sell Log'!C{s0}:C{s1},$B$4)",
        "C8": f"=SUMIFS('Stand Sell Log'!G{s0}:G{s1},'Stand Sell Log'!C{s0}:C{s1},$B$4)",
        "D8": "=IFERROR(C8/$C$13,0)",
        "B9": f"=COUNTIF('Buy Orders & Inv'!C{b0}:C{b1},$B$4)",
        "C9": f"=SUMIFS('Buy Orders & Inv'!G{b0}:G{b1},'Buy Orders & Inv'!C{b0}:C{b1},$B$4)",
        "D9": "=IFERROR(C9/$C$13,0)",
        "B10": "='Buy Orders & Inv'!B3",
        "C10": "='Buy Orders & Inv'!F3",
        "D10": "=IFERROR(C10/$C$13,0)",
        "B11": "=Slots!B3",
        "C11": "=Slots!F3",
        "D11": "=IFERROR(C11/$C$13,0)",
        "B12": "=SUM(B7:B9)",
        "C12": "=SUM(C7:C9)",
        "D12": "=IFERROR(C12/$C$13,0)",
        "B13": "=SUM(B7:B11)",
        "C13": "=SUM(C7:C11)",
        "D13": "=IFERROR(C13/$C$13,0)",
        "B14": f"=COUNT(B{e0}:B{e1})",
        "C14": f'=SUMIFS(D{e0}:D{e1},B{e0}:B{e1},">0")',
        "D14": "=IFERROR(C14/C13,0)",
        "C15": f"=IF(COUNT(B{e0}:B{e1})=0,0,INDEX(D{e0}:D{e1},COUNT(B{e0}:B{e1})))",
        "D15": f"=IF(COUNT(B{e0}:B{e1})=0,0,INDEX(E{e0}:E{e1},COUNT(B{e0}:B{e1})))",
        "E15": '=IF(C15>=0,"GAIN","LOSS")',
        "B16": f'=COUNTIF(D{e_next}:D{e1},">0")',
        "C16": f"=IF(COUNT(B{e0}:B{e1})=0,0,MAX(B{e0}:B{e1}))",
        "D16": "=IF(C16>0,(C13-C16)/C16,0)",
        "E16": f'=IF(COUNT(D{e_next}:D{e1})=0,"Day 1","Win "&TEXT(B16/COUNT(D{e_next}:D{e1}),"0%")&" | "&IF(C13>=C16,"AT ATH","BELOW"))',
        "B17": f"=IF(COUNT(B{e0}:B{e1})<=1,0,MIN(7,COUNT(B{e0}:B{e1})-1))",
        "C17": f"=IF(COUNT(B{e0}:B{e1})<=1,0,C13-INDEX(B{e0}:B{e1},MAX(1,COUNT(B{e0}:B{e1})-7)))",
        "D17": f"=IF(COUNT(B{e0}:B{e1})<=1,0,IFERROR(C17/INDEX(B{e0}:B{e1},MAX(1,COUNT(B{e0}:B{e1})-7)),0))",
        "B18": f'=COUNTIFS(B{e_next}:B{e1},">0",D{e_next}:D{e1},"<>0")',
        "C18": f'=IFERROR(AVERAGEIFS(D{e_next}:D{e1},B{e_next}:B{e1},">0",D{e_next}:D{e1},"<>0"),0)',
        "D18": "=IFERROR(C18/C13,0)",
    }
