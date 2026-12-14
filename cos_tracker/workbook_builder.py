"""Build a clean, 100% Excel + Google Sheets compatible 7-tab Trading Log workbook."""

from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .formulas import (
    analytics_live_summary_formulas,
    buy_order_total_formula,
    held_inv_total_formula,
    slot_history_profit_formula,
    slot_owned_gain_formula,
    stand_sell_total_formula,
)
from .schema import (
    ANALYTICS_BREAKDOWN_END_ROW,
    ANALYTICS_BREAKDOWN_START_ROW,
    ANALYTICS_EOD_HEADER_ROW,
    ANALYTICS_EOD_MAX_ROW,
    ANALYTICS_EOD_START_ROW,
    ANALYTICS_STAND_END_ROW,
    ANALYTICS_STAND_START_ROW,
    BREAKDOWN_CATEGORIES,
    BUY_ORDERS_START_ROW,
    COLORS,
    HELD_INV_END_ROW,
    HELD_INV_START_ROW,
    SLOTS_HISTORY_MAX_ROW,
    SLOTS_HISTORY_START_ROW,
    SLOTS_OWNED_END_ROW,
    SLOTS_OWNED_START_ROW,
    TABS,
)


def _thin_border() -> Border:
    side = Side(style="thin", color=COLORS["border"])
    return Border(left=side, right=side, top=side, bottom=side)


def _font(bold: bool = False, size: int = 10, color: Optional[str] = None, italic: bool = False) -> Font:
    return Font(name="Arial", size=size, bold=bold, italic=italic, color=color or COLORS["text_dark"])


def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def _style_section_banner(ws, row: int, end_col: int, title: str) -> None:
    ws.cell(row=row, column=1, value=title)
    for col in range(1, end_col + 1):
        c = ws.cell(row=row, column=col)
        c.font = _font(bold=True, size=11, color=COLORS["text_white"])
        c.fill = _fill(COLORS["navy_header"])
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.border = _thin_border()
    ws.row_dimensions[row].height = 24


def _style_table_header(ws, row: int, headers, align_map=None) -> None:
    align_map = align_map or {}
    for idx, text in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=text)
        c.font = _font(bold=True, size=10, color=COLORS["text_dark"])
        c.fill = _fill(COLORS["slate_subheader"])
        c.alignment = Alignment(horizontal=align_map.get(idx, "center"), vertical="center", wrap_text=True)
        c.border = _thin_border()
    ws.row_dimensions[row].height = 22


def _set_col_widths(ws, widths: dict) -> None:
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def _build_analytics_tab(ws) -> None:
    border = _thin_border()
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A4"

    # Row 1 intro banner
    ws["A1"] = "Creatures of Sonaria Trading Log & Analytics — Edit blue cell C5 for Liquid Mush or run CLI sync. See Guide tab."
    ws["A1"].font = _font(italic=True, size=10, color=COLORS["text_muted"])
    ws.row_dimensions[1].height = 20

    # Section 1: Live Account Summary
    _style_section_banner(ws, 3, 5, "1. Live Account Summary")
    ws["A4"] = "Active Stock #:"
    ws["C4"] = "Latest Date:"
    ws["E4"] = "Auto-Synced"
    for col in range(1, 6):
        c = ws.cell(row=4, column=col)
        c.font = _font(bold=(col in (1, 2, 3)), size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
        c.alignment = Alignment(horizontal="center" if col in (2, 4, 5) else "left", vertical="center")

    # Row 5: Liquid Input
    ws["A5"] = "Liquid Balance (Input):"
    ws["C5"] = 0
    ws["E5"] = "EDIT CASH HERE"
    for col in range(1, 6):
        c = ws.cell(row=5, column=col)
        c.font = _font(bold=(col in (1, 3)), size=10)
        c.fill = _fill(COLORS["input_blue"])
        c.border = border
    ws["A5"].alignment = Alignment(horizontal="left", vertical="center")
    ws["C5"].alignment = Alignment(horizontal="right", vertical="center")
    ws["C5"].number_format = "#,##0"
    ws["D5"].alignment = Alignment(horizontal="right", vertical="center")
    ws["D5"].number_format = "0.00%"
    ws["E5"].alignment = Alignment(horizontal="center", vertical="center")

    _style_table_header(ws, 6, ["Account Component", "Count", "Mush Value", "% Share", "Quick View"], {1: "left"})

    summary_rows = [
        (7, "Liquid Mush", 1, "Liquid", "#,##0", "0.00%", False),
        (8, "Stand Selling Items", None, "Active Stand", "#,##0", "0.00%", False),
        (9, "Stand Buy Orders", None, "Locked Mush", "#,##0", "0.00%", False),
        (10, "Held Inventory Species", None, "In Inventory", "#,##0", "0.00%", False),
        (11, "Creature Slots", None, "Owned Slots", "#,##0", "0.00%", False),
        (12, "Ready-to-Trade Mush (Liquid + Stand)", None, "Ready Cash", "#,##0", "0.00%", True),
        (13, "Total Account Net Worth", None, "Total NW", "#,##0", "0.00%", True),
        (14, "All-Time Total Profit", None, "Logged Days", "+#,##0;-#,##0;0", "0.00%", False),
        (15, "Today's Profit", 1, None, "+#,##0;-#,##0;0", "0.00%", False),
        (16, "Peak Net Worth (ATH) | Win Days", None, None, "#,##0", "0.00%", False),
        (17, "Last 7 Logged Days Profit", None, "Last 7 Days", "+#,##0;-#,##0;0", "0.00%", False),
        (18, "Average Daily Profit (Active Days)", None, "Skip 0-days", "+#,##0;-#,##0;0", "0.00%", False),
    ]

    for row_idx, label, b_val, e_val, c_fmt, d_fmt, is_total in summary_rows:
        ws.cell(row=row_idx, column=1, value=label)
        if b_val is not None:
            ws.cell(row=row_idx, column=2, value=b_val)
        if e_val is not None:
            ws.cell(row=row_idx, column=5, value=e_val)
        fill = _fill(COLORS["total_gold"] if row_idx == 13 else (COLORS["zebra"] if is_total else COLORS["white"]))
        for col in range(1, 6):
            c = ws.cell(row=row_idx, column=col)
            c.font = _font(bold=is_total, size=10)
            c.fill = fill
            c.border = border
        ws.cell(row=row_idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=row_idx, column=2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=row_idx, column=2).number_format = "#,##0"
        ws.cell(row=row_idx, column=3).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=row_idx, column=3).number_format = c_fmt
        ws.cell(row=row_idx, column=4).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=row_idx, column=4).number_format = d_fmt
        ws.cell(row=row_idx, column=5).alignment = Alignment(horizontal="center", vertical="center")

    for cell_ref, formula in analytics_live_summary_formulas().items():
        ws[cell_ref] = formula

    # Section 2: Slot Profit Summary
    _style_section_banner(ws, 20, 5, "2. Slot Profit Summary")
    _style_table_header(ws, 21, ["Slot Stat", "Slots", "Mush Value / Profit", "Win / Gain %", "Notes"], {1: "left"})

    sh0, sh1 = SLOTS_HISTORY_START_ROW, SLOTS_HISTORY_MAX_ROW
    slot_stats = [
        (22, "Slots Owned Now", "=Slots!B3", "=Slots!F3", "=IFERROR(C22/$C$13,0)", "Owned", "#,##0"),
        (23, "Total Paid for Owned Slots", "=Slots!B3", "=Slots!D3", "=IFERROR(C23/C22,0)", "Buy Cost", "#,##0"),
        (24, "Current Slot Paper Gain", "=Slots!B3", "=Slots!H3", "=Slots!J3", "Est. Gain", "+#,##0;-#,##0;0"),
        (25, "Past Slots Sold for Mush", f'=COUNTIF(Slots!J{sh0}:J{sh1},"Sold")', f'=SUMIFS(Slots!H{sh0}:H{sh1},Slots!J{sh0}:J{sh1},"Sold")', "=IFERROR(B25/Slots!B22,0)", "Cash Sales", "#,##0"),
        (26, "Past Slots Traded (Swapped)", f'=COUNTIF(Slots!J{sh0}:J{sh1},"Swapped")', f'=SUMIFS(Slots!H{sh0}:H{sh1},Slots!J{sh0}:J{sh1},"Swapped")', "=IFERROR(B26/Slots!B22,0)", "Swaps", "#,##0"),
        (27, "Sold & Traded Slots Buy Cost", "=B25+B26", f'=SUMIFS(Slots!G{sh0}:G{sh1},Slots!J{sh0}:J{sh1},"<>Removed (Uncounted)",Slots!C{sh0}:C{sh1},"<>")', "=IFERROR(C27/Slots!D22,0)", "Paid Cost", "#,##0"),
        (28, "Sold & Traded Total Return", "=B25+B26", "=C25+C26", "=IFERROR(C28/C27,0)", "Got Back", "#,##0"),
        (29, "Profit from Sold & Traded Slots", "=B25+B26", "=Slots!H22", "=IFERROR(C29/C27,0)", "Realized", "+#,##0;-#,##0;0"),
        (30, "Removed Slots (Uncounted)", f'=COUNTIF(Slots!J{sh0}:J{sh1},"Removed (Uncounted)")', f'=SUMIFS(Slots!G{sh0}:G{sh1},Slots!J{sh0}:J{sh1},"Removed (Uncounted)")', "=IFERROR(B30/Slots!B22,0)", "Skipped", "#,##0"),
        (31, f'=IF(COUNT(Slots!I{sh0}:I{sh1})=0,"Best Slot: —","Best Slot: "&INDEX(Slots!C{sh0}:C{sh1},MATCH(C31,Slots!I{sh0}:I{sh1},0)))', f"=IF(COUNT(Slots!I{sh0}:I{sh1})=0,0,1)", f"=IF(COUNT(Slots!I{sh0}:I{sh1})=0,0,MAX(Slots!I{sh0}:I{sh1}))", f"=IF(COUNT(Slots!I{sh0}:I{sh1})=0,0,IFERROR(C31/INDEX(Slots!G{sh0}:G{sh1},MATCH(C31,Slots!I{sh0}:I{sh1},0)),0))", f'=IF(COUNT(Slots!I{sh0}:I{sh1})=0,"—",INDEX(Slots!B{sh0}:B{sh1},MATCH(C31,Slots!I{sh0}:I{sh1},0)))', "+#,##0;-#,##0;0"),
        (32, "Total Slots Ever Held", "=B22+Slots!B22", "=C23+Slots!D22", "=IFERROR(B22/(B22+Slots!B22),0)", "Owned %", "#,##0"),
        (33, "Total Slot Profit (Sold + Owned)", "=B22+B25+B26", "=C24+C29", "=IFERROR(C33/(C23+C27),0)", "Total Gain %", "+#,##0;-#,##0;0"),
    ]
    for r_idx, lbl, f_b, f_c, f_d, f_e, c_fmt in slot_stats:
        ws.cell(row=r_idx, column=1, value=lbl)
        ws.cell(row=r_idx, column=2, value=f_b)
        ws.cell(row=r_idx, column=3, value=f_c)
        ws.cell(row=r_idx, column=4, value=f_d)
        ws.cell(row=r_idx, column=5, value=f_e)
        is_bold = r_idx in (22, 29, 33)
        fill = _fill(COLORS["zebra"] if r_idx == 33 else COLORS["white"])
        for col in range(1, 6):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(bold=is_bold, size=10)
            c.fill = fill
            c.border = border
        ws.cell(row=r_idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r_idx, column=2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=r_idx, column=2).number_format = "#,##0"
        ws.cell(row=r_idx, column=3).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=3).number_format = c_fmt
        ws.cell(row=r_idx, column=4).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=4).number_format = "0.00%"
        ws.cell(row=r_idx, column=5).alignment = Alignment(horizontal="center", vertical="center")

    # Section 3: Items on Stand Right Now (populated sorted on sync; Excel-safe formulas)
    _style_section_banner(ws, 36, 5, '="3. Items on Stand Right Now ("&B4&")"')
    _style_table_header(ws, 37, ["Item / Species", "Quantity", "Price Each (Mush)", "Total Value", "% of Account"], {1: "left"})
    for r_idx in range(ANALYTICS_STAND_START_ROW, ANALYTICS_STAND_END_ROW + 1):
        ws.cell(row=r_idx, column=4, value=f'=IF(A{r_idx}="","",B{r_idx}*C{r_idx})')
        ws.cell(row=r_idx, column=5, value=f'=IF(A{r_idx}="","",IFERROR(D{r_idx}/$C$13,0))')
        for col in range(1, 6):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10)
            c.fill = _fill(COLORS["white"])
            c.border = border
        ws.cell(row=r_idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r_idx, column=2).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=2).number_format = "#,##0"
        ws.cell(row=r_idx, column=3).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=3).number_format = "#,##0"
        ws.cell(row=r_idx, column=4).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=4).number_format = "#,##0"
        ws.cell(row=r_idx, column=5).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=5).number_format = "0.00%"

    tot_stand_row = ANALYTICS_STAND_END_ROW + 1  # Row 61
    ws.cell(row=tot_stand_row, column=1, value="Total Stand Selling Value")
    ws.cell(row=tot_stand_row, column=2, value=f"=SUM(B{ANALYTICS_STAND_START_ROW}:B{ANALYTICS_STAND_END_ROW})")
    ws.cell(row=tot_stand_row, column=4, value=f"=SUM(D{ANALYTICS_STAND_START_ROW}:D{ANALYTICS_STAND_END_ROW})")
    ws.cell(row=tot_stand_row, column=5, value=f"=SUM(E{ANALYTICS_STAND_START_ROW}:E{ANALYTICS_STAND_END_ROW})")
    for col in range(1, 6):
        c = ws.cell(row=tot_stand_row, column=col)
        c.font = _font(bold=True, size=10)
        c.fill = _fill(COLORS["total_gold"])
        c.border = border
    ws.cell(row=tot_stand_row, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=tot_stand_row, column=2).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_stand_row, column=2).number_format = "#,##0"
    ws.cell(row=tot_stand_row, column=4).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_stand_row, column=4).number_format = "#,##0"
    ws.cell(row=tot_stand_row, column=5).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_stand_row, column=5).number_format = "0.00%"

    # Section 4: Decoupled Daily Average Breakdown (11 rows: 65..75, Total Row 76)
    e0, e1 = ANALYTICS_EOD_START_ROW, ANALYTICS_EOD_MAX_ROW
    _style_section_banner(ws, 63, 5, f'="4. Daily Average Breakdown ("&COUNT(B{e0}:B{e1})&" Days) — Decoupled"')
    _style_table_header(ws, 64, ["Item / Category", "Average Daily Mush", "Average Share %", "Visual Scale", "Notes"], {1: "left"})

    tot_bd_row = ANALYTICS_BREAKDOWN_END_ROW + 1  # Row 76
    notes_by_cat = {
        "Full Mission Unlock Tokens": "Decoupled from Other",
        "Held Inventory": "Decoupled from Other",
        "Other (Materials, Plushies, Species & Misc)": "Residual stand items",
    }
    for offset, (cat_label, helper_col) in enumerate(BREAKDOWN_CATEGORIES):
        r_idx = ANALYTICS_BREAKDOWN_START_ROW + offset
        ws.cell(row=r_idx, column=1, value=cat_label)
        ws.cell(row=r_idx, column=2, value=f"=IF(COUNT({helper_col}{e0}:{helper_col}{e1})=0,0,ROUND(AVERAGE({helper_col}{e0}:{helper_col}{e1}),0))")
        ws.cell(row=r_idx, column=3, value=f"=IFERROR(B{r_idx}/$B${tot_bd_row},0)")
        ws.cell(
            row=r_idx,
            column=4,
            value=f'=IF(MAX($B${ANALYTICS_BREAKDOWN_START_ROW}:$B${ANALYTICS_BREAKDOWN_END_ROW})=0,"",REPT("|",ROUND(B{r_idx}/MAX($B${ANALYTICS_BREAKDOWN_START_ROW}:$B${ANALYTICS_BREAKDOWN_END_ROW})*24,0)))',
        )
        ws.cell(row=r_idx, column=5, value=notes_by_cat.get(cat_label, ""))
        for col in range(1, 6):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10, color=COLORS["navy_header"] if col == 4 else COLORS["text_dark"])
            c.fill = _fill(COLORS["white"])
            c.border = border
        ws.cell(row=r_idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r_idx, column=2).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=2).number_format = "#,##0"
        ws.cell(row=r_idx, column=3).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=3).number_format = "0.00%"
        ws.cell(row=r_idx, column=4).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r_idx, column=5).alignment = Alignment(horizontal="left", vertical="center")

    ws.cell(row=tot_bd_row, column=1, value="Total Daily Average")
    ws.cell(row=tot_bd_row, column=2, value=f"=SUM(B{ANALYTICS_BREAKDOWN_START_ROW}:B{ANALYTICS_BREAKDOWN_END_ROW})")
    ws.cell(row=tot_bd_row, column=3, value=f"=SUM(C{ANALYTICS_BREAKDOWN_START_ROW}:C{ANALYTICS_BREAKDOWN_END_ROW})")
    for col in range(1, 6):
        c = ws.cell(row=tot_bd_row, column=col)
        c.font = _font(bold=True, size=10)
        c.fill = _fill(COLORS["total_gold"])
        c.border = border
    ws.cell(row=tot_bd_row, column=1).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=tot_bd_row, column=2).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_bd_row, column=2).number_format = "#,##0"
    ws.cell(row=tot_bd_row, column=3).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(row=tot_bd_row, column=3).number_format = "0.00%"

    # Section 5: Daily End-of-Day Profit History (Header row 84, data starts row 85)
    _style_section_banner(ws, 82, 8, "5. Daily End-of-Day Profit History")
    ws["A83"] = "Total Days:"
    ws["B83"] = f"=COUNT(B{e0}:B{e1})"
    ws["C83"] = "Peak Net Worth:"
    ws["D83"] = f"=IF(COUNT(B{e0}:B{e1})=0,0,MAX(B{e0}:B{e1}))"
    ws["E83"] = "All-Time Profit:"
    ws["F83"] = f"=SUM(D{e0}:D{e1})"
    for col in range(1, 9):
        c = ws.cell(row=83, column=col)
        c.font = _font(bold=(col in (1, 2, 3, 4, 5, 6)), size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
    ws["B83"].number_format = "#,##0"
    ws["D83"].number_format = "#,##0"
    ws["F83"].number_format = "+#,##0;-#,##0;0"

    _style_table_header(
        ws,
        ANALYTICS_EOD_HEADER_ROW,
        [
            "Date",
            "EOD Total (Full Net Worth)",
            "EOD Total (Excl. Slots)",
            "Daily Profit",
            "Daily Growth %",
            "Cumulative Profit",
            "Running Peak (ATH)",
            "Drawdown %",
        ],
    )

    # Hidden/off-to-right daily category snapshot headers in AA84:AK84
    for offset, (cat_label, helper_col) in enumerate(BREAKDOWN_CATEGORIES):
        col_idx = 27 + offset  # AA = 27
        c = ws.cell(row=ANALYTICS_EOD_HEADER_ROW, column=col_idx, value=f"Daily {cat_label}")
        c.font = _font(bold=True, size=9, color=COLORS["text_muted"])
        c.fill = _fill(COLORS["slate_subheader"])
        ws.column_dimensions[helper_col].hidden = True

    _set_col_widths(ws, {
        "A": 40,
        "B": 18,
        "C": 20,
        "D": 18,
        "E": 22,
        "F": 18,
        "G": 18,
        "H": 15,
    })

    # Native Excel + Google Sheets Charts (placed cleanly in G3:N58, zero overlap)
    alloc_chart = BarChart()
    alloc_chart.type = "col"
    alloc_chart.style = 10
    alloc_chart.title = "Live Portfolio Allocation (Mush)"
    alloc_chart.y_axis.title = "Mush"
    alloc_chart.legend = None
    alloc_chart.width = 16
    alloc_chart.height = 9.5
    data_ref = Reference(ws, min_col=3, min_row=6, max_row=11)
    cats_ref = Reference(ws, min_col=1, min_row=7, max_row=11)
    alloc_chart.add_data(data_ref, titles_from_data=True)
    alloc_chart.set_categories(cats_ref)
    ws.add_chart(alloc_chart, "G3")

    bd_chart = BarChart()
    bd_chart.type = "bar"
    bd_chart.style = 10
    bd_chart.title = "Daily Average Breakdown (Decoupled)"
    bd_chart.x_axis.title = "Avg Daily Mush"
    bd_chart.legend = None
    bd_chart.width = 16
    bd_chart.height = 11.0
    bd_data = Reference(ws, min_col=2, min_row=64, max_row=ANALYTICS_BREAKDOWN_END_ROW)
    bd_cats = Reference(ws, min_col=1, min_row=ANALYTICS_BREAKDOWN_START_ROW, max_row=ANALYTICS_BREAKDOWN_END_ROW)
    bd_chart.add_data(bd_data, titles_from_data=True)
    bd_chart.set_categories(bd_cats)
    ws.add_chart(bd_chart, "G22")

    nw_chart = LineChart()
    nw_chart.style = 10
    nw_chart.title = "Net Worth Growth (EOD History)"
    nw_chart.y_axis.title = "Mush"
    nw_chart.x_axis.title = "Date"
    nw_chart.width = 16
    nw_chart.height = 10.0
    nw_data = Reference(ws, min_col=2, max_col=3, min_row=ANALYTICS_EOD_HEADER_ROW, max_row=ANALYTICS_EOD_START_ROW + 30)
    nw_cats = Reference(ws, min_col=1, min_row=ANALYTICS_EOD_START_ROW, max_row=ANALYTICS_EOD_START_ROW + 30)
    nw_chart.add_data(nw_data, titles_from_data=True)
    nw_chart.set_categories(nw_cats)
    ws.add_chart(nw_chart, "G45")


def _build_trading_log_tab(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A3"
    _style_section_banner(ws, 1, 10, "Trading Log — Chronological Stand Check-Ins & Net Worth History")
    _style_table_header(
        ws,
        2,
        [
            "Date",
            "Time",
            "Stock #",
            "Max Growth",
            "Partial Growth",
            "Revive",
            "Other Items & Balances",
            "Net Worth",
            "Stock Profit",
            "Growth %",
        ],
        {7: "left"},
    )
    _set_col_widths(ws, {
        "A": 13,
        "B": 11,
        "C": 12,
        "D": 15,
        "E": 15,
        "F": 15,
        "G": 58,
        "H": 16,
        "I": 15,
        "J": 12,
    })


def _build_stand_sell_log_tab(ws) -> None:
    border = _thin_border()
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A5"
    _style_section_banner(ws, 1, 7, "Stand Sell Log — Itemized Active Stand Inventory Per Stock")

    ws["A3"] = "Total Logged Rows:"
    ws["B3"] = "=COUNTA(D5:D20000)"
    ws["C3"] = "Active Stock:"
    ws["D3"] = "=Analytics!B4"
    ws["E3"] = "Active Stand Value:"
    ws["F3"] = "=SUMIFS(G5:G20000,C5:C20000,D3)"
    for col in range(1, 8):
        c = ws.cell(row=3, column=col)
        c.font = _font(bold=(col in (1, 2, 3, 4, 5, 6)), size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
    ws["B3"].number_format = "#,##0"
    ws["F3"].number_format = "#,##0"

    _style_table_header(
        ws,
        4,
        ["Date", "Time", "Stock #", "Item Name", "Quantity", "Price Each", "Total Value"],
        {4: "left"},
    )
    _set_col_widths(ws, {"A": 13, "B": 11, "C": 12, "D": 28, "E": 13, "F": 14, "G": 16})


def _build_buy_orders_inv_tab(ws) -> None:
    border = _thin_border()
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A5"

    # Section 1: Held Inventory
    _style_section_banner(ws, 1, 7, "1. Held Inventory (Off-Stand Species, Materials & Plushies)")
    ws["A3"] = "Held Items:"
    ws["B3"] = f"=COUNTA(A{HELD_INV_START_ROW}:A{HELD_INV_END_ROW})"
    ws["C3"] = "Total Qty:"
    ws["D3"] = f"=SUM(B{HELD_INV_START_ROW}:B{HELD_INV_END_ROW})"
    ws["E3"] = "Total Value:"
    ws["F3"] = f"=SUM(D{HELD_INV_START_ROW}:D{HELD_INV_END_ROW})"
    for col in range(1, 8):
        c = ws.cell(row=3, column=col)
        c.font = _font(bold=(col in (1, 2, 3, 4, 5, 6)), size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
    ws["B3"].number_format = "#,##0"
    ws["D3"].number_format = "#,##0"
    ws["F3"].number_format = "#,##0"

    _style_table_header(
        ws,
        4,
        ["Species / Item", "Quantity", "Est. Price Each (Mush)", "Total Value", "Notes"],
        {1: "left", 5: "left"},
    )
    for r_idx in range(HELD_INV_START_ROW, HELD_INV_END_ROW + 1):
        ws.cell(row=r_idx, column=4, value=held_inv_total_formula(r_idx))
        for col in range(1, 6):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10)
            c.fill = _fill(COLORS["white"])
            c.border = border
        ws.cell(row=r_idx, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r_idx, column=2).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=2).number_format = "#,##0"
        ws.cell(row=r_idx, column=3).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=3).number_format = "#,##0"
        ws.cell(row=r_idx, column=4).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(row=r_idx, column=4).number_format = "#,##0"
        ws.cell(row=r_idx, column=5).alignment = Alignment(horizontal="left", vertical="center")

    # Section 2: Stand Buy Orders Log
    _style_section_banner(ws, 20, 7, "2. Stand Buy Orders Log (Locked Mush Per Stock)")
    _style_table_header(
        ws,
        21,
        ["Date", "Time", "Stock #", "Item Name", "Quantity", "Bid Price", "Locked Mush"],
        {4: "left"},
    )
    for r_idx in range(BUY_ORDERS_START_ROW, BUY_ORDERS_START_ROW + 20):
        ws.cell(row=r_idx, column=7, value=buy_order_total_formula(r_idx))
        for col in range(1, 8):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10)
            c.border = border
        ws.cell(row=r_idx, column=7).number_format = "#,##0"

    _set_col_widths(ws, {"A": 24, "B": 13, "C": 20, "D": 24, "E": 34, "F": 16, "G": 16})


def _build_slots_tab(ws) -> None:
    border = _thin_border()
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A6"

    # Section 1: Owned Creature Slots
    _style_section_banner(ws, 1, 10, "1. Owned Creature Slots (Active Portfolio)")
    ws["A3"] = "Active Slots:"
    ws["B3"] = f"=COUNTA(A{SLOTS_OWNED_START_ROW}:A{SLOTS_OWNED_END_ROW})"
    ws["C3"] = "Total Buy Cost:"
    ws["D3"] = f"=SUM(H{SLOTS_OWNED_START_ROW}:H{SLOTS_OWNED_END_ROW})"
    ws["E3"] = "Total Value:"
    ws["F3"] = f"=SUM(I{SLOTS_OWNED_START_ROW}:I{SLOTS_OWNED_END_ROW})"
    ws["G3"] = "Paper Gain:"
    ws["H3"] = f"=SUM(J{SLOTS_OWNED_START_ROW}:J{SLOTS_OWNED_END_ROW})"
    ws["I3"] = "Gain %:"
    ws["J3"] = "=IFERROR(H3/D3,0)"
    for col in range(1, 11):
        c = ws.cell(row=3, column=col)
        c.font = _font(bold=True, size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
    ws["B3"].number_format = "#,##0"
    ws["D3"].number_format = "#,##0"
    ws["F3"].number_format = "#,##0"
    ws["H3"].number_format = "+#,##0;-#,##0;0"
    ws["J3"].number_format = "0.00%"

    _style_table_header(
        ws,
        5,
        [
            "Species",
            "Mutation 1",
            "Mutation 2",
            "Mutation 3",
            "Trait 1",
            "Trait 2",
            "Veneration",
            "Buy Cost",
            "Current Value",
            "Paper Gain",
        ],
        {1: "left"},
    )
    for r_idx in range(SLOTS_OWNED_START_ROW, SLOTS_OWNED_END_ROW + 1):
        ws.cell(row=r_idx, column=10, value=slot_owned_gain_formula(r_idx))
        for col in range(1, 11):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10)
            c.fill = _fill(COLORS["white"])
            c.border = border
            c.alignment = Alignment(horizontal="left" if col == 1 else ("right" if col >= 8 else "center"), vertical="center")
        ws.cell(row=r_idx, column=8).number_format = "#,##0"
        ws.cell(row=r_idx, column=9).number_format = "#,##0"
        ws.cell(row=r_idx, column=10).number_format = "+#,##0;-#,##0;0"

    # Section 2: Past Sold & Traded History
    sh0, sh1 = SLOTS_HISTORY_START_ROW, SLOTS_HISTORY_MAX_ROW
    _style_section_banner(ws, 21, 10, "2. Past Sold & Traded Slot History")
    ws["A22"] = "Past Slots:"
    ws["B22"] = f"=COUNTA(C{sh0}:C{sh1})"
    ws["C22"] = "Total Buy Cost:"
    ws["D22"] = f"=SUM(G{sh0}:G{sh1})"
    ws["E22"] = "Total Sold Price:"
    ws["F22"] = f"=SUM(H{sh0}:H{sh1})"
    ws["G22"] = "Sold/Traded Profit:"
    ws["H22"] = f'=SUMIFS(I{sh0}:I{sh1},J{sh0}:J{sh1},"<>Removed (Uncounted)",C{sh0}:C{sh1},"<>")'
    ws["I22"] = "Win / BE %:"
    ws["J22"] = f'=IFERROR(COUNTIFS(I{sh0}:I{sh1},">=0",J{sh0}:J{sh1},"<>Removed (Uncounted)",C{sh0}:C{sh1},"<>")/COUNTIFS(J{sh0}:J{sh1},"<>Removed (Uncounted)",C{sh0}:C{sh1},"<>"),0)'
    for col in range(1, 11):
        c = ws.cell(row=22, column=col)
        c.font = _font(bold=True, size=10)
        c.fill = _fill(COLORS["zebra"])
        c.border = border
    ws["B22"].number_format = "#,##0"
    ws["D22"].number_format = "#,##0"
    ws["F22"].number_format = "#,##0"
    ws["H22"].number_format = "+#,##0;-#,##0;0"
    ws["J22"].number_format = "0.00%"

    _style_table_header(
        ws,
        24,
        [
            "Date",
            "Stock #",
            "Species",
            "Mutations",
            "Traits",
            "Veneration",
            "Buy Cost",
            "Sold / Swap Value",
            "Realized Profit",
            "Status",
        ],
        {3: "left", 4: "left"},
    )
    for r_idx in range(sh0, sh0 + 40):
        ws.cell(row=r_idx, column=9, value=slot_history_profit_formula(r_idx))
        for col in range(1, 11):
            c = ws.cell(row=r_idx, column=col)
            c.font = _font(size=10)
            c.border = border
        ws.cell(row=r_idx, column=7).number_format = "#,##0"
        ws.cell(row=r_idx, column=8).number_format = "#,##0"
        ws.cell(row=r_idx, column=9).number_format = "+#,##0;-#,##0;0"

    _set_col_widths(ws, {
        "A": 18,
        "B": 13,
        "C": 16,
        "D": 24,
        "E": 16,
        "F": 12,
        "G": 14,
        "H": 16,
        "I": 16,
        "J": 18,
    })


def _build_item_totals_tab(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A4"
    _style_section_banner(ws, 1, 6, "Item Totals — All Unique Stand Items Tracked Across Stocks")
    ws["A2"] = "Auto-updated on each sync. All values use Excel + Google Sheets universal formulas."
    ws["A2"].font = _font(italic=True, size=10, color=COLORS["text_muted"])
    _style_table_header(
        ws,
        3,
        [
            "Item Name",
            "Stocks Listed",
            "Latest Qty",
            "Latest Price",
            "Latest Value",
            "Historical Avg Price",
        ],
        {1: "left"},
    )
    _set_col_widths(ws, {"A": 28, "B": 15, "C": 14, "D": 15, "E": 18, "F": 20})


def _build_guide_tab(ws) -> None:
    ws.views.sheetView[0].showGridLines = True
    _style_section_banner(ws, 1, 3, "Creatures of Sonaria Trading Log — Quick Start Guide")
    _style_table_header(ws, 2, ["Topic", "How It Works", "Notes / CLI Command"], {1: "left", 2: "left", 3: "left"})

    rows = [
        ("1. Universal Compatibility", "100% standard Excel + Google Sheets formulas (SUMIFS, COUNTIFS, INDEX/MATCH, AVERAGEIF).", "Zero #NAME? errors when opening in Excel, LibreOffice, or Google Sheets."),
        ("2. Blue Input Cell", "Analytics!C5 holds your live Liquid Mush balance.", "Updated automatically by `sync` and `liquid` commands, or editable manually."),
        ("3. Stand Check-In Sync", "Upload stand screenshots to Claude or run one CLI command.", "python3 scripts/tracker.py --xlsx my_log.xlsx sync --liquid 5000000 --item 'Revive=100@2100' --apply"),
        ("4. Midnight Date Rollover", "First sync on a new calendar date freezes yesterday's EOD Net Worth and starts today's live row.", "Handled automatically in Analytics Section 5 (Row 85+)."),
        ("5. Decoupled Breakdown", "Analytics Section 4 splits Full Mission Unlock Tokens and Held Inventory out of Other.", "Powered by hidden daily snapshot columns AA:AK on Analytics."),
        ("6. Creature Slots", "Tracks owned slots (Slots!A6:J20) and sold/swapped history (Slots!A25:J500) with Win/BE %.", "python3 scripts/tracker.py --xlsx my_log.xlsx slot buy --species Turrim --buy 650000 --value 1200000 ..."),
        ("7. Held Inventory", "Tracks off-stand high-value species/materials (Buy Orders & Inv!A5:E18).", "python3 scripts/tracker.py --xlsx my_log.xlsx inv add --name Luminosity --qty 1 --price 800000"),
        ("8. Google Sheets Sync", "Optional live cloud sync using gspread + Google Service Account or OAuth.", "Pass --gsheet <SPREADSHEET_ID> instead of --xlsx <FILE>."),
        ("9. Formula Audit", "Scans every tab for #REF!, #VALUE!, #N/A, #DIV/0!, #NAME?, #ERROR!.", "python3 scripts/tracker.py --xlsx my_log.xlsx audit"),
        ("10. Formula Protection", "Never overwrite formula columns manually: Slots Col J/I, Buy Orders Col D/G, Stand Sell Col G.", "Always use the CLI subcommands or edit only white/blue input columns."),
        ("11. Manual Fill (Step 1)", "Type Liquid Mush in Analytics!C5, add stand rows in Stand Sell Log!A5:F, copy Col G formula down.", "Example: 2026-01-01 | 10:00:00 | Stock 1 | Revive Token | 800 | 2200"),
        ("12. Manual Fill (Step 2)", "Add summary row in Trading Log!A3:H (H = =Analytics!$C$13) and copy live stand items to Analytics!A38:C60.", "Before Stock 2, Paste Values Only on Stock 1 Col H so history stays frozen."),
        ("13. Manual Fill (Slots)", "Owned slots go in Slots!A6:I20 (leave Col J formula). When sold, copy to Slots!A25:H + J ('Sold'), clear A:I.", "Example Sold Row: 2026-01-04 | Stock 4 | Turrim | Shimmer, Glowtail | Weight, Health | Ven 5 | 600000 | 950000 | (auto) | Sold"),
        ("14. Manual Fill (New Day)", "On a new date, Paste Values Only on yesterday's Analytics!B85:C85, then add today's row with =C13 and =C13-Slots!F3.", "See MANUAL_GUIDE.md and templates/trading_log_demo.xlsx for full worked examples."),
    ]
    border = _thin_border()
    for idx, (topic, desc, note) in enumerate(rows, start=3):
        ws.cell(row=idx, column=1, value=topic).font = _font(bold=True, size=10)
        ws.cell(row=idx, column=2, value=desc).font = _font(size=10)
        ws.cell(row=idx, column=3, value=note).font = _font(size=10, color=COLORS["text_muted"])
        for col in range(1, 4):
            c = ws.cell(row=idx, column=col)
            c.border = border
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[idx].height = 28

    _set_col_widths(ws, {"A": 26, "B": 56, "C": 68})


def create_blank_workbook(output_path: str) -> Path:
    """Create a fresh, blank 7-tab Excel/Google Sheets compatible workbook."""
    wb = openpyxl.Workbook()
    default_ws = wb.active
    default_ws.title = TABS[0]
    for tab_name in TABS[1:]:
        wb.create_sheet(title=tab_name)

    _build_analytics_tab(wb["Analytics"])
    _build_trading_log_tab(wb["Trading Log"])
    _build_stand_sell_log_tab(wb["Stand Sell Log"])
    _build_buy_orders_inv_tab(wb["Buy Orders & Inv"])
    _build_slots_tab(wb["Slots"])
    _build_item_totals_tab(wb["Item Totals"])
    _build_guide_tab(wb["Guide"])

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out
