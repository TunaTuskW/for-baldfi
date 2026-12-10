"""Unified Trading Log business logic for both Excel (.xlsx) and Google Sheets backends."""

import re
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

from .formulas import (
    build_trading_log_summary_cells,
    buy_order_total_formula,
    compute_category_breakdown,
    eod_row_formulas,
    item_totals_row_formulas,
    stand_sell_total_formula,
    trading_log_row_formulas,
)
from .schema import (
    ANALYTICS_EOD_MAX_ROW,
    ANALYTICS_EOD_START_ROW,
    ANALYTICS_LIQUID_CELL,
    ANALYTICS_STAND_END_ROW,
    ANALYTICS_STAND_START_ROW,
    BUY_ORDERS_MAX_ROW,
    BUY_ORDERS_START_ROW,
    HELD_INV_END_ROW,
    HELD_INV_START_ROW,
    ITEM_TOTALS_START_ROW,
    SLOTS_HISTORY_MAX_ROW,
    SLOTS_HISTORY_START_ROW,
    SLOTS_OWNED_END_ROW,
    SLOTS_OWNED_START_ROW,
    STAND_SELL_MAX_ROW,
    STAND_SELL_START_ROW,
    TRADING_LOG_MAX_ROW,
    TRADING_LOG_START_ROW,
    normalize_item_name,
    parse_number,
)


def _read_owned_slots(backend) -> List[Dict[str, Any]]:
    rows = backend.read_rows("Slots", SLOTS_OWNED_START_ROW, SLOTS_OWNED_END_ROW, 1, 9, formula=False)
    slots = []
    for idx, r in enumerate(rows):
        species = str(r[0]).strip() if r[0] is not None else ""
        if not species:
            continue
        slots.append({
            "row": SLOTS_OWNED_START_ROW + idx,
            "species": species,
            "mut1": str(r[1] or "None").strip(),
            "mut2": str(r[2] or "None").strip(),
            "mut3": str(r[3] or "None").strip(),
            "trait1": str(r[4] or "None").strip(),
            "trait2": str(r[5] or "None").strip(),
            "ven": str(r[6] or "Ven 5").strip(),
            "buy_cost": parse_number(r[7]),
            "value": parse_number(r[8]),
        })
    return slots


def _read_held_inventory(backend) -> List[Dict[str, Any]]:
    rows = backend.read_rows("Buy Orders & Inv", HELD_INV_START_ROW, HELD_INV_END_ROW, 1, 5, formula=False)
    items = []
    for idx, r in enumerate(rows):
        name = str(r[0]).strip() if r[0] is not None else ""
        if not name:
            continue
        qty = parse_number(r[1])
        price = parse_number(r[2])
        items.append({
            "row": HELD_INV_START_ROW + idx,
            "name": name,
            "qty": qty,
            "price": price,
            "total": qty * price,
            "notes": str(r[4] or "").strip(),
        })
    return items


def _read_preflight(backend) -> Dict[str, Any]:
    """Read current portfolio state from any backend starting safely from Row 1."""
    liquid_val = parse_number(backend.read_cell("Analytics", ANALYTICS_LIQUID_CELL, formula=False))
    owned_slots = _read_owned_slots(backend)
    slots_val = sum(s["value"] for s in owned_slots)
    held_inv = _read_held_inventory(backend)
    held_inv_val = sum(i["total"] for i in held_inv)

    # Trading Log populated rows
    tl_rows = backend.read_rows("Trading Log", TRADING_LOG_START_ROW, TRADING_LOG_MAX_ROW, 1, 8, formula=False)
    tl_fml_rows = backend.read_rows("Trading Log", TRADING_LOG_START_ROW, TRADING_LOG_MAX_ROW, 8, 8, formula=True)
    last_tl_row = TRADING_LOG_START_ROW - 1
    last_stock_num = 0
    prev_tl_h_is_formula = False
    for idx, r in enumerate(tl_rows):
        label = str(r[2]).strip() if len(r) >= 3 and r[2] is not None else ""
        if not label:
            continue
        last_tl_row = TRADING_LOG_START_ROW + idx
        m = re.search(r"Stock\s+(\d+)", label)
        if m:
            last_stock_num = int(m.group(1))
        fml_cell = tl_fml_rows[idx][0] if idx < len(tl_fml_rows) and tl_fml_rows[idx] else ""
        prev_tl_h_is_formula = isinstance(fml_cell, str) and fml_cell.startswith("=")

    # Stand Sell Log populated rows + previous stock items
    ssl_rows = backend.read_rows("Stand Sell Log", STAND_SELL_START_ROW, STAND_SELL_MAX_ROW, 1, 6, formula=False)
    last_ssl_row = STAND_SELL_START_ROW - 1
    last_stock_label = f"Stock {last_stock_num}" if last_stock_num > 0 else ""
    prev_items: Dict[str, Tuple[int, int]] = {}
    prev_stand_total = 0
    for idx, r in enumerate(ssl_rows):
        item_name = str(r[3]).strip() if len(r) >= 4 and r[3] is not None else ""
        if not item_name:
            continue
        last_ssl_row = STAND_SELL_START_ROW + idx
        if last_stock_label and str(r[2] or "").strip() == last_stock_label:
            q = parse_number(r[4])
            p = parse_number(r[5])
            prev_items[item_name] = (q, p)
            prev_stand_total += q * p

    # Buy Orders for previous stock
    bo_rows = backend.read_rows("Buy Orders & Inv", BUY_ORDERS_START_ROW, BUY_ORDERS_MAX_ROW, 1, 6, formula=False)
    last_bo_row = BUY_ORDERS_START_ROW - 1
    prev_bo_val = 0
    for idx, r in enumerate(bo_rows):
        item_name = str(r[3]).strip() if len(r) >= 4 and r[3] is not None else ""
        if not item_name:
            continue
        last_bo_row = BUY_ORDERS_START_ROW + idx
        if last_stock_label and str(r[2] or "").strip() == last_stock_label:
            prev_bo_val += parse_number(r[4]) * parse_number(r[5])

    prev_nw = liquid_val + prev_stand_total + prev_bo_val + held_inv_val + slots_val if last_stock_num > 0 else 0
    prev_ex_slots = prev_nw - slots_val

    # Analytics EOD rows
    eod_rows = backend.read_rows("Analytics", ANALYTICS_EOD_START_ROW, ANALYTICS_EOD_MAX_ROW, 1, 3, formula=False)
    eod_fml_rows = backend.read_rows("Analytics", ANALYTICS_EOD_START_ROW, ANALYTICS_EOD_MAX_ROW, 2, 3, formula=True)
    last_eod_row = ANALYTICS_EOD_START_ROW - 1
    last_eod_date = ""
    last_eod_is_formula = False
    for idx, r in enumerate(eod_rows):
        d = str(r[0]).strip() if r and r[0] is not None else ""
        if not d:
            continue
        last_eod_row = ANALYTICS_EOD_START_ROW + idx
        last_eod_date = d[:10]
        fml_b = eod_fml_rows[idx][0] if idx < len(eod_fml_rows) and eod_fml_rows[idx] else ""
        last_eod_is_formula = isinstance(fml_b, str) and fml_b.startswith("=")

    return {
        "prev_liquid": liquid_val,
        "owned_slots": owned_slots,
        "slots_val": slots_val,
        "held_inv": held_inv,
        "held_inv_val": held_inv_val,
        "prev_stand_total": prev_stand_total,
        "prev_bo_val": prev_bo_val,
        "prev_nw": prev_nw,
        "prev_ex_slots": prev_ex_slots,
        "last_tl_row": last_tl_row,
        "last_stock_num": last_stock_num,
        "prev_tl_h_is_formula": prev_tl_h_is_formula,
        "last_ssl_row": last_ssl_row,
        "last_bo_row": last_bo_row,
        "prev_items": prev_items,
        "last_eod_row": last_eod_row,
        "last_eod_date": last_eod_date,
        "last_eod_is_formula": last_eod_is_formula,
    }


def _update_item_totals(backend, new_item_names: List[str]) -> None:
    existing_rows = backend.read_rows("Item Totals", ITEM_TOTALS_START_ROW, 500, 1, 1, formula=False)
    existing = []
    for r in existing_rows:
        if r and r[0]:
            existing.append(str(r[0]).strip())
    existing_set = set(existing)
    next_row = ITEM_TOTALS_START_ROW + len(existing)

    for name in new_item_names:
        if name not in existing_set:
            row_vals = item_totals_row_formulas(next_row, name)
            backend.write_row(
                "Item Totals",
                next_row,
                1,
                row_vals,
                formats={2: "#,##0", 3: "#,##0", 4: "#,##0", 5: "#,##0", 6: "#,##0"},
                aligns={1: "left", 2: "center", 3: "right", 4: "right", 5: "right", 6: "right"},
            )
            existing_set.add(name)
            next_row += 1


def sync_stock(
    backend,
    liquid: int,
    items: List[Tuple[str, int, int]],
    buy_orders: Optional[List[Tuple[str, int, int]]] = None,
    timestamp: Optional[str] = None,
    stock_num: Optional[int] = None,
    apply: bool = False,
) -> Dict[str, Any]:
    """Perform an atomic stand check-in sync (preview with apply=False, write with apply=True)."""
    if not items:
        raise ValueError("At least one stand item is required.")
    buy_orders = buy_orders or []

    dt = datetime.strptime(timestamp, "%Y-%m-%d %H:%M:%S") if timestamp else datetime.now()
    date_s = dt.strftime("%Y-%m-%d")
    time_s = dt.strftime("%H:%M:%S")

    state = _read_preflight(backend)
    next_stock = stock_num if stock_num is not None else state["last_stock_num"] + 1
    stock_label = f"Stock {next_stock}"

    stand_total = sum(q * p for _, q, p in items)
    buy_orders_val = sum(q * p for _, q, p in buy_orders)
    expected_nw = liquid + stand_total + buy_orders_val + state["held_inv_val"] + state["slots_val"]
    profit_delta = expected_nw - state["prev_nw"] if state["last_stock_num"] > 0 else 0
    profit_pct = (profit_delta / state["prev_nw"] * 100.0) if state["prev_nw"] > 0 else 0.0

    new_tl_row = state["last_tl_row"] + 1
    new_ssl_start = state["last_ssl_row"] + 1
    new_ssl_end = new_ssl_start + len(items) - 1
    new_bo_start = state["last_bo_row"] + 1

    is_first_day = state["last_eod_row"] < ANALYTICS_EOD_START_ROW
    date_rolled = is_first_day or (date_s > state["last_eod_date"])
    target_eod_row = (state["last_eod_row"] + 1) if date_rolled else state["last_eod_row"]

    breakdown_vals = compute_category_breakdown(
        liquid=liquid,
        slots_val=state["slots_val"],
        items=items,
        buy_orders_val=buy_orders_val,
        held_inv_val=state["held_inv_val"],
    )

    summary: Dict[str, Any] = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "stock": stock_label,
        "timestamp": f"{date_s} {time_s}",
        "date_rollover": date_rolled,
        "target_rows": {
            "Trading Log": new_tl_row,
            "Stand Sell Log": f"{new_ssl_start}-{new_ssl_end}",
            "Analytics EOD": target_eod_row,
        },
        "metrics": {
            "liquid": liquid,
            "liquid_delta": liquid - state["prev_liquid"] if state["last_stock_num"] > 0 else 0,
            "stand_total": stand_total,
            "buy_orders": buy_orders_val,
            "held_inventory": state["held_inv_val"],
            "slots": state["slots_val"],
            "ready_to_trade": liquid + stand_total + buy_orders_val,
            "net_worth": expected_nw,
            "prev_net_worth": state["prev_nw"],
            "profit_delta": profit_delta,
            "profit_pct": round(profit_pct, 2),
        },
        "items": [
            {
                "name": name,
                "qty": qty,
                "price": price,
                "subtotal": qty * price,
                "prev_qty": state["prev_items"].get(name, (0, 0))[0],
                "prev_price": state["prev_items"].get(name, (0, 0))[1],
                "qty_delta": qty - state["prev_items"].get(name, (0, 0))[0],
            }
            for name, qty, price in items
        ],
    }

    if not apply:
        return summary

    # 1. Update Liquid Mush (Analytics!C5)
    backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, liquid, num_format="#,##0", align="right", bold=True)

    # 2. Update Analytics Section 3 (Live Stand Items sorted by Total Value desc)
    sorted_items = sorted(items, key=lambda x: x[1] * x[2], reverse=True)
    max_stand_slots = ANALYTICS_STAND_END_ROW - ANALYTICS_STAND_START_ROW + 1
    backend.clear_range("Analytics", ANALYTICS_STAND_START_ROW, ANALYTICS_STAND_END_ROW, 1, 3)
    for idx, (name, qty, price) in enumerate(sorted_items[:max_stand_slots]):
        r_idx = ANALYTICS_STAND_START_ROW + idx
        backend.write_row(
            "Analytics",
            r_idx,
            1,
            [name, qty, price],
            formats={2: "#,##0", 3: "#,##0"},
            aligns={1: "left", 2: "right", 3: "right"},
        )

    # 3. EOD Row + Decoupled Daily Breakdown Snapshot (Analytics!AA:AK)
    if date_rolled:
        if not is_first_day and state["last_eod_is_formula"]:
            backend.write_row(
                "Analytics",
                state["last_eod_row"],
                2,
                [state["prev_nw"], state["prev_ex_slots"]],
                formats={2: "#,##0", 3: "#,##0"},
                aligns={2: "right", 3: "right"},
                apply_style=False,
            )
        eod_vals = [date_s, "=C13", "=C13-Slots!F3"] + eod_row_formulas(target_eod_row, is_first_day=is_first_day)
        backend.write_row(
            "Analytics",
            target_eod_row,
            1,
            eod_vals,
            formats={
                1: "yyyy-mm-dd",
                2: "#,##0",
                3: "#,##0",
                4: "+#,##0;-#,##0;0",
                5: "0.00%",
                6: "+#,##0;-#,##0;0",
                7: "#,##0",
                8: "0.00%",
            },
            aligns={1: "center", 2: "right", 3: "right", 4: "right", 5: "right", 6: "right", 7: "right", 8: "right"},
        )
    # Always write latest daily breakdown snapshot for target_eod_row in AA:AK (cols 27..37)
    backend.write_row("Analytics", target_eod_row, 27, breakdown_vals, apply_style=False)

    # 4. Freeze prior Trading Log Col H if formula, then append new Trading Log row
    if state["last_tl_row"] >= TRADING_LOG_START_ROW and state["prev_tl_h_is_formula"]:
        backend.write_cell(
            "Trading Log",
            f"H{state['last_tl_row']}",
            state["prev_nw"],
            num_format="#,##0",
            align="right",
        )

    tl_cells = build_trading_log_summary_cells(
        date_s=date_s,
        time_s=time_s,
        stock_label=stock_label,
        items=items,
        slots_val=state["slots_val"],
        liquid=liquid,
        held_inv_val=state["held_inv_val"],
        buy_orders_val=buy_orders_val,
    )
    profit_f, pct_f = trading_log_row_formulas(new_tl_row)
    tl_cells.extend([profit_f, pct_f])
    backend.write_row(
        "Trading Log",
        new_tl_row,
        1,
        tl_cells,
        formats={1: "yyyy-mm-dd", 2: "hh:mm:ss", 8: "#,##0", 9: "+#,##0;-#,##0;0", 10: "0.00%"},
        aligns={1: "center", 2: "center", 3: "center", 4: "center", 5: "center", 6: "center", 7: "left", 8: "right", 9: "right", 10: "right"},
    )

    # 5. Append Stand Sell Log rows (Col G formula)
    for idx, (name, qty, price) in enumerate(items):
        r_idx = new_ssl_start + idx
        backend.write_row(
            "Stand Sell Log",
            r_idx,
            1,
            [date_s, time_s, stock_label, name, qty, price, stand_sell_total_formula(r_idx)],
            formats={1: "yyyy-mm-dd", 2: "hh:mm:ss", 5: "#,##0", 6: "#,##0", 7: "#,##0"},
            aligns={1: "center", 2: "center", 3: "center", 4: "left", 5: "right", 6: "right", 7: "right"},
        )

    # 6. Append Buy Orders if any
    for idx, (name, qty, price) in enumerate(buy_orders):
        r_idx = new_bo_start + idx
        backend.write_row(
            "Buy Orders & Inv",
            r_idx,
            1,
            [date_s, time_s, stock_label, name, qty, price, buy_order_total_formula(r_idx)],
            formats={1: "yyyy-mm-dd", 2: "hh:mm:ss", 5: "#,##0", 6: "#,##0", 7: "#,##0"},
            aligns={1: "center", 2: "center", 3: "center", 4: "left", 5: "right", 6: "right", 7: "right"},
        )

    # 7. Keep Item Totals tab synchronized with newly encountered stand items
    _update_item_totals(backend, [name for name, _, _ in items])

    backend.save()
    audit_res = backend.audit()
    summary["audit"] = audit_res
    return summary


def slot_buy(
    backend,
    species: str,
    buy_cost: int,
    value: Optional[int] = None,
    mut1: str = "None",
    mut2: str = "None",
    mut3: str = "None",
    trait1: str = "None",
    trait2: str = "None",
    ven: str = "Ven 5",
    deduct_liquid: bool = True,
    apply: bool = False,
) -> Dict[str, Any]:
    """Add an owned creature slot to Slots!A6:I20 (preserving Col J Paper Gain formula)."""
    owned = _read_owned_slots(backend)
    if len(owned) >= (SLOTS_OWNED_END_ROW - SLOTS_OWNED_START_ROW + 1):
        raise RuntimeError("Owned Slots section (Rows 6-20) is full.")
    next_row = SLOTS_OWNED_START_ROW + len(owned)
    est_val = value if value is not None else buy_cost
    cur_liquid = parse_number(backend.read_cell("Analytics", ANALYTICS_LIQUID_CELL, formula=False))
    new_liquid = cur_liquid - buy_cost if deduct_liquid else cur_liquid

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": "slot_buy",
        "row": next_row,
        "slot": {
            "species": species,
            "mutations": [mut1, mut2, mut3],
            "traits": [trait1, trait2],
            "ven": ven,
            "buy_cost": buy_cost,
            "value": est_val,
            "paper_gain": est_val - buy_cost,
        },
        "liquid_before": cur_liquid,
        "liquid_after": new_liquid,
        "owned_slots_count": len(owned) + 1,
        "owned_slots_total_value": sum(s["value"] for s in owned) + est_val,
    }
    if not apply:
        return result

    backend.write_row(
        "Slots",
        next_row,
        1,
        [species, mut1, mut2, mut3, trait1, trait2, ven, buy_cost, est_val],
        formats={8: "#,##0", 9: "#,##0"},
        aligns={1: "left", 2: "center", 3: "center", 4: "center", 5: "center", 6: "center", 7: "center", 8: "right", 9: "right"},
    )
    if deduct_liquid:
        backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, new_liquid, num_format="#,##0", align="right", bold=True)
    backend.save()
    result["audit"] = backend.audit()
    return result


def slot_sell(
    backend,
    species: str,
    sale_price: int,
    status: str = "Sold",
    mutation_filter: Optional[str] = None,
    credit_liquid: bool = True,
    date_s: Optional[str] = None,
    apply: bool = False,
) -> Dict[str, Any]:
    """Move an owned slot to Past History (Slots!A25:J500) and optionally credit Liquid Mush."""
    owned = _read_owned_slots(backend)
    matches = [s for s in owned if s["species"].lower() == species.lower()]
    if mutation_filter:
        mf = mutation_filter.lower()
        matches = [
            s for s in matches
            if mf in f"{s['mut1']} {s['mut2']} {s['mut3']}".lower()
        ]
    if not matches:
        raise ValueError(f"No owned slot matched species='{species}' (filter='{mutation_filter}').")
    if len(matches) > 1:
        raise ValueError(
            f"Multiple owned slots match '{species}'. Pass --mutation-filter to disambiguate."
        )
    target = matches[0]
    remaining = [s for s in owned if s["row"] != target["row"]]

    # Locate next empty Past History row
    hist_rows = backend.read_rows("Slots", SLOTS_HISTORY_START_ROW, SLOTS_HISTORY_MAX_ROW, 3, 3, formula=False)
    next_hist_row = SLOTS_HISTORY_START_ROW
    for idx, r in enumerate(hist_rows):
        if r and r[0]:
            next_hist_row = SLOTS_HISTORY_START_ROW + idx + 1

    state = _read_preflight(backend)
    stock_label = f"Stock {state['last_stock_num']}" if state["last_stock_num"] > 0 else "Stock 0"
    sell_date = date_s or datetime.now().strftime("%Y-%m-%d")
    cur_liquid = state["prev_liquid"]
    should_credit = credit_liquid and status == "Sold"
    new_liquid = cur_liquid + sale_price if should_credit else cur_liquid

    muts_str = ", ".join([target["mut1"], target["mut2"], target["mut3"]])
    traits_str = ", ".join([target["trait1"], target["trait2"]])

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": "slot_sell",
        "species": target["species"],
        "mutations": muts_str,
        "traits": traits_str,
        "buy_cost": target["buy_cost"],
        "book_value": target["value"],
        "sale_price": sale_price,
        "realized_profit": sale_price - target["buy_cost"],
        "status": status,
        "history_row": next_hist_row,
        "liquid_before": cur_liquid,
        "liquid_after": new_liquid,
        "remaining_slots_count": len(remaining),
    }
    if not apply:
        return result

    # Compact owned slots A6:I20 (preserve Col J formulas!)
    for idx in range(SLOTS_OWNED_END_ROW - SLOTS_OWNED_START_ROW + 1):
        r_idx = SLOTS_OWNED_START_ROW + idx
        if idx < len(remaining):
            s = remaining[idx]
            backend.write_row(
                "Slots",
                r_idx,
                1,
                [s["species"], s["mut1"], s["mut2"], s["mut3"], s["trait1"], s["trait2"], s["ven"], s["buy_cost"], s["value"]],
                formats={8: "#,##0", 9: "#,##0"},
                aligns={1: "left", 2: "center", 3: "center", 4: "center", 5: "center", 6: "center", 7: "center", 8: "right", 9: "right"},
            )
        else:
            backend.write_row("Slots", r_idx, 1, [None] * 9, apply_style=False)

    # Write Past History A:H and J (preserve Col I formula!)
    backend.write_row(
        "Slots",
        next_hist_row,
        1,
        [sell_date, stock_label, target["species"], muts_str, traits_str, target["ven"], target["buy_cost"], sale_price],
        formats={1: "yyyy-mm-dd", 7: "#,##0", 8: "#,##0"},
        aligns={1: "center", 2: "center", 3: "left", 4: "left", 5: "center", 6: "center", 7: "right", 8: "right"},
    )
    backend.write_cell("Slots", f"J{next_hist_row}", status, align="center")

    if should_credit:
        backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, new_liquid, num_format="#,##0", align="right", bold=True)
    backend.save()
    result["audit"] = backend.audit()
    return result


def slot_revalue(
    backend,
    species: str,
    new_value: int,
    mutation_filter: Optional[str] = None,
    apply: bool = False,
) -> Dict[str, Any]:
    """Update Current Value (Col I) of an owned creature slot."""
    owned = _read_owned_slots(backend)
    matches = [s for s in owned if s["species"].lower() == species.lower()]
    if mutation_filter:
        mf = mutation_filter.lower()
        matches = [s for s in matches if mf in f"{s['mut1']} {s['mut2']} {s['mut3']}".lower()]
    if len(matches) != 1:
        raise ValueError(f"Expected 1 matching slot for '{species}', found {len(matches)}.")
    target = matches[0]

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": "slot_revalue",
        "row": target["row"],
        "species": target["species"],
        "old_value": target["value"],
        "new_value": new_value,
        "delta": new_value - target["value"],
    }
    if not apply:
        return result

    backend.write_cell("Slots", f"I{target['row']}", new_value, num_format="#,##0", align="right")
    backend.save()
    result["audit"] = backend.audit()
    return result


def inv_add(
    backend,
    name: str,
    qty: int,
    price: int,
    notes: str = "",
    deduct_liquid: bool = False,
    cost: Optional[int] = None,
    apply: bool = False,
) -> Dict[str, Any]:
    """Add an off-stand item to Held Inventory (Buy Orders & Inv!A5:E18, preserving Col D)."""
    held = _read_held_inventory(backend)
    if len(held) >= (HELD_INV_END_ROW - HELD_INV_START_ROW + 1):
        raise RuntimeError("Held Inventory section (Rows 5-18) is full.")
    next_row = HELD_INV_START_ROW + len(held)
    cur_liquid = parse_number(backend.read_cell("Analytics", ANALYTICS_LIQUID_CELL, formula=False))
    debit = (cost if cost is not None else qty * price) if deduct_liquid else 0
    new_liquid = cur_liquid - debit

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": "inv_add",
        "row": next_row,
        "item": {"name": normalize_item_name(name), "qty": qty, "price": price, "total": qty * price, "notes": notes},
        "liquid_before": cur_liquid,
        "liquid_after": new_liquid,
    }
    if not apply:
        return result

    backend.write_row(
        "Buy Orders & Inv",
        next_row,
        1,
        [normalize_item_name(name), qty, price],
        formats={2: "#,##0", 3: "#,##0"},
        aligns={1: "left", 2: "right", 3: "right"},
    )
    backend.write_cell("Buy Orders & Inv", f"E{next_row}", notes, align="left")
    if deduct_liquid:
        backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, new_liquid, num_format="#,##0", align="right", bold=True)
    backend.save()
    result["audit"] = backend.audit()
    return result


def inv_sell(
    backend,
    name: str,
    sale_price: int,
    qty: Optional[int] = None,
    credit_liquid: bool = True,
    apply: bool = False,
) -> Dict[str, Any]:
    """Sell/remove an item from Held Inventory (preserving Col D formulas) and credit Liquid Mush."""
    held = _read_held_inventory(backend)
    canon = normalize_item_name(name).lower()
    matches = [i for i in held if i["name"].lower() == canon]
    if not matches:
        raise ValueError(f"Item '{name}' not found in Held Inventory.")
    target = matches[0]
    sell_qty = qty if qty is not None else target["qty"]
    if sell_qty <= 0 or sell_qty > target["qty"]:
        raise ValueError(f"Invalid sell qty {sell_qty} for '{target['name']}' (owned: {target['qty']}).")

    cur_liquid = parse_number(backend.read_cell("Analytics", ANALYTICS_LIQUID_CELL, formula=False))
    new_liquid = cur_liquid + sale_price if credit_liquid else cur_liquid

    updated: List[Dict[str, Any]] = []
    for item in held:
        if item["row"] == target["row"]:
            rem_q = item["qty"] - sell_qty
            if rem_q > 0:
                updated.append({**item, "qty": rem_q})
        else:
            updated.append(item)

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": "inv_sell",
        "name": target["name"],
        "sold_qty": sell_qty,
        "sale_price": sale_price,
        "book_value_removed": sell_qty * target["price"],
        "liquid_before": cur_liquid,
        "liquid_after": new_liquid,
        "remaining_held_count": len(updated),
    }
    if not apply:
        return result

    for idx in range(HELD_INV_END_ROW - HELD_INV_START_ROW + 1):
        r_idx = HELD_INV_START_ROW + idx
        if idx < len(updated):
            it = updated[idx]
            backend.write_row(
                "Buy Orders & Inv",
                r_idx,
                1,
                [it["name"], it["qty"], it["price"]],
                formats={2: "#,##0", 3: "#,##0"},
                aligns={1: "left", 2: "right", 3: "right"},
            )
            backend.write_cell("Buy Orders & Inv", f"E{r_idx}", it["notes"], align="left")
        else:
            backend.write_row("Buy Orders & Inv", r_idx, 1, [None, None, None], apply_style=False)
            backend.write_cell("Buy Orders & Inv", f"E{r_idx}", None)

    if credit_liquid:
        backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, new_liquid, num_format="#,##0", align="right", bold=True)
    backend.save()
    result["audit"] = backend.audit()
    return result


def liquid_adjust(
    backend,
    amount: int,
    mode: str = "add",
    apply: bool = False,
) -> Dict[str, Any]:
    """Adjust Analytics!C5 Liquid Mush balance ('add', 'sub', or 'set')."""
    cur = parse_number(backend.read_cell("Analytics", ANALYTICS_LIQUID_CELL, formula=False))
    if mode == "add":
        nxt = cur + amount
    elif mode == "sub":
        nxt = cur - amount
    elif mode == "set":
        nxt = amount
    else:
        raise ValueError(f"Unsupported liquid mode '{mode}'. Use add, sub, or set.")

    result = {
        "mode": "APPLY" if apply else "DRY_RUN",
        "action": f"liquid_{mode}",
        "liquid_before": cur,
        "delta": nxt - cur,
        "liquid_after": nxt,
    }
    if not apply:
        return result

    backend.write_cell("Analytics", ANALYTICS_LIQUID_CELL, nxt, num_format="#,##0", align="right", bold=True)
    backend.save()
    result["audit"] = backend.audit()
    return result


def populate_demo_data(backend) -> List[Dict[str, Any]]:
    """Populate a fresh workbook with 5 days of realistic synthetic CoS trading data."""
    log = []
    # Day 1: Initial stock + 1 held item + 1 owned slot
    log.append(inv_add(backend, "Luminosity", 1, 750000, notes="Demo held material", apply=True))
    log.append(
        slot_buy(
            backend,
            species="Turrim",
            buy_cost=600000,
            value=900000,
            mut1="Shimmer",
            mut2="Glowtail",
            mut3="None",
            trait1="Weight",
            trait2="Health",
            ven="Ven 5",
            deduct_liquid=False,
            apply=True,
        )
    )
    log.append(
        sync_stock(
            backend,
            liquid=1500000,
            items=[
                ("Revive Token", 800, 2200),
                ("Max Growth Token", 900, 1200),
                ("Partial Growth Token", 1200, 550),
                ("Full Mission Unlock Token", 20, 22000),
                ("Appearance Change Token", 2000, 95),
            ],
            timestamp="2026-01-01 10:00:00",
            apply=True,
        )
    )
    # Day 2: Token turnover + restock
    log.append(
        sync_stock(
            backend,
            liquid=2350000,
            items=[
                ("Revive Token", 620, 2200),
                ("Max Growth Token", 750, 1200),
                ("Partial Growth Token", 900, 550),
                ("Full Mission Unlock Token", 16, 22000),
                ("Appearance Change Token", 1400, 95),
                ("Rune Walker", 3, 140000),
            ],
            timestamp="2026-01-02 14:30:00",
            apply=True,
        )
    )
    # Day 3: Buy & flip a slot, plus stand restock
    log.append(
        slot_buy(
            backend,
            species="Orneep",
            buy_cost=350000,
            value=500000,
            mut1="Shimmer",
            mut2="Glowtail",
            mut3="Glimmer",
            trait1="Bite",
            trait2="Weight",
            ven="Ven 5",
            deduct_liquid=True,
            apply=True,
        )
    )
    log.append(
        sync_stock(
            backend,
            liquid=950000,
            items=[
                ("Revive Token", 1250, 2150),
                ("Max Growth Token", 1100, 1150),
                ("Partial Growth Token", 1500, 550),
                ("Full Mission Unlock Token", 28, 22000),
                ("Appearance Change Token", 2500, 95),
                ("Rune Walker", 5, 140000),
            ],
            timestamp="2026-01-03 18:15:00",
            apply=True,
        )
    )
    # Day 4: Sell Orneep slot for +150k profit + heavy sales
    log.append(slot_sell(backend, species="Orneep", sale_price=500000, date_s="2026-01-04", apply=True))
    log.append(
        sync_stock(
            backend,
            liquid=3420000,
            items=[
                ("Revive Token", 700, 2150),
                ("Max Growth Token", 640, 1150),
                ("Partial Growth Token", 820, 550),
                ("Full Mission Unlock Token", 22, 22000),
                ("Appearance Change Token", 1100, 95),
                ("Rune Walker", 4, 140000),
                ("Floraegge", 1, 500000),
            ],
            timestamp="2026-01-04 20:45:00",
            apply=True,
        )
    )
    # Day 5: Strong compounding day
    log.append(
        sync_stock(
            backend,
            liquid=2180000,
            items=[
                ("Revive Token", 1300, 2150),
                ("Max Growth Token", 1200, 1150),
                ("Partial Growth Token", 1400, 550),
                ("Full Mission Unlock Token", 30, 22000),
                ("Appearance Change Token", 1900, 95),
                ("Rune Walker", 6, 140000),
                ("Floraegge", 1, 500000),
            ],
            timestamp="2026-01-05 21:00:00",
            apply=True,
        )
    )
    return log
