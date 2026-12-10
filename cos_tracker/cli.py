"""Unified CLI for Creatures of Sonaria Trading Log & Analytics."""

import argparse
import json
import os
import sys
from typing import List, Tuple

from .engine import (
    inv_add,
    inv_sell,
    liquid_adjust,
    populate_demo_data,
    slot_buy,
    slot_revalue,
    slot_sell,
    sync_stock,
)
from .excel_backend import ExcelBackend
from .gsheets_backend import GSheetsBackend
from .schema import normalize_item_name, parse_item_spec
from .workbook_builder import create_blank_workbook


def _get_backend(args):
    xlsx_path = args.xlsx or os.environ.get("TRADING_LOG_XLSX")
    gsheet_id = args.gsheet or os.environ.get("GOOGLE_SHEET_ID")
    if args.gsheet:
        return GSheetsBackend(args.gsheet, credentials_path=args.credentials)
    if args.xlsx:
        return ExcelBackend(args.xlsx)
    if xlsx_path:
        return ExcelBackend(xlsx_path)
    if gsheet_id:
        return GSheetsBackend(gsheet_id, credentials_path=args.credentials)
    raise SystemExit("Error: specify --xlsx <FILE> or --gsheet <SPREADSHEET_ID> (or set TRADING_LOG_XLSX / GOOGLE_SHEET_ID).")


def _parse_items_list(item_specs: List[str], items_json: str = None) -> List[Tuple[str, int, int]]:
    items = [parse_item_spec(s) for s in item_specs]
    if items_json:
        raw = json.loads(items_json)
        for entry in raw:
            if isinstance(entry, dict):
                items.append((normalize_item_name(entry["name"]), int(entry["qty"]), int(entry["price"])))
            else:
                items.append((normalize_item_name(entry[0]), int(entry[1]), int(entry[2])))
    return items


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="tracker",
        description="Creatures of Sonaria Trading Log & Analytics — Dual-Mode Excel + Google Sheets CLI",
    )
    parser.add_argument("--xlsx", help="Path to local Excel .xlsx workbook")
    parser.add_argument("--gsheet", help="Google Sheets Spreadsheet ID (requires gspread)")
    parser.add_argument("--credentials", help="Path to Google Service Account JSON (optional)")

    sub = parser.add_subparsers(dest="command", required=True)

    # init
    p_init = sub.add_parser("init", help="Generate a fresh 7-tab Excel/Google Sheets starter workbook")
    p_init.add_argument("--out", help="Output .xlsx path (defaults to --xlsx)")
    p_init.add_argument("--demo", action="store_true", help="Pre-populate with 5 days of synthetic demo data")

    # sync
    p_sync = sub.add_parser("sync", help="Atomic stand check-in sync (Trading Log, Stand Sell Log, Analytics EOD)")
    p_sync.add_argument("--liquid", type=int, required=True, help="Exact Liquid Mush balance")
    p_sync.add_argument("--item", action="append", default=[], help="Stand item as 'Name=Qty@Price' (repeatable)")
    p_sync.add_argument("--items-json", help="JSON array of [name, qty, price] or {name, qty, price}")
    p_sync.add_argument("--buy-order", action="append", default=[], help="Active buy order as 'Name=Qty@BidPrice'")
    p_sync.add_argument("--timestamp", help="Timestamp 'YYYY-MM-DD HH:MM:SS' (default: local now)")
    p_sync.add_argument("--stock-num", type=int, help="Override Stock # (default: auto-increment)")
    p_sync.add_argument("--apply", action="store_true", help="Write changes (omit for dry-run preview)")

    # slot
    p_slot = sub.add_parser("slot", help="Manage Owned Creature Slots and Past Sold/Swapped History")
    slot_sub = p_slot.add_subparsers(dest="slot_cmd", required=True)

    p_sb = slot_sub.add_parser("buy", help="Add a newly acquired creature slot")
    p_sb.add_argument("--species", required=True)
    p_sb.add_argument("--buy", type=int, required=True, help="Purchase cost in Mush")
    p_sb.add_argument("--value", type=int, help="Estimated current value (defaults to --buy)")
    p_sb.add_argument("--mut1", default="None")
    p_sb.add_argument("--mut2", default="None")
    p_sb.add_argument("--mut3", default="None")
    p_sb.add_argument("--trait1", default="None")
    p_sb.add_argument("--trait2", default="None")
    p_sb.add_argument("--ven", default="Ven 5")
    p_sb.add_argument("--no-deduct-liquid", action="store_true", help="Do not subtract buy cost from Liquid Mush")
    p_sb.add_argument("--apply", action="store_true")

    p_ss = slot_sub.add_parser("sell", help="Move an owned slot to Past History as Sold/Swapped/Removed")
    p_ss.add_argument("--species", required=True)
    p_ss.add_argument("--price", type=int, required=True, help="Sale or swap value in Mush")
    p_ss.add_argument("--status", default="Sold", choices=["Sold", "Swapped", "Removed (Uncounted)"])
    p_ss.add_argument("--mutation-filter", help="Substring to disambiguate duplicate species (e.g. Shadow)")
    p_ss.add_argument("--no-credit-liquid", action="store_true", help="Do not add sale price to Liquid Mush")
    p_ss.add_argument("--date", help="Override sale date YYYY-MM-DD")
    p_ss.add_argument("--apply", action="store_true")

    p_sr = slot_sub.add_parser("revalue", help="Update estimated Current Value of an owned slot")
    p_sr.add_argument("--species", required=True)
    p_sr.add_argument("--value", type=int, required=True)
    p_sr.add_argument("--mutation-filter")
    p_sr.add_argument("--apply", action="store_true")

    # inv
    p_inv = sub.add_parser("inv", help="Manage Held Inventory (off-stand items)")
    inv_sub = p_inv.add_subparsers(dest="inv_cmd", required=True)

    p_ia = inv_sub.add_parser("add", help="Add an item to Held Inventory")
    p_ia.add_argument("--name", required=True)
    p_ia.add_argument("--qty", type=int, default=1)
    p_ia.add_argument("--price", type=int, required=True, help="Estimated unit value")
    p_ia.add_argument("--notes", default="")
    p_ia.add_argument("--deduct-liquid", action="store_true", help="Deduct purchase cost from Liquid Mush")
    p_ia.add_argument("--cost", type=int, help="Actual purchase cost if different from qty*price")
    p_ia.add_argument("--apply", action="store_true")

    p_is = inv_sub.add_parser("sell", help="Sell or remove an item from Held Inventory")
    p_is.add_argument("--name", required=True)
    p_is.add_argument("--price", type=int, required=True, help="Total sale proceeds in Mush (0 if just removing)")
    p_is.add_argument("--qty", type=int, help="Quantity sold (defaults to full stack)")
    p_is.add_argument("--no-credit-liquid", action="store_true", help="Remove without crediting Liquid Mush")
    p_is.add_argument("--apply", action="store_true")

    # liquid
    p_liq = sub.add_parser("liquid", help="Adjust Liquid Mush balance (Analytics!C5)")
    p_liq.add_argument("action", choices=["add", "sub", "set"])
    p_liq.add_argument("amount", type=int)
    p_liq.add_argument("--apply", action="store_true")

    # audit
    sub.add_parser("audit", help="Scan every tab for formula errors and Excel-incompatible functions")

    return parser


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "init":
        out_path = args.out or args.xlsx or "trading_log.xlsx"
        created = create_blank_workbook(out_path)
        backend = ExcelBackend(str(created))
        demo_steps = populate_demo_data(backend) if args.demo else []
        audit_res = backend.audit()
        print(
            json.dumps(
                {
                    "action": "init",
                    "path": str(created),
                    "demo": bool(args.demo),
                    "demo_operations": len(demo_steps),
                    "audit": audit_res,
                },
                indent=2,
            )
        )
        return 0 if audit_res["healthy"] else 1

    backend = _get_backend(args)

    if args.command == "sync":
        items = _parse_items_list(args.item, args.items_json)
        buy_orders = _parse_items_list(args.buy_order)
        res = sync_stock(
            backend,
            liquid=args.liquid,
            items=items,
            buy_orders=buy_orders,
            timestamp=args.timestamp,
            stock_num=args.stock_num,
            apply=args.apply,
        )
    elif args.command == "slot":
        if args.slot_cmd == "buy":
            res = slot_buy(
                backend,
                species=args.species,
                buy_cost=args.buy,
                value=args.value,
                mut1=args.mut1,
                mut2=args.mut2,
                mut3=args.mut3,
                trait1=args.trait1,
                trait2=args.trait2,
                ven=args.ven,
                deduct_liquid=not args.no_deduct_liquid,
                apply=args.apply,
            )
        elif args.slot_cmd == "sell":
            res = slot_sell(
                backend,
                species=args.species,
                sale_price=args.price,
                status=args.status,
                mutation_filter=args.mutation_filter,
                credit_liquid=not args.no_credit_liquid,
                date_s=args.date,
                apply=args.apply,
            )
        else:
            res = slot_revalue(
                backend,
                species=args.species,
                new_value=args.value,
                mutation_filter=args.mutation_filter,
                apply=args.apply,
            )
    elif args.command == "inv":
        if args.inv_cmd == "add":
            res = inv_add(
                backend,
                name=args.name,
                qty=args.qty,
                price=args.price,
                notes=args.notes,
                deduct_liquid=args.deduct_liquid,
                cost=args.cost,
                apply=args.apply,
            )
        else:
            res = inv_sell(
                backend,
                name=args.name,
                sale_price=args.price,
                qty=args.qty,
                credit_liquid=not args.no_credit_liquid,
                apply=args.apply,
            )
    elif args.command == "liquid":
        res = liquid_adjust(backend, amount=args.amount, mode=args.action, apply=args.apply)
    elif args.command == "audit":
        res = backend.audit()
    else:
        parser.error(f"Unknown command: {args.command}")
        return 2

    print(json.dumps(res, indent=2))
    audit = res.get("audit") if isinstance(res, dict) and "audit" in res else (res if args.command == "audit" else None)
    if audit and not audit.get("healthy", True):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
