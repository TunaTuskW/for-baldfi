"""End-to-end tests for Creatures of Sonaria Trading Log & Analytics."""

import json
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from cos_tracker.engine import (
    inv_add,
    inv_sell,
    liquid_adjust,
    populate_demo_data,
    slot_buy,
    slot_revalue,
    slot_sell,
    sync_stock,
)
from cos_tracker.excel_backend import ExcelBackend
from cos_tracker.schema import TABS, normalize_item_name, parse_item_spec
from cos_tracker.workbook_builder import create_blank_workbook


def test_parse_and_normalize():
    assert normalize_item_name("revives") == "Revive Token"
    assert normalize_item_name("FMU") == "Full Mission Unlock Token"
    assert normalize_item_name("Maxs") == "Max Growth Token"
    assert parse_item_spec("revive=1,200@2,100") == ("Revive Token", 1200, 2100)
    assert parse_item_spec("Floraegge:6@500,000") == ("Floraegge", 6, 500000)


def test_blank_init_and_audit(tmp_path):
    xlsx = tmp_path / "blank.xlsx"
    create_blank_workbook(str(xlsx))
    backend = ExcelBackend(str(xlsx))
    audit = backend.audit()
    assert audit["healthy"] is True
    assert audit["missing_tabs"] == []
    assert audit["formula_errors"] == []
    assert audit["excel_compatibility_warnings"] == []
    assert audit["tabs_present"] == TABS
    assert audit["formula_count"] > 100


def test_sync_and_midnight_rollover(tmp_path):
    xlsx = tmp_path / "rollover.xlsx"
    create_blank_workbook(str(xlsx))
    backend = ExcelBackend(str(xlsx))

    # Day 1, Stock 1
    r1 = sync_stock(
        backend,
        liquid=1_000_000,
        items=[("Revive Token", 100, 2000), ("Full Mission Unlock Token", 10, 22000)],
        timestamp="2026-06-01 10:00:00",
        apply=True,
    )
    assert r1["stock"] == "Stock 1"
    assert r1["date_rollover"] is True
    assert r1["metrics"]["net_worth"] == 1_420_000
    assert r1["audit"]["healthy"] is True

    # Day 1, Stock 2 (same date -> no EOD rollover, prior Trading Log Col H frozen)
    r2 = sync_stock(
        backend,
        liquid=1_220_000,
        items=[("Revive Token", 50, 2000), ("Full Mission Unlock Token", 10, 22000)],
        timestamp="2026-06-01 18:00:00",
        apply=True,
    )
    assert r2["stock"] == "Stock 2"
    assert r2["date_rollover"] is False
    assert r2["metrics"]["net_worth"] == 1_540_000
    assert r2["metrics"]["profit_delta"] == 120_000
    assert backend.read_cell("Trading Log", "H3", formula=True) == 1_420_000
    assert backend.read_cell("Trading Log", "H4", formula=True) == "=Analytics!$C$13"

    # Day 2, Stock 3 (new date -> freezes Row 85, appends live Row 86)
    r3 = sync_stock(
        backend,
        liquid=1_600_000,
        items=[("Revive Token", 50, 2000)],
        timestamp="2026-06-02 09:00:00",
        apply=True,
    )
    assert r3["stock"] == "Stock 3"
    assert r3["date_rollover"] is True
    assert r3["target_rows"]["Analytics EOD"] == 86
    assert backend.read_cell("Analytics", "B85", formula=True) == 1_540_000
    assert backend.read_cell("Analytics", "B86", formula=True) == "=C13"
    # Decoupled FMU column (AF = col 32) on Day 1 was 220,000 and Day 2 is 0
    assert backend.read_cell("Analytics", "AF85", formula=False) == 220_000
    assert backend.read_cell("Analytics", "AF86", formula=False) == 0
    # Section 3 live stand cleared row 39 cleanly when item count shrank from 2 to 1
    assert backend.read_cell("Analytics", "A38", formula=False) == "Revive Token"
    assert backend.read_cell("Analytics", "A39", formula=False) is None


def test_slots_and_held_inventory_preserve_formulas(tmp_path):
    xlsx = tmp_path / "slots_inv.xlsx"
    create_blank_workbook(str(xlsx))
    backend = ExcelBackend(str(xlsx))

    liquid_adjust(backend, 5_000_000, mode="set", apply=True)

    # Buy two slots of same species with different mutations
    slot_buy(backend, species="Danténos", buy_cost=2_000_000, value=2_000_000, mut1="Shimmer", mut2="Shadow", mut3="Glimmer", apply=True)
    slot_buy(backend, species="Danténos", buy_cost=1_500_000, value=1_800_000, mut1="Shimmer", mut2="Glowtail", mut3="None", apply=True)
    assert backend.read_cell("Analytics", "C5", formula=False) == 1_500_000

    # Ambiguous sell without filter must fail
    with pytest.raises(ValueError, match="Multiple owned slots"):
        slot_sell(backend, species="Danténos", sale_price=1_000_000, apply=True)

    # Disambiguated sell succeeds and preserves Col J & Col I formulas
    res = slot_sell(backend, species="Danténos", mutation_filter="Shadow", sale_price=1_000_000, date_s="2026-06-03", apply=True)
    assert res["realized_profit"] == -1_000_000
    assert res["liquid_after"] == 2_500_000
    assert str(backend.read_cell("Slots", "J6", formula=True)).startswith("=IF(")
    assert str(backend.read_cell("Slots", "I25", formula=True)).startswith("=IF(")

    # Revalue remaining Danténos
    rv = slot_revalue(backend, species="Danténos", new_value=2_200_000, apply=True)
    assert rv["delta"] == 400_000

    # Held Inventory add & sell preserves Col D formula
    inv_add(backend, name="Frostmaw", qty=1, price=1_000_000, cost=600_000, deduct_liquid=True, apply=True)
    assert backend.read_cell("Analytics", "C5", formula=False) == 1_900_000
    inv_sell(backend, name="Frostmaw", sale_price=800_000, apply=True)
    assert backend.read_cell("Analytics", "C5", formula=False) == 2_700_000
    assert str(backend.read_cell("Buy Orders & Inv", "D5", formula=True)).startswith("=IF(")
    assert backend.audit()["healthy"] is True


def test_cli_init_demo_and_audit(tmp_path):
    demo_xlsx = tmp_path / "demo.xlsx"
    cmd = [sys.executable, str(ROOT / "scripts" / "tracker.py"), "init", "--out", str(demo_xlsx), "--demo"]
    proc = subprocess.run(cmd, capture_output=True, text=True, check=True)
    payload = json.loads(proc.stdout)
    assert payload["audit"]["healthy"] is True
    assert payload["demo_operations"] >= 9

    wb = openpyxl.load_workbook(demo_xlsx, data_only=False)
    assert len(wb["Analytics"]._charts) == 3
    assert wb["Trading Log"].max_row == 7  # 2 header rows + 5 demo stocks
