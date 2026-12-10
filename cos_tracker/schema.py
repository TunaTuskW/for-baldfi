"""Canonical schema, tab names, item aliases, and visual style constants."""

from typing import Dict, List, Tuple

TABS: List[str] = [
    "Analytics",
    "Trading Log",
    "Stand Sell Log",
    "Buy Orders & Inv",
    "Slots",
    "Item Totals",
    "Guide",
]

# Dedicated columns in Trading Log (Cols D, E, F)
DEDICATED_COLS = {
    "Max Growth Token",
    "Partial Growth Token",
    "Revive Token",
}

# Canonical item name normalization (lowercase alias -> canonical name)
CANONICAL_NAMES: Dict[str, str] = {
    "max growth": "Max Growth Token",
    "max growth token": "Max Growth Token",
    "max": "Max Growth Token",
    "maxs": "Max Growth Token",
    "partial growth": "Partial Growth Token",
    "partial growth token": "Partial Growth Token",
    "partial": "Partial Growth Token",
    "partials": "Partial Growth Token",
    "revive": "Revive Token",
    "revive token": "Revive Token",
    "revives": "Revive Token",
    "rev": "Revive Token",
    "full mission": "Full Mission Unlock Token",
    "full mission unlock": "Full Mission Unlock Token",
    "full mission unlock token": "Full Mission Unlock Token",
    "fmu": "Full Mission Unlock Token",
    "appearance change": "Appearance Change Token",
    "appearance change token": "Appearance Change Token",
    "app change": "Appearance Change Token",
    "app": "Appearance Change Token",
    "strong glimmer": "Strong Glimmer Token",
    "strong glimmer token": "Strong Glimmer Token",
    "death gacha": "Death Gacha Token",
    "death gacha token": "Death Gacha Token",
    "ancestral origin": "Ancestral Origin",
}

# Decoupled Section 4 Daily Average Breakdown categories (11 rows: Analytics!A65:A75)
# Stored per EOD day in Analytics!AA85:AK1500 for 100% Excel + Google Sheets compatibility.
BREAKDOWN_CATEGORIES: List[Tuple[str, str]] = [
    ("Liquid Balance", "AA"),
    ("Slots", "AB"),
    ("Revive Tokens", "AC"),
    ("Max Growth Tokens", "AD"),
    ("Partial Growth Tokens", "AE"),
    ("Full Mission Unlock Tokens", "AF"),
    ("Buy Orders", "AG"),
    ("Held Inventory", "AH"),
    ("Appearance Change Tokens", "AI"),
    ("Death Gacha Tokens", "AJ"),
    ("Other (Materials, Plushies, Species & Misc)", "AK"),
]

# Analytics layout anchors
ANALYTICS_LIQUID_CELL = "C5"
ANALYTICS_STAND_START_ROW = 38
ANALYTICS_STAND_END_ROW = 60
ANALYTICS_BREAKDOWN_START_ROW = 65
ANALYTICS_BREAKDOWN_END_ROW = 75
ANALYTICS_EOD_HEADER_ROW = 84
ANALYTICS_EOD_START_ROW = 85
ANALYTICS_EOD_MAX_ROW = 1500

# Trading Log layout anchors
TRADING_LOG_START_ROW = 3
TRADING_LOG_MAX_ROW = 5000

# Stand Sell Log layout anchors
STAND_SELL_START_ROW = 5
STAND_SELL_MAX_ROW = 20000

# Buy Orders & Inv layout anchors
HELD_INV_START_ROW = 5
HELD_INV_END_ROW = 18
BUY_ORDERS_START_ROW = 22
BUY_ORDERS_MAX_ROW = 5000

# Slots layout anchors
SLOTS_OWNED_START_ROW = 6
SLOTS_OWNED_END_ROW = 20
SLOTS_HISTORY_START_ROW = 25
SLOTS_HISTORY_MAX_ROW = 500

# Item Totals layout anchors
ITEM_TOTALS_START_ROW = 4

# Error tokens scanned by audit
ERROR_TOKENS = ("#REF!", "#VALUE!", "#N/A", "#DIV/0!", "#NAME?", "#ERROR!", "#NUM!", "#NULL!")

# Consistent visual design tokens (Arial 10pt, subtle slate palette, zero clutter)
COLORS = {
    "navy_header": "1F3A5F",
    "slate_subheader": "E8EEF5",
    "input_blue": "E8F0FE",
    "total_gold": "FFF4CC",
    "white": "FFFFFF",
    "zebra": "F8FAFC",
    "border": "D0D6DE",
    "text_dark": "1E293B",
    "text_muted": "475569",
    "text_white": "FFFFFF",
    "accent_green": "1E8E3E",
    "accent_red": "D93025",
}


def normalize_item_name(raw_name: str) -> str:
    """Normalize shorthand item names to canonical Creatures of Sonaria names."""
    cleaned = raw_name.strip()
    return CANONICAL_NAMES.get(cleaned.lower(), cleaned)


def parse_item_spec(spec: str) -> Tuple[str, int, int]:
    """Parse 'Name=Qty@Price' or 'Name:Qty@Price' into (canonical_name, qty, price)."""
    if "=" in spec:
        name, rest = spec.split("=", 1)
    elif ":" in spec:
        name, rest = spec.split(":", 1)
    else:
        raise ValueError(f"Invalid item format '{spec}'. Expected 'Name=Qty@Price'.")

    if "@" not in rest:
        raise ValueError(f"Invalid item format '{spec}'. Missing '@Price'.")

    qty_s, price_s = rest.split("@", 1)
    qty = int(qty_s.replace(",", "").strip())
    price = int(price_s.replace(",", "").strip())
    if qty < 0 or price < 0:
        raise ValueError(f"Negative quantity or price not allowed in '{spec}'.")
    return normalize_item_name(name), qty, price


def parse_number(val) -> int:
    """Safely parse formatted spreadsheet numbers into int."""
    if val is None or val == "":
        return 0
    if isinstance(val, bool):
        return 0
    if isinstance(val, (int, float)):
        return int(round(val))
    s = str(val).replace(",", "").replace("+", "").strip()
    if not s or s == "—" or s.startswith("#"):
        return 0
    return int(round(float(s)))
