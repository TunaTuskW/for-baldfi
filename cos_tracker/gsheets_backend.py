"""Google Sheets live backend powered by gspread (Service Account or OAuth)."""

import os
from typing import Any, Dict, List, Optional

from openpyxl.utils import get_column_letter

from .excel_backend import FORBIDDEN_EXCEL_FUNCTIONS
from .schema import ERROR_TOKENS, TABS


def _import_gspread():
    try:
        import gspread  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "gspread is required for --gsheet mode. Install with: pip install gspread google-auth"
        ) from exc
    return gspread


class GSheetsBackend:
    """Read, write, format, and audit a live Google Sheets workbook via gspread."""

    def __init__(self, spreadsheet_id: str, credentials_path: Optional[str] = None):
        gspread = _import_gspread()
        creds = credentials_path or os.environ.get("GOOGLE_APPLICATION_CREDENTIALS")
        if creds:
            self.client = gspread.service_account(filename=creds)
        else:
            self.client = gspread.oauth()
        self.spreadsheet_id = spreadsheet_id
        self.sh = self.client.open_by_key(spreadsheet_id)
        self._pending_writes: List[Dict[str, Any]] = []
        self._ws_cache: Dict[str, Any] = {}

    def _ws(self, sheet: str):
        if sheet not in self._ws_cache:
            self._ws_cache[sheet] = self.sh.worksheet(sheet)
        return self._ws_cache[sheet]

    def read_cell(self, sheet: str, coord: str, formula: bool = False) -> Any:
        ws = self._ws(sheet)
        opt = "FORMULA" if formula else "UNFORMATTED_VALUE"
        vals = ws.get(coord, value_render_option=opt)
        if not vals or not vals[0]:
            return None
        return vals[0][0]

    def read_rows(
        self,
        sheet: str,
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
        formula: bool = False,
    ) -> List[List[Any]]:
        ws = self._ws(sheet)
        c1 = get_column_letter(start_col)
        c2 = get_column_letter(end_col)
        rng = f"{c1}{start_row}:{c2}{end_row}"
        opt = "FORMULA" if formula else "UNFORMATTED_VALUE"
        raw = ws.get(rng, value_render_option=opt)
        width = end_col - start_col + 1
        padded: List[List[Any]] = []
        for row in raw:
            if len(row) < width:
                row = list(row) + [None] * (width - len(row))
            padded.append(row[:width])
        return padded

    def write_cell(
        self,
        sheet: str,
        coord: str,
        value: Any,
        num_format: Optional[str] = None,
        align: Optional[str] = None,
        bold: Optional[bool] = None,
    ) -> None:
        self._pending_writes.append({"sheet": sheet, "range": coord, "values": [["" if value is None else value]]})

    def write_row(
        self,
        sheet: str,
        row: int,
        start_col: int,
        values: List[Any],
        formats: Optional[Dict[int, str]] = None,
        aligns: Optional[Dict[int, str]] = None,
        apply_style: bool = True,
    ) -> None:
        c1 = get_column_letter(start_col)
        c2 = get_column_letter(start_col + len(values) - 1)
        clean_vals = ["" if v is None else v for v in values]
        self._pending_writes.append({"sheet": sheet, "range": f"{c1}{row}:{c2}{row}", "values": [clean_vals]})

    def clear_range(self, sheet: str, start_row: int, end_row: int, start_col: int, end_col: int) -> None:
        c1 = get_column_letter(start_col)
        c2 = get_column_letter(end_col)
        width = end_col - start_col + 1
        blank = [[""] * width for _ in range(end_row - start_row + 1)]
        self._pending_writes.append({"sheet": sheet, "range": f"{c1}{start_row}:{c2}{end_row}", "values": blank})

    def save(self) -> None:
        """Flush all pending writes grouped by worksheet in atomic batch_update calls."""
        by_sheet: Dict[str, List[Dict[str, Any]]] = {}
        for item in self._pending_writes:
            by_sheet.setdefault(item["sheet"], []).append(
                {"range": item["range"], "values": item["values"]}
            )
        for sheet_name, batch in by_sheet.items():
            ws = self._ws(sheet_name)
            ws.batch_update(batch, value_input_option="USER_ENTERED")
        self._pending_writes.clear()

    def audit(self) -> Dict[str, Any]:
        """Audit all tabs in the live Google Sheet for formula errors and Excel safety."""
        present = [w.title for w in self.sh.worksheets()]
        missing_tabs = [t for t in TABS if t not in present]
        errors: List[str] = []
        excel_warnings: List[str] = []
        formula_count = 0

        for name in present:
            ws = self._ws(name)
            vals = ws.get_all_values(value_render_option="FORMATTED_VALUE")
            fmls = ws.get_all_values(value_render_option="FORMULA")
            for r_idx, row in enumerate(vals, start=1):
                for c_idx, val in enumerate(row, start=1):
                    if str(val).strip() in ERROR_TOKENS:
                        errors.append(f"{name}!{get_column_letter(c_idx)}{r_idx}={val}")
            for r_idx, row in enumerate(fmls, start=1):
                for c_idx, val in enumerate(row, start=1):
                    if isinstance(val, str) and val.startswith("="):
                        formula_count += 1
                        upper_f = val.upper()
                        for bad_fn in FORBIDDEN_EXCEL_FUNCTIONS:
                            if bad_fn in upper_f:
                                excel_warnings.append(
                                    f"{name}!{get_column_letter(c_idx)}{r_idx} uses Sheets-only function {bad_fn[:-1]}"
                                )

        return {
            "backend": "gsheets",
            "target": self.spreadsheet_id,
            "tabs_present": present,
            "missing_tabs": missing_tabs,
            "formula_count": formula_count,
            "formula_errors": errors,
            "excel_compatibility_warnings": excel_warnings,
            "healthy": (not missing_tabs and not errors and not excel_warnings),
        }
