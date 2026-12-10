"""Local Excel (.xlsx) storage backend powered by openpyxl."""

from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, coordinate_to_tuple

from .schema import COLORS, ERROR_TOKENS, TABS

# Functions that work in Google Sheets only and cause #NAME? in classic Excel
FORBIDDEN_EXCEL_FUNCTIONS = (
    "QUERY(",
    "SPARKLINE(",
    "REGEXEXTRACT(",
    "REGEXMATCH(",
    "REGEXREPLACE(",
    "ARRAYFORMULA(",
    "GOOGLEFINANCE(",
    "IMPORTRANGE(",
)


def _border() -> Border:
    side = Side(style="thin", color=COLORS["border"])
    return Border(left=side, right=side, top=side, bottom=side)


class ExcelBackend:
    """Read, write, format, and audit a local .xlsx Trading Log workbook."""

    def __init__(self, path: str):
        self.path = Path(path)
        if not self.path.exists():
            raise FileNotFoundError(
                f"Workbook not found: {self.path}. Run `init --xlsx {self.path}` first."
            )
        self.wb = openpyxl.load_workbook(self.path, data_only=False)
        self.wb_values = openpyxl.load_workbook(self.path, data_only=True)

    def save(self) -> None:
        self.wb.save(self.path)
        self.wb_values = openpyxl.load_workbook(self.path, data_only=True)

    def read_cell(self, sheet: str, coord: str, formula: bool = False) -> Any:
        ws = self.wb[sheet] if formula else self.wb_values[sheet]
        val = ws[coord].value
        if not formula and val is None:
            # Fallback to raw cell if workbook has not been opened/recalculated in Excel yet
            raw = self.wb[sheet][coord].value
            if raw is not None and not (isinstance(raw, str) and raw.startswith("=")):
                return raw
        return val

    def read_rows(
        self,
        sheet: str,
        start_row: int,
        end_row: int,
        start_col: int,
        end_col: int,
        formula: bool = False,
    ) -> List[List[Any]]:
        ws = self.wb[sheet] if formula else self.wb_values[sheet]
        ws_raw = self.wb[sheet]
        rows: List[List[Any]] = []
        max_r = min(end_row, ws_raw.max_row)
        if max_r < start_row:
            return []
        for r in range(start_row, max_r + 1):
            row_vals = []
            for c in range(start_col, end_col + 1):
                v = ws.cell(row=r, column=c).value
                if not formula and v is None:
                    raw = ws_raw.cell(row=r, column=c).value
                    if raw is not None and not (isinstance(raw, str) and raw.startswith("=")):
                        v = raw
                row_vals.append(v)
            rows.append(row_vals)
        return rows

    def write_cell(
        self,
        sheet: str,
        coord: str,
        value: Any,
        num_format: Optional[str] = None,
        align: Optional[str] = None,
        bold: Optional[bool] = None,
    ) -> None:
        ws = self.wb[sheet]
        cell = ws[coord]
        cell.value = value
        if num_format:
            cell.number_format = num_format
        if align:
            cell.alignment = Alignment(horizontal=align, vertical="center")
        if bold is not None:
            cell.font = Font(name="Arial", size=10, bold=bold, color=COLORS["text_dark"])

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
        ws = self.wb[sheet]
        border = _border()
        formats = formats or {}
        aligns = aligns or {}
        for offset, val in enumerate(values):
            col = start_col + offset
            cell = ws.cell(row=row, column=col)
            cell.value = val
            if apply_style:
                cell.font = Font(name="Arial", size=10, bold=False, color=COLORS["text_dark"])
                cell.fill = PatternFill(start_color=COLORS["white"], end_color=COLORS["white"], fill_type="solid")
                cell.border = border
            if col in formats:
                cell.number_format = formats[col]
            if col in aligns:
                cell.alignment = Alignment(horizontal=aligns[col], vertical="center")

    def clear_range(self, sheet: str, start_row: int, end_row: int, start_col: int, end_col: int) -> None:
        ws = self.wb[sheet]
        for r in range(start_row, end_row + 1):
            for c in range(start_col, end_col + 1):
                ws.cell(row=r, column=c).value = None

    def audit(self) -> Dict[str, Any]:
        """Audit all tabs for formula errors, missing tabs, and Excel-incompatible functions."""
        missing_tabs = [t for t in TABS if t not in self.wb.sheetnames]
        errors: List[str] = []
        excel_warnings: List[str] = []
        formula_count = 0

        for name in self.wb.sheetnames:
            ws_f = self.wb[name]
            ws_v = self.wb_values[name]
            for r in range(1, ws_f.max_row + 1):
                for c in range(1, ws_f.max_column + 1):
                    f_val = ws_f.cell(row=r, column=c).value
                    v_val = ws_v.cell(row=r, column=c).value
                    coord = f"{name}!{ws_f.cell(row=r, column=c).coordinate}"
                    if isinstance(f_val, str) and f_val.startswith("="):
                        formula_count += 1
                        upper_f = f_val.upper()
                        for bad_fn in FORBIDDEN_EXCEL_FUNCTIONS:
                            if bad_fn in upper_f:
                                excel_warnings.append(f"{coord} uses Sheets-only function {bad_fn[:-1]}")
                        if any(tok in f_val for tok in ERROR_TOKENS):
                            errors.append(f"{coord}={f_val}")
                    if v_val is not None:
                        s = str(v_val).strip()
                        if s in ERROR_TOKENS:
                            errors.append(f"{coord}={s}")

        return {
            "backend": "excel",
            "target": str(self.path),
            "tabs_present": self.wb.sheetnames,
            "missing_tabs": missing_tabs,
            "formula_count": formula_count,
            "formula_errors": errors,
            "excel_compatibility_warnings": excel_warnings,
            "healthy": (not missing_tabs and not errors and not excel_warnings),
        }
