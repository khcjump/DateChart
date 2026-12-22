"""Workbook loading, saving, and formula-aware value helpers."""

from __future__ import annotations

import re
import warnings
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

_CELL_OFFSET_RE = re.compile(r"^=\s*\$?([A-Za-z]+)\$?(\d+)\s*([+-]\s*\d+)?\s*$")
_TODAY_OFFSET_RE = re.compile(r"^=\s*TODAY\(\s*\)\s*([+-]\s*\d+)?\s*$", re.IGNORECASE)


def load_workbook_pair(
    path: str | Path,
    keep_vba: bool = False,
) -> tuple[Workbook, Workbook]:
    """Load both formula-preserving and cached-value workbooks.

    Suppresses openpyxl's DrawingML / unknown-extension warnings for `.xlsm`
    files so CLI output stays clean.
    """
    file_path = Path(path)
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        wb = openpyxl.load_workbook(file_path, data_only=False, keep_vba=keep_vba)
        wb_values = openpyxl.load_workbook(file_path, data_only=True, keep_vba=False)
    return wb, wb_values


def save_workbook(wb: Workbook, output_path: str | Path) -> Path:
    """Save workbook to `output_path`, creating parent directories if needed."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def parse_column_range(range_str: str) -> tuple[int, int]:
    """Parse an Excel column range like `'M:CZ'` into 1-based `(start_col, end_col)`."""
    parts = [p.strip().upper() for p in range_str.split(":") if p.strip()]
    if len(parts) != 2:
        raise ValueError(f"Invalid column range: {range_str!r}")
    return column_index_from_string(parts[0]), column_index_from_string(parts[1])


def set_columns_hidden(ws: Worksheet, range_str: str, hidden: bool) -> None:
    """Hide or unhide all columns in an Excel range like `'M:CZ'`."""
    start_col, end_col = parse_column_range(range_str)
    for col_idx in range(start_col, end_col + 1):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].hidden = hidden


def _coerce_date(val: Any) -> date | None:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        s = val.strip()
        if not s or s.startswith("----"):
            return None
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(s, fmt).date()
            except ValueError:
                continue
    return None


def resolve_cell_date(
    ws: Worksheet,
    row: int,
    col: int,
    ws_values: Worksheet | None = None,
    today: date | None = None,
    _depth: int = 0,
) -> date | None:
    """Resolve a cell's date value, falling back to simple formula evaluation."""
    if _depth > 8:
        return None
    ref_today = today or date.today()

    raw = ws.cell(row, col).value
    direct = _coerce_date(raw)
    if direct is not None:
        return direct

    if isinstance(raw, str) and raw.startswith("="):
        m_today = _TODAY_OFFSET_RE.match(raw)
        if m_today:
            offset = int(m_today.group(1).replace(" ", "")) if m_today.group(1) else 0
            return ref_today + timedelta(days=offset)

        m_ref = _CELL_OFFSET_RE.match(raw)
        if m_ref:
            ref_col = column_index_from_string(m_ref.group(1).upper())
            ref_row = int(m_ref.group(2))
            offset = int(m_ref.group(3).replace(" ", "")) if m_ref.group(3) else 0
            base_date = resolve_cell_date(
                ws, ref_row, ref_col, ws_values=ws_values, today=ref_today, _depth=_depth + 1
            )
            if base_date is not None:
                return base_date + timedelta(days=offset)

    if ws_values is not None:
        return _coerce_date(ws_values.cell(row, col).value)

    return None


def parse_percent(value: Any) -> float | None:
    """Convert cell progress (`0.5`, `'50%'`, etc.) to a float in `0.0..1.0`."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        s = value.strip()
        if not s or s.startswith("----"):
            return None
        if s.endswith("%"):
            try:
                return float(s[:-1].strip()) / 100.0
            except ValueError:
                return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def format_percent_str(value: Any) -> str:
    """Format a progress value as `'55%'`."""
    pct = parse_percent(value)
    if pct is None:
        return ""
    return f"{pct * 100:.0f}%"
