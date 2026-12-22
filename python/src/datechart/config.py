"""Global constants and Config worksheet loader (ported from GB.bas)."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from typing import Any

from openpyxl.workbook import Workbook

# Table constants from GB.bas
ROW_ITEM_START = 9

COL_SERIALNO = 1
COL_SUBJECT = 2
COL_DESCRIPTION = 3
COL_STARTDATE = 4
COL_DUEDATE = 5
COL_REALSTARTDATE = 6
COL_REALDUEDATE = 7
COL_PERCENT = 8
COL_STATUS = 9
COL_ITEMOWNER = 10
COL_WEEKLY_FLAG = 11
COL_SYNC_FLAG = 12

AP_BRANCH = "DateChart2"
AP_VERSION = "1.4"

DEFAULT_CONFIG_SHEET = "Config"
CONTACT_ROW_START = 4
CONTACT_ROW_END = 103
ALERT_ROW_START = 7


def _to_date(value: Any, fallback: date) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%Y-%m-%d", "%Y/%m/%d"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return fallback


@dataclass(slots=True)
class DateChartConfig:
    """Configuration parsed from the `Config` worksheet."""

    proj_id: str = "DateChart2_1.4"
    proj_task: str = "Program"
    proj_contact: str = "Contact"
    proj_alert: str = "Alert"
    max_items: int = 500
    recalc_serial: bool = False
    daily_gantt_cols: str = "M:CZ"
    weekly_gantt_cols: str = "DA:FL"
    use_outlook: bool = False
    quick_hide_cols: str = "C:C,D:E,F:G,K:L"
    week_view_use_proj_start: bool = True
    proj_start_date: date = date(2007, 1, 1)
    day_view_use_today_offset: bool = True
    day_view_offset_days: int = 14

    @property
    def row_item_end(self) -> int:
        return ROW_ITEM_START + self.max_items - 1

    @property
    def alert_row_end(self) -> int:
        return ALERT_ROW_START + (self.row_item_end - ROW_ITEM_START)


def load_config(wb: Workbook, config_sheet: str = DEFAULT_CONFIG_SHEET) -> DateChartConfig:
    """Load `DateChartConfig` from the workbook's `Config` sheet."""
    ws = wb[config_sheet]

    def cell_str(row: int, col: int = 2, default: str = "") -> str:
        val = ws.cell(row, col).value
        return str(val).strip() if val is not None else default

    def cell_int(row: int, col: int = 2, default: int = 0) -> int:
        val = ws.cell(row, col).value
        try:
            return int(val)
        except (TypeError, ValueError):
            return default

    max_items = cell_int(12, 2, 500)
    recalc_raw = cell_str(13, 2, "不重新計算")
    outlook_raw = cell_str(16, 2, "沒有用MS OUTLOOK")
    week_switch_raw = cell_str(22, 2, "Yes")
    day_switch_raw = cell_str(24, 2, "Yes")

    return DateChartConfig(
        proj_id=cell_str(4, 2, "DateChart2_1.4"),
        proj_task=cell_str(5, 2, "Program"),
        proj_contact=cell_str(7, 2, "Contact"),
        proj_alert=cell_str(8, 2, "Alert"),
        max_items=max_items,
        recalc_serial=(recalc_raw == "重新計算"),
        daily_gantt_cols=cell_str(14, 2, "m:cz").upper(),
        weekly_gantt_cols=cell_str(15, 2, "da:fl").upper(),
        use_outlook=(outlook_raw != "沒有用MS OUTLOOK"),
        quick_hide_cols=cell_str(17, 2, "C:C,D:E,F:G,K:L").upper(),
        week_view_use_proj_start=(week_switch_raw.lower() == "yes"),
        proj_start_date=_to_date(ws.cell(23, 2).value, date(2007, 1, 1)),
        day_view_use_today_offset=(day_switch_raw.lower() == "yes"),
        day_view_offset_days=cell_int(25, 2, 14),
    )
