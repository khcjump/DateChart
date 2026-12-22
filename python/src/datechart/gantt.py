"""Gantt view switching and task refresh logic (ported from UserForm2.frm, Sheet1.cls, Sheet5.cls)."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .config import (
    COL_DUEDATE,
    COL_ITEMOWNER,
    COL_PERCENT,
    COL_SERIALNO,
    COL_STARTDATE,
    COL_STATUS,
    COL_SUBJECT,
    ROW_ITEM_START,
    DateChartConfig,
)
from .workbook import set_columns_hidden

STATUS_PERCENT_MAP: dict[str, float] = {
    "已完成": 1.0,
    "未開始": 0.0,
    "延期": 0.0,
}


@dataclass(slots=True)
class RefreshSummary:
    """Summary of a `refresh_tasks` run."""

    processed_rows: int
    updated_serials: int
    updated_percents: int
    stopped_at_row: int | None


def first_monday_day(year: int, month: int) -> int:
    """Return the day-of-month (1..7) of the first Monday in `year`/`month`."""
    first = date(year, month, 1)
    for offset in range(7):
        candidate = first + timedelta(days=offset)
        if candidate.weekday() == 0:  # Monday
            return candidate.day
    return 1


def update_week_start_day(ws: Worksheet) -> int:
    """Update `DA5` with the first Monday day of the sheet's `C2`/`E2` year/month."""
    year = int(ws.cell(2, 3).value)
    month = int(ws.cell(2, 5).value)
    monday_day = first_monday_day(year, month)
    ws["DA5"].value = monday_day
    return monday_day


def switch_weekview(wb: Workbook, cfg: DateChartConfig) -> None:
    """Switch the task sheet to weekly Gantt view (ported from `UserForm2.switch_weekview`)."""
    ws = wb[cfg.proj_task]
    ws.cell(5, 1).value = "W"

    set_columns_hidden(ws, cfg.daily_gantt_cols, True)
    set_columns_hidden(ws, cfg.weekly_gantt_cols, False)

    if cfg.week_view_use_proj_start:
        ws.cell(2, 3).value = cfg.proj_start_date.year
        ws.cell(2, 5).value = cfg.proj_start_date.month

    update_week_start_day(ws)


def switch_dayview(wb: Workbook, cfg: DateChartConfig, today: date | None = None) -> None:
    """Switch the task sheet to daily Gantt view (ported from `UserForm2.switch_dayview`)."""
    ws = wb[cfg.proj_task]
    ref_today = today or date.today()
    ws.cell(5, 1).value = "D"

    if cfg.day_view_use_today_offset:
        ws.cell(2, 3).value = ref_today.year
        ws.cell(2, 5).value = ref_today.month
        ws.cell(5, 4).value = ref_today.day - cfg.day_view_offset_days
    else:
        ws.cell(5, 4).value = 1

    set_columns_hidden(ws, cfg.daily_gantt_cols, False)
    set_columns_hidden(ws, cfg.weekly_gantt_cols, True)


def redraw(wb: Workbook, cfg: DateChartConfig, today: date | None = None) -> str:
    """Redraw Gantt view based on `A5` (`'W'` or `'D'`), returning the active mode."""
    ws = wb[cfg.proj_task]
    mode = str(ws.cell(5, 1).value or "D").strip().upper()
    if mode == "W":
        switch_weekview(wb, cfg)
        return "W"
    switch_dayview(wb, cfg, today=today)
    return "D"


def jump_to_today(wb: Workbook, cfg: DateChartConfig, today: date | None = None) -> None:
    """Set `C2`/`E2` to current year/month and update `DA5` (ported from `CommandButton3_Click`)."""
    ws = wb[cfg.proj_task]
    ref_today = today or date.today()
    ws.cell(2, 3).value = ref_today.year
    ws.cell(2, 5).value = ref_today.month
    update_week_start_day(ws)


def refresh_tasks(
    wb: Workbook,
    cfg: DateChartConfig,
    fill_blank_placeholders: bool = True,
) -> RefreshSummary:
    """Recalculate serial numbers and sync status -> percent (ported from `CommandButton4_Click`)."""
    ws = wb[cfg.proj_task]
    processed = 0
    updated_serials = 0
    updated_percents = 0
    stopped_at: int | None = None

    for row in range(ROW_ITEM_START, cfg.row_item_end + 1):
        subject_raw = ws.cell(row, COL_SUBJECT).value
        subject = str(subject_raw).strip() if subject_raw is not None else ""

        if subject == "" or subject.startswith("----"):
            if fill_blank_placeholders and subject == "":
                ws.cell(row, COL_SERIALNO).value = "----"
                ws.cell(row, COL_STARTDATE).value = "--------"
                ws.cell(row, COL_DUEDATE).value = "----"
                ws.cell(row, COL_STATUS).value = "----------"
                ws.cell(row, COL_ITEMOWNER).value = "----"
            stopped_at = row
            break

        processed += 1

        if cfg.recalc_serial:
            ws.cell(row, COL_SERIALNO).value = row - ROW_ITEM_START + 1
            updated_serials += 1

        status_raw = ws.cell(row, COL_STATUS).value
        status = str(status_raw).strip() if status_raw is not None else ""
        if status in STATUS_PERCENT_MAP:
            pct_cell = ws.cell(row, COL_PERCENT)
            pct_cell.value = STATUS_PERCENT_MAP[status]
            pct_cell.number_format = "0%"
            updated_percents += 1

    return RefreshSummary(
        processed_rows=processed,
        updated_serials=updated_serials,
        updated_percents=updated_percents,
        stopped_at_row=stopped_at,
    )


def apply_outlook_visibility(wb: Workbook, cfg: DateChartConfig) -> None:
    """Hide or show `Alert` and `Contact` sheets based on `cfg.use_outlook` (Sheet5.cls)."""
    state = "visible" if cfg.use_outlook else "hidden"
    for sheet_name in (cfg.proj_alert, cfg.proj_contact):
        if sheet_name in wb.sheetnames:
            wb[sheet_name].sheet_state = state
