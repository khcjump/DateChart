"""Alert generation for delayed or upcoming tasks (ported from SendMailAlert.bas & Sheet4.cls)."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
from typing import Any

from openpyxl.workbook import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

from .config import (
    ALERT_ROW_START,
    COL_DESCRIPTION,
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
from .workbook import parse_percent, resolve_cell_date


@dataclass(slots=True)
class AlertItem:
    """A task flagged by `alert_delay`."""

    source_row: int
    serial_no: Any
    subject: str
    description: str
    start_date: date | None
    due_date: date | None
    percent: float | None
    status: str
    owner: str
    notify: str = "不通知"


def _clear_alert_rows(ws_alert: Worksheet, start_row: int, end_row: int) -> None:
    for row in range(start_row, end_row + 1):
        for col in range(1, 10):
            ws_alert.cell(row, col).value = None
    ws_alert.data_validations.dataValidation.clear()


def alert_delay(
    wb: Workbook,
    cfg: DateChartConfig,
    days: int = 0,
    ws_values: Worksheet | None = None,
    today: date | None = None,
) -> list[AlertItem]:
    """Populate the `Alert` worksheet with incomplete tasks due before `today + days`.

    Ported from `SendMailAlert.alert_delay` and `Sheet4.cls`.
    """
    ref_today = today or date.today()
    cutoff = ref_today + timedelta(days=days)

    ws_task = wb[cfg.proj_task]
    ws_alert = wb[cfg.proj_alert]

    if days == 0:
        ws_alert.cell(3, 6).value = "Delay"
    else:
        ws_alert.cell(3, 3).value = days
        ws_alert.cell(3, 6).value = f"{days} D 待辦事項"

    _clear_alert_rows(ws_alert, ALERT_ROW_START, cfg.alert_row_end)

    items: list[AlertItem] = []
    cur_w_row = ALERT_ROW_START - 1

    for row in range(ROW_ITEM_START, cfg.row_item_end + 1):
        subj_raw = ws_task.cell(row, COL_SUBJECT).value
        subject = str(subj_raw).strip() if subj_raw is not None else ""

        if subject == "" or subject.startswith("----"):
            sep_row = cur_w_row + 1
            ws_alert.cell(sep_row, 1).value = ""
            ws_alert.cell(sep_row, 2).value = "--------------------"
            ws_alert.cell(sep_row, 3).value = "--------"
            ws_alert.cell(sep_row, 4).value = "----"
            ws_alert.cell(sep_row, 5).value = "----"
            ws_alert.cell(sep_row, 6).value = "------"
            ws_alert.cell(sep_row, 7).value = "----"
            ws_alert.cell(sep_row, 8).value = "----"
            ws_alert.cell(sep_row, 9).value = ""
            break

        status_raw = ws_task.cell(row, COL_STATUS).value
        status = str(status_raw).strip() if status_raw is not None else ""
        if status == "已完成":
            continue

        due_date = resolve_cell_date(
            ws_task, row, COL_DUEDATE, ws_values=ws_values, today=ref_today
        )
        if due_date is None or due_date >= cutoff:
            continue

        start_date = resolve_cell_date(
            ws_task, row, COL_STARTDATE, ws_values=ws_values, today=ref_today
        )
        pct_raw = ws_task.cell(row, COL_PERCENT).value
        pct = parse_percent(pct_raw)
        if pct is None and ws_values is not None:
            pct = parse_percent(ws_values.cell(row, COL_PERCENT).value)

        serial_no = ws_task.cell(row, COL_SERIALNO).value
        desc_raw = ws_task.cell(row, COL_DESCRIPTION).value
        desc = str(desc_raw).strip() if desc_raw is not None else ""
        owner_raw = ws_task.cell(row, COL_ITEMOWNER).value
        owner = str(owner_raw).strip() if owner_raw is not None else ""

        cur_w_row += 1
        ws_alert.cell(cur_w_row, 1).value = serial_no
        ws_alert.cell(cur_w_row, 2).value = subject
        ws_alert.cell(cur_w_row, 3).value = desc

        c_start = ws_alert.cell(cur_w_row, 4)
        c_start.value = start_date
        c_start.number_format = "m/d"

        c_due = ws_alert.cell(cur_w_row, 5)
        c_due.value = due_date
        c_due.number_format = "m/d"

        c_pct = ws_alert.cell(cur_w_row, 6)
        c_pct.value = pct if pct is not None else 0.0
        c_pct.number_format = "0%"

        ws_alert.cell(cur_w_row, 7).value = status
        ws_alert.cell(cur_w_row, 8).value = owner
        ws_alert.cell(cur_w_row, 9).value = "不通知"

        items.append(
            AlertItem(
                source_row=row,
                serial_no=serial_no,
                subject=subject,
                description=desc,
                start_date=start_date,
                due_date=due_date,
                percent=pct,
                status=status,
                owner=owner,
            )
        )

    if cur_w_row >= ALERT_ROW_START:
        dv = DataValidation(type="list", formula1='"通知,不通知"', allow_blank=False)
        ws_alert.add_data_validation(dv)
        dv.add(f"I{ALERT_ROW_START}:I{cur_w_row}")

    return items
