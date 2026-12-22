"""Tests for DateChart2 Python port against DateChart2_v1.4.1.14.xlsm."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from datechart.alert import alert_delay
from datechart.cli import main as cli_main
from datechart.config import COL_PERCENT, COL_STATUS, COL_SUBJECT, load_config
from datechart.export import (
    export_calendar_ics,
    export_tasks_ics,
    generate_alert_emails,
    generate_task_email,
)
from datechart.gantt import (
    first_monday_day,
    jump_to_today,
    redraw,
    refresh_tasks,
    switch_dayview,
    switch_weekview,
)
from datechart.workbook import load_workbook_pair, save_workbook

SAMPLE_XLSM = Path(__file__).resolve().parents[2] / "DateChart2_v1.4.1.14.xlsm"


@pytest.mark.skipif(not SAMPLE_XLSM.exists(), reason="Sample xlsm not found")
def test_load_config_from_sample() -> None:
    wb, _ = load_workbook_pair(SAMPLE_XLSM)
    cfg = load_config(wb)
    assert cfg.proj_id == "DateChart2_1.4"
    assert cfg.proj_task == "Program"
    assert cfg.proj_contact == "Contact"
    assert cfg.proj_alert == "Alert"
    assert cfg.max_items == 500
    assert cfg.daily_gantt_cols == "M:CZ"
    assert cfg.weekly_gantt_cols == "DA:FL"


def test_first_monday_day() -> None:
    # 2025-02-01 is Saturday; first Monday is Feb 3
    assert first_monday_day(2025, 2) == 3
    # 2007-01-01 is Monday
    assert first_monday_day(2007, 1) == 1


@pytest.mark.skipif(not SAMPLE_XLSM.exists(), reason="Sample xlsm not found")
def test_switch_views_and_redraw(tmp_path: Path) -> None:
    wb, _ = load_workbook_pair(SAMPLE_XLSM)
    cfg = load_config(wb)
    ws = wb[cfg.proj_task]

    switch_weekview(wb, cfg)
    assert ws["A5"].value == "W"
    assert ws.column_dimensions["M"].hidden is True
    assert ws.column_dimensions["DA"].hidden is False
    assert ws["C2"].value == cfg.proj_start_date.year
    assert ws["E2"].value == cfg.proj_start_date.month
    assert ws["DA5"].value == first_monday_day(cfg.proj_start_date.year, cfg.proj_start_date.month)

    ref_today = date(2025, 2, 20)
    switch_dayview(wb, cfg, today=ref_today)
    assert ws["A5"].value == "D"
    assert ws.column_dimensions["M"].hidden is False
    assert ws.column_dimensions["DA"].hidden is True
    assert ws["C2"].value == 2025
    assert ws["E2"].value == 2
    assert ws["D5"].value == 20 - cfg.day_view_offset_days

    jump_to_today(wb, cfg, today=date(2025, 3, 10))
    assert ws["C2"].value == 2025
    assert ws["E2"].value == 3
    assert ws["DA5"].value == 3  # 2025-03-03 is Monday

    assert redraw(wb, cfg, today=ref_today) == "D"

    out = save_workbook(wb, tmp_path / "out.xlsx")
    assert out.exists()


@pytest.mark.skipif(not SAMPLE_XLSM.exists(), reason="Sample xlsm not found")
def test_refresh_tasks() -> None:
    wb, _ = load_workbook_pair(SAMPLE_XLSM)
    cfg = load_config(wb)
    cfg.recalc_serial = True
    ws = wb[cfg.proj_task]
    ws.cell(9, COL_STATUS).value = "已完成"
    ws.cell(10, COL_STATUS).value = "延期"
    ws.cell(11, COL_SUBJECT).value = None

    summary = refresh_tasks(wb, cfg)
    assert summary.processed_rows == 2
    assert summary.updated_serials == 2
    assert summary.updated_percents == 2
    assert ws.cell(9, COL_PERCENT).value == 1.0
    assert ws.cell(10, COL_PERCENT).value == 0.0
    assert ws.cell(11, COL_SUBJECT).value is None


@pytest.mark.skipif(not SAMPLE_XLSM.exists(), reason="Sample xlsm not found")
def test_alert_and_exports(tmp_path: Path) -> None:
    wb, wb_val = load_workbook_pair(SAMPLE_XLSM)
    cfg = load_config(wb)
    ws_val = wb_val[cfg.proj_task]

    # Sample has tasks due around 2025-02-15 and 2025-02-20 (from TODAY=2025-02-10 cached)
    items = alert_delay(wb, cfg, days=30, ws_values=ws_val, today=date(2025, 2, 10))
    assert len(items) == 2
    ws_alert = wb[cfg.proj_alert]
    assert ws_alert.cell(7, 2).value == "需求訪談"
    assert ws_alert.cell(7, 9).value == "不通知"

    # Mark row 7 as 通知 and test alert email generation
    ws_alert.cell(7, 9).value = "通知"
    eml_files = generate_alert_emails(wb, cfg, tmp_path / "emls")
    assert len(eml_files) == 1
    eml_text = eml_files[0].read_text(encoding="utf-8")
    assert "user1@mail.com" in eml_text

    task_eml = generate_task_email(wb, cfg, 9, tmp_path / "emls", ws_values=ws_val, today=date(2025, 2, 10))
    assert task_eml.exists()

    todo_ics, todo_count = export_tasks_ics(wb, cfg, tmp_path / "tasks.ics", ws_values=ws_val, today=date(2025, 2, 10))
    assert todo_count == 2
    assert "BEGIN:VTODO" in todo_ics.read_text(encoding="utf-8")

    cal_ics, cal_count = export_calendar_ics(wb, cfg, tmp_path / "cal.ics", ws_values=ws_val, today=date(2025, 2, 10))
    assert cal_count == 2
    assert "BEGIN:VEVENT" in cal_ics.read_text(encoding="utf-8")


@pytest.mark.skipif(not SAMPLE_XLSM.exists(), reason="Sample xlsm not found")
def test_cli_end_to_end(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    out_xlsx = tmp_path / "cli_out.xlsx"
    assert cli_main(["info", str(SAMPLE_XLSM)]) == 0
    captured = capsys.readouterr()
    assert "DateChart2_1.4" in captured.out

    assert cli_main(["weekview", str(SAMPLE_XLSM), "-o", str(out_xlsx)]) == 0
    assert out_xlsx.exists()
