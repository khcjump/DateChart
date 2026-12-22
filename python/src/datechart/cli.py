"""CLI and interactive control panel for DateChart2 (ported from UserForm2.frm)."""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from .alert import alert_delay
from .config import (
    COL_DUEDATE,
    COL_ITEMOWNER,
    COL_PERCENT,
    COL_SERIALNO,
    COL_STARTDATE,
    COL_STATUS,
    COL_SUBJECT,
    ROW_ITEM_START,
    load_config,
)
from .export import (
    export_calendar_ics,
    export_tasks_ics,
    generate_alert_emails,
    generate_task_email,
)
from .gantt import (
    apply_outlook_visibility,
    jump_to_today,
    redraw,
    refresh_tasks,
    switch_dayview,
    switch_weekview,
)
from .workbook import (
    format_percent_str,
    load_workbook_pair,
    resolve_cell_date,
    save_workbook,
)


def _default_output_path(input_path: Path, in_place: bool, keep_vba: bool) -> Path:
    if in_place:
        return input_path
    ext = ".xlsm" if keep_vba else ".xlsx"
    return input_path.with_name(f"{input_path.stem}_py{ext}")


def _cmd_info(args: argparse.Namespace) -> int:
    wb, wb_val = load_workbook_pair(args.file)
    cfg = load_config(wb)
    ws = wb[cfg.proj_task]
    ws_val = wb_val[cfg.proj_task]

    print(f"Project ID : {cfg.proj_id}")
    print(f"Task Sheet : {cfg.proj_task} (view={ws.cell(5, 1).value}, {ws.cell(2, 3).value}/{ws.cell(2, 5).value})")
    print(f"Max Items  : {cfg.max_items} (rows {ROW_ITEM_START}..{cfg.row_item_end})")
    print(f"Recalc No. : {cfg.recalc_serial}")
    print(f"Outlook    : {cfg.use_outlook}")
    print("-" * 72)

    for row in range(ROW_ITEM_START, cfg.row_item_end + 1):
        subj = str(ws.cell(row, COL_SUBJECT).value or "").strip()
        if not subj or subj.startswith("----"):
            break
        serial = ws.cell(row, COL_SERIALNO).value
        start_d = resolve_cell_date(ws, row, COL_STARTDATE, ws_values=ws_val)
        due_d = resolve_cell_date(ws, row, COL_DUEDATE, ws_values=ws_val)
        pct = format_percent_str(ws.cell(row, COL_PERCENT).value or ws_val.cell(row, COL_PERCENT).value)
        status = ws.cell(row, COL_STATUS).value or ""
        owner = ws.cell(row, COL_ITEMOWNER).value or ""
        print(f"Row {row:3d} | #{serial} | {subj} | {start_d} ~ {due_d} | {pct:>4} | {status} | {owner}")

    return 0


def _save_after(wb, args: argparse.Namespace) -> Path:
    out = Path(args.output) if args.output else _default_output_path(Path(args.file), args.in_place, args.keep_vba)
    return save_workbook(wb, out)


def _cmd_workbook_action(args: argparse.Namespace, action: str) -> int:
    wb, wb_val = load_workbook_pair(args.file, keep_vba=args.keep_vba)
    cfg = load_config(wb)
    today = date.fromisoformat(args.today) if getattr(args, "today", None) else date.today()

    if action == "redraw":
        mode = redraw(wb, cfg, today=today)
        apply_outlook_visibility(wb, cfg)
        print(f"Redrawn Gantt view: mode={mode}")
    elif action == "dayview":
        switch_dayview(wb, cfg, today=today)
        print("Switched to daily Gantt view (D)")
    elif action == "weekview":
        switch_weekview(wb, cfg)
        print("Switched to weekly Gantt view (W)")
    elif action == "today":
        jump_to_today(wb, cfg, today=today)
        print(f"Updated view month to {today.year}/{today.month}")
    elif action == "refresh":
        summary = refresh_tasks(wb, cfg, fill_blank_placeholders=not args.no_placeholders)
        print(
            f"Refreshed {summary.processed_rows} tasks "
            f"(serials={summary.updated_serials}, percents={summary.updated_percents})"
        )
    elif action == "alert":
        items = alert_delay(wb, cfg, days=args.days, ws_values=wb_val[cfg.proj_task], today=today)
        print(f"Generated {len(items)} alert items (days={args.days})")
        for item in items:
            print(f"  - [{item.serial_no}] {item.subject} (due={item.due_date}, owner={item.owner})")

    out = _save_after(wb, args)
    print(f"Saved: {out}")
    return 0


def _cmd_export_ics(args: argparse.Namespace) -> int:
    wb, wb_val = load_workbook_pair(args.file)
    cfg = load_config(wb)
    ws_val = wb_val[cfg.proj_task]
    if args.mode == "tasks":
        out, count = export_tasks_ics(wb, cfg, args.output, ws_values=ws_val)
    else:
        out, count = export_calendar_ics(wb, cfg, args.output, ws_values=ws_val)
    print(f"Exported {count} {args.mode} entries to {out}")
    return 0


def _cmd_export_eml(args: argparse.Namespace) -> int:
    wb, wb_val = load_workbook_pair(args.file)
    cfg = load_config(wb)
    if args.from_alert:
        files = generate_alert_emails(wb, cfg, args.output)
        print(f"Generated {len(files)} alert email drafts in {args.output}")
    elif args.row is not None:
        out = generate_task_email(wb, cfg, args.row, args.output, ws_values=wb_val[cfg.proj_task])
        print(f"Generated task email draft: {out}")
    else:
        print("Specify --row R or --from-alert", file=sys.stderr)
        return 2
    return 0


def _cmd_menu(args: argparse.Namespace) -> int:
    wb, wb_val = load_workbook_pair(args.file, keep_vba=args.keep_vba)
    cfg = load_config(wb)
    ws_val = wb_val[cfg.proj_task]
    dirty = False

    actions = {
        "1": "重繪視圖 (Redraw)",
        "2": "切換日別檢視 (Day View)",
        "3": "切換週別檢視 (Week View)",
        "4": "跳至今日年月 (Today)",
        "5": "重整編號與進度 (Refresh)",
        "6": "產生逾期/待辦警示 (Alert)",
        "7": "匯出待辦事項 (.ics VTODO)",
        "8": "匯出行事曆 (.ics VEVENT)",
        "9": "儲存並離開 (Save & Exit)",
        "0": "不儲存離開 (Exit)",
    }

    while True:
        print(f"\n=== DateChart2 ({cfg.proj_id}) ===")
        for k, label in actions.items():
            print(f"  {k}. {label}")
        choice = input("請選擇操作 [0-9]: ").strip()

        if choice == "1":
            mode = redraw(wb, cfg)
            dirty = True
            print(f"已重繪視圖: {mode}")
        elif choice == "2":
            switch_dayview(wb, cfg)
            dirty = True
            print("已切換為日別檢視 (D)")
        elif choice == "3":
            switch_weekview(wb, cfg)
            dirty = True
            print("已切換為週別檢視 (W)")
        elif choice == "4":
            jump_to_today(wb, cfg)
            dirty = True
            print("已更新至今日年月")
        elif choice == "5":
            summary = refresh_tasks(wb, cfg)
            dirty = True
            print(f"已重整 {summary.processed_rows} 筆任務")
        elif choice == "6":
            days_str = input("預先警示天數 (0=Delay, 預設 0): ").strip()
            days = int(days_str) if days_str else 0
            items = alert_delay(wb, cfg, days=days, ws_values=ws_val)
            dirty = True
            print(f"已產生 {len(items)} 筆警示至 {cfg.proj_alert}")
        elif choice == "7":
            out_path = input("輸出 .ics 路徑 (預設 tasks.ics): ").strip() or "tasks.ics"
            out, count = export_tasks_ics(wb, cfg, out_path, ws_values=ws_val)
            print(f"已匯出 {count} 筆待辦至 {out}")
        elif choice == "8":
            out_path = input("輸出 .ics 路徑 (預設 calendar.ics): ").strip() or "calendar.ics"
            out, count = export_calendar_ics(wb, cfg, out_path, ws_values=ws_val)
            print(f"已匯出 {count} 筆事件至 {out}")
        elif choice == "9":
            if dirty or args.output:
                out = _save_after(wb, args)
                print(f"已儲存至 {out}")
            return 0
        elif choice == "0":
            return 0
        else:
            print("無效選項，請重新輸入。")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="datechart", description="DateChart2 Python CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    def add_common_wb_flags(p: argparse.ArgumentParser) -> None:
        p.add_argument("file", help="Path to .xlsm or .xlsx workbook")
        p.add_argument("-o", "--output", help="Output workbook path")
        p.add_argument("--in-place", action="store_true", help="Overwrite input file")
        p.add_argument("--keep-vba", action="store_true", help="Preserve VBA macros (.xlsm)")

    p_info = sub.add_parser("info", help="Show project config and tasks")
    p_info.add_argument("file", help="Path to .xlsm or .xlsx workbook")

    for name, help_text in [
        ("redraw", "Redraw Gantt view based on A5"),
        ("dayview", "Switch to daily Gantt view"),
        ("weekview", "Switch to weekly Gantt view"),
        ("today", "Set C2/E2 to today's year/month"),
    ]:
        p = sub.add_parser(name, help=help_text)
        add_common_wb_flags(p)
        if name != "weekview":
            p.add_argument("--today", help="Override today date (YYYY-MM-DD)")

    p_ref = sub.add_parser("refresh", help="Recalculate serials and sync status -> percent")
    add_common_wb_flags(p_ref)
    p_ref.add_argument("--no-placeholders", action="store_true", help="Do not write ---- placeholders")

    p_alert = sub.add_parser("alert", help="Populate Alert sheet with delayed/upcoming tasks")
    add_common_wb_flags(p_alert)
    p_alert.add_argument("--days", type=int, default=0, help="Lookahead days (0 = overdue only)")
    p_alert.add_argument("--today", help="Override today date (YYYY-MM-DD)")

    p_ics = sub.add_parser("export-ics", help="Export tasks or schedule to iCalendar (.ics)")
    p_ics.add_argument("file", help="Path to .xlsm or .xlsx workbook")
    p_ics.add_argument("--mode", choices=["tasks", "calendar"], default="tasks")
    p_ics.add_argument("-o", "--output", required=True, help="Output .ics file path")

    p_eml = sub.add_parser("export-eml", help="Generate .eml email drafts from Contact sheet")
    p_eml.add_argument("file", help="Path to .xlsm or .xlsx workbook")
    p_eml.add_argument("--row", type=int, help="Task row number in Program sheet")
    p_eml.add_argument("--from-alert", action="store_true", help="Export Alert rows marked '通知'")
    p_eml.add_argument("-o", "--output", required=True, help="Output directory for .eml files")

    p_menu = sub.add_parser("menu", help="Interactive control panel (UserForm2 equivalent)")
    add_common_wb_flags(p_menu)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "info":
        return _cmd_info(args)
    if args.command in ("redraw", "dayview", "weekview", "today", "refresh", "alert"):
        return _cmd_workbook_action(args, args.command)
    if args.command == "export-ics":
        return _cmd_export_ics(args)
    if args.command == "export-eml":
        return _cmd_export_eml(args)
    if args.command == "menu":
        return _cmd_menu(args)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
