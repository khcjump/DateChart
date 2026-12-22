"""Cross-platform Outlook replacements: ICS calendar/todo and EML mail drafts.

Ported from `ExportOutlook.bas`, `SendMail.bas`, and `SendMailAlert.alert_mailall`.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from pathlib import Path

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .config import (
    ALERT_ROW_START,
    COL_DESCRIPTION,
    COL_DUEDATE,
    COL_ITEMOWNER,
    COL_PERCENT,
    COL_REALDUEDATE,
    COL_REALSTARTDATE,
    COL_SERIALNO,
    COL_STARTDATE,
    COL_STATUS,
    COL_SUBJECT,
    COL_SYNC_FLAG,
    CONTACT_ROW_END,
    CONTACT_ROW_START,
    ROW_ITEM_START,
    DateChartConfig,
)
from .workbook import format_percent_str, resolve_cell_date

_STATUS_TO_ICAL: dict[str, str] = {
    "未開始": "NEEDS-ACTION",
    "": "NEEDS-ACTION",
    "進行中": "IN-PROCESS",
    "已完成": "COMPLETED",
    "延期": "NEEDS-ACTION",
    "等待某人": "IN-PROCESS",
}


@dataclass(slots=True)
class Contact:
    """Contact entry from the `Contact` worksheet."""

    name: str
    alias: str
    email: str


def load_contacts(wb: Workbook, cfg: DateChartConfig) -> list[Contact]:
    """Load contacts from rows 4..103 of the `Contact` sheet."""
    if cfg.proj_contact not in wb.sheetnames:
        return []
    ws = wb[cfg.proj_contact]
    contacts: list[Contact] = []
    for row in range(CONTACT_ROW_START, CONTACT_ROW_END + 1):
        name = str(ws.cell(row, 2).value or "").strip()
        alias = str(ws.cell(row, 3).value or "").strip()
        email_addr = str(ws.cell(row, 4).value or "").strip()
        if alias and email_addr:
            contacts.append(Contact(name=name or alias, alias=alias, email=email_addr))
    return contacts


def resolve_recipients(owner: str, contacts: list[Contact]) -> list[str]:
    """Return formatted `'Name <email>'` strings matching `owner` alias."""
    target = owner.strip()
    if not target:
        return []
    return [f"{c.name} <{c.email}>" for c in contacts if c.alias == target]


def _ics_escape(text: str) -> str:
    return (
        text.replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\r\n", "\\n")
        .replace("\n", "\\n")
    )


def _fmt_date(d: date | None) -> str:
    return d.strftime("%Y/%m/%d") if d is not None else ""


def export_tasks_ics(
    wb: Workbook,
    cfg: DateChartConfig,
    output_path: str | Path,
    ws_values: Worksheet | None = None,
    today: date | None = None,
) -> tuple[Path, int]:
    """Export incomplete tasks as iCalendar `VTODO` entries (ported from `execle2outlook`)."""
    ref_today = today or date.today()
    ws = wb[cfg.proj_task]
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//DateChart2//Python Port//ZH",
    ]
    count = 0

    for row in range(ROW_ITEM_START, cfg.row_item_end + 1):
        subject = str(ws.cell(row, COL_SUBJECT).value or "").strip()
        if subject == "" or subject.startswith("----"):
            if subject == "":
                continue
            break

        sync_flag = str(ws.cell(row, COL_SYNC_FLAG).value or "").strip()
        if sync_flag == "1":
            continue

        status = str(ws.cell(row, COL_STATUS).value or "").strip()
        if status == "已完成":
            continue

        start_date = resolve_cell_date(
            ws, row, COL_STARTDATE, ws_values=ws_values, today=ref_today
        )
        due_date = resolve_cell_date(
            ws, row, COL_DUEDATE, ws_values=ws_values, today=ref_today
        ) or start_date
        desc = str(ws.cell(row, COL_DESCRIPTION).value or "").strip()

        summary = f"[{cfg.proj_id}]:{subject}"
        ical_status = _STATUS_TO_ICAL.get(status, "NEEDS-ACTION")

        lines.extend(
            [
                "BEGIN:VTODO",
                f"UID:datechart-{cfg.proj_id}-todo-{row}@datechart",
                f"DTSTAMP:{stamp}",
                f"SUMMARY:{_ics_escape(summary)}",
                f"CATEGORIES:{_ics_escape(cfg.proj_id)}",
                f"STATUS:{ical_status}",
            ]
        )
        if desc:
            lines.append(f"DESCRIPTION:{_ics_escape(desc)}")
        if start_date is not None:
            lines.append(f"DTSTART;VALUE=DATE:{start_date.strftime('%Y%m%d')}")
        if due_date is not None:
            lines.append(f"DUE;VALUE=DATE:{due_date.strftime('%Y%m%d')}")
        lines.append("END:VTODO")
        count += 1

    lines.append("END:VCALENDAR")
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8")
    return out, count


def export_calendar_ics(
    wb: Workbook,
    cfg: DateChartConfig,
    output_path: str | Path,
    ws_values: Worksheet | None = None,
    today: date | None = None,
) -> tuple[Path, int]:
    """Export scheduled tasks as all-day `VEVENT` entries (ported from `execle2outlook_sched`)."""
    ref_today = today or date.today()
    ws = wb[cfg.proj_task]
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//DateChart2//Python Port//ZH",
    ]
    count = 0

    for row in range(ROW_ITEM_START, cfg.row_item_end + 1):
        subject = str(ws.cell(row, COL_SUBJECT).value or "").strip()
        if subject == "" or subject.startswith("----"):
            if subject == "":
                continue
            break

        sync_flag = str(ws.cell(row, COL_SYNC_FLAG).value or "").strip()
        if sync_flag == "1":
            continue

        start_date = resolve_cell_date(
            ws, row, COL_STARTDATE, ws_values=ws_values, today=ref_today
        )
        due_date = resolve_cell_date(
            ws, row, COL_DUEDATE, ws_values=ws_values, today=ref_today
        )
        if start_date is None or due_date is None:
            continue

        desc = str(ws.cell(row, COL_DESCRIPTION).value or "").strip()
        summary = f"[{cfg.proj_id}]:{subject}"
        dt_end = due_date + timedelta(days=1)

        lines.extend(
            [
                "BEGIN:VEVENT",
                f"UID:datechart-{cfg.proj_id}-event-{row}@datechart",
                f"DTSTAMP:{stamp}",
                f"SUMMARY:{_ics_escape(summary)}",
                f"CATEGORIES:{_ics_escape(cfg.proj_id)}",
                f"DTSTART;VALUE=DATE:{start_date.strftime('%Y%m%d')}",
                f"DTEND;VALUE=DATE:{dt_end.strftime('%Y%m%d')}",
            ]
        )
        if desc:
            lines.append(f"DESCRIPTION:{_ics_escape(desc)}")
        lines.append("END:VEVENT")
        count += 1

    lines.append("END:VCALENDAR")
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\r\n".join(lines) + "\r\n", encoding="utf-8")
    return out, count


def _write_eml(
    recipients: list[str],
    subject: str,
    body: str,
    output_path: Path,
) -> Path:
    msg = EmailMessage()
    if recipients:
        msg["To"] = ", ".join(recipients)
    msg["Subject"] = subject
    msg["X-Unsent"] = "1"
    msg.set_content(body, charset="utf-8")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(msg.as_bytes())
    return output_path


def generate_task_email(
    wb: Workbook,
    cfg: DateChartConfig,
    row: int,
    output_dir: str | Path,
    ws_values: Worksheet | None = None,
    today: date | None = None,
) -> Path:
    """Create an `.eml` draft for a single task row (ported from `SendMail.Send_Msg`)."""
    if not (ROW_ITEM_START <= row <= cfg.row_item_end):
        raise ValueError(f"Row {row} is outside valid task range {ROW_ITEM_START}..{cfg.row_item_end}")

    ref_today = today or date.today()
    ws = wb[cfg.proj_task]
    subject_name = str(ws.cell(row, COL_SUBJECT).value or "").strip()
    if not subject_name:
        raise ValueError(f"Row {row} has no task subject")

    owner = str(ws.cell(row, COL_ITEMOWNER).value or "").strip()
    if not owner:
        raise ValueError(f"Row {row} has no owner")

    contacts = load_contacts(wb, cfg)
    recipients = resolve_recipients(owner, contacts)

    serial_no = ws.cell(row, COL_SERIALNO).value or ""
    desc = str(ws.cell(row, COL_DESCRIPTION).value or "").strip()
    start_d = resolve_cell_date(ws, row, COL_STARTDATE, ws_values=ws_values, today=ref_today)
    due_d = resolve_cell_date(ws, row, COL_DUEDATE, ws_values=ws_values, today=ref_today)
    real_start_d = resolve_cell_date(ws, row, COL_REALSTARTDATE, ws_values=ws_values, today=ref_today)
    real_due_d = resolve_cell_date(ws, row, COL_REALDUEDATE, ws_values=ws_values, today=ref_today)
    pct_val = ws.cell(row, COL_PERCENT).value
    if pct_val is None and ws_values is not None:
        pct_val = ws_values.cell(row, COL_PERCENT).value
    status = str(ws.cell(row, COL_STATUS).value or "").strip()

    body = (
        f"For {owner}\n\n"
        f"編號：{serial_no}\n"
        f"名稱：{subject_name}\n"
        f"說明：{desc}\n"
        f"預定開始日期：{_fmt_date(start_d)}\n"
        f"預定結束日期：{_fmt_date(due_d)}\n"
        f"實際開始日期：{_fmt_date(real_start_d)}\n"
        f"實際結束日期：{_fmt_date(real_due_d)}\n"
        f"進度：{format_percent_str(pct_val)}\n"
        f"狀況：{status}\n"
        f"負責：{owner}\n\n"
    )
    mail_subject = f"[{cfg.proj_id}]：{subject_name}"
    out_file = Path(output_dir) / f"task_row_{row}.eml"
    return _write_eml(recipients, mail_subject, body, out_file)


def generate_alert_emails(
    wb: Workbook,
    cfg: DateChartConfig,
    output_dir: str | Path,
) -> list[Path]:
    """Create `.eml` drafts for `Alert` rows marked `'通知'` (ported from `alert_mailall`)."""
    ws_alert = wb[cfg.proj_alert]
    contacts = load_contacts(wb, cfg)
    generated: list[Path] = []

    for row in range(ALERT_ROW_START, cfg.alert_row_end + 1):
        serial_raw = ws_alert.cell(row, 1).value
        if serial_raw is None or str(serial_raw).strip() == "":
            break

        notify_flag = str(ws_alert.cell(row, 9).value or "").strip()
        if notify_flag != "通知":
            continue

        subject_name = str(ws_alert.cell(row, 2).value or "").strip()
        desc = str(ws_alert.cell(row, 3).value or "").strip()
        start_d = resolve_cell_date(ws_alert, row, 4)
        due_d = resolve_cell_date(ws_alert, row, 5)
        pct_str = format_percent_str(ws_alert.cell(row, 6).value)
        status = str(ws_alert.cell(row, 7).value or "").strip()
        owner = str(ws_alert.cell(row, 8).value or "").strip()

        recipients = resolve_recipients(owner, contacts)
        body = (
            f"編號：{serial_raw}\n"
            f"名稱：{subject_name}\n"
            f"說明：{desc}\n"
            f"預定開始日期：{_fmt_date(start_d)}\n"
            f"預定結束日期：{_fmt_date(due_d)}\n"
            f"進度：{pct_str}\n"
            f"狀況：{status}\n"
            f"負責：{owner}\n\n"
        )
        mail_subject = f"[{cfg.proj_id}]：{subject_name}"
        out_file = Path(output_dir) / f"alert_row_{row}.eml"
        generated.append(_write_eml(recipients, mail_subject, body, out_file))

    return generated
