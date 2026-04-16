"""
Automated email pipeline: queues pre-filled Outlook calendar invites from schedule.xlsx.
Opens each invite link, waits for you to complete sending, then press Enter to advance.
All details come from the Detailed Assignments sheet in schedule.xlsx.
"""

import re
import webbrowser
from pathlib import Path
from urllib.parse import quote

import pandas as pd
from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Paths: schedule.xlsx Detailed Assignments; interviewer emails from dataset
# ---------------------------------------------------------------------------
SCRIPT_DIR = Path(__file__).resolve().parent
INTERVIEWER_AVAILABILITY_PATH = SCRIPT_DIR / "datasets" / "interviewer_availability.xlsx"
INVITE_SENT_COL = "Invite Sent"
INVITE_SENT_EXCEL_COL = 7  # column G

# Outlook compose URL: must open the new-event form in the SCNO shared mailbox context.
# RSO.SCNO only exists at this calendar; it's not selectable on the generic compose page.
# Try: .../calendar/RSO.SCNO@msu.edu/deeplink/compose (mailbox + deeplink)
# If that still opens month view, try: .../owa/?path=/calendar/action/compose&... (and add mailbox param if you find one)
OUTLOOK_COMPOSE_BASE = "https://outlook.office.com/calendar/RSO.SCNO@msu.edu/deeplink/compose"

# Interview week: used to convert "February 2nd (Monday)" etc. to real dates
DATE_STRING_TO_ISO = {
    "February 2nd (Monday)": "2026-02-02",
    "February 3rd (Tuesday)": "2026-02-03",
    "February 4th (Wednesday)": "2026-02-04",
    "February 5th (Thursday)": "2026-02-05",
}

# "8 AM - 9 AM" -> (start_hour, end_hour) in 24h
TIME_RANGE_RE = re.compile(r"(\d{1,2})\s*AM\s*-\s*(\d{1,2})\s*AM|(\d{1,2})\s*PM\s*-\s*(\d{1,2})\s*PM", re.I)


def parse_time_range(time_str: str) -> tuple[str, str]:
    """Convert '8 AM - 9 AM' to ('08:00', '09:00'); '12 PM - 1 PM' to ('12:00', '13:00')."""
    if pd.isna(time_str):
        return "09:00", "10:00"
    s = str(time_str).strip()
    m = TIME_RANGE_RE.search(s)
    if not m:
        return "09:00", "10:00"
    g = m.groups()
    if g[0] is not None and g[1] is not None:
        start_h = int(g[0]) if g[0] != "12" else 12
        end_h = int(g[1]) if g[1] != "12" else 12
        return f"{start_h:02d}:00", f"{end_h:02d}:00"
    if g[2] is not None and g[3] is not None:
        start_h = int(g[2]) if g[2] != "12" else 12
        end_h = int(g[3]) if g[3] != "12" else 12
        start_h = start_h + 12 if start_h < 12 else start_h
        end_h = end_h + 12 if end_h < 12 else end_h
        return f"{start_h:02d}:00", f"{end_h:02d}:00"
    return "09:00", "10:00"


def load_interviewer_emails(interviewer_path: Path) -> dict[str, str]:
    """
    Load name -> email from interviewer_availability.xlsx.
    Uses Full Name / Name and MSU Email Address / Email. Returns dict for lookup by name.
    """
    if not interviewer_path.exists():
        return {}
    df = pd.read_excel(interviewer_path)
    name_col = "Full Name" if "Full Name" in df.columns else "Name"
    email_col = "MSU Email Address" if "MSU Email Address" in df.columns else "Email"
    if name_col not in df.columns or email_col not in df.columns:
        return {}
    out = {}
    for _, row in df.iterrows():
        name = str(row.get(name_col, "")).strip()
        email = str(row.get(email_col, "")).strip()
        if name and email and "@" in email:
            out[name] = email
    return out


def build_outlook_calendar_url(
    date_str: str,
    time_str: str,
    candidate_name: str,
    candidate_email: str,
    interviewer_emails: list[str],
) -> str:
    """
    Build Outlook Office 365 calendar compose URL in the SCNO shared mailbox context.
    Candidate and all available interviewer emails are added to the invite (to=) so you can remove some in Outlook.
    """
    base = OUTLOOK_COMPOSE_BASE
    iso_date = DATE_STRING_TO_ISO.get(date_str, "2025-02-02")
    start_time, end_time = parse_time_range(time_str)
    startdt = f"{iso_date}T{start_time}:00"
    enddt = f"{iso_date}T{end_time}:00"

    subject = quote(f"SCNO Round 1 Interview - {candidate_name}")
    location = quote("Russell Palmer Center, Broad College of Business, 651 N Shaw Ln, East Lansing, MI 48824")
    # Outlook calendar body uses HTML; plain \n is ignored
    body_html = (
        f"<p>Date: {date_str}<br>Time: {time_str}<br>"
        "Location: Russell Palmer Center</p>"
        "<p><strong>What to expect:</strong></p>"
        "<ul>"
        "<li>Please arrive on time and wait for your interviewer(s) to take you to the Deloitte Foundation Interview Suite.</li>"
        "<li>45 minutes total: 15 min behavioral, 30 min case</li>"
        "<li>Dress: business professional</li>"
        "<li>Bring: pencil and notepad/notebook</li>"
        "</ul>"
        "<p>Please email us 12 hours beforehand to reschedule or cancel your interview.</p>"
    )
    body = quote(body_html)
    # to= accepts comma-separated emails: candidate + all available interviewers (narrow down by deleting in Outlook)
    to_list = [e for e in [candidate_email] + list(interviewer_emails) if e and "@" in e]
    to_param = quote(",".join(to_list)) if to_list else ""

    params = [
        f"subject={subject}",
        f"location={location}",
        f"startdt={quote(startdt)}",
        f"enddt={quote(enddt)}",
        f"body={body}",
    ]
    if to_param:
        params.append(f"to={to_param}")

    return base + "?" + "&".join(params)


def load_schedule(schedule_path: Path) -> pd.DataFrame:
    """Load Detailed Assignments sheet from schedule.xlsx."""
    if not schedule_path.exists():
        raise FileNotFoundError(f"Schedule not found: {schedule_path}. Run the interviewer scheduler first.")
    xl = pd.ExcelFile(schedule_path)
    if "Detailed Assignments" not in xl.sheet_names:
        raise ValueError('schedule.xlsx must contain a sheet named "Detailed Assignments".')
    return pd.read_excel(schedule_path, sheet_name="Detailed Assignments")


def _is_invite_sent(row: dict) -> bool:
    """True if this row is already marked as invite sent (checks boolean truth)."""
    if INVITE_SENT_COL not in row:
        return False
    val = row.get(INVITE_SENT_COL)
    if pd.isna(val):
        return False
    if isinstance(val, bool):
        return val
    # Backwards compat: Excel/strings like "TRUE", "Yes"
    if isinstance(val, str):
        return val.strip().lower() in ("true", "yes", "1")
    return bool(val)


def run_pipeline(schedule_path: Path) -> None:
    """Queue pre-filled Outlook calendar invites; open link, then Enter to advance.
    Uses the 'Invite Sent' column in Detailed Assignments to skip already-sent invites
    and records each send so restarts do not reschedule people."""
    print("Loading schedule from", schedule_path)
    df = load_schedule(schedule_path)

    print("Loading interviewer emails from", INTERVIEWER_AVAILABILITY_PATH)
    name_to_email = load_interviewer_emails(INTERVIEWER_AVAILABILITY_PATH)
    if not name_to_email:
        print("Warning: No interviewer emails loaded. Calendar invites will only include the candidate.")

    # Columns from Detailed Assignments (Date, Time, Room, Candidate Name, Candidate Email, Available Interviewers, Invite Sent)
    date_col = "Date"
    time_col = "Time"
    room_col = "Room"
    name_col = "Candidate Name"
    email_col = "Candidate Email"
    available_interviewers_col = "Available Interviewers"

    for c in [date_col, time_col, room_col, name_col, email_col, available_interviewers_col]:
        if c not in df.columns:
            raise ValueError(f"Schedule missing column: {c}")

    rows = df.to_dict("records")
    # Only process rows that have not yet had their invite sent (avoids rescheduling on restart)
    to_process: list[tuple[int, dict]] = []
    for i, row in enumerate(rows):
        if _is_invite_sent(row):
            continue
        excel_row = i + 2  # data starts at row 2 in Excel
        to_process.append((excel_row, row))

    already_sent = len(rows) - len(to_process)
    if already_sent:
        print(f"Already sent: {already_sent} invite(s) (skipping).")
    if not to_process:
        print("No remaining invites to send. All interviews in this schedule have already been sent.")
        return

    total = len(to_process)
    print(f"\nRemaining to send: {total} invite(s). Opening Outlook calendar invite for each.")
    print("Complete the send in Outlook, then press Enter in this terminal to go to the next.\n")

    wb = load_workbook(schedule_path)
    detail_sheet = wb["Detailed Assignments"]
    wb.save(schedule_path)

    for idx, (excel_row, row) in enumerate(to_process, start=1):
        date_str = str(row[date_col]).strip()
        time_str = str(row[time_col]).strip()
        room = int(row[room_col]) if pd.notna(row[room_col]) else 1
        candidate_name = str(row[name_col]).strip()
        candidate_email = str(row[email_col]).strip() if pd.notna(row[email_col]) else ""

        # Available Interviewers column has comma-separated names; resolve to emails via interviewer_availability.xlsx
        if pd.notna(row.get(available_interviewers_col)):
            cell = str(row[available_interviewers_col])
            names = [s.strip() for s in cell.split(",") if s.strip()]
            interviewer_emails = [name_to_email.get(n, "") for n in names]
            interviewer_emails = [e for e in interviewer_emails if e and "@" in e]
        else:
            interviewer_emails = []

        url = build_outlook_calendar_url(
            date_str=date_str,
            time_str=time_str,
            candidate_name=candidate_name,
            candidate_email=candidate_email,
            interviewer_emails=interviewer_emails,
        )

        print(f"[{idx}/{total}] {candidate_name} - {date_str} - {time_str} - Room {room}")
        print("Opening Outlook calendar invite in browser...")
        webbrowser.open_new(url)
        if idx < total:
            input("Press Enter when you have finished sending this invite, then we'll continue to the next candidate. ")
        else:
            print("Last candidate. Press Enter to exit.")
            input()

        # Record that this invite was sent so we don't reschedule on restart
        detail_sheet.cell(row=excel_row, column=INVITE_SENT_EXCEL_COL, value=True)
        wb.save(schedule_path)

    print("Done. All invite links have been processed.")


if __name__ == "__main__":
    run_pipeline(Path('Round1Schedule.xlsx'))
