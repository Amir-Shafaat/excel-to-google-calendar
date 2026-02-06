"""
Excel → Google Calendar Importer
--------------------------------
Features:
- Reads events from Excel
- Supports Gregorian and Persian (Jalali) dates
- Prevents past events
- Detects duplicates
- Detects overlapping events
- Asks user how to resolve conflicts
- Handles expired OAuth tokens automatically

Author: Amir, Reza
"""

import os
import re
import pandas as pd
from datetime import datetime
import pytz
import jdatetime

from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError


# ===================== CONFIGURATION =====================

SCOPES = ['https://www.googleapis.com/auth/calendar']
TIMEZONE = 'Asia/Tehran'
CALENDAR_ID = 'primary'

REQUIRED_COLUMNS = ['start time', 'end time', 'job', 'description']


# ===================== AUTHENTICATION =====================

def authenticate_google_calendar():
    """
    Authenticates the user via OAuth2 and returns
    an authorized Google Calendar service instance.

    Automatically refreshes expired tokens.
    """
    creds = None

    if os.path.exists('token.json'):
        creds = Credentials.from_authorized_user_file('token.json', SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(
                'credentials.json', SCOPES
            )
            creds = flow.run_local_server(port=0)

        with open('token.json', 'w') as token:
            token.write(creds.to_json())

    return build('calendar', 'v3', credentials=creds)


# ===================== EXCEL HANDLING =====================

def read_excel(file_path):
    """
    Reads an Excel file and validates required columns.
    Column names are normalized to lowercase.
    """
    df = pd.read_excel(file_path)

    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
        .str.lower()
    )

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    # Remove incomplete rows
    return df.dropna(subset=['start time', 'end time', 'job'])


# ===================== DATE PARSING =====================

def parse_persian_datetime(value):
    """
    Parses Persian (Jalali) datetime strings such as:
    1403/12/08 14:30
    1403-12-08 14:30

    Returns a Gregorian datetime or None.
    """
    value = str(value).strip()

    match = re.match(
        r'(\d{4})[/-](\d{1,2})[/-](\d{1,2})\s+(\d{1,2}):(\d{2})',
        value
    )
    if not match:
        return None

    jy, jm, jd, h, m = map(int, match.groups())
    jy = int(jy)

    #Jalali year sanity check
    if jy > 1500:
        return None #Not a valid Jalali year
    h = int(h) if h else 0
    m = int(m) if m else 0
    
    return jdatetime.datetime(jy, jm, jd, h, m).togregorian()



def to_iso_datetime(value, tz_name):
    """
    Converts Excel / string datetime values into
    timezone-aware ISO-8601 strings.
    Supports Persian and Gregorian formats.
    """
    tz = pytz.timezone(tz_name)

    persian_dt = parse_persian_datetime(value)
    if persian_dt:
        dt = persian_dt
    else:
        if isinstance(value, pd.Timestamp):
            dt = value.to_pydatetime()
        else:
            dt = pd.to_datetime(value).to_pydatetime()

    if dt.tzinfo is None:
        dt = tz.localize(dt)
    else:
        dt = dt.astimezone(tz)

    return dt.isoformat()


# ===================== GOOGLE CALENDAR =====================

def create_event(service, start, end, title, description, tentative=False):
    """
    Creates an event in Google Calendar.
    Tentative events are marked transparent.
    """
    event = {
        'summary': f"[TENTATIVE] {title}" if tentative else title,
        'description': description,
        'start': {'dateTime': start, 'timeZone': TIMEZONE},
        'end': {'dateTime': end, 'timeZone': TIMEZONE},
    }

    if tentative:
        event['transparency'] = 'transparent'

    try:
        return service.events().insert(
            calendarId=CALENDAR_ID,
            body=event
        ).execute()

    except HttpError as e:
        # Handle expired or revoked token
        if e.resp.status in (401, 403):
            print("⚠ Token expired. Re-authenticating...")
            if os.path.exists("token.json"):
                os.remove("token.json")
            service = authenticate_google_calendar()
            return service.events().insert(
                calendarId=CALENDAR_ID,
                body=event
            ).execute()
        else:
            raise


def get_overlapping_events(service, start_iso, end_iso):
    """
    Returns calendar events overlapping the given time range.
    """
    events = service.events().list(
        calendarId=CALENDAR_ID,
        timeMin=start_iso,
        timeMax=end_iso,
        singleEvents=True,
        orderBy='startTime'
    ).execute()

    return events.get('items', [])


def delete_events(service, events):
    """
    Deletes a list of Google Calendar events.
    """
    for e in events:
        service.events().delete(
            calendarId=CALENDAR_ID,
            eventId=e['id']
        ).execute()


# ===================== USER INTERACTION =====================

def ask_user_conflict_action(existing_events, new_title, start, end):
    """
    Prompts user to decide how to handle overlapping events.
    """
    print("\n⚠ OVERLAPPING EVENTS DETECTED")
    print(f"New event: {new_title} | {start} → {end}\n")

    for i, e in enumerate(existing_events, 1):
        s = e['start'].get('dateTime')
        e_ = e['end'].get('dateTime')
        print(f"{i}. {e.get('summary')} | {s} → {e_}")

    print("\nChoose action:")
    print("[1] Skip new event")
    print("[2] Replace existing event(s)")
    print("[3] Keep both (tentative)")

    while True:
        choice = input("> ").strip()
        if choice in ("1", "2", "3"):
            return choice


# ===================== MAIN PIPELINE =====================

def process_excel_to_calendar(excel_path):
    """
    Main pipeline:
    Excel → validation → conflict detection → calendar insertion
    """
    service = authenticate_google_calendar()
    df = read_excel(excel_path)

    now = datetime.now(pytz.timezone(TIMEZONE))
    success = failed = 0

    for idx, row in df.iterrows():
        try:
            start = to_iso_datetime(row['start time'], TIMEZONE)
            end = to_iso_datetime(row['end time'], TIMEZONE)

            start_dt = datetime.fromisoformat(start)
            end_dt = datetime.fromisoformat(end)

            if start_dt < now:
                raise ValueError("Event is in the past")

            if start_dt >= end_dt:
                raise ValueError("Invalid time range")

            title = str(row['job']).strip()
            description = str(row.get('description', '')).strip()

            if not title:
                raise ValueError("Empty job title")

            overlapping = get_overlapping_events(service, start, end)

            # Exact duplicate detection
            for e in overlapping:
                if e.get('summary') == title and e['start'].get('dateTime') == start:
                    raise ValueError("Duplicate event exists")

            if overlapping:
                action = ask_user_conflict_action(overlapping, title, start, end)

                if action == "1":
                    continue
                elif action == "2":
                    delete_events(service, overlapping)
                    create_event(service, start, end, title, description)
                else:
                    create_event(service, start, end, title, description, tentative=True)
            else:
                create_event(service, start, end, title, description)

            print(f"✔ Event processed: {title}")
            success += 1

        except Exception as e:
            print(f"✖ Row {idx + 1} skipped: {e}")
            failed += 1

    print("\n===== SUMMARY =====")
    print(f"Events created: {success}")
    print(f"Failed rows:   {failed}")


# ===================== ENTRY POINT =====================

if __name__ == "__main__":
    process_excel_to_calendar("a.xlsx")
