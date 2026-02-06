# Excel to Google Calendar

A Python CLI application that imports events from an Excel file into Google Calendar.
The program supports both Gregorian and Persian (Jalali) date formats and handles
duplicate, overlapping, and past events in a safe and interactive way.

This project was developed as a university assignment.

---

## Features

- Read events from an Excel (.xlsx) file
- Support for Persian (Jalali) and Gregorian date formats
- Google Calendar OAuth 2.0 authentication
- Automatic handling of expired OAuth tokens
- Prevention of creating past events
- Detection of duplicate events
- Detection of overlapping events
- Interactive conflict resolution:
  - Skip the new event
  - Replace existing event(s)
  - Keep both events (marked as tentative)

---

## Supported Date Formats

The following date formats are supported in the Excel file:

- 1403/12/08 14:00  (Persian / Jalali)
- 1403-12-08 14:00  (Persian / Jalali)
- 2025-02-26 14:00  (Gregorian)

All dates are converted internally to timezone-aware Gregorian timestamps.

---

## Excel File Format

The Excel file must contain the following columns (case-insensitive):

| start time | end time | job | description |
|-----------|----------|-----|-------------|

Example row:

| 1403/12/08 14:00 | 1403/12/08 16:00 | AI Class | University lecture |

---

## Project Structure

excel-to-google-calendar/
├── main.py
├── requirements.txt
├── sample.xlsx
├── README.md
└── .gitignore


credentials.json and token.json are generated locally and are intentionally excluded
from version control for security reasons.

---

## Installation

1. Clone the repository:

git clone https://github.com/Amir-Shafaat/excel-to-google-calendar.git
cd excel-to-google-calendar


2. Install dependencies:

pip install -r requirements.txt


3. Google API setup:

- Create a project in Google Cloud Console
- Enable Google Calendar API
- Create an OAuth 2.0 Client ID (Application type: Desktop)
- Download credentials.json
- Place credentials.json in the project root directory

---

## Usage

1. Prepare the Excel file with the required columns
2. Run the script:

python main.py


During execution:
- Past events are skipped
- Duplicate events are rejected
- Overlapping events trigger an interactive prompt asking how to proceed
- OAuth tokens are refreshed automatically when expired

---

## Notes

- OAuth tokens are stored locally in token.json
- Credential files are not committed to GitHub
- Internet access is required
- The script runs in interactive command-line mode

---

## Author

Amir, Reza
