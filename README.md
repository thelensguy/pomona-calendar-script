# Pomona Calendar Script

A Google Apps Script that syncs a church team's weekly schedule ("Onestop") from Google Sheets into Google Calendar — one calendar per ministry group, kept automatically in sync.

## What it does

- Reads weekly schedule tabs named like `7/13-7/19`, where each row is an event (start/end time, what, location, in charge, helpers, notes) tagged with a ministry group.
- Mirrors each row into a dedicated Google Calendar per group (e.g. College, Youth, Childcare, Older Staff), color-coded.
- Also syncs two extra tabs if present:
  - **UPCOMING CAL** — a month-grid overview, synced as all-day events to a "Major Events" calendar.
  - **TRAVEL** — a flat "who's away and when" list, synced to a "Travel" calendar.
- Re-running the sync creates, updates, or deletes calendar events to match the sheet — events it created are tagged in their description so it never touches events people made by hand.
- Only touches today-forward; past events are left alone.
- Can run manually from a spreadsheet menu, or automatically every night via a time-based trigger.

## Usage

From the Google Sheet (once the script is bound to it via Apps Script):

- **📅 Calendar Sync → Sync to Calendar** — runs the real sync.
- **📅 Calendar Sync → Dry Run** — logs what would change without touching any calendar.
- **📅 Calendar Sync → Enable/Disable Nightly Auto-Sync** — toggles an automatic run around 2 AM.

## File structure

| File | Responsibility |
|---|---|
| `Main.gs` | Entry points, menu setup, orchestrates the full sync |
| `Config.gs` | Layout settings — column headers, tab name patterns, markers |
| `MinistryGroupUtils.gs` | Ministry group list and their calendar colors |
| `SyncUtils.gs` | Diffs "what the sheet wants" against calendar state and applies it |
| `EventUtils.gs` | Builds event details from a parsed row |
| `DateUtils.gs` | Date/time parsing for the sheet's schedule format |
| `MajorEventsUtils.gs` | Syncs the UPCOMING CAL tab |
| `TravelUtils.gs` | Syncs the TRAVEL tab |

Column headers, tab name patterns, and the ministry group list are all defined in `Config.gs` and `MinistryGroupUtils.gs` — if the sheet layout changes, those are the only files that should need editing.

## Setup

This script is meant to be bound to a specific Google Sheet (Extensions → Apps Script). It has no external dependencies and no hardcoded IDs — it reads whichever spreadsheet it's bound to via `SpreadsheetApp.getActiveSpreadsheet()`.
