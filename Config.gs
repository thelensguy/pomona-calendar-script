/**
 * All layout- and team-specific settings live here. When the Onestop layout
 * changes, this file (plus the group list in MinistryGroupUtils.gs) should be
 * the only place that needs editing.
 */
const CONFIG = {
  // Tabs named like "7/13-7/19" are schedule weeks; every other tab is ignored.
  weekSheetPattern: /^\d{1,2}\/\d{1,2}-\d{1,2}\/\d{1,2}$/,

  // Rows whose first cell looks like "7/13 Mon" start a new day. These rows
  // also carry the column headers (START / END / WHAT / ...).
  dayRowPattern: /^\d{1,2}\/\d{1,2}\s+[A-Za-z]+/,

  // Header labels as they appear in the day rows. Columns are located by
  // these labels, so the script keeps working if a column moves.
  headers: {
    start: "START",
    end: "END",
    what: "WHAT",
    location: "LOCATION",
    inCharge: "IN CHARGE",
    helpers: "HELPERS",
    notes: "NOTES",
  },

  // Fallback 0-based column indexes if a header label can't be found.
  // B=start, C=end, D=what, E=location, F=in charge, G=helpers, H=notes
  defaultColumns: { start: 1, end: 2, what: 3, location: 4, inCharge: 5, helpers: 6, notes: 7 },

  // The ministry group dropdown is always column A (it has no header label).
  groupColumn: 0,

  // Start-time values that mean "no specific time" — the row becomes an all-day event.
  noTimeValues: ["", "-", "--", "ALL DAY", "VARIOUS", "TBD"],

  // Appended to every description so the script can recognize its own events
  // and never touch ones people created by hand.
  managedMarker: "Synced from Onestop",
  // The old version of the script used this marker. Still recognized so
  // existing events get updated/cleaned up instead of duplicated.
  legacyMarkers: ["Event Managed by WUD"],

  // If a row has a start time but no end time, the event lasts this long.
  defaultDurationMs: 60 * 60 * 1000,

  // Pause between batches of calendar writes to stay under Google's quota.
  batchSize: 20,
  batchSleepMs: 1000,

  // The "UPCOMING CAL" tab: a month-grid overview (columns B–H = Sun–Sat)
  // synced as all-day events to one dedicated calendar. Only today-forward
  // is synced, so past events are never touched.
  majorEvents: {
    sheetPattern: /^UPCOMING CAL/i,
    calendarName: "Major Events",
    color: CalendarApp.Color.TEAL,
  },

  // The "TRAVEL" tab: a flat list of who's away and when, synced one event
  // per row to a dedicated calendar so the team can see who's out at a
  // glance. Only today-forward is synced.
  travel: {
    sheetPattern: /^TRAVEL$/i,
    calendarName: "Travel",
    color: CalendarApp.Color.BROWN,
  },
};
