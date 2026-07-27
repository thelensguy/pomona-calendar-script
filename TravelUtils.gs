/**
 * Sync for the "TRAVEL" tab — a flat "who's out" list: Name, From When,
 * (Time), To When, (Time), Reason. Each row becomes one event, named
 * "<Name> - Out", on a dedicated calendar (CONFIG.travel.calendarName).
 *
 * - A row with no time on either side (or blank/"All Day") becomes a
 *   multi-day all-day event spanning From When through To When.
 * - A row with real times becomes a timed event (e.g. a specific dinner or
 *   service window).
 * - Descriptive but unparseable time text (e.g. "Afternoon/evening") falls
 *   back to all-day, with the original text preserved in the description
 *   instead of being discarded.
 * - Only today-forward is synced, so past trips are never touched.
 */
function syncTravel(dryRun, report) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .find(s => !s.isSheetHidden() && CONFIG.travel.sheetPattern.test(s.getName()));
  if (!sheet) {
    Logger.log("No TRAVEL tab found — skipping travel sync.");
    return;
  }

  const today = startOfToday();
  const startYear = inferSchoolYearStart();
  const { events, horizon } = parseTravelSheet(sheet, today, startYear, report);
  Logger.log(`Travel: ${events.length} upcoming trip(s) found in "${sheet.getName()}"`);

  const wanted = {};
  for (const ev of events) {
    const key = ev.allDay
      ? `allday;${ev.start.getTime()};${ev.endExclusive.getTime()};${ev.name}`
      : `${ev.start.getTime()};${ev.endExclusive.getTime()};${ev.name}`;
    wanted[key] = buildTravelEventDetails(ev);
  }

  const hasNewEvents = Object.keys(wanted).length > 0;
  const calendar = hasNewEvents
    ? getOrCreateCalendar(CONFIG.travel.calendarName, CONFIG.travel.color, dryRun)
    : CalendarApp.getCalendarsByName(CONFIG.travel.calendarName)[0];

  if (calendar && horizon > today) {
    reconcileExistingEvents(calendar, wanted, calendar.getEvents(today, horizon), dryRun, report);
  }
  for (const key of Object.keys(wanted)) {
    createCalendarEvent(calendar, wanted[key], dryRun, report);
  }
}

/**
 * Reads the tab into a list of travel events, filtered to trips that end
 * today or later, plus the sweep horizon (the day after the last trip ends).
 */
function parseTravelSheet(sheet, today, startYear, report) {
  const numRows = sheet.getLastRow();
  const numCols = sheet.getLastColumn();
  if (numRows === 0) return { events: [], horizon: today };

  const range = sheet.getRange(1, 1, numRows, numCols);
  const values = range.getDisplayValues();
  const richText = range.getRichTextValues();

  const headerRow = values.findIndex(row => row.some(c => c.trim().toUpperCase() === "NAME"));
  if (headerRow === -1) {
    report.skipped.push(`${sheet.getName()}: couldn't find the "Name" header row`);
    return { events: [], horizon: today };
  }
  const cols = readTravelColumnMap(values[headerRow]);

  const events = [];
  let horizon = today;

  for (let r = headerRow + 1; r < numRows; r++) {
    const ev = parseTravelRow(sheet.getName(), values[r], richText[r], r + 1, cols, startYear, report);
    if (!ev) continue;
    events.push(ev);
    if (ev.endExclusive > horizon) horizon = ev.endExclusive;
  }

  return { events: events.filter(ev => ev.endExclusive > today), horizon: horizon };
}

/** Maps header labels to column indexes; the Time columns follow their Date column. */
function readTravelColumnMap(headerRow) {
  const find = label => headerRow.findIndex(c => c.trim().toUpperCase() === label);
  const findContains = substr => headerRow.findIndex(c => c.trim().toUpperCase().includes(substr));

  const name = find("NAME");
  const fromDate = find("FROM WHEN");
  const toDate = find("TO WHEN");
  const reason = findContains("REASON");

  return {
    name: name !== -1 ? name : 0,
    fromDate: fromDate !== -1 ? fromDate : 1,
    fromTime: (fromDate !== -1 ? fromDate : 1) + 1,
    toDate: toDate !== -1 ? toDate : 3,
    toTime: (toDate !== -1 ? toDate : 3) + 1,
    reason: reason !== -1 ? reason : 5,
  };
}

/** Parses one travel row, or returns null for a blank row / unrecoverable date. */
function parseTravelRow(sheetName, row, richTextRow, rowNumber, cols, startYear, report) {
  const name = normalizeTitle(cellText(row, cols.name));
  if (!name) return null;

  const where = `${sheetName} row ${rowNumber}`;
  const fromText = cellText(row, cols.fromDate);
  const fromMonthDay = parseTravelDate(fromText);
  if (!fromMonthDay) {
    report.skipped.push(`${where}: can't read From When date "${fromText}" for "${name}"`);
    return null;
  }
  const fromDate = schoolYearDate(fromMonthDay, startYear);

  const toText = cellText(row, cols.toDate);
  const toMonthDay = parseTravelDate(toText);
  let toDate = toMonthDay ? schoolYearDate(toMonthDay, startYear) : fromDate;
  if (toDate < fromDate) toDate = fromDate;

  const fromTimeText = cellText(row, cols.fromTime);
  const toTimeText = cellText(row, cols.toTime);
  const fromTime = parseTimeOfDay(fromDate, fromTimeText);
  const toTime = toTimeText ? parseTimeOfDay(toDate, toTimeText) : null;

  let start, endExclusive, allDay, timeNote = "";
  if (fromTime) {
    allDay = false;
    start = fromTime;
    endExclusive = toTime || new Date(fromTime.getTime() + CONFIG.defaultDurationMs);
    if (endExclusive < start) endExclusive = new Date(endExclusive.getTime() + MS_PER_DAY);
  } else {
    allDay = true;
    start = fromDate;
    endExclusive = addDays(toDate, 1);
    // fromTime is undefined (not null) when the text was descriptive but
    // unreadable, e.g. "Afternoon/evening" — keep it instead of dropping it.
    if (fromTime === undefined && fromTimeText) timeNote = fromTimeText;
  }

  return {
    name: `${name} - Out`,
    start: start,
    endExclusive: endExclusive,
    allDay: allDay,
    reason: cellText(row, cols.reason),
    timeNote: timeNote,
    links: getLinks(richTextRow[cols.reason]),
  };
}

/** Parses a "Sat | Jul 25" (or plain "Jul 25") travel-sheet date cell. */
function parseTravelDate(text) {
  if (!text) return null;
  const parts = text.split("|");
  return parseMonthDay(parts[parts.length - 1]);
}

/** Calendar event payload for one travel row. */
function buildTravelEventDetails(ev) {
  const sections = [];
  if (ev.reason) sections.push(`<b>Reason:</b> ${ev.reason}`);
  if (ev.timeNote) sections.push(`<b>Note:</b> ${ev.timeNote}`);
  if (ev.links.length > 0) sections.push(`<b>Links:</b>\n${ev.links.join("\n")}`);
  sections.push(`<i>${CONFIG.managedMarker}</i>`);

  return {
    name: ev.name,
    allDay: ev.allDay,
    start: ev.start,
    end: ev.endExclusive,
    options: {
      location: "",
      description: sections.join("\n\n"),
    },
  };
}
