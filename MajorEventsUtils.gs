/**
 * Sync for the "UPCOMING CAL" tab — a month-grid overview where columns B–H
 * are Sunday–Saturday, each week starts with a date header row ("Jul 19" ...
 * "Jul 25"), and the rows below hold event cells. Everything becomes an
 * all-day event on one dedicated calendar (CONFIG.majorEvents.calendarName).
 *
 * - Merged cells spanning several day columns become one multi-day event.
 * - Same-name events that continue into the next week block are stitched
 *   into a single continuous event (e.g. a mission trip crossing weeks).
 * - Row 1 is a color legend (background color → ministry area); when an
 *   event cell's color matches, the area is noted in the description.
 * - Only today-forward is synced, so past events are never touched.
 */
function syncMajorEvents(dryRun, report) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .find(s => !s.isSheetHidden() && CONFIG.majorEvents.sheetPattern.test(s.getName()));
  if (!sheet) {
    Logger.log("No UPCOMING CAL tab found — skipping major events sync.");
    return;
  }

  const today = startOfToday();
  const startYear = inferSchoolYearStart();
  const { events, horizon } = parseMajorEventsGrid(sheet, today, startYear, report);
  Logger.log(`Major events: ${events.length} upcoming event(s) found in "${sheet.getName()}"`);

  const wanted = {};
  for (const ev of events) {
    const key = `allday;${ev.start.getTime()};${ev.endExclusive.getTime()};${ev.name}`;
    wanted[key] = buildMajorEventDetails(ev);
  }

  const hasNewEvents = Object.keys(wanted).length > 0;
  const calendar = hasNewEvents
    ? getOrCreateCalendar(CONFIG.majorEvents.calendarName, CONFIG.majorEvents.color, dryRun)
    : CalendarApp.getCalendarsByName(CONFIG.majorEvents.calendarName)[0];

  if (calendar && horizon > today) {
    reconcileExistingEvents(calendar, wanted, calendar.getEvents(today, horizon), dryRun, report);
  }
  for (const key of Object.keys(wanted)) {
    createCalendarEvent(calendar, wanted[key], dryRun, report);
  }
}

/** The first calendar year of the school year, from the doc title ("... 2025-2026 ..."). */
function inferSchoolYearStart() {
  const match = SpreadsheetApp.getActiveSpreadsheet().getName().match(/(\d{4})\s*-\s*(\d{4})/);
  return match ? Number(match[1]) : new Date().getFullYear();
}

/**
 * Reads the grid into a list of {name, start, endExclusive, area, links},
 * filtered to events that end today or later, plus the sweep horizon (the
 * day after the last date in the sheet).
 */
function parseMajorEventsGrid(sheet, today, startYear, report) {
  const numRows = sheet.getLastRow();
  const numCols = sheet.getLastColumn();
  if (numRows === 0) return { events: [], horizon: today };

  const range = sheet.getRange(1, 1, numRows, numCols);
  const values = range.getDisplayValues();
  const backgrounds = range.getBackgrounds();
  const richText = range.getRichTextValues();

  const areaByColor = readAreaLegend(values[0], backgrounds[0]);

  // Index merged ranges so multi-day events are read once, from their top-left cell.
  const mergeByTopLeft = {};
  const coveredByMerge = {};
  for (const merged of range.getMergedRanges()) {
    mergeByTopLeft[`${merged.getRow() - 1};${merged.getColumn() - 1}`] = merged;
    for (let r = merged.getRow(); r <= merged.getLastRow(); r++) {
      for (let c = merged.getColumn(); c <= merged.getLastColumn(); c++) {
        if (r === merged.getRow() && c === merged.getColumn()) continue;
        coveredByMerge[`${r - 1};${c - 1}`] = true;
      }
    }
  }

  // The grid has no years, so they're inferred: the first date row anchors to
  // the school year from the doc title, and each later date bumps the year
  // whenever the dates wrap around (Dec → Jan).
  const yearState = { year: null, prev: null };
  const rawEvents = [];
  let dayByColumn = null;
  let horizon = today;

  for (let r = 1; r < numRows; r++) {
    const dateRow = tryParseDateRow(values[r], yearState, startYear);
    if (dateRow) {
      dayByColumn = dateRow.byColumn;
      const after = addDays(dateRow.max, 1);
      if (after > horizon) horizon = after;
      continue;
    }
    if (!dayByColumn) continue;

    for (const key of Object.keys(dayByColumn)) {
      const c = Number(key);
      if (coveredByMerge[`${r};${c}`]) continue;
      const name = normalizeTitle(values[r][c]);
      if (!name) continue;

      // A merge spanning day columns means the event covers those days.
      const merged = mergeByTopLeft[`${r};${c}`];
      let endCol = merged ? merged.getLastColumn() - 1 : c;
      while (endCol > c && !(endCol in dayByColumn)) endCol--;

      rawEvents.push({
        name: name,
        start: dayByColumn[c],
        endExclusive: addDays(dayByColumn[endCol], 1),
        area: areaByColor[backgrounds[r][c]] || "",
        links: getLinks(richText[r][c]),
      });
    }
  }

  return { events: stitchAndFilter(rawEvents, today), horizon: horizon };
}

/** Maps legend-row background colors to area labels ("College", "Youth", ...). */
function readAreaLegend(legendRow, legendBackgrounds) {
  const byColor = {};
  for (let c = 1; c < legendRow.length; c++) {
    const label = legendRow[c].trim();
    if (label) byColor[legendBackgrounds[c]] = label;
  }
  return byColor;
}

/**
 * If the row is a week's date header ("Jul 19" ... "Jul 25"), returns the
 * date for each day column plus the week's last date; otherwise null.
 * Years are tracked in yearState across calls (see parseMajorEventsGrid).
 */
function tryParseDateRow(row, yearState, startYear) {
  const parsed = [];
  for (let c = 1; c < row.length; c++) {
    const monthDay = parseMonthDay(row[c]);
    if (monthDay) parsed.push({ col: c, monthDay: monthDay });
  }
  if (parsed.length < 4) return null; // not a date header row

  const byColumn = {};
  let max = null;
  for (const { col, monthDay } of parsed) {
    const date = nextChronoDate(monthDay, yearState, startYear);
    byColumn[col] = date;
    if (!max || date > max) max = date;
  }
  return { byColumn: byColumn, max: max };
}

/**
 * Joins same-name events that continue directly into the next week block
 * (the grid splits multi-week spans at week boundaries), then drops
 * everything that ended before today.
 */
function stitchAndFilter(rawEvents, today) {
  rawEvents.sort((a, b) => a.name.localeCompare(b.name) || a.start - b.start);

  const stitched = [];
  for (const ev of rawEvents) {
    const prev = stitched[stitched.length - 1];
    if (prev && prev.name === ev.name && prev.endExclusive.getTime() === ev.start.getTime()) {
      prev.endExclusive = ev.endExclusive;
      if (!prev.area) prev.area = ev.area;
      prev.links = [...new Set([...prev.links, ...ev.links])];
    } else {
      stitched.push(Object.assign({}, ev));
    }
  }
  return stitched.filter(ev => ev.endExclusive > today);
}

/** Calendar event payload for a major event (all-day, with area + links in the description). */
function buildMajorEventDetails(ev) {
  const sections = [];
  if (ev.area) sections.push(`<b>Area:</b> ${ev.area}`);
  if (ev.links.length > 0) sections.push(`<b>Links:</b>\n${ev.links.join("\n")}`);
  sections.push(`<i>${CONFIG.managedMarker}</i>`);

  return {
    name: ev.name,
    allDay: true,
    start: ev.start,
    end: ev.endExclusive,
    options: {
      location: "",
      description: sections.join("\n\n"),
    },
  };
}
