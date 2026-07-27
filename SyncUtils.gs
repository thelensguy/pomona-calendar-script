/**
 * Core sync logic: read the week tabs into a "wanted" event set, then diff
 * that against the calendars and create / update / delete as needed.
 */

/**
 * Reads one week tab and adds every schedule row to `wanted`.
 * `wanted` is keyed by group, then by an event key encoding start/end/name so
 * unchanged events can be matched against what's already on the calendar.
 */
function parseWeekSheet(sheet, wanted, days, report) {
  const numRows = sheet.getLastRow();
  const numCols = sheet.getLastColumn();
  if (numRows === 0) return;

  const range = sheet.getRange(1, 1, numRows, numCols);
  const values = range.getDisplayValues();
  const richText = range.getRichTextValues();
  const fontLines = range.getFontLines(); // strikethrough = cancelled
  const mergedRanges = range.getMergedRanges();

  let cols = null;       // column map, read from the first day row's headers
  let currentDay = null; // the date that rows below a day row belong to

  for (let r = 0; r < numRows; r++) {
    const row = values[r];
    const rowNumber = r + 1;
    const firstCell = cellText(row, CONFIG.groupColumn);

    // Day rows ("7/13 Mon") set the date and carry the column headers.
    if (CONFIG.dayRowPattern.test(firstCell)) {
      try {
        currentDay = parseDayLabel(firstCell);
        days.push(currentDay);
        if (!cols) cols = readColumnMap(row);
      } catch (e) {
        report.skipped.push(`${sheet.getName()} row ${rowNumber}: ${e.message}`);
        currentDay = null;
      }
      continue;
    }
    if (!currentDay) continue;

    parseEventRow(sheet.getName(), row, richText[r], fontLines[r], mergedRanges,
                  rowNumber, currentDay, cols, wanted, report);
  }
}

/** Parses a single schedule row into `wanted`, or records why it was skipped. */
function parseEventRow(sheetName, row, richTextRow, fontLineRow, mergedRanges,
                       rowNumber, day, cols, wanted, report) {
  const group = cellText(row, CONFIG.groupColumn);
  const where = `${sheetName} row ${rowNumber}`;

  // Full-width merged rows (e.g. FAMILY NIGHT) have their title in the merged
  // cell instead of the What column, and always become all-day events.
  const mergedTitle = getMergedRowTitle(mergedRanges, rowNumber, row);
  const name = normalizeTitle(mergedTitle || cellText(row, cols.what));

  if (!group && !name) return; // blank row

  // Strikethrough on the group or What cell means the event was cancelled.
  if (fontLineRow[CONFIG.groupColumn] === "line-through" ||
      fontLineRow[cols.what] === "line-through") {
    return;
  }

  if (!group) {
    report.skipped.push(`${where}: no ministry group selected for "${name}"`);
    return;
  }
  if (!isMinistryGroup(group)) {
    report.skipped.push(`${where}: unknown ministry group "${group}"`);
    return;
  }
  if (!name) return; // group chip with nothing scheduled

  const start = mergedTitle ? null : parseTimeOfDay(day, cellText(row, cols.start));
  let end = mergedTitle ? null : parseTimeOfDay(day, cellText(row, cols.end));

  if (start === undefined) {
    report.skipped.push(`${where}: can't read start time "${cellText(row, cols.start)}" for "${name}"`);
    return;
  }
  if (end === undefined) {
    report.skipped.push(`${where}: can't read end time "${cellText(row, cols.end)}" for "${name}" — using default duration`);
    end = null;
  }

  let key;
  let details;
  if (start === null) {
    // No start time — all-day event.
    key = `allday;${day.getTime()};${addDays(day, 1).getTime()};${name}`;
    details = buildEventDetails(day, name, null, null, true, row, richTextRow, cols);
  } else {
    if (end === null) end = new Date(start.getTime() + CONFIG.defaultDurationMs);
    if (end < start) end = new Date(end.getTime() + MS_PER_DAY); // ends after midnight
    key = `${start.getTime()};${end.getTime()};${name}`;
    details = buildEventDetails(day, name, start, end, false, row, richTextRow, cols);
  }

  if (!wanted[group]) wanted[group] = {};
  wanted[group][key] = details;
}

/** Maps header labels (START, END, ...) to column indexes, with fallbacks. */
function readColumnMap(dayRow) {
  const cols = Object.assign({}, CONFIG.defaultColumns);
  for (const [key, label] of Object.entries(CONFIG.headers)) {
    const index = dayRow.findIndex(cell => cell.trim().toUpperCase() === label);
    if (index !== -1) cols[key] = index;
  }
  return cols;
}

/**
 * If this row is a full-width merged banner (like FAMILY NIGHT), returns its
 * text; otherwise null.
 */
function getMergedRowTitle(mergedRanges, rowNumber, row) {
  for (const merged of mergedRanges) {
    if (merged.getRow() === rowNumber &&
        merged.getLastRow() === rowNumber &&
        merged.getNumColumns() > 2) {
      const title = cellText(row, merged.getColumn() - 1);
      if (title) return title;
    }
  }
  return null;
}

/** Calendar titles are single-line; collapse any line breaks in the What cell. */
function normalizeTitle(text) {
  return text.replace(/\s*\n\s*/g, " ").trim();
}

/** Applies the parsed sheet data to the calendars (or just reports, on dry run). */
function applyToCalendars(wanted, days, dryRun, report) {
  const uniqueDays = [...new Map(days.map(d => [d.getTime(), d])).values()];

  // Include every known group — not just ones with rows this time — so events
  // whose rows were removed from the sheet still get cleaned up.
  const groups = new Set([...Object.keys(wanted), ...MINISTRY_GROUP_COLORS.keys()]);

  for (const group of groups) {
    const wantedForGroup = wanted[group] || {};
    const hasNewEvents = Object.keys(wantedForGroup).length > 0;
    const calendar = hasNewEvents
      ? getOrCreateCalendar(group, getMinistryGroupColor(group), dryRun)
      : CalendarApp.getCalendarsByName(group)[0];

    if (calendar) {
      const existing = collectEventsForDays(calendar, uniqueDays);
      reconcileExistingEvents(calendar, wantedForGroup, existing, dryRun, report);
    }
    // Whatever wasn't matched against an existing event gets created.
    for (const key of Object.keys(wantedForGroup)) {
      createCalendarEvent(calendar, wantedForGroup[key], dryRun, report);
    }
  }
}

/**
 * Walks every existing calendar event in the synced date range and decides
 * its fate: managed events still in the sheet are updated in place (and
 * removed from `wantedForGroup` so they aren't re-created), managed events no
 * longer in the sheet are deleted, and hand-made events are left alone.
 */
function reconcileExistingEvents(calendar, wantedForGroup, existingEvents, dryRun, report) {
  const seen = {}; // event key -> event id, to catch duplicates
  for (const event of existingEvents) {
    try {
      const key = eventKey(event);
      const id = event.getId();

      if (seen[key] === id) continue; // same event fetched twice (spans midnight)
      if (key in seen) {
        // A true duplicate — same details, different event. Remove ours.
        if (isManagedEvent(event)) deleteCalendarEvent(event, dryRun, report);
        continue;
      }
      seen[key] = id;

      if (key in wantedForGroup) {
        if (isManagedEvent(event) && updateEventIfNeeded(event, wantedForGroup[key], dryRun)) {
          report.updated++;
        }
        delete wantedForGroup[key]; // already on the calendar — don't re-create
      } else if (isManagedEvent(event)) {
        deleteCalendarEvent(event, dryRun, report); // removed from the sheet
      }
    } catch (e) {
      report.errors.push(`${calendar.getName()}: error reconciling an event — ${e.message}`);
    }
  }
}

/** Every event on the calendar for the given days (an event can appear once per day it spans). */
function collectEventsForDays(calendar, days) {
  const events = [];
  for (const day of days) {
    events.push(...calendar.getEventsForDay(day));
  }
  return events;
}

/** The same key format as parseEventRow builds, derived from a calendar event. */
function eventKey(event) {
  if (event.isAllDayEvent()) {
    return `allday;${event.getAllDayStartDate().getTime()};${event.getAllDayEndDate().getTime()};${event.getTitle()}`;
  }
  return `${event.getStartTime().getTime()};${event.getEndTime().getTime()};${event.getTitle()}`;
}

/** Only events carrying our marker (old or new) are ever modified or deleted. */
function isManagedEvent(event) {
  const description = event.getDescription() || "";
  return description.includes(CONFIG.managedMarker) ||
         CONFIG.legacyMarkers.some(marker => description.includes(marker));
}

/** @returns {boolean} True if the event differed from the sheet (and was/would be updated). */
function updateEventIfNeeded(event, details, dryRun) {
  let updated = false;
  if (event.getLocation() !== details.options.location) {
    if (!dryRun) event.setLocation(details.options.location);
    updated = true;
  }
  if (event.getDescription() !== details.options.description) {
    if (!dryRun) event.setDescription(details.options.description);
    updated = true;
  }
  if (updated) {
    Logger.log(`${dryRun ? "[dry run] Would update" : "Updated"}: "${event.getTitle()}"`);
  }
  return updated;
}

function getOrCreateCalendar(name, color, dryRun) {
  const existing = CalendarApp.getCalendarsByName(name)[0];
  if (existing) return existing;
  if (dryRun) {
    Logger.log(`[dry run] Would create calendar "${name}"`);
    return null;
  }
  Logger.log(`Creating calendar "${name}"`);
  return CalendarApp.createCalendar(name, {
    timeZone: SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),
    color: color,
  });
}

function createCalendarEvent(calendar, details, dryRun, report) {
  if (dryRun || !calendar) {
    Logger.log(`[dry run] Would create: ${describeEvent(details)}`);
    report.created++;
    return;
  }
  try {
    if (details.allDay) {
      // For all-day events, `end` is the exclusive end date (the day after the
      // last day), which is what createAllDayEvent expects.
      calendar.createAllDayEvent(details.name, details.start, details.end, details.options);
    } else {
      calendar.createEvent(details.name, details.start, details.end, details.options);
    }
    report.created++;
    throttleWrites(report);
  } catch (e) {
    report.errors.push(`Couldn't create "${details.name}": ${e.message}`);
  }
}

function deleteCalendarEvent(event, dryRun, report) {
  if (dryRun) {
    Logger.log(`[dry run] Would delete: "${event.getTitle()}" on ${event.getStartTime()}`);
    report.deleted++;
    return;
  }
  try {
    event.deleteEvent();
    report.deleted++;
    throttleWrites(report);
  } catch (e) {
    report.errors.push(`Couldn't delete "${event.getTitle()}": ${e.message}`);
  }
}

function describeEvent(details) {
  if (!details.allDay) return `${details.name} (${details.start} – ${details.end})`;
  const lastDay = new Date(details.end.getTime() - MS_PER_DAY);
  const span = lastDay > details.start
    ? `${details.start.toDateString()} – ${lastDay.toDateString()}`
    : details.start.toDateString();
  return `${details.name} (all day, ${span})`;
}

/** Sleeps periodically so bursts of writes stay under Google's rate limits. */
function throttleWrites(report) {
  report.writes++;
  if (report.writes % CONFIG.batchSize === 0) {
    Utilities.sleep(CONFIG.batchSleepMs);
  }
}
