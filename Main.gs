/**
 * Pomona Onestop → Google Calendar sync.
 *
 * Reads the weekly schedule tabs (named like "7/13-7/19") and mirrors each
 * row into a Google Calendar per ministry group. Events created by this
 * script are tagged in their description, so re-running keeps the calendars
 * in sync with the sheet (create / update / delete) without ever touching
 * events people made by hand.
 *
 * Layout assumptions live in Config.gs; the group list in MinistryGroupUtils.gs.
 */

/** Adds the sync menu to the spreadsheet. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📅 Calendar Sync")
    .addItem("Sync to Calendar", "syncAll")
    .addItem("Dry Run (log only, no changes)", "dryRunSync")
    .addSeparator()
    .addItem("Enable Nightly Auto-Sync", "enableNightlySync")
    .addItem("Disable Nightly Auto-Sync", "disableNightlySync")
    .addToUi();
}

function syncAll() {
  runSync(false);
}

function dryRunSync() {
  runSync(true);
}

/**
 * Sets up a trigger that runs syncAll() automatically once a night, around
 * 2 AM. Safe to click more than once — it clears any existing sync trigger
 * first so there's never a duplicate.
 */
function enableNightlySync() {
  disableNightlySync();
  ScriptApp.newTrigger("syncAll")
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();
  Logger.log("Nightly Auto-Sync enabled — syncAll() will run automatically every night around 2 AM.");
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      "syncAll() will now run automatically every night around 2 AM.",
      "Nightly Auto-Sync enabled",
      10
    );
  } catch (e) {
    // No spreadsheet context — the execution log has the confirmation.
  }
}

/** Removes any nightly sync trigger. Manual runs from the menu still work. */
function disableNightlySync() {
  const triggers = ScriptApp.getProjectTriggers().filter(
    t => t.getHandlerFunction() === "syncAll" && t.getEventType() === ScriptApp.EventType.CLOCK
  );
  triggers.forEach(t => ScriptApp.deleteTrigger(t));
  return triggers.length;
}

/**
 * Full sync: parse every week tab, then apply the diff to the calendars.
 * @param {boolean} dryRun When true nothing is created/updated/deleted — only reported.
 */
function runSync(dryRun) {
  const report = {
    created: 0,
    updated: 0,
    deleted: 0,
    skipped: [], // rows that couldn't be synced, with the reason
    errors: [],  // calendar operations that failed
    writes: 0,   // running count of calendar writes, for rate limiting
  };

  SpreadsheetApp.flush();
  const weekSheets = SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .filter(s => !s.isSheetHidden() && CONFIG.weekSheetPattern.test(s.getName()));

  if (weekSheets.length === 0) {
    throw new Error('No week tabs found (expected tab names like "7/13-7/19")');
  }
  Logger.log(`Processing ${weekSheets.length} week tab(s): ${weekSheets.map(s => s.getName()).join(", ")}`);

  // wanted: group name -> event key -> event details
  // (everything the sheet says should exist on the calendars)
  const wanted = {};
  const days = [];
  weekSheets.forEach(sheet => parseWeekSheet(sheet, wanted, days, report));

  applyToCalendars(wanted, days, dryRun, report);
  syncMajorEvents(dryRun, report);
  syncTravel(dryRun, report);
  showReport(report, dryRun);
}

/**
 * Logs the full outcome and shows a brief on-screen summary.
 *
 * Deliberately uses toast() instead of ui.alert() here: alert() opens a
 * modal in the spreadsheet tab and blocks the script until someone clicks
 * OK there. That's invisible (and looks like a hang) if the script was run
 * from the Apps Script editor rather than the sheet's own menu. toast()
 * never blocks, so the run always finishes on its own.
 */
function showReport(report, dryRun) {
  const lines = [
    dryRun ? "DRY RUN — no calendar changes were made." : "Sync complete.",
    `Created: ${report.created}   Updated: ${report.updated}   Deleted: ${report.deleted}`,
  ];
  if (report.skipped.length > 0) lines.push("", "Skipped rows:", ...report.skipped);
  if (report.errors.length > 0) lines.push("", "Errors:", ...report.errors);
  Logger.log(lines.join("\n"));

  try {
    const issueCount = report.skipped.length + report.errors.length;
    const summary =
      `Created: ${report.created}  Updated: ${report.updated}  Deleted: ${report.deleted}` +
      (issueCount > 0 ? `  (${issueCount} issue(s) — see Executions log)` : "");
    SpreadsheetApp.getActiveSpreadsheet().toast(summary, dryRun ? "Dry Run" : "Calendar Sync", 10);
  } catch (e) {
    // No spreadsheet context (e.g. certain trigger contexts) — the execution log has everything.
  }
}
