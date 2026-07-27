/**
 * Builds the calendar event payload for one sheet row. The description
 * mirrors the sheet (In Charge, Helpers, Notes, Location, links) so people
 * can rely on either the doc or the calendar.
 */
function buildEventDetails(day, name, start, end, isAllDay, row, richTextRow, cols) {
  const location = cellText(row, cols.location);
  const inCharge = cellText(row, cols.inCharge);
  const helpers = cellText(row, cols.helpers);
  const notes = cellText(row, cols.notes);

  // Hyperlinks (Zoom links, RSVP docs, ...) live inside the rich text of the
  // What / Location / Notes cells. Surface them all in the description, and
  // use a Location-cell link as the event's location so it's clickable.
  const locationLinks = getLinks(richTextRow[cols.location]);
  const allLinks = [...new Set([
    ...getLinks(richTextRow[cols.what]),
    ...locationLinks,
    ...getLinks(richTextRow[cols.notes]),
  ])];

  const sections = [];
  if (inCharge) sections.push(`<b>In Charge:</b> ${inCharge}`);
  if (helpers) sections.push(`<b>Helpers:</b> ${helpers}`);
  if (notes) sections.push(`<b>Notes:</b> ${notes}`);
  if (location) sections.push(`<b>Location:</b> ${location}`);
  if (allLinks.length > 0) sections.push(`<b>Links:</b>\n${allLinks.join("\n")}`);
  sections.push(`<i>${CONFIG.managedMarker}</i>`);

  return {
    name: name,
    allDay: isAllDay,
    start: isAllDay ? day : start,
    // All-day events carry their exclusive end date (the day after the last day).
    end: isAllDay ? addDays(day, 1) : end,
    options: {
      location: locationLinks[0] || location,
      description: sections.join("\n\n"),
    },
  };
}

/** Safely reads and trims a cell that may be past the end of the row. */
function cellText(row, index) {
  return (row[index] || "").trim();
}

/** Returns every hyperlink URL inside a rich text cell. */
function getLinks(richTextValue) {
  if (!richTextValue) return [];
  return richTextValue
    .getRuns()
    .map(run => run.getLinkUrl())
    .filter(url => url);
}
