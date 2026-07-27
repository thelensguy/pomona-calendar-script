/** Date and time parsing for sheet values. */

const MS_PER_DAY = 24 * 60 * 60 * 1000;

/** Midnight at the start of today, in the script's time zone. */
function startOfToday() {
  const now = new Date();
  return new Date(now.getFullYear(), now.getMonth(), now.getDate());
}

/** Returns a new Date n days after the given one (time-of-day preserved as midnight math). */
function addDays(date, n) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate() + n);
}

const MONTH_NUMBERS = {
  JAN: 0, FEB: 1, MAR: 2, APR: 3, MAY: 4, JUN: 5,
  JUL: 6, AUG: 7, SEP: 8, OCT: 9, NOV: 10, DEC: 11,
};

/**
 * Parses a grid date cell like "Jul 19" or "Sept 3" into {month, day}, or
 * null if the text isn't a date. No year — the grid parser infers it from
 * the sheet's chronological order.
 */
function parseMonthDay(text) {
  const match = text.trim().match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2})$/);
  if (!match) return null;
  const month = MONTH_NUMBERS[match[1].slice(0, 3).toUpperCase()];
  if (month === undefined) return null;
  return { month: month, day: Number(match[2]) };
}

/**
 * Parses a day row label like "7/13 Mon" into a Date at local midnight.
 * The sheet doesn't include a year, so we assume the current year — unless
 * that lands more than 6 months in the past, in which case it's next year
 * (handles December tabs being synced in January, etc).
 */
function parseDayLabel(label) {
  const match = label.match(/^(\d{1,2})\/(\d{1,2})/);
  if (!match) throw new Error("Unrecognized day label: " + label);

  const month = Number(match[1]) - 1;
  const day = Number(match[2]);
  let date = new Date(new Date().getFullYear(), month, day);

  const sixMonthsAgo = new Date();
  sixMonthsAgo.setMonth(sixMonthsAgo.getMonth() - 6);
  if (date < sixMonthsAgo) {
    date = new Date(date.getFullYear() + 1, month, day);
  }
  return date;
}

/**
 * Parses a time cell like "7:00 AM", "7:00AM", "7AM", "13:00", or
 * "4:00:00 PM" (Sheets sometimes displays a stray seconds component) into a
 * Date on the given day.
 * @returns {Date|null|undefined} A Date on success, null when the cell means
 *   "no time" (blank, "TBD", "All Day", ...), or undefined when the text is
 *   unreadable.
 */
function parseTimeOfDay(day, text) {
  const cleaned = text.trim().toUpperCase();
  if (CONFIG.noTimeValues.includes(cleaned)) return null;

  const match = cleaned.match(/^(\d{1,2})(?::(\d{2})(?::\d{2})?)?\s*(AM|PM)?$/);
  if (!match) return undefined;

  let hour = Number(match[1]);
  const minute = Number(match[2] || 0);
  const meridiem = match[3];
  if (meridiem === "PM" && hour < 12) hour += 12;
  if (meridiem === "AM" && hour === 12) hour = 0;

  return new Date(day.getFullYear(), day.getMonth(), day.getDate(), hour, minute);
}

/**
 * Advances yearState to the calendar date for a {month, day} pair
 * encountered while scanning a sheet top-to-bottom, where the rows are
 * guaranteed to already be in date order (a week-by-week grid). The first
 * date anchors to the school year inferred from the doc title (Jun–Dec =
 * its first calendar year, Jan–May = its second); later dates roll the year
 * forward whenever they jump backward by more than ~6 months (a Dec → Jan
 * wrap). For sheets that aren't guaranteed to be in order, use
 * schoolYearDate instead.
 * @param {{month: number, day: number}} monthDay
 * @param {{year: number|null, prev: Date|null}} yearState mutated in place
 * @param {number} startYear the school year's first calendar year
 */
function nextChronoDate(monthDay, yearState, startYear) {
  if (yearState.year === null) {
    yearState.year = monthDay.month >= 5 ? startYear : startYear + 1;
  }
  let date = new Date(yearState.year, monthDay.month, monthDay.day);
  if (yearState.prev && yearState.prev - date > 180 * MS_PER_DAY) {
    yearState.year++;
    date = new Date(yearState.year, monthDay.month, monthDay.day);
  }
  yearState.prev = date;
  return date;
}

/**
 * The calendar date for a {month, day} pair within a school year running
 * Jun of startYear through May of startYear + 1 (matching a doc title like
 * "2026-2027"). Unlike nextChronoDate, each date is resolved independently
 * of the others, so this is safe for sheets like a sign-up list where rows
 * aren't necessarily entered in chronological order.
 * @param {{month: number, day: number}} monthDay
 * @param {number} startYear the school year's first calendar year
 */
function schoolYearDate(monthDay, startYear) {
  const year = monthDay.month >= 5 ? startYear : startYear + 1;
  return new Date(year, monthDay.month, monthDay.day);
}
