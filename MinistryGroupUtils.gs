/**
 * The ministry groups, exactly as they appear in the column A dropdown.
 * Each group gets its own Google Calendar in the mapped color.
 */
// Colors must come from the CalendarApp.Color enum (NOT CalendarApp.EventColor —
// names like PALE_BLUE only exist there and silently resolve to undefined here).
const MINISTRY_GROUP_COLORS = new Map([
  ["Pomona Church", CalendarApp.Color.SEA_BLUE],
  ["All Bros", CalendarApp.Color.BLUE],
  ["All Sis", CalendarApp.Color.PINK],
  ["College", CalendarApp.Color.GREEN],
  ["Youth", CalendarApp.Color.PURPLE],
  ["Childcare", CalendarApp.Color.YELLOW],
  ["Older Staff", CalendarApp.Color.RED],
  ["A2K", CalendarApp.Color.ORANGE],
  ["Other", CalendarApp.Color.GRAY],
]);

function isMinistryGroup(name) {
  return MINISTRY_GROUP_COLORS.has(name);
}

function getMinistryGroupColor(name) {
  if (!MINISTRY_GROUP_COLORS.has(name)) {
    throw new Error("Unknown ministry group: " + name);
  }
  // May be undefined if a color name is invalid — createCalendar then just
  // uses Google's default color instead of failing the whole sync.
  return MINISTRY_GROUP_COLORS.get(name);
}
