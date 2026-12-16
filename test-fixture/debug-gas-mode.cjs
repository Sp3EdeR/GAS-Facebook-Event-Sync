const {parseArgs} = require("node:util");
const {join} = require("node:path");
const {createContext} = require(join(__dirname, "..", "test", "run-gas.cjs"));

/**
 * Converts an ICS feed to CalendarList and Events fixtures, preserving series
 * masters, instance overrides and the original start of cancelled instances.
 */
function icsToGoogleCalendar(context, id, ics) {
  const {ICAL} = context;
  const component = new ICAL.Component(ICAL.parse(ics));
  const timeZone = component.getFirstPropertyValue("x-wr-timezone") ||
    context.Calendar.Settings.get("timezone").value;
  const calendar = {
    id, timeZone, accessRole: "reader",
    summary: component.getFirstPropertyValue("x-wr-calname") ||
      component.getFirstPropertyValue("name") || id
  };
  for (const zone of component.getAllSubcomponents("vtimezone"))
    ICAL.TimezoneService.register(zone);
  const toDate = (time, property) => time.isDate ? {date: time.toString()} : {
    dateTime: context.getIcalInstant(time, timeZone, property).toISOString(),
    timeZone: context.getIcalTimeZone(time, timeZone, property)
  };
  const toContact = property => {
    const email = /^mailto:(.+)$/i.exec(property.getFirstValue())?.[1];
    const partstat = property.getParameter("partstat")?.toLowerCase();
    return email && {
      email, displayName: property.getParameter("cn"),
      responseStatus: partstat === "needs-action" ? "needsAction" : partstat
    };
  };
  const events = component.getAllSubcomponents("vevent").map(item => {
    const event = new ICAL.Event(item);
    const value = name => item.getFirstPropertyValue(name) ?? undefined;
    const property = name => item.getFirstProperty(name);
    const masterId = `${event.uid}-master`;
    const organizer = property("organizer");
    const startProperty = property("dtstart");
    const result = {
      id: event.recurrenceId ? `${event.uid}-${event.recurrenceId}` : masterId,
      iCalUID: event.uid,
      status: value("status")?.toLowerCase() || "confirmed",
      summary: value("summary"), description: value("description"), location: value("location"),
      visibility: value("class")?.toLowerCase(), transparency: value("transp")?.toLowerCase(),
      source: value("url") && {url: value("url")},
      organizer: organizer && toContact(organizer),
      attendees: item.getAllProperties("attendee").map(toContact).filter(Boolean)
    };
    if (event.recurrenceId) {
      result.recurringEventId = masterId;
      result.originalStartTime = toDate(event.recurrenceId, property("recurrence-id"));
    }
    if (result.status !== "cancelled") {
      result.start = toDate(event.startDate, startProperty);
      result.end = toDate(event.endDate, property("dtend") || startProperty);
      if (event.isRecurring())
        result.recurrence = context.parseRecurrenceRule(item, result.start.timeZone || timeZone);
      const overrides = item.getAllSubcomponents("valarm").flatMap(alarm => {
        const trigger = alarm.getFirstPropertyValue("trigger");
        const seconds = trigger instanceof ICAL.Duration ? trigger.toSeconds() :
          (context.getIcalInstant(trigger, timeZone, alarm.getFirstProperty("trigger")) -
            context.getIcalInstant(event.startDate, timeZone, startProperty)) / 1000;
        const minutes = -seconds / 60;
        return Number.isInteger(minutes) && minutes >= 0 && minutes <= 40320
          ? [{method: "popup", minutes}] : [];
      }).slice(0, 5);
      if (overrides.length)
        result.reminders = {useDefault: false, overrides};
    }
    return result;
  });
  return {calendar, events};
}

/**
 * Downloads each selected Google feed once and installs simulated API reads for
 * those source calendars. Non-Google sources and target writes use the runner.
 */
function seedGoogleCalendarSources(context) {
  const fixtures = new Map();
  for (const mapping of context.sourceCalendars) {
    const url = mapping.src.replace("webcal://", "https://");
    const id = context.googleCalendarIdFromUrl(url);
    if (!id || fixtures.has(id))
      continue;
    const response = context.fetchWithRateLimitRetry(url, {muteHttpExceptions: true});
    if (response.getResponseCode() !== 200)
      throw new Error(`Could not download Google Calendar fixture for ${id}: HTTP ${response.getResponseCode()}`);
    fixtures.set(id, icsToGoogleCalendar(context, id, response.getContentText()));
  }
  const listCalendars = context.Calendar.CalendarList.list;
  const listEvents = context.Calendar.Events.list;
  context.Calendar.CalendarList.list = options => {
    const page = listCalendars(options);
    return {...page, items: [...page.items, ...Array.from(fixtures.values(), fixture => fixture.calendar)]};
  };
  context.Calendar.Events.list = (id, options) => {
    const fixture = fixtures.get(id);
    if (!fixture)
      return listEvents(id, options);
    context.Logger.log("Calendar.Events.list (ICS-backed source fixture): %s", id);
    return {
      timeZone: fixture.calendar.timeZone,
      items: fixture.events.filter(event => options.showDeleted || event.status !== "cancelled")
    };
  };
}

/** Runs a GAS entry point with the standard runner's filters and ICS-backed Google reads. */
function main() {
  const {values, positionals} = parseArgs({
    options: {src: {type: "string"}, trgt: {type: "string"}, "eml-dir": {type: "string"}},
    allowPositionals: true
  });
  if (positionals.length > 1)
    throw new Error("Expected at most one GAS entry point");
  const entryPoint = positionals[0] || "startSync";
  const context = createContext(console.log, {src: values.src, trgt: values.trgt, emlDir: values["eml-dir"]});
  if (!/^[A-Za-z_$][\w$]*$/.test(entryPoint) || typeof context[entryPoint] !== "function")
    throw new Error(`Unknown GAS entry point: ${entryPoint}`);
  seedGoogleCalendarSources(context);
  context[entryPoint]();
}

module.exports = {icsToGoogleCalendar, seedGoogleCalendarSources};
if (require.main === module)
  main();
