/**
 * Adds a Google event date to an iCalendar component. All-day dates stay
 * date-only; timed values use UTC unless keepZone is set for a recurring series.
 */
function setGoogleIcalDate(component, name, value, calendarTz, keepZone){
  if (value.date){
    component.addPropertyWithValue(name, ICAL.Time.fromDateString(value.date));
    return;
  }
  var timeZone = value.timeZone || calendarTz;
  var instant = /(?:Z|[+-]\d{2}:\d{2})$/i.test(value.dateTime)
    ? new Date(value.dateTime)
    : Utilities.parseDate(value.dateTime.slice(0, 19), timeZone, "yyyy-MM-dd'T'HH:mm:ss");
  if (!keepZone){
    component.addPropertyWithValue(name, ICAL.Time.fromJSDate(instant, true));
    return;
  }
  var local = Utilities.formatDate(instant, timeZone, "yyyy-MM-dd'T'HH:mm:ss");
  var property = component.addPropertyWithValue(name, ICAL.Time.fromDateTimeString(local));
  property.setParameter("tzid", timeZone);
}

/**
 * Adds an organizer or attendee as a mailto property with optional name and RSVP status.
 */
function addGoogleIcalContact(component, name, contact){
  var property = component.addPropertyWithValue(name, "mailto:" + contact.email);
  if (contact.displayName)
    property.setParameter("cn", contact.displayName);
  if (contact.responseStatus)
    property.setParameter(
      "partstat",
      contact.responseStatus == "needsAction" ? "NEEDS-ACTION" : contact.responseStatus.toUpperCase()
    );
}

/**
 * Converts API events to the same ICS representation used by the sync pipeline.
 * Overrides share the series UID; cancelled instances become EXDATEs on the master.
 */
function googleEventsToIcal(events, summary, timeZone){
  var calendar = new ICAL.Component("vcalendar");
  calendar.addPropertyWithValue("version", "2.0");
  if (summary)
    calendar.addPropertyWithValue("x-wr-calname", summary);
  // Recurrence event masters
  var masters = new Map();
  for (var event of events){
    if (event.recurrence && event.status != "cancelled")
      masters.set(event.id, event);
  }
  // Cancellations within recurrences
  var cancellations = new Map();
  for (var event of events){
    if (event.status != "cancelled" || !event.originalStartTime || !masters.has(event.recurringEventId))
      continue;
    if (!cancellations.has(event.recurringEventId))
      cancellations.set(event.recurringEventId, []);
    cancellations.get(event.recurringEventId).push(event.originalStartTime);
  }
  for (var event of events){
    if (event.status == "cancelled")
      continue;
    var master = masters.get(event.recurringEventId);
    var component = new ICAL.Component("vevent");
    component.addPropertyWithValue("uid", master?.iCalUID || event.iCalUID || event.id);
    setGoogleIcalDate(component, "dtstart", event.start, timeZone, !!event.recurrence);
    setGoogleIcalDate(component, "dtend", event.end, event.start.timeZone || timeZone, !!event.recurrence);
    if (event.originalStartTime)
      setGoogleIcalDate(component, "recurrence-id", event.originalStartTime, master?.start.timeZone || timeZone, false);
    for (var rule of event.recurrence || [])
      component.addProperty(ICAL.Property.fromString(rule));
    for (var cancelled of cancellations.get(event.id) || [])
      setGoogleIcalDate(component, "exdate", cancelled, event.start.timeZone || timeZone, false);
    for (var [field, name] of [["summary", "summary"], ["description", "description"], ["location", "location"]]){
      if (event[field] != null)
        component.addPropertyWithValue(name, event[field]);
    }
    for (var [field, name] of [["status", "status"], ["visibility", "class"], ["transparency", "transp"]]){
      if (event[field] != null)
        component.addPropertyWithValue(name, event[field].toString().toUpperCase());
    }
    if (event.source?.url)
      component.addPropertyWithValue("url", event.source.url);
    if (event.organizer?.email)
      addGoogleIcalContact(component, "organizer", event.organizer);
    for (var attendee of event.attendees || []){
      if (attendee.email)
        addGoogleIcalContact(component, "attendee", attendee);
    }
    for (var reminder of event.reminders?.overrides || []){
      if (reminder.method == "popup"){
        var alarm = new ICAL.Component("valarm");
        alarm.addPropertyWithValue("trigger", ICAL.Duration.fromSeconds(-reminder.minutes * 60));
        component.addSubcomponent(alarm);
      }
    }
    calendar.addSubcomponent(component);
  }
  return calendar.toString();
}
