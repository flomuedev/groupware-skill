function localDateParts(date: Date, timezone: string): Record<string, number> {
  const parts = new Intl.DateTimeFormat("en-CA", { timeZone: timezone, year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(date);
  return Object.fromEntries(parts.filter((part) => part.type !== "literal").map((part) => [part.type, Number(part.value)]));
}

/** Convert a wall-clock time in the account timezone to an absolute instant, including DST offsets. */
function zonedTime(year: number, month: number, day: number, hour: number, timezone: string): Date {
  const wanted = Date.UTC(year, month - 1, day, hour);
  let instant = wanted;
  for (let i = 0; i < 3; i++) {
    const actual = localDateParts(new Date(instant), timezone);
    const offset = wanted - Date.UTC(actual.year, actual.month - 1, actual.day, actual.hour, actual.minute);
    if (offset === 0) break;
    instant += offset;
  }
  return new Date(instant);
}

export function calendarDate(value: string, timezone: string): Date {
  const bareDate = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  const date = bareDate ? zonedTime(Number(bareDate[1]), Number(bareDate[2]), Number(bareDate[3]), 0, timezone) : new Date(value);
  if (Number.isNaN(date.getTime())) throw new Error("Date must be a valid ISO date or date-time.");
  return date;
}

export function freeTime(events: Array<{ start: string; end: string }>, start: Date, end: Date, startHour: number, endHour: number, minimumMinutes: number, timezone: string, days: number[]) {
  const slots: Array<{ start: string; end: string }> = [];
  const rangeStart = start;
  const rangeEnd = end;
  if (rangeStart >= rangeEnd) throw new Error("end must be after start.");
  if (endHour <= startHour) throw new Error("workDayEndHour must be after workDayStartHour.");
  if (!Number.isInteger(minimumMinutes) || minimumMinutes < 1) throw new Error("minSlotMinutes must be a positive integer.");
  const first = localDateParts(rangeStart, timezone);
  for (let day = new Date(Date.UTC(first.year, first.month - 1, first.day)); day < rangeEnd; day.setUTCDate(day.getUTCDate() + 1)) {
    if (!days.includes(day.getUTCDay())) continue;
    const year = day.getUTCFullYear(), month = day.getUTCMonth() + 1, date = day.getUTCDate();
    const dayStart = new Date(Math.max(zonedTime(year, month, date, startHour, timezone).getTime(), rangeStart.getTime()));
    const dayEnd = new Date(Math.min(zonedTime(year, month, date, endHour, timezone).getTime(), rangeEnd.getTime()));
    if (dayStart >= dayEnd) continue;
    let cursor = dayStart;
    for (const busy of events.map((event) => ({ start: new Date(event.start), end: new Date(event.end) })).filter((event) => event.end > dayStart && event.start < dayEnd).sort((a, b) => a.start.getTime() - b.start.getTime())) {
      const busyStart = new Date(Math.max(busy.start.getTime(), dayStart.getTime()));
      const busyEnd = new Date(Math.min(busy.end.getTime(), dayEnd.getTime()));
      if (busyStart.getTime() - cursor.getTime() >= minimumMinutes * 60_000) slots.push({ start: cursor.toISOString(), end: busyStart.toISOString() });
      if (busyEnd > cursor) cursor = busyEnd;
    }
    if (dayEnd.getTime() - cursor.getTime() >= minimumMinutes * 60_000) slots.push({ start: cursor.toISOString(), end: dayEnd.toISOString() });
  }
  return slots;
}
