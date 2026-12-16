import { EwsClient, esc, fields, isoDate, isTrue, itemId, list, responseMessages, text, windowsTimezone, type Xml } from "./ews.ts";
import { items, mailbox } from "./ews-mail.ts";
import { assertDateRange, parseAddress, type Attendee, type Busy, type CalendarBackend, type CalendarEvent, type CalendarInfo, type EventScope, type EventUpdate, type InviteResponse, type NewEvent, type Recurrence } from "./types.ts";

const SUMMARY_FIELDS = ["item:Subject", "item:Categories", "calendar:UID", "calendar:Start", "calendar:End", "calendar:IsAllDayEvent", "calendar:LegacyFreeBusyStatus", "calendar:Location", "calendar:IsCancelled", "calendar:IsMeeting", "calendar:CalendarItemType", "calendar:MyResponseType", "calendar:Organizer"];
const DETAIL_SHAPE = `<t:BaseShape>IdOnly</t:BaseShape><t:BodyType>Text</t:BodyType>${fields(...SUMMARY_FIELDS, "item:Body", "item:ReminderIsSet", "item:ReminderMinutesBeforeStart", "calendar:RequiredAttendees", "calendar:OptionalAttendees", "calendar:Recurrence")}`;
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

/** Calendar date (YYYY-MM-DD) of an instant in the account timezone. */
function localDate(date: Date, timezone: string): string {
  return new Intl.DateTimeFormat("en-CA", { timeZone: timezone, year: "numeric", month: "2-digit", day: "2-digit" }).format(date);
}

export function recurrenceXml(recurrence: Recurrence, start: Date, timezone: string): string {
  const interval = recurrence.interval ?? 1;
  const first = localDate(start, timezone);
  const [, month, day] = first.split("-").map(Number);
  const weekday = new Date(`${first}T00:00:00Z`).getUTCDay();
  let pattern: string;
  switch (recurrence.frequency) {
    case "daily": pattern = `<t:DailyRecurrence><t:Interval>${interval}</t:Interval></t:DailyRecurrence>`; break;
    case "weekly": {
      const days = recurrence.days?.length ? recurrence.days : [weekday];
      if (!days.includes(weekday)) throw new Error("The event must start on one of its recurrence days.");
      pattern = `<t:WeeklyRecurrence><t:Interval>${interval}</t:Interval><t:DaysOfWeek>${days.map((value) => DAYS[value]).join(" ")}</t:DaysOfWeek></t:WeeklyRecurrence>`;
      break;
    }
    case "monthly": pattern = `<t:AbsoluteMonthlyRecurrence><t:Interval>${interval}</t:Interval><t:DayOfMonth>${day}</t:DayOfMonth></t:AbsoluteMonthlyRecurrence>`; break;
    case "yearly":
      if (interval !== 1) throw new Error("Yearly recurrence supports only interval 1.");
      pattern = `<t:AbsoluteYearlyRecurrence><t:DayOfMonth>${day}</t:DayOfMonth><t:Month>${MONTHS[month - 1]}</t:Month></t:AbsoluteYearlyRecurrence>`;
      break;
  }
  if (recurrence.until && recurrence.until < first) throw new Error("recurrence.until must not be before the event start.");
  const range = recurrence.count
    ? `<t:NumberedRecurrence><t:StartDate>${first}</t:StartDate><t:NumberOfOccurrences>${recurrence.count}</t:NumberOfOccurrences></t:NumberedRecurrence>`
    : recurrence.until
      ? `<t:EndDateRecurrence><t:StartDate>${first}</t:StartDate><t:EndDate>${recurrence.until}</t:EndDate></t:EndDateRecurrence>`
      : `<t:NoEndRecurrence><t:StartDate>${first}</t:StartDate></t:NoEndRecurrence>`;
  return `<t:Recurrence>${pattern}${range}</t:Recurrence>`;
}

function plain(value: Xml): unknown {
  if (typeof value !== "object" || value === null) return text(value);
  return Object.fromEntries(Object.entries(value).filter(([key]) => !key.startsWith("@") && key !== "#text").map(([key, child]) => [key, plain(child)]));
}

interface CalendarFolder extends CalendarInfo { isDefault: boolean }

export class EwsCalendarClient implements CalendarBackend {
  private ews: EwsClient;
  constructor(ews: EwsClient) { this.ews = ews; }

  private async calendars(): Promise<CalendarFolder[]> {
    const [main] = responseMessages(await this.ews.call("GetFolder", `<m:GetFolder><m:FolderShape><t:BaseShape>Default</t:BaseShape></m:FolderShape><m:FolderIds><t:DistinguishedFolderId Id="calendar"/></m:FolderIds></m:GetFolder>`));
    const [found] = responseMessages(await this.ews.call("FindFolder", `<m:FindFolder Traversal="Deep"><m:FolderShape><t:BaseShape>Default</t:BaseShape>${fields("folder:FolderClass")}</m:FolderShape><m:ParentFolderIds><t:DistinguishedFolderId Id="msgfolderroot"/></m:ParentFolderIds></m:FindFolder>`));
    const defaultFolder = items(main.Folders)[0];
    const folder = (value: Xml, isDefault: boolean): CalendarFolder => ({ id: value.FolderId["@Id"], displayName: text(value.DisplayName), isDefault });
    return [folder(defaultFolder, true), ...items(found.RootFolder?.Folders)
      .filter((value) => text(value.FolderClass)?.startsWith("IPF.Appointment") && value.FolderId["@Id"] !== defaultFolder.FolderId["@Id"])
      .map((value) => folder(value, false))];
  }

  async calendarInfos(): Promise<CalendarInfo[]> { return this.calendars(); }

  private folderXml(calendarId?: string): string {
    return calendarId ? `<t:FolderId Id="${esc(calendarId)}"/>` : `<t:DistinguishedFolderId Id="calendar"/>`;
  }

  private toEvent(item: Xml): CalendarEvent {
    const people = (value: Xml, optional: boolean): Attendee[] => list(value?.Attendee).map((attendee) => ({ name: text(attendee.Mailbox?.Name), email: text(attendee.Mailbox?.EmailAddress), optional: optional || undefined, response: text(attendee.ResponseType) }));
    const attendees = [...people(item.RequiredAttendees, false), ...people(item.OptionalAttendees, true)];
    const busyStatus = text(item.LegacyFreeBusyStatus);
    return {
      id: item.ItemId["@Id"], etag: item.ItemId["@ChangeKey"], uid: text(item.UID),
      summary: text(item.Subject),
      start: isoDate(item.Start) ?? "", end: isoDate(item.End) ?? "",
      allDay: isTrue(item.IsAllDayEvent),
      isRecurring: (text(item.CalendarItemType) ?? "Single") !== "Single",
      location: text(item.Location), description: text(item.Body),
      organizer: mailbox(item.Organizer),
      attendees: attendees.length ? attendees : undefined,
      status: isTrue(item.IsCancelled) ? "CANCELLED" : undefined,
      transparent: busyStatus === "Free", busyStatus,
      myResponse: text(item.MyResponseType),
      labels: list(item.Categories?.String).map((label) => text(label) ?? ""),
      reminderMinutes: isTrue(item.ReminderIsSet) ? Number(text(item.ReminderMinutesBeforeStart)) : undefined,
      recurrence: item.Recurrence ? plain(item.Recurrence) : undefined,
    };
  }

  async listEvents(start: Date, end: Date, calendarId?: string): Promise<CalendarEvent[]> {
    assertDateRange(start, end);
    // A calendar view expands recurring series, including moved and deleted occurrences, on the server.
    const [page] = responseMessages(await this.ews.call("FindItem", `<m:FindItem Traversal="Shallow"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape>${fields(...SUMMARY_FIELDS)}</m:ItemShape><m:CalendarView MaxEntriesReturned="1000" StartDate="${start.toISOString()}" EndDate="${end.toISOString()}"/><m:ParentFolderIds>${this.folderXml(calendarId)}</m:ParentFolderIds></m:FindItem>`));
    if (page.RootFolder?.["@IncludesLastItemInRange"] === "false") throw new Error("More than 1000 events in this range; use a shorter range.");
    return items(page.RootFolder?.Items).map((item) => this.toEvent(item)).sort((a, b) => a.start.localeCompare(b.start));
  }

  async searchEvents(start: Date, end: Date, needle: string, calendarId?: string): Promise<CalendarEvent[]> {
    const wanted = needle.trim().toLowerCase();
    if (!wanted) throw new Error("Search text is required.");
    const found = await this.listEvents(start, end, calendarId);
    const detailed: CalendarEvent[] = [];
    // List results have no description, so load details in batches.
    for (let i = 0; i < found.length; i += 100) detailed.push(...await this.getItems(found.slice(i, i + 100).map((event) => itemId(event.id))));
    return detailed.filter((event) => [event.summary, event.location, event.description, event.organizer, ...(event.labels ?? []), ...(event.attendees ?? []).flatMap((person) => [person.name, person.email])].some((value) => value?.toLowerCase().includes(wanted)));
  }

  private async getItems(idsXml: string[]): Promise<CalendarEvent[]> {
    const messages = responseMessages(await this.ews.call("GetItem", `<m:GetItem><m:ItemShape>${DETAIL_SHAPE}</m:ItemShape><m:ItemIds>${idsXml.join("")}</m:ItemIds></m:GetItem>`));
    return messages.map((message) => this.toEvent(items(message.Items)[0]));
  }

  async getEvent(id: string, options: { series?: boolean } = {}): Promise<CalendarEvent> {
    const [event] = await this.getItems([itemId(id)]);
    if (!options.series || !event.isRecurring || event.recurrence) return event;
    return (await this.getItems([`<t:RecurringMasterItemId OccurrenceId="${esc(id)}"/>`]))[0];
  }

  /** Load the event a change applies to, after checking that it is the version the user reviewed. */
  private async target(id: string, etag: string | undefined, scope: EventScope | undefined): Promise<CalendarEvent> {
    const event = await this.getEvent(id);
    if (event.isRecurring && !scope) throw new Error('This event is recurring. Set scope to "occurrence" or "series".');
    if (etag !== undefined && event.etag !== etag) throw new Error("The event changed since it was read. Read it again and confirm the change.");
    const isMaster = Boolean(event.recurrence);
    if (event.isRecurring && scope === "occurrence" && isMaster) throw new Error("This id is the whole series. Use an occurrence id from calendar-list.");
    return event.isRecurring && scope === "series" && !isMaster ? this.getEvent(id, { series: true }) : event;
  }

  /** Attendees are only involved when this account organizes the meeting. */
  private notification(event: CalendarEvent, notify: boolean | undefined): "SendToNone" | "SendToAllAndSaveCopy" {
    const organizes = Boolean(event.attendees?.length) && (event.myResponse === "Organizer" || !event.myResponse || event.myResponse === "Unknown");
    if (organizes && notify === undefined) throw new Error("This meeting has attendees. Set notifyAttendees to true or false.");
    return organizes && notify ? "SendToAllAndSaveCopy" : "SendToNone";
  }

  private async create(input: NewEvent, calendarId?: string): Promise<{ id: string; etag?: string }> {
    assertDateRange(input.start, input.end);
    const zone = esc(windowsTimezone(this.ews.account));
    const people = (element: string, values: string[] | undefined) => values?.length ? `<t:${element}>${values.map((value) => `<t:Attendee><t:Mailbox><t:EmailAddress>${esc(parseAddress(value).email)}</t:EmailAddress></t:Mailbox></t:Attendee>`).join("")}</t:${element}>` : "";
    const invited = Boolean(input.attendees?.length || input.optionalAttendees?.length);
    // Element order is fixed by the EWS schema.
    const item = `<t:CalendarItem><t:Subject>${esc(input.summary)}</t:Subject>`
      + (input.description ? `<t:Body BodyType="Text">${esc(input.description)}</t:Body>` : "")
      + (input.labels?.length ? this.categories(input.labels) : "")
      + (input.reminderMinutes !== undefined ? `<t:ReminderIsSet>true</t:ReminderIsSet><t:ReminderMinutesBeforeStart>${input.reminderMinutes}</t:ReminderMinutesBeforeStart>` : "<t:ReminderIsSet>false</t:ReminderIsSet>")
      + `<t:Start>${input.start.toISOString()}</t:Start><t:End>${input.end.toISOString()}</t:End><t:IsAllDayEvent>${Boolean(input.allDay)}</t:IsAllDayEvent>`
      + `<t:LegacyFreeBusyStatus>${input.allDay ? "Free" : "Busy"}</t:LegacyFreeBusyStatus>`
      + (input.location ? `<t:Location>${esc(input.location)}</t:Location>` : "")
      + people("RequiredAttendees", input.attendees) + people("OptionalAttendees", input.optionalAttendees)
      + (input.recurrence ? recurrenceXml(input.recurrence, input.start, this.ews.account.timezone) : "")
      + `<t:StartTimeZone Id="${zone}"/><t:EndTimeZone Id="${zone}"/></t:CalendarItem>`;
    const [message] = responseMessages(await this.ews.call("CreateItem", `<m:CreateItem SendMeetingInvitations="${invited ? "SendToAllAndSaveCopy" : "SendToNone"}"><m:SavedItemFolderId>${this.folderXml(calendarId)}</m:SavedItemFolderId><m:Items>${item}</m:Items></m:CreateItem>`, { mutates: true }));
    const created = items(message.Items)[0]?.ItemId;
    if (!created) throw new Error("Exchange did not return the new event. Check the calendar before retrying.");
    return { id: created["@Id"], etag: created["@ChangeKey"] };
  }

  async createEvent(input: NewEvent, calendarId?: string): Promise<{ id: string; etag?: string }> {
    if (input.attendees?.length || input.optionalAttendees?.length) throw new Error("Use calendar-invite for events with attendees.");
    return this.create(input, calendarId);
  }

  async sendInvite(input: NewEvent): Promise<{ id: string; etag?: string }> {
    if (!input.attendees?.length) throw new Error("At least one attendee is required.");
    return this.create(input);
  }

  private categories(labels: string[]): string {
    return `<t:Categories>${labels.map((label) => `<t:String>${esc(label)}</t:String>`).join("")}</t:Categories>`;
  }

  async updateEvent(input: EventUpdate): Promise<void> {
    const event = await this.target(input.id, input.etag, input.scope);
    const notify = this.notification(event, input.notifyAttendees);
    const start = input.start ?? new Date(event.start), end = input.end ?? new Date(event.end);
    if (input.start || input.end) assertDateRange(start, end);
    const updates: string[] = [];
    const set = (uri: string, content: string) => updates.push(`<t:SetItemField><t:FieldURI FieldURI="${uri}"/><t:CalendarItem>${content}</t:CalendarItem></t:SetItemField>`);
    const setText = (uri: string, element: string, value: string | undefined, attributes = "") => {
      if (value === undefined) return;
      if (value) set(uri, `<t:${element}${attributes}>${esc(value)}</t:${element}>`);
      else updates.push(`<t:DeleteItemField><t:FieldURI FieldURI="${uri}"/></t:DeleteItemField>`);
    };
    setText("item:Subject", "Subject", input.summary);
    setText("item:Body", "Body", input.description, ' BodyType="Text"');
    setText("calendar:Location", "Location", input.location);
    if (input.labels) {
      if (input.labels.length) set("item:Categories", this.categories(input.labels));
      else updates.push(`<t:DeleteItemField><t:FieldURI FieldURI="item:Categories"/></t:DeleteItemField>`);
    }
    if (input.reminderMinutes !== undefined) {
      set("item:ReminderIsSet", "<t:ReminderIsSet>true</t:ReminderIsSet>");
      set("item:ReminderMinutesBeforeStart", `<t:ReminderMinutesBeforeStart>${input.reminderMinutes}</t:ReminderMinutesBeforeStart>`);
    }
    if (input.start || input.end || input.allDay !== undefined) {
      set("calendar:Start", `<t:Start>${start.toISOString()}</t:Start>`);
      set("calendar:End", `<t:End>${end.toISOString()}</t:End>`);
    }
    if (input.allDay !== undefined && input.allDay !== event.allDay) {
      set("calendar:IsAllDayEvent", `<t:IsAllDayEvent>${input.allDay}</t:IsAllDayEvent>`);
      // An all-day event is usually free; once it has a time it should block that time.
      if (!input.allDay) set("calendar:LegacyFreeBusyStatus", "<t:LegacyFreeBusyStatus>Busy</t:LegacyFreeBusyStatus>");
    }
    if (!updates.length) throw new Error("No changes were supplied.");
    responseMessages(await this.ews.call("UpdateItem", `<m:UpdateItem MessageDisposition="SaveOnly" ConflictResolution="NeverOverwrite" SendMeetingInvitationsOrCancellations="${notify}"><m:ItemChanges><t:ItemChange>${itemId(event.id, event.etag)}<t:Updates>${updates.join("")}</t:Updates></t:ItemChange></m:ItemChanges></m:UpdateItem>`, { mutates: true }));
  }

  async deleteEvent(input: { id: string; etag: string; scope?: EventScope; notifyAttendees?: boolean }): Promise<void> {
    const event = await this.target(input.id, input.etag, input.scope);
    const notify = this.notification(event, input.notifyAttendees);
    responseMessages(await this.ews.call("DeleteItem", `<m:DeleteItem DeleteType="MoveToDeletedItems" SendMeetingCancellations="${notify}"><m:ItemIds>${itemId(event.id, event.etag)}</m:ItemIds></m:DeleteItem>`, { mutates: true }));
  }

  async respondToInvite(input: { id: string; response: InviteResponse; scope?: EventScope; comment?: string }): Promise<void> {
    const event = await this.target(input.id, undefined, input.scope);
    if (event.myResponse === "Organizer" || !event.organizer) throw new Error("This event is not an invitation from someone else.");
    const element = { accepted: "AcceptItem", declined: "DeclineItem", tentative: "TentativelyAcceptItem" }[input.response];
    responseMessages(await this.ews.call("CreateItem", `<m:CreateItem MessageDisposition="SendAndSaveCopy"><m:Items><t:${element}>${input.comment ? `<t:Body BodyType="Text">${esc(input.comment)}</t:Body>` : ""}<t:ReferenceItemId Id="${esc(event.id)}" ChangeKey="${esc(event.etag ?? "")}"/></t:${element}></m:Items></m:CreateItem>`, { mutates: true }));
  }

  async availability(emails: string[], start: Date, end: Date): Promise<Array<{ email: string; busy: Busy[] }>> {
    assertDateRange(start, end);
    if (end.getTime() - start.getTime() > 42 * 86_400_000) throw new Error("Availability can be checked for at most 42 days at once.");
    const addresses = emails.map((value) => parseAddress(value).email);
    // Times are in the request's timezone context, so use UTC for both it and the mandatory TimeZone element.
    const transition = (name: string, month: number) => `<t:${name}><t:Bias>0</t:Bias><t:Time>02:00:00</t:Time><t:DayOrder>5</t:DayOrder><t:Month>${month}</t:Month><t:DayOfWeek>Sunday</t:DayOfWeek></t:${name}>`;
    const local = (date: Date) => date.toISOString().slice(0, 19);
    const response = await this.ews.call("GetUserAvailability", `<m:GetUserAvailabilityRequest><t:TimeZone><t:Bias>0</t:Bias>${transition("StandardTime", 10)}${transition("DaylightTime", 3)}</t:TimeZone><m:MailboxDataArray>${addresses.map((email) => `<t:MailboxData><t:Email><t:Address>${esc(email)}</t:Address></t:Email><t:AttendeeType>Required</t:AttendeeType></t:MailboxData>`).join("")}</m:MailboxDataArray><t:FreeBusyViewOptions><t:TimeWindow><t:StartTime>${local(start)}</t:StartTime><t:EndTime>${local(end)}</t:EndTime></t:TimeWindow><t:MergedFreeBusyIntervalInMinutes>30</t:MergedFreeBusyIntervalInMinutes><t:RequestedView>FreeBusy</t:RequestedView></t:FreeBusyViewOptions></m:GetUserAvailabilityRequest>`, { timezone: "UTC" });
    const results = list(response.FreeBusyResponseArray?.FreeBusyResponse);
    return addresses.map((email, i) => {
      const result = results[i];
      const view = text(result?.FreeBusyView?.FreeBusyViewType);
      if (!result || result.ResponseMessage?.["@ResponseClass"] === "Error" || !view || view === "None") {
        throw new Error(`No availability is visible for ${email}: ${text(result?.ResponseMessage?.MessageText) ?? "access is restricted"}`);
      }
      const busy = list(result.FreeBusyView.CalendarEventArray?.CalendarEvent).map((event) => ({ start: new Date(`${text(event.StartTime)}Z`).toISOString(), end: new Date(`${text(event.EndTime)}Z`).toISOString(), status: text(event.BusyType) ?? "Busy" }));
      return { email, busy };
    });
  }
}
