/** Interfaces shared by the IMAP/CalDAV and EWS backends. All message and event ids are opaque to callers. */

export class UnsupportedError extends Error {
  constructor(feature: string) {
    super(`${feature} is not supported by this account's IMAP/CalDAV backend; it needs the EWS backend.`);
  }
}

export interface FolderInfo { path: string; specialUse?: string; flags?: string[]; total?: number; unread?: number }

export interface MessageSummary {
  id: string;
  folder?: string;
  from?: string;
  to?: string[];
  subject?: string;
  date?: string;
  isRead: boolean;
  isFlagged: boolean;
  isDraft?: boolean;
  labels: string[];
  hasAttachments: boolean;
  messageId?: string;
}

export interface MessageDetail extends MessageSummary {
  text?: string;
  /** Present only when explicitly requested; HTML bodies can be very large. */
  html?: string;
  bodyTruncated?: boolean;
  cc?: string[];
  bcc?: string[];
  replyTo?: string[];
  inReplyTo?: string;
  references?: string[];
  /** Version of the message; needed to send a draft exactly as it was reviewed. */
  changeKey?: string;
}

export interface ThreadSummary { subject: string; messages: MessageSummary[] }

export interface MailQuery {
  text?: string; from?: string; to?: string; subject?: string;
  since?: string; before?: string; unseen?: boolean; hasAttachments?: boolean; label?: string;
}

export interface SendOptions {
  to: string[];
  cc?: string[];
  bcc?: string[];
  /** Optional only for replies and forwards, where it is derived from the original. */
  subject?: string;
  text: string;
  attachments?: { filename: string; path: string }[];
  reference?: { id: string; mode: "reply" | "forward" };
}

export interface DraftResult { id?: string; changeKey?: string; folder: string; to?: string[]; cc?: string[]; bcc?: string[]; subject?: string }
export interface SendResult { sent: true; messageId?: string; savedTo?: string; saveWarning?: string }
export interface AttachmentInfo { index: number; filename?: string; contentType?: string; size: number }
export interface AttachmentContent extends AttachmentInfo { contentBase64?: string; contentOmitted?: boolean }
export interface Label { name: string; color?: number }
/** Outlook category colours; the position is the number Exchange stores. */
export const LABEL_COLORS = ["red", "orange", "peach", "yellow", "green", "teal", "olive", "blue", "purple", "maroon", "steel", "darksteel", "gray", "darkgray", "black", "darkred", "darkorange", "darkpeach", "darkyellow", "darkgreen", "darkteal", "darkolive", "darkblue", "darkpurple", "darkmaroon"];
export interface LabelUsage { folder: string; messages: number }

export interface MailRule {
  id: string;
  name?: string;
  priority: number;
  enabled: boolean;
  hasError?: boolean;
  /** Conditions, exceptions and actions under their Exchange names. */
  conditions: Record<string, unknown>;
  exceptions?: Record<string, unknown>;
  actions: Record<string, unknown>;
}

/** All given conditions must match; within one list, any entry is enough. */
export interface NewMailRule {
  name: string;
  from?: string[]; sentTo?: string[]; senderContains?: string[]; subjectContains?: string[]; subjectOrBodyContains?: string[]; hasAttachments?: boolean;
  labels?: string[]; moveTo?: string; markRead?: boolean;
  stopProcessing?: boolean;
}

export interface AutoReply {
  state: "disabled" | "enabled" | "scheduled";
  start?: string;
  end?: string;
  /** Who outside the organisation gets the external reply. */
  externalAudience: "none" | "known" | "all";
  internalReply?: string;
  externalReply?: string;
}
export interface AutoReplyUpdate extends Partial<Omit<AutoReply, "state" | "start" | "end">> { state: AutoReply["state"]; start?: Date; end?: Date }

/** Omitted fields stay unchanged. */
export interface DraftUpdate {
  id: string;
  changeKey: string;
  to?: string[]; cc?: string[]; bcc?: string[]; subject?: string; text?: string;
  attachments?: { filename: string; path: string }[];
  removeAttachments?: number[];
}

export interface Contact { name?: string; email?: string; department?: string; title?: string; phone?: string }
export type MarkAction = "read" | "unread" | "flag" | "unflag" | "label" | "unlabel";

export interface MailBackend {
  listFolders(): Promise<FolderInfo[]>;
  listMessages(folder: string, limit: number, offset: number): Promise<MessageSummary[]>;
  search(folder: string, query: MailQuery, limit: number, offset: number): Promise<MessageSummary[]>;
  searchThreads(query: MailQuery, limit: number): Promise<ThreadSummary[]>;
  readMessage(id: string, includeHtml: boolean, maxBytes: number): Promise<MessageDetail>;
  getThread(id: string, limit: number): Promise<MessageSummary[]>;
  listAttachments(id: string): Promise<AttachmentInfo[]>;
  downloadAttachment(id: string, index: number, maxBytes: number): Promise<AttachmentContent>;
  labels(): Promise<Label[]>;
  /** Define a label with a colour, given as an index into LABEL_COLORS. */
  createLabel(name: string, color: number): Promise<Label>;
  labelUsage(name: string): Promise<LabelUsage[]>;
  /** Renaming also changes the label on every message that carries it. */
  updateLabel(name: string, change: { newName?: string; color?: number }): Promise<Label & { messagesChanged?: number }>;
  deleteLabel(name: string): Promise<void>;
  createFolder(name: string, parent?: string): Promise<{ path: string }>;
  rules(): Promise<{ rules: MailRule[]; outlookOnlyRules: boolean }>;
  createRule(rule: NewMailRule, discardOutlookRules: boolean): Promise<MailRule | undefined>;
  deleteRule(id: string, discardOutlookRules: boolean): Promise<MailRule>;
  autoReply(): Promise<AutoReply>;
  setAutoReply(update: AutoReplyUpdate): Promise<AutoReply>;
  mark(ids: string[], action: MarkAction, label?: string): Promise<void>;
  /** Moving changes message ids; new ones are returned when the server reports them. */
  move(ids: string[], destination: string): Promise<{ ids?: string[] }>;
  createDraft(options: SendOptions): Promise<DraftResult>;
  updateDraft(update: DraftUpdate): Promise<DraftResult>;
  send(options: SendOptions): Promise<SendResult>;
  sendDraft(id: string, changeKey: string): Promise<SendResult>;
  searchContacts(query: string): Promise<Contact[]>;
}

export interface Attendee { email?: string; name?: string; optional?: boolean; response?: string }

export interface CalendarEvent {
  id: string;
  etag?: string;
  uid?: string;
  summary?: string;
  start: string;
  end: string;
  allDay: boolean;
  /** True for a recurring series or one of its occurrences. */
  isRecurring: boolean;
  location?: string;
  description?: string;
  organizer?: string;
  attendees?: Attendee[];
  status?: string;
  /** A transparent event does not block availability. */
  transparent: boolean;
  busyStatus?: string;
  myResponse?: string;
  labels?: string[];
  reminderMinutes?: number;
  recurrence?: unknown;
}

export interface Recurrence {
  frequency: "daily" | "weekly" | "monthly" | "yearly";
  interval?: number;
  /** Weekdays for weekly recurrence, 0 (Sunday) through 6 (Saturday). */
  days?: number[];
  count?: number;
  until?: string;
}

export interface NewEvent {
  summary: string;
  start: Date;
  end: Date;
  allDay?: boolean;
  location?: string;
  description?: string;
  attendees?: string[];
  optionalAttendees?: string[];
  labels?: string[];
  reminderMinutes?: number;
  recurrence?: Recurrence;
}

export interface EventUpdate extends Partial<Omit<NewEvent, "recurrence" | "attendees" | "optionalAttendees">> {
  id: string;
  /** ETag returned by calendar-list/get; prevents overwriting a newer change. */
  etag: string;
  /** Required for recurring events. */
  scope?: EventScope;
  /** Required for meetings with attendees. */
  notifyAttendees?: boolean;
}

export type EventScope = "occurrence" | "series";
export interface CalendarInfo { id: string; displayName?: string; description?: string }
export interface Busy { start: string; end: string; status: string }
export type InviteResponse = "accepted" | "declined" | "tentative";

export interface CalendarBackend {
  calendarInfos(): Promise<CalendarInfo[]>;
  listEvents(start: Date, end: Date, calendarId?: string): Promise<CalendarEvent[]>;
  searchEvents(start: Date, end: Date, text: string, calendarId?: string): Promise<CalendarEvent[]>;
  getEvent(id: string, options: { calendarId?: string; series?: boolean }): Promise<CalendarEvent>;
  createEvent(input: NewEvent, calendarId?: string): Promise<{ id: string; etag?: string; uid?: string }>;
  sendInvite(input: NewEvent): Promise<{ id: string; etag?: string; uid?: string }>;
  updateEvent(input: EventUpdate, calendarId?: string): Promise<void>;
  deleteEvent(input: { id: string; etag: string; scope?: EventScope; notifyAttendees?: boolean }, calendarId?: string): Promise<void>;
  respondToInvite(input: { id: string; response: InviteResponse; scope?: EventScope; comment?: string }, calendarId?: string): Promise<void>;
  availability(emails: string[], start: Date, end: Date): Promise<Array<{ email: string; busy: Busy[] }>>;
}

export function assertDateRange(start: Date, end: Date): void {
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime()) || end <= start) {
    throw new Error("Event end must be after its start, and both must be valid dates.");
  }
}

/** Split "Name <address>" or a bare address, rejecting anything that is not exactly one address. */
export function parseAddress(value: string): { name?: string; email: string } {
  const match = /^\s*(?:"?([^"<>]*?)"?\s*<([^<>\s]+)>|([^<>\s]+))\s*$/.exec(value);
  const email = match?.[2] ?? match?.[3];
  if (!email || !/^[^@\s,;]+@[^@\s,;]+$/.test(email)) throw new Error(`Invalid email address: ${value}`);
  return { name: match?.[1] || undefined, email };
}

export function truncateUtf8(value: string | undefined, maxBytes: number): { value?: string; truncated: boolean } {
  if (!value || Buffer.byteLength(value) <= maxBytes) return { value, truncated: false };
  return { value: `${Buffer.from(value).subarray(0, maxBytes).toString("utf8")}\n[Content truncated]`, truncated: true };
}

/** Suggested recipients, derived only from message headers, for the user to approve. */
export function suggestedRecipients(message: MessageDetail, ownEmail: string): { reply: string[]; replyAll: { to: string[]; cc: string[] } } {
  const address = (value: string) => { try { return parseAddress(value).email.toLowerCase(); } catch { return value.toLowerCase(); } };
  const own = ownEmail.toLowerCase();
  const seen = new Set<string>([own]);
  const unique = (values: string[]) => values.filter((value) => { const key = address(value); if (seen.has(key)) return false; seen.add(key); return true; });
  const sender = message.replyTo?.length ? message.replyTo : message.from ? [message.from] : [];
  // Replying to one's own sent message continues the conversation with its recipients.
  const fromSelf = sender.length > 0 && sender.every((value) => address(value) === own);
  const reply = fromSelf ? message.to ?? [] : sender;
  return { reply, replyAll: { to: unique([...reply, ...(message.to ?? [])]), cc: unique(message.cc ?? []) } };
}
