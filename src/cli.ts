#!/usr/bin/env node
import { statSync } from "node:fs";
import { writeFile } from "node:fs/promises";
import { basename, isAbsolute } from "node:path";
import { stdin as input } from "node:process";

import { TU_DARMSTADT_DEFAULTS, getDefaultAccount, upsertAccount, type AccountConfig } from "./config.ts";
import { getPassword, setPassword } from "./secrets.ts";
import { createBackends } from "./backends.ts";
import { calendarDate, freeTime } from "./free-time.ts";
import { LABEL_COLORS, parseAddress, suggestedRecipients, type AutoReplyUpdate, type CalendarBackend, type EventScope, type InviteResponse, type MailBackend, type MailQuery, type MarkAction, type NewEvent, type Recurrence, type SendOptions } from "./types.ts";

type Input = Record<string, unknown>;
type InputSource = "arguments" | "stdin" | "none";

async function readInput(): Promise<{ values: Input; source: InputSource }> {
  const argumentInput = process.argv.slice(3).join(" ");
  const source: InputSource = argumentInput ? "arguments" : input.isTTY ? "none" : "stdin";
  const raw = argumentInput || (await readStdin());
  if (!raw.trim()) return { values: {}, source };
  try {
    const values = JSON.parse(raw) as unknown;
    if (!values || Array.isArray(values) || typeof values !== "object") throw new Error();
    return { values: values as Input, source };
  } catch {
    throw new Error("Input must be a JSON object, supplied after the command or on stdin.");
  }
}

async function readStdin(): Promise<string> {
  if (input.isTTY) return "";
  // Some agent harnesses leave stdin as an open pipe even when no JSON was
  // supplied. Do not let a no-argument command wait forever for its first byte.
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    const timeout = setTimeout(() => { cleanup(); input.pause(); resolve(""); }, 2_000);
    const cleanup = () => {
      clearTimeout(timeout);
      input.removeListener("data", onData);
      input.removeListener("end", onEnd);
      input.removeListener("error", onError);
    };
    const onData = (chunk: Buffer) => { clearTimeout(timeout); chunks.push(Buffer.from(chunk)); };
    const onEnd = () => { cleanup(); resolve(Buffer.concat(chunks).toString("utf8")); };
    const onError = (error: Error) => { cleanup(); reject(error); };
    input.on("data", onData);
    input.once("end", onEnd);
    input.once("error", onError);
    input.resume();
  });
}

function string(value: unknown, name: string): string {
  if (typeof value !== "string" || !value) throw new Error(`Missing required string: ${name}`);
  return value;
}

function number(value: unknown, fallback: number): number {
  return typeof value === "number" && Number.isFinite(value) ? value : fallback;
}

function positiveInteger(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isInteger(value) || value < 1) throw new Error(`${name} must be a positive integer.`);
  return value;
}

function bool(value: unknown, name: string): boolean | undefined {
  if (value === undefined || typeof value === "boolean") return value;
  throw new Error(`${name} must be true or false.`);
}

function optional(value: unknown, name: string): string | undefined {
  if (value === undefined || typeof value === "string") return value;
  throw new Error(`${name} must be a string.`);
}

function required<T>(value: T[] | undefined, name: string): T[] {
  if (!value?.length) throw new Error(`${name} must contain at least one value.`);
  return value;
}

function checkKeys(values: Input, allowed: string[], name = "input"): void {
  const unknown = Object.keys(values).filter((key) => !allowed.includes(key));
  if (unknown.length) throw new Error(`Unknown ${name} option: ${unknown.join(", ")}. Allowed: ${allowed.join(", ") || "none"}.`);
}

function strings(value: unknown, name: string): string[] | undefined {
  if (value === undefined) return undefined;
  if (!Array.isArray(value) || !value.every((item) => typeof item === "string")) throw new Error(`${name} must be an array of strings.`);
  return value;
}

function attachments(value: unknown): { filename: string; path: string }[] | undefined {
  return strings(value, "attachments")?.map((path) => {
    if (!isAbsolute(path)) throw new Error(`Attachment path must be absolute: ${path}`);
    if (!statSync(path, { throwIfNoEntry: false })?.isFile()) throw new Error(`Attachment is not a file: ${path}`);
    return { filename: basename(path), path };
  });
}

function addresses(value: unknown, name: string): string[] | undefined {
  const values = strings(value, name);
  values?.forEach(parseAddress);
  return values;
}

function ids(value: unknown): string[] {
  return required(strings(value, "ids"), "ids");
}

function nonNegativeInteger(value: unknown, name: string): number {
  if (typeof value !== "number" || !Number.isInteger(value) || value < 0) throw new Error(`${name} must be a non-negative integer.`);
  return value;
}

async function storedAccount(): Promise<{ account: AccountConfig; password: string }> {
  const account = await getDefaultAccount();
  if (!account) throw new Error("No groupware account configured. Run `groupware setup` first.");
  const password = await getPassword(account.primaryEmail);
  if (!password) throw new Error(`No password available for ${account.primaryEmail}. Run \`groupware setup\` again.`);
  return { account, password };
}

async function prompt(question: string): Promise<string> {
  if (!input.isTTY) throw new Error("Interactive setup requires a terminal. Supply JSON input and GROUPWARE_PASSWORD instead.");
  process.stdout.write(question);
  input.resume();
  return new Promise((resolve) => {
    input.once("data", (chunk: Buffer) => { input.pause(); resolve(chunk.toString().trim()); });
  });
}

async function promptPassword(question: string): Promise<string> {
  if (!input.isTTY) throw new Error("Interactive setup requires a terminal. Supply JSON input and GROUPWARE_PASSWORD instead.");
  process.stdout.write(question);
  input.setRawMode(true);
  input.resume();
  return new Promise((resolve, reject) => {
    let value = "";
    const done = () => {
      input.setRawMode(false);
      input.pause();
      input.removeListener("data", onData);
    };
    const onData = (chunk: Buffer) => {
      const key = chunk.toString();
      if (key === "\u0003") { done(); reject(new Error("Setup cancelled.")); return; }
      if (key === "\r" || key === "\n") { done(); process.stdout.write("\n"); resolve(value); return; }
      if (key === "\u007f" || key === "\b") { value = value.slice(0, -1); return; }
      if (!key.startsWith("\u001b")) value += key;
    };
    input.on("data", onData);
  });
}

async function setup(values: Input, source: InputSource) {
  let interactivePassword: string | undefined;
  if (!Object.keys(values).length) {
    const existing = await getDefaultAccount();
    if (existing && await getPassword(existing.primaryEmail)) return { configured: existing.primaryEmail, alreadyConfigured: true };
    if (existing) console.log(`Credential-store password for ${existing.primaryEmail} is unavailable; enter setup details to restore it.`);
    if (!input.isTTY) throw new Error("Run `groupware setup` in an interactive terminal, or supply JSON input and GROUPWARE_PASSWORD.");
    console.log("TU Darmstadt groupware setup");
    values = {
      preset: "tu-darmstadt",
      loginId: await prompt("TU-ID: "),
      primaryEmail: await prompt("Primary email address: "),
      password: await promptPassword("Password (input hidden): "),
    };
    interactivePassword = values.password as string;
  }
  if (source !== "none" && typeof values.password === "string") {
    throw new Error("Do not provide passwords in JSON input. Use GROUPWARE_PASSWORD for this command or interactive setup.");
  }
  const preset = values.preset === "tu-darmstadt";
  const password = interactivePassword ?? process.env.GROUPWARE_PASSWORD;
  if (!password) throw new Error("Enter a password in interactive setup, or set GROUPWARE_PASSWORD only for this setup command; it is stored in the OS keychain, not the config file.");
  const loginId = string(values.loginId, "loginId");
  const primaryEmail = string(values.primaryEmail, "primaryEmail").toLowerCase();
  const requested = optional(values.backend, "backend");
  if (requested !== undefined && requested !== "ews" && requested !== "imap") throw new Error("backend must be ews or imap.");
  const ews = requested === "ews";
  // Protocol settings for the backend that is not selected are optional.
  const imap = (name: string) => ews ? optional(values[name], name) ?? "" : string(values[name], name);
  const account: AccountConfig = preset
    ? { ...TU_DARMSTADT_DEFAULTS, loginId, primaryEmail, backend: requested ?? TU_DARMSTADT_DEFAULTS.backend }
    : {
        label: string(values.label, "label"), loginId, primaryEmail, backend: requested ?? "imap",
        imapHost: imap("imapHost"), imapPort: number(values.imapPort, 993),
        imapUserTemplate: imap("imapUserTemplate"),
        smtpHost: imap("smtpHost"), smtpPort: number(values.smtpPort, 465),
        smtpUserTemplate: imap("smtpUserTemplate"),
        caldavUrlTemplate: imap("caldavUrlTemplate"),
        caldavUserTemplate: imap("caldavUserTemplate"),
        ewsUrl: ews ? string(values.ewsUrl, "ewsUrl") : optional(values.ewsUrl, "ewsUrl"),
        ewsUserTemplate: ews ? string(values.ewsUserTemplate, "ewsUserTemplate") : optional(values.ewsUserTemplate, "ewsUserTemplate"),
        windowsTimezone: optional(values.windowsTimezone, "windowsTimezone"),
        timezone: typeof values.timezone === "string" ? values.timezone : "UTC",
      };
  const { mail, calendar, close } = createBackends(account, password);
  let calendars: number;
  try {
    const folders = await mail.listFolders();
    if (account.backend === "imap") {
      const special = (flag: string) => folders.find((folder) => folder.specialUse === flag)?.path;
      account.folders = { inbox: special("\\Inbox") ?? "INBOX", sent: special("\\Sent"), drafts: special("\\Drafts"), trash: special("\\Trash"), archive: special("\\Archive") };
    }
    calendars = (await calendar.calendarInfos()).length;
  } finally { close(); }
  await setPassword(primaryEmail, password);
  await upsertAccount(account);
  return { configured: primaryEmail, backend: account.backend, folders: account.folders, calendars };
}

function hour(value: unknown, name: string, fallback: number): number {
  const result = number(value, fallback);
  if (!Number.isInteger(result) || result < 0 || result > 23) throw new Error(`${name} must be an integer from 0 through 23.`);
  return result;
}

function weekdays(value: unknown, name: string): number[] {
  if (!Array.isArray(value) || !value.every((day) => typeof day === "number" && Number.isInteger(day) && day >= 0 && day <= 6)) throw new Error(`${name} must be an array of weekdays numbered 0 (Sunday) through 6 (Saturday).`);
  return value;
}

interface Command {
  /** Accepted input keys. Anything else is rejected, so a misspelled option is never silently ignored. */
  keys: string[];
  run(values: Input, context: { account: AccountConfig; mail: MailBackend; calendar: CalendarBackend }): Promise<unknown>;
}

const QUERY_KEYS = ["text", "from", "to", "subject", "since", "before", "unseen", "hasAttachments", "label", "limit"];
const SEND_KEYS = ["to", "cc", "bcc", "subject", "body", "attachments", "replyToId", "forwardId"];
const EVENT_KEYS = ["summary", "start", "end", "allDay", "location", "description", "labels", "reminderMinutes"];

function mailQuery(values: Input): MailQuery {
  return { text: optional(values.text, "text"), from: optional(values.from, "from"), to: optional(values.to, "to"), subject: optional(values.subject, "subject"), since: optional(values.since, "since"), before: optional(values.before, "before"), unseen: bool(values.unseen, "unseen"), hasAttachments: bool(values.hasAttachments, "hasAttachments"), label: optional(values.label, "label") };
}

function sendOptions(values: Input, recipientsRequired: boolean): SendOptions {
  const to = addresses(values.to, "to") ?? [];
  if (recipientsRequired && !to.length) throw new Error("to must contain at least one recipient.");
  if (values.replyToId !== undefined && values.forwardId !== undefined) throw new Error("Use either replyToId or forwardId, not both.");
  const replyToId = optional(values.replyToId, "replyToId"), forwardId = optional(values.forwardId, "forwardId");
  // Recipients always come from the caller: a reply never adds anyone the user has not seen.
  if ((replyToId || forwardId) && !to.length) throw new Error("to is required for replies and forwards; mail-read returns suggestedRecipients.");
  return {
    to, cc: addresses(values.cc, "cc"), bcc: addresses(values.bcc, "bcc"), subject: optional(values.subject, "subject"), text: string(values.body, "body"), attachments: attachments(values.attachments),
    reference: replyToId ? { id: replyToId, mode: "reply" } : forwardId ? { id: forwardId, mode: "forward" } : undefined,
  };
}

function recurrence(value: unknown): Recurrence | undefined {
  if (value === undefined) return undefined;
  if (!value || typeof value !== "object" || Array.isArray(value)) throw new Error("recurrence must be an object.");
  const input = value as Input;
  checkKeys(input, ["frequency", "interval", "days", "count", "until"], "recurrence");
  const frequency = string(input.frequency, "recurrence.frequency");
  if (!["daily", "weekly", "monthly", "yearly"].includes(frequency)) throw new Error("recurrence.frequency must be daily, weekly, monthly, or yearly.");
  if (input.days !== undefined && frequency !== "weekly") throw new Error("recurrence.days is only valid for weekly recurrence.");
  if (input.count !== undefined && input.until !== undefined) throw new Error("Use either recurrence.count or recurrence.until, not both.");
  const until = optional(input.until, "recurrence.until");
  if (until && !/^\d{4}-\d{2}-\d{2}$/.test(until)) throw new Error("recurrence.until must be a date such as 2026-01-31.");
  return {
    frequency: frequency as Recurrence["frequency"], until,
    interval: input.interval === undefined ? undefined : positiveInteger(input.interval, "recurrence.interval"),
    count: input.count === undefined ? undefined : positiveInteger(input.count, "recurrence.count"),
    days: input.days === undefined ? undefined : weekdays(input.days, "recurrence.days"),
  };
}

function scope(value: unknown): EventScope | undefined {
  if (value === undefined || value === "occurrence" || value === "series") return value;
  throw new Error('scope must be "occurrence" or "series".');
}

function range(values: Input, account: AccountConfig): [Date, Date] {
  return [calendarDate(string(values.start, "start"), account.timezone), calendarDate(string(values.end, "end"), account.timezone)];
}

function newEvent(values: Input, account: AccountConfig): NewEvent {
  const [start, end] = range(values, account);
  return {
    summary: string(values.summary, "summary"), start, end, allDay: bool(values.allDay, "allDay"),
    location: optional(values.location, "location"), description: optional(values.description, "description"),
    attendees: addresses(values.attendees, "attendees"), optionalAttendees: addresses(values.optionalAttendees, "optionalAttendees"),
    labels: strings(values.labels, "labels"), reminderMinutes: values.reminderMinutes === undefined ? undefined : nonNegativeInteger(values.reminderMinutes, "reminderMinutes"),
    recurrence: recurrence(values.recurrence),
  };
}

function labelColor(value: unknown): number {
  const color = LABEL_COLORS.indexOf(string(value, "color"));
  if (color < 0) throw new Error(`color must be one of: ${LABEL_COLORS.join(", ")}.`);
  return color;
}

/** For rule parts that can only be present or absent. */
function onlyTrue(value: unknown, name: string): true | undefined {
  if (value === undefined || value === true) return value;
  throw new Error(`${name} can only be true; leave it out otherwise.`);
}

function autoReplyUpdate(values: Input, account: AccountConfig): AutoReplyUpdate {
  const state = string(values.state, "state");
  if (state !== "disabled" && state !== "enabled" && state !== "scheduled") throw new Error("state must be disabled, enabled, or scheduled.");
  if (state === "disabled") {
    if (Object.keys(values).length > 1) throw new Error("No other options are allowed when disabling automatic replies.");
    return { state };
  }
  const internalReply = string(values.internalReply, "internalReply"), externalReply = optional(values.externalReply, "externalReply") || undefined;
  const externalAudience = optional(values.externalAudience, "externalAudience") ?? (externalReply ? "all" : "none");
  if (externalAudience !== "none" && externalAudience !== "known" && externalAudience !== "all") throw new Error("externalAudience must be none, known, or all.");
  if ((externalAudience === "none") !== !externalReply) throw new Error("externalReply is required when externalAudience is known or all, and not allowed when it is none.");
  if (state === "enabled") {
    if (values.start !== undefined || values.end !== undefined) throw new Error("start and end are only valid when state is scheduled.");
    return { state, internalReply, externalReply, externalAudience };
  }
  const [start, end] = range(values, account);
  if (!(end > start)) throw new Error("end must be after start.");
  if (end.getTime() <= Date.now()) throw new Error("end must be in the future.");
  return { state, internalReply, externalReply, externalAudience, start, end };
}

const limit = (values: Input, fallback = 20) => positiveInteger(values.limit ?? fallback, "limit");
const offset = (values: Input) => nonNegativeInteger(values.offset ?? 0, "offset");
const maxBytes = (values: Input) => positiveInteger(values.maxBytes ?? 1_000_000, "maxBytes");
const folder = (values: Input) => optional(values.folder, "folder") ?? "inbox";
const calendarId = (values: Input) => optional(values.calendarId, "calendarId");

const COMMANDS: Record<string, Command> = {
  "mail-folders": { keys: [], run: (_, { mail }) => mail.listFolders() },
  "mail-labels": { keys: [], run: (_, { mail }) => mail.labels() },
  "mail-label-create": {
    keys: ["name", "color"],
    run: (v, { mail }) => {
      return mail.createLabel(string(v.name, "name"), labelColor(v.color));
    },
  },
  "mail-label-usage": { keys: ["name"], run: (v, { mail }) => mail.labelUsage(string(v.name, "name")) },
  "mail-label-update": {
    keys: ["name", "newName", "color"],
    run: (v, { mail }) => {
      if (v.newName === undefined && v.color === undefined) throw new Error("Supply newName, color, or both.");
      return mail.updateLabel(string(v.name, "name"), { newName: v.newName === undefined ? undefined : string(v.newName, "newName"), color: v.color === undefined ? undefined : labelColor(v.color) });
    },
  },
  "mail-label-delete": { keys: ["name"], run: async (v, { mail }) => { await mail.deleteLabel(string(v.name, "name")); return { ok: true }; } },
  "mail-folder-create": {
    keys: ["name", "parent"],
    run: (v, { mail }) => mail.createFolder(string(string(v.name, "name").trim(), "name"), v.parent === undefined ? undefined : string(v.parent, "parent")),
  },
  "mail-rules": { keys: [], run: (_, { mail }) => mail.rules() },
  "mail-rule-create": {
    keys: ["name", "from", "sentTo", "senderContains", "subjectContains", "subjectOrBodyContains", "hasAttachments", "labels", "moveTo", "markRead", "stopProcessing", "discardOutlookRules"],
    run: (v, { mail }) => {
      const texts = (name: string) => {
        const values = strings(v[name], name);
        if (values?.some((value) => !value.trim())) throw new Error(`${name} must not contain empty text.`);
        return values;
      };
      return mail.createRule({
        name: string(v.name, "name"), from: addresses(v.from, "from"), sentTo: addresses(v.sentTo, "sentTo"),
        senderContains: texts("senderContains"), subjectContains: texts("subjectContains"), subjectOrBodyContains: texts("subjectOrBodyContains"), hasAttachments: onlyTrue(v.hasAttachments, "hasAttachments"),
        labels: texts("labels"), moveTo: v.moveTo === undefined ? undefined : string(v.moveTo, "moveTo"), markRead: onlyTrue(v.markRead, "markRead"), stopProcessing: bool(v.stopProcessing, "stopProcessing"),
      }, bool(v.discardOutlookRules, "discardOutlookRules") ?? false);
    },
  },
  "mail-rule-delete": { keys: ["id", "discardOutlookRules"], run: async (v, { mail }) => ({ deleted: await mail.deleteRule(string(v.id, "id"), bool(v.discardOutlookRules, "discardOutlookRules") ?? false) }) },
  "mail-autoreply": { keys: [], run: (_, { mail }) => mail.autoReply() },
  "mail-autoreply-set": { keys: ["state", "start", "end", "internalReply", "externalReply", "externalAudience"], run: (v, { mail, account }) => mail.setAutoReply(autoReplyUpdate(v, account)) },
  "mail-list": { keys: ["folder", "limit", "offset"], run: (v, { mail }) => mail.listMessages(folder(v), limit(v), offset(v)) },
  "mail-search": { keys: ["folder", "offset", ...QUERY_KEYS], run: (v, { mail }) => mail.search(folder(v), mailQuery(v), limit(v), offset(v)) },
  "mail-search-threads": { keys: QUERY_KEYS, run: (v, { mail }) => mail.searchThreads(mailQuery(v), limit(v)) },
  "mail-read": {
    keys: ["id", "includeHtml", "maxBytes"],
    run: async (v, { mail, account }) => {
      const message = await mail.readMessage(string(v.id, "id"), bool(v.includeHtml, "includeHtml") ?? false, maxBytes(v));
      return { ...message, suggestedRecipients: message.isDraft ? undefined : suggestedRecipients(message, account.primaryEmail) };
    },
  },
  "mail-thread": { keys: ["id", "limit"], run: (v, { mail }) => mail.getThread(string(v.id, "id"), limit(v, 100)) },
  "mail-attachments": { keys: ["id"], run: (v, { mail }) => mail.listAttachments(string(v.id, "id")) },
  "mail-attachment-get": {
    keys: ["id", "index", "maxBytes", "saveTo"],
    run: async (v, { mail }) => {
      const saveTo = optional(v.saveTo, "saveTo");
      if (saveTo && !isAbsolute(saveTo)) throw new Error("saveTo must be an absolute file path.");
      const result = await mail.downloadAttachment(string(v.id, "id"), nonNegativeInteger(v.index, "index"), saveTo && v.maxBytes === undefined ? Number.MAX_SAFE_INTEGER : maxBytes(v));
      if (!saveTo || result.contentBase64 === undefined) return result;
      const { contentBase64, ...info } = result;
      // "wx" refuses to overwrite an existing file.
      await writeFile(saveTo, Buffer.from(contentBase64, "base64"), { flag: "wx" });
      return { ...info, savedTo: saveTo };
    },
  },
  "mail-mark": {
    keys: ["ids", "action", "label"],
    run: async (v, { mail }) => {
      const action = string(v.action, "action");
      if (!["read", "unread", "flag", "unflag", "label", "unlabel"].includes(action)) throw new Error("action must be read, unread, flag, unflag, label, or unlabel.");
      const label = optional(v.label, "label");
      if (Boolean(label) !== action.endsWith("label")) throw new Error("label is required for label and unlabel, and only valid there.");
      await mail.mark(ids(v.ids), action as MarkAction, label);
      return { ok: true };
    },
  },
  "mail-move": { keys: ["ids", "destination"], run: async (v, { mail }) => ({ ok: true, ...await mail.move(ids(v.ids), string(v.destination, "destination")) }) },
  "mail-draft": { keys: SEND_KEYS, run: (v, { mail }) => mail.createDraft(sendOptions(v, false)) },
  "mail-draft-update": {
    keys: ["id", "changeKey", "to", "cc", "bcc", "subject", "body", "attachments", "removeAttachments"],
    run: (v, { mail }) => {
      if (v.removeAttachments !== undefined && !Array.isArray(v.removeAttachments)) throw new Error("removeAttachments must be an array of attachment indexes.");
      return mail.updateDraft({
        id: string(v.id, "id"), changeKey: string(v.changeKey, "changeKey"), to: addresses(v.to, "to"), cc: addresses(v.cc, "cc"), bcc: addresses(v.bcc, "bcc"),
        subject: optional(v.subject, "subject"), text: optional(v.body, "body"), attachments: attachments(v.attachments),
        removeAttachments: (v.removeAttachments as unknown[] | undefined)?.map((index) => nonNegativeInteger(index, "removeAttachments")),
      });
    },
  },
  "mail-send": { keys: SEND_KEYS, run: (v, { mail }) => mail.send(sendOptions(v, true)) },
  "mail-send-draft": { keys: ["id", "changeKey"], run: (v, { mail }) => mail.sendDraft(string(v.id, "id"), string(v.changeKey, "changeKey")) },
  "contacts-search": { keys: ["query"], run: (v, { mail }) => mail.searchContacts(string(v.query, "query")) },
  "calendar-calendars": { keys: [], run: (_, { calendar }) => calendar.calendarInfos() },
  "calendar-list": { keys: ["start", "end", "calendarId"], run: (v, { calendar, account }) => calendar.listEvents(...range(v, account), calendarId(v)) },
  "calendar-get": { keys: ["id", "series", "calendarId"], run: (v, { calendar }) => calendar.getEvent(string(v.id, "id"), { series: bool(v.series, "series"), calendarId: calendarId(v) }) },
  "calendar-search": { keys: ["start", "end", "text", "calendarId"], run: (v, { calendar, account }) => calendar.searchEvents(...range(v, account), string(v.text, "text"), calendarId(v)) },
  "calendar-create": { keys: [...EVENT_KEYS, "recurrence", "calendarId"], run: (v, { calendar, account }) => calendar.createEvent(newEvent(v, account), calendarId(v)) },
  "calendar-invite": { keys: [...EVENT_KEYS, "recurrence", "attendees", "optionalAttendees"], run: (v, { calendar, account }) => calendar.sendInvite(newEvent(v, account)) },
  "calendar-update": {
    keys: ["id", "etag", "scope", "notifyAttendees", "calendarId", ...EVENT_KEYS],
    run: async (v, { calendar, account }) => {
      const date = (name: string) => { const value = optional(v[name], name); return value ? calendarDate(value, account.timezone) : undefined; };
      await calendar.updateEvent({
        id: string(v.id, "id"), etag: string(v.etag, "etag"), scope: scope(v.scope), notifyAttendees: bool(v.notifyAttendees, "notifyAttendees"),
        summary: optional(v.summary, "summary"), start: date("start"), end: date("end"), allDay: bool(v.allDay, "allDay"),
        location: optional(v.location, "location"), description: optional(v.description, "description"), labels: strings(v.labels, "labels"),
        reminderMinutes: v.reminderMinutes === undefined ? undefined : nonNegativeInteger(v.reminderMinutes, "reminderMinutes"),
      }, calendarId(v));
      return { ok: true };
    },
  },
  "calendar-delete": {
    keys: ["id", "etag", "scope", "notifyAttendees", "calendarId"],
    run: async (v, { calendar }) => {
      await calendar.deleteEvent({ id: string(v.id, "id"), etag: string(v.etag, "etag"), scope: scope(v.scope), notifyAttendees: bool(v.notifyAttendees, "notifyAttendees") }, calendarId(v));
      return { ok: true };
    },
  },
  "calendar-respond": {
    keys: ["id", "response", "scope", "comment", "calendarId"],
    run: async (v, { calendar }) => {
      const response = string(v.response, "response");
      if (!["accepted", "declined", "tentative"].includes(response)) throw new Error("response must be accepted, declined, or tentative.");
      await calendar.respondToInvite({ id: string(v.id, "id"), response: response as InviteResponse, scope: scope(v.scope), comment: optional(v.comment, "comment") }, calendarId(v));
      return { ok: true };
    },
  },
  "calendar-availability": { keys: ["emails", "start", "end"], run: (v, { calendar, account }) => calendar.availability(required(addresses(v.emails, "emails"), "emails"), ...range(v, account)) },
  "calendar-free": {
    keys: ["start", "end", "workDayStartHour", "workDayEndHour", "minSlotMinutes", "workDays", "calendarIds", "attendees"],
    run: async (v, { calendar, account }) => {
      const [start, end] = range(v, account);
      const busy: Array<{ start: string; end: string }> = [];
      for (const id of strings(v.calendarIds, "calendarIds") ?? [undefined]) {
        busy.push(...(await calendar.listEvents(start, end, id)).filter((event) => event.status !== "CANCELLED" && !event.transparent));
      }
      const attendees = addresses(v.attendees, "attendees");
      if (attendees?.length) busy.push(...(await calendar.availability(attendees, start, end)).flatMap((person) => person.busy.filter((block) => block.status !== "Free")));
      return freeTime(busy, start, end, hour(v.workDayStartHour, "workDayStartHour", 9), hour(v.workDayEndHour, "workDayEndHour", 18), positiveInteger(v.minSlotMinutes ?? 30, "minSlotMinutes"), account.timezone, v.workDays === undefined ? [1, 2, 3, 4, 5] : weekdays(v.workDays, "workDays"));
    },
  },
};

/** Switch the configured account between protocols after checking that the new one works. */
async function setBackend(values: Input): Promise<unknown> {
  checkKeys(values, ["backend", "ewsUrl", "ewsUserTemplate", "windowsTimezone"]);
  const backend = string(values.backend, "backend");
  if (backend !== "ews" && backend !== "imap") throw new Error("backend must be ews or imap.");
  const { account, password } = await storedAccount();
  const known = account.imapHost === TU_DARMSTADT_DEFAULTS.imapHost ? TU_DARMSTADT_DEFAULTS : undefined;
  const updated: AccountConfig = {
    ...account, backend,
    ewsUrl: optional(values.ewsUrl, "ewsUrl") ?? account.ewsUrl ?? known?.ewsUrl,
    ewsUserTemplate: optional(values.ewsUserTemplate, "ewsUserTemplate") ?? account.ewsUserTemplate ?? known?.ewsUserTemplate,
    windowsTimezone: optional(values.windowsTimezone, "windowsTimezone") ?? account.windowsTimezone,
  };
  if (backend === "imap" && !updated.imapHost) throw new Error("This account has no IMAP configuration.");
  const { mail, calendar, close } = createBackends(updated, password);
  try {
    const [folders, calendars] = [await mail.listFolders(), await calendar.calendarInfos()];
    await upsertAccount(updated);
    return { configured: updated.primaryEmail, backend, folders: folders.length, calendars: calendars.length };
  } finally { close(); }
}

async function run(command: string, values: Input, source: InputSource): Promise<unknown> {
  if (command === "setup") return setup(values, source);
  if (command === "backend") return setBackend(values);
  const definition = Object.hasOwn(COMMANDS, command) ? COMMANDS[command] : undefined;
  if (!definition) throw new Error(`Unknown command: ${command}`);
  checkKeys(values, definition.keys);
  const { account, password } = await storedAccount();
  const { mail, calendar, close } = createBackends(account, password);
  try {
    return await definition.run(values, { account, mail, calendar });
  } finally { close(); }
}

const command = process.argv[2];
if (!command || ["--help", "help"].includes(command)) {
  console.error(`Usage: groupware <setup|backend|${Object.keys(COMMANDS).join("|")}> [JSON input]`);
  process.exit(command ? 0 : 1);
}
const suppliedInput = await readInput();
run(command, suppliedInput.values, suppliedInput.source).then((result) => console.log(JSON.stringify(result, null, 2))).catch((error) => { console.error(JSON.stringify({ error: error instanceof Error ? error.message : String(error) })); process.exit(1); });
