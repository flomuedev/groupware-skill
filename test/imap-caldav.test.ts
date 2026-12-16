import assert from "node:assert/strict";
import test from "node:test";

import { CalendarClient } from "../src/calendar.ts";
import type { AccountConfig } from "../src/config.ts";
import { freeTime } from "../src/free-time.ts";
import { MailClient, decodeMessageId, encodeMessageId } from "../src/mail.ts";
import { parseAddress, suggestedRecipients } from "../src/types.ts";

const account: AccountConfig = {
  label: "Test", loginId: "ada", primaryEmail: "ada@example.test",
  imapHost: "imap.example.test", imapPort: 993, imapUserTemplate: "{id}", smtpHost: "smtp.example.test", smtpPort: 465, smtpUserTemplate: "{id}",
  caldavUrlTemplate: "https://calendar.example.test/", caldavUserTemplate: "{id}", timezone: "UTC", folders: { inbox: "INBOX", sent: "Sent" },
};
type Any = any; // eslint-disable-line @typescript-eslint/no-explicit-any

function mailWith(client: Any): Any {
  const mail: Any = new MailClient(account, "secret");
  mail.withImap = (fn: Any) => fn(client);
  mail.listFolders = async () => [{ path: "INBOX" }, { path: "Sent" }];
  return mail;
}

test("message ids round-trip folder paths", () => {
  assert.deepEqual(decodeMessageId(encodeMessageId("A/B:ü", 7)), { folder: "A/B:ü", uid: 7 });
  assert.throws(() => decodeMessageId("AAMkAD="), /Invalid message id/);
});

test("a moved occurrence is listed once, with its own details", () => {
  const event = (lines: string[]) => ["BEGIN:VEVENT", "UID:1", "DTSTAMP:20260101T000000Z", ...lines, "END:VEVENT"];
  const data = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:x",
    ...event(["DTSTART:20260105T100000Z", "DTEND:20260105T110000Z", "RRULE:FREQ=DAILY;COUNT=3", "LOCATION:Old"]),
    ...event(["RECURRENCE-ID:20260106T100000Z", "DTSTART:20260106T140000Z", "DTEND:20260106T150000Z", "LOCATION:New"]),
    "END:VCALENDAR"].join("\r\n");
  const calendar: Any = new CalendarClient(account, "secret");
  const events = calendar.parseObject({ url: "u", data }, new Date("2026-01-01"), new Date("2026-01-31"));
  assert.deepEqual(events.map((item: Any) => [item.start.slice(0, 13), item.location, item.isRecurring]).sort(), [["2026-01-05T10", "Old", true], ["2026-01-06T14", "New", true], ["2026-01-07T10", "Old", true]]);
});

test("threads work without an archive folder and include later replies", async () => {
  const source = Buffer.from("Message-ID: <1@x>\r\nSubject: s\r\n\r\nbody");
  const message = (uid: number) => ({ uid, envelope: { messageId: `<${uid}@x>`, date: `2026-01-0${uid}` }, flags: new Set() });
  let open = "";
  const mail = mailWith({
    mailboxOpen: async (path: string) => { open = path; },
    fetchOne: async () => ({ ...message(1), source }),
    search: async ({ header }: Any) => open === "INBOX" ? header.references === "<1@x>" ? [2] : header["message-id"] === "<1@x>" ? [1] : [] : [],
    fetch: async function* (uids: number[]) { for (const uid of uids) yield message(uid); },
  });
  const thread = await mail.getThread(encodeMessageId("INBOX", 1));
  assert.deepEqual(thread.map((item: Any) => item.messageId), ["<1@x>", "<2@x>"]);
});

test("reading reports attachments, and search is newest first", async () => {
  const mail = mailWith({
    mailboxOpen: async () => undefined,
    fetchOne: async (_: string, query: Any) => ({ uid: 1, flags: new Set(), source: Buffer.from("Subject: s\r\n\r\nb"), bodyStructure: query.bodyStructure && { disposition: "attachment" } }),
    search: async () => [1, 2, 3],
    fetch: async function* (uids: number[]) { for (const uid of uids) yield { uid, envelope: { date: `2026-01-0${uid}` } }; },
  });
  assert.equal((await mail.readMessage(encodeMessageId("INBOX", 1))).hasAttachments, true);
  assert.deepEqual((await mail.search("inbox", {}, 2, 0)).map((item: Any) => decodeMessageId(item.id).uid), [3, 2]);
  assert.deepEqual((await mail.search("inbox", {}, 2, 2)).map((item: Any) => decodeMessageId(item.id).uid), [1]);
});

test("the reported Message-ID is the one in the message, and Bcc appears only in drafts", async () => {
  const mail = mailWith({});
  const options = { to: ["b@example.test"], bcc: ["hidden@example.test"], subject: "s", text: "t" };
  const sent = await mail.compose(options);
  assert.ok(sent.raw.toString().includes(`Message-ID: ${sent.messageId}`));
  assert.ok(!sent.raw.toString().includes("hidden@"));
  assert.ok((await mail.compose(options, true)).raw.toString().includes("hidden@"));
});

test("labels are refused when the server does not store custom keywords", async () => {
  const calls: string[][] = [];
  const client = (flags: string[]) => ({ mailbox: { permanentFlags: new Set(flags) }, mailboxOpen: async () => undefined, messageFlagsAdd: async (_: Any, added: string[]) => { calls.push(added); return true; } });
  await assert.rejects(mailWith(client(["\\Seen"])).mark([encodeMessageId("INBOX", 1)], "label", "todo"), /does not allow custom labels/);
  await assert.rejects(mailWith(client(["\\*"])).mark([encodeMessageId("INBOX", 1)], "label", "two words"), /one ASCII word/);
  await mailWith(client(["\\*"])).mark([encodeMessageId("INBOX", 1)], "label", "todo");
  assert.deepEqual(calls, [["todo"]]);
});

test("folders are created with the server's delimiter, and existing ones are reported", async () => {
  const created: Any[] = [];
  const mail = mailWith({ list: async () => [{ delimiter: "." }], mailboxCreate: async (path: Any) => { created.push(path); return { path: path.join("."), created: path.length > 1 }; } });
  assert.deepEqual(await mail.createFolder("New", "inbox"), { path: "INBOX.New" });
  await assert.rejects(mail.createFolder("Sent"), /already exists/);
  await assert.rejects(mail.createFolder("a.b"), /cannot contain "\."/);
  assert.deepEqual(created, [["INBOX", "New"], ["Sent"]]);
});

test("suggested recipients leave out the user and duplicates", () => {
  const message: Any = { from: "Bob <bob@example.test>", to: ["ada@example.test", "Cy <cy@example.test>"], cc: ["BOB@example.test", "di@example.test"] };
  assert.deepEqual(suggestedRecipients(message, "Ada@example.test"), { reply: ["Bob <bob@example.test>"], replyAll: { to: ["Bob <bob@example.test>", "Cy <cy@example.test>"], cc: ["di@example.test"] } });
  assert.throws(() => parseAddress("a@example.test, b@example.test"), /Invalid email address/);
});

test("free time honours working hours across a daylight-saving change", () => {
  const slots = freeTime([{ start: "2026-03-30T08:00:00Z", end: "2026-03-30T09:00:00Z" }], new Date("2026-03-26T23:00:00Z"), new Date("2026-03-30T22:00:00Z"), 9, 12, 30, "Europe/Berlin", [1, 5]);
  assert.deepEqual(slots.map((slot) => [slot.start.slice(0, 16), slot.end.slice(0, 16)]), [["2026-03-27T08:00", "2026-03-27T11:00"], ["2026-03-30T07:00", "2026-03-30T08:00"], ["2026-03-30T09:00", "2026-03-30T10:00"]]);
});
