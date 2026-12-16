import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";

import { TU_DARMSTADT_DEFAULTS, type AccountConfig } from "../src/config.ts";
import { EwsCalendarClient, recurrenceXml } from "../src/ews-calendar.ts";
import { addCategory, changeCategory, parseCategories, removeCategory } from "../src/ews-categories.ts";
import { EwsMailClient, queryString } from "../src/ews-mail.ts";
import { ruleXml } from "../src/ews-rules.ts";
import { EwsClient, decodeEntities, esc, parseXml } from "../src/ews.ts";

const account: AccountConfig = { ...TU_DARMSTADT_DEFAULTS, loginId: "ada", primaryEmail: "ada@example.test" };
const ok = (operation: string, content = "", attributes = 'ResponseClass="Success"') => `<m:${operation}ResponseMessage ${attributes}><m:ResponseCode>NoError</m:ResponseCode>${content}</m:${operation}ResponseMessage>`;

/** Answers each operation from a handler and records the request bodies. */
class FakeEws extends EwsClient {
  /** Some operations return their result without a ResponseMessages wrapper. */
  bare: Record<string, string> = {};
  requests: Array<{ operation: string; body: string; mutates: boolean }> = [];
  private handler: (operation: string, body: string) => string;
  constructor(handler: (operation: string, body: string) => string) { super(account, "secret"); this.handler = handler; }
  override async call(operation: string, body: string, options: { mutates?: boolean } = {}) {
    parseXml(body);
    this.requests.push({ operation, body, mutates: options.mutates ?? false });
    if (this.bare[operation]) return parseXml(this.bare[operation]).r;
    return parseXml(`<r><m:ResponseMessages>${this.handler(operation, body)}</m:ResponseMessages></r>`).r;
  }
  last(operation: string): string { return this.requests.filter((request) => request.operation === operation).at(-1)?.body ?? ""; }
}

const folders = (operation: string) => operation === "GetFolder"
  ? ["inbox", "sent", "drafts", "trash", "junk"].map((id) => ok("GetFolder", `<m:Folders><t:Folder><t:FolderId Id="${id}"/></t:Folder></m:Folders>`)).join("")
  : ok("FindFolder", `<m:RootFolder IncludesLastItemInRange="true"><t:Folders><t:Folder><t:FolderId Id="inbox"/><t:ParentFolderId Id="root"/><t:DisplayName>Posteingang</t:DisplayName></t:Folder><t:Folder><t:FolderId Id="sub"/><t:ParentFolderId Id="inbox"/><t:DisplayName>R&amp;D</t:DisplayName></t:Folder></t:Folders></m:RootFolder>`);

test("escapes values and never expands document-defined entities", () => {
  assert.equal(esc(`<a b="c">&\u0000`), "&lt;a b=&quot;c&quot;&gt;&amp;");
  assert.equal(decodeEntities("&lt;&#xE4;&#13;&amp;lt; &custom;"), "<ä\r&lt; &custom;");
});

test("search values cannot add query operators, and dates use the form Exchange honours", () => {
  assert.equal(queryString({ from: 'x" OR from:"y', since: "2026-01-02", before: "2026-02-01", unseen: true }), 'from:"x  OR from: y" AND received:>=2026-01-02 AND received:<2026-02-01 AND isread:false');
  assert.throws(() => queryString({ since: "yesterday" }), /must be a date/);
});

test("folder paths are nested and decoded", async () => {
  const mail = new EwsMailClient(new FakeEws(folders));
  assert.deepEqual((await mail.listFolders()).map((folder) => [folder.path, folder.specialUse]), [["Posteingang", "inbox"], ["Posteingang/R&D", undefined]]);
});

test("messages and meeting requests are merged newest first", async () => {
  const item = (element: string, id: string, date: string) => `<t:${element}><t:ItemId Id="${id}" ChangeKey="k"/><t:ParentFolderId Id="inbox"/><t:DateTimeReceived>${date}</t:DateTimeReceived></t:${element}>`;
  const ews = new FakeEws((operation) => operation === "FindItem"
    ? ok("FindItem", `<m:RootFolder><t:Items>${item("Message", "a", "2026-01-03T00:00:00Z")}${item("MeetingRequest", "b", "2026-01-02T00:00:00Z")}${item("Message", "c", "2026-01-01T00:00:00Z")}</t:Items></m:RootFolder>`)
    : folders(operation));
  assert.deepEqual((await new EwsMailClient(ews).listMessages("inbox", 10, 0)).map((message) => message.id), ["a", "b", "c"]);
});

test("labelling keeps existing labels, uses the read version, and skips unchanged messages", async () => {
  const ews = new FakeEws((operation) => operation === "GetItem"
    ? ok("GetItem", `<m:Items><t:Message><t:ItemId Id="1" ChangeKey="k1"/><t:Categories><t:String>Old</t:String></t:Categories></t:Message></m:Items>`) + ok("GetItem", `<m:Items><t:Message><t:ItemId Id="2" ChangeKey="k2"/><t:Categories><t:String>New &amp; hot</t:String></t:Categories></t:Message></m:Items>`)
    : ok(operation));
  await new EwsMailClient(ews).mark(["1", "2"], "label", "New & hot");
  const update = ews.last("UpdateItem");
  assert.match(update, /Id="1" ChangeKey="k1".*<t:String>Old<\/t:String><t:String>New &amp; hot<\/t:String>/);
  assert.doesNotMatch(update, /Id="2"/);
  assert.match(update, /SuppressReadReceipts="true"/);
});

test("creating a label keeps the stored category list intact", async () => {
  const old = `<category renameOnFirstUse="1" name="Gr\u00fcn &amp; Co" color="4" guid="{a}" />`;
  const stored = `\uFEFF<?xml version="1.0"?><categories lastSavedTime="2024-01-01T00:00:00Z" xmlns="CategoryList.xsd">${old}</categories>`;
  const ews = new FakeEws((operation) => operation === "GetUserConfiguration"
    ? ok(operation, `<m:UserConfiguration><t:XmlData>${Buffer.from(stored).toString("base64")}</t:XmlData></m:UserConfiguration>`) : ok(operation));
  const mail = new EwsMailClient(ews);
  assert.deepEqual(await mail.createLabel("R&D $1", 0), { name: "R&D $1", color: 0 });
  assert.equal(ews.requests.at(-1)?.mutates, true);
  const saved = Buffer.from(/<t:XmlData>(.*)<\/t:XmlData>/.exec(ews.last("UpdateUserConfiguration"))![1], "base64").toString("utf8");
  assert.ok(saved.startsWith(`\uFEFF<?xml version="1.0"?><categories lastSavedTime="2`));
  assert.ok(saved.includes(`${old}<category name="R&amp;D $1" color="0"`));
  assert.ok(saved.endsWith("</categories>"));

  await assert.rejects(mail.createLabel("gr\u00fcn & co", 1), /already exists/);
  await assert.rejects(mail.createLabel("a, b", 1), /without commas/);
  assert.equal(ews.requests.filter((request) => request.mutates).length, 1);
  assert.throws(() => addCategory("", "todo", 0), /no category list yet/);
});

const categoryList = `\uFEFF<?xml version="1.0"?><categories lastSavedTime="2024-01-01T00:00:00Z" xmlns="CategoryList.xsd"><category renameOnFirstUse="1" name="A &amp; B" color="0" guid="{a}" /><category name="Other > x" color="4" guid="{b}" /></categories>`;

test("changing one category leaves the others as stored", () => {
  const { name, xml } = changeCategory(categoryList, "a & b", { newName: "New & $1", color: 7 });
  assert.equal(name, "A & B");
  assert.ok(xml.includes(`<category name="New &amp; $1" color="7" guid="{a}" /><category name="Other > x" color="4" guid="{b}" />`));
  assert.deepEqual(parseCategories(removeCategory(xml, "other > x")), [{ name: "New & $1", color: 7 }]);
  assert.equal(changeCategory(categoryList, "A & B", { newName: "a & b" }).name, "A & B"); // changing only the case is allowed
  assert.throws(() => changeCategory(categoryList, "A & B", { newName: "other > X" }), /already exists/);
  assert.throws(() => removeCategory(categoryList, "missing"), /Label not found/);
});

const labelServer = (updateItem: () => string) => new FakeEws((operation) => {
  if (operation === "GetUserConfiguration") return ok(operation, `<m:UserConfiguration><t:XmlData>${Buffer.from(categoryList).toString("base64")}</t:XmlData></m:UserConfiguration>`);
  if (operation === "FindFolder") return ok(operation, `<m:RootFolder IncludesLastItemInRange="true"><t:Folders><t:Folder><t:FolderId Id="inbox"/><t:DisplayName>Inbox</t:DisplayName><t:TotalCount>2</t:TotalCount></t:Folder><t:Folder><t:FolderId Id="empty"/><t:DisplayName>Empty</t:DisplayName><t:TotalCount>0</t:TotalCount></t:Folder></t:Folders></m:RootFolder>`);
  if (operation === "FindItem") return ok(operation, `<m:RootFolder IncludesLastItemInRange="true"><t:Items><t:Message><t:ItemId Id="1"/></t:Message></t:Items></m:RootFolder>`);
  if (operation === "GetItem") return ok(operation, `<m:Items><t:Message><t:ItemId Id="1" ChangeKey="k1"/><t:Categories><t:String>Keep</t:String><t:String>a &amp; b</t:String></t:Categories></t:Message></m:Items>`);
  return operation === "UpdateItem" ? updateItem() : folders(operation).length && operation === "GetFolder" ? folders(operation) : ok(operation);
});

test("renaming a label relabels messages first and the list last", async () => {
  const ews = labelServer(() => ok("UpdateItem"));
  const result = await new EwsMailClient(ews).updateLabel("A & B", { newName: "New" });
  assert.deepEqual(result, { name: "New", color: 0, messagesChanged: 1 });
  assert.match(ews.last("UpdateItem"), /<t:String>Keep<\/t:String><t:String>New<\/t:String>/);
  assert.deepEqual(ews.requests.filter((request) => request.mutates).map((request) => request.operation), ["UpdateItem", "UpdateUserConfiguration"]);
  assert.equal(ews.requests.filter((request) => request.operation === "FindItem").length, 1); // empty folders are skipped

  const failing = labelServer(() => `<m:UpdateItemResponseMessage ResponseClass="Error"><m:MessageText>Busy.</m:MessageText><m:ResponseCode>ErrorServerBusy</m:ResponseCode></m:UpdateItemResponseMessage>`);
  await assert.rejects(new EwsMailClient(failing).updateLabel("A & B", { newName: "New" }), /run the same command again/);
  assert.equal(failing.last("UpdateUserConfiguration"), "");
});

const ruleList = (blob: boolean) => `<r ResponseClass="Success"><m:ResponseCode>NoError</m:ResponseCode><m:OutlookRuleBlobExists>${blob}</m:OutlookRuleBlobExists><m:InboxRules><t:Rule><t:RuleId>r1</t:RuleId><t:DisplayName>Old</t:DisplayName><t:Priority>3</t:Priority><t:IsEnabled>false</t:IsEnabled><t:Conditions><t:FromAddresses><t:Address><t:Name>Bob</t:Name><t:EmailAddress>bob@example.test</t:EmailAddress></t:Address></t:FromAddresses></t:Conditions><t:Actions><t:ForwardToRecipients><t:Address><t:EmailAddress>out@example.test</t:EmailAddress></t:Address></t:ForwardToRecipients><t:MoveToFolder><t:FolderId Id="sub"/></t:MoveToFolder></t:Actions></t:Rule></m:InboxRules></r>`;

test("rules show every action, and Outlook's own rules are never discarded silently", async () => {
  const ews = new FakeEws(folders);
  ews.bare = { GetInboxRules: ruleList(true), UpdateInboxRules: `<r ResponseClass="Success"/>` };
  const mail = new EwsMailClient(ews);
  const { rules, outlookOnlyRules } = await mail.rules();
  assert.equal(outlookOnlyRules, true);
  assert.deepEqual(rules[0], { id: "r1", name: "Old", priority: 3, enabled: false, hasError: undefined, conditions: { FromAddresses: ["Bob <bob@example.test>"] }, exceptions: undefined, actions: { ForwardToRecipients: ["out@example.test"], MoveToFolder: "Posteingang/R&D" } });

  const rule = { name: "New", from: ["Bob <bob@example.test>"], labels: ["todo"], moveTo: "Posteingang/R&D" };
  await assert.rejects(mail.createRule(rule, false), /Nothing was changed/);
  await assert.rejects(mail.deleteRule("r1", false), /Nothing was changed/);
  assert.equal(ews.requests.filter((request) => request.mutates).length, 0);

  await mail.createRule(rule, true);
  const update = ews.last("UpdateInboxRules");
  assert.match(update, /<m:RemoveOutlookRuleBlob>true<.*<t:Priority>4<.*<t:EmailAddress>bob@example.test<.*<t:AssignCategories><t:String>todo<\/t:String><\/t:AssignCategories><t:MoveToFolder><t:FolderId Id="sub"\/>/);

  ews.bare.UpdateInboxRules = `<r ResponseClass="Error"><m:MessageText>Invalid.</m:MessageText><m:ResponseCode>ErrorInboxRulesValidationError</m:ResponseCode></r>`;
  await assert.rejects(mail.deleteRule("r1", true), /Invalid.*ErrorInboxRulesValidationError/);
});

test("a rule needs a condition and an action", () => {
  assert.throws(() => ruleXml({ name: "x", labels: ["todo"] }, 1), /at least one condition/);
  assert.throws(() => ruleXml({ name: "x", from: ["b@example.test"], stopProcessing: true }, 1), /at least one action/);
});

test("switching automatic replies off keeps the stored texts", async () => {
  const ews = new FakeEws(() => "");
  const stored = esc("<div>Away &amp; offline<br>Bye</div>");
  ews.bare = {
    GetUserOofSettings: `<r><m:ResponseMessage ResponseClass="Success"/><t:OofSettings><t:OofState>Enabled</t:OofState><t:ExternalAudience>Known</t:ExternalAudience><t:InternalReply xml:lang="de"><t:Message>${stored}</t:Message></t:InternalReply><t:ExternalReply><t:Message/></t:ExternalReply></t:OofSettings></r>`,
    SetUserOofSettings: `<r><m:ResponseMessage ResponseClass="Success"/></r>`,
  };
  const mail = new EwsMailClient(ews);
  assert.deepEqual(await mail.autoReply(), { state: "enabled", start: undefined, end: undefined, externalAudience: "known", internalReply: "Away & offline\nBye", externalReply: undefined });
  await assert.rejects(mail.setAutoReply({ state: "enabled" }), /needs the reply texts/);
  await assert.rejects(mail.setAutoReply({ state: "enabled", internalReply: "a" }), /needs the reply texts/);
  assert.equal(ews.last("SetUserOofSettings"), "");
  await mail.setAutoReply({ state: "disabled" });
  assert.ok(ews.last("SetUserOofSettings").includes(`<t:OofState>Disabled</t:OofState><t:ExternalAudience>Known</t:ExternalAudience><t:InternalReply xml:lang="de"><t:Message>${stored}</t:Message>`));
  await mail.setAutoReply({ state: "scheduled", internalReply: "a <b>\nc", externalAudience: "none", start: new Date("2026-01-01T00:00:00Z"), end: new Date("2026-01-02T00:00:00Z") });
  assert.ok(ews.last("SetUserOofSettings").includes(`<t:EndTime>2026-01-02T00:00:00.000Z</t:EndTime></t:Duration><t:InternalReply><t:Message>${esc("<div>a &lt;b&gt;<br>c</div>")}</t:Message>`));
});

test("a draft is only changed in the version that was read", async () => {
  const server = (draft: boolean) => new FakeEws((operation, body) => operation === "GetItem"
    ? ok(operation, `<m:Items><t:Message><t:ItemId Id="d" ChangeKey="k1"/><t:IsDraft>${draft}</t:IsDraft>${body.includes("item:Attachments") ? `<t:Attachments><t:FileAttachment><t:AttachmentId Id="att0"/><t:Name>a</t:Name></t:FileAttachment></t:Attachments>` : ""}</t:Message></m:Items>`)
    : operation === "GetFolder" || operation === "FindFolder" ? folders(operation) : ok(operation));
  const ews = server(true);
  const mail = new EwsMailClient(ews);
  await assert.rejects(mail.updateDraft({ id: "d", changeKey: "old", subject: "s" }), /changed since it was read/);
  await assert.rejects(mail.updateDraft({ id: "d", changeKey: "k1", subject: "s", removeAttachments: [1] }), /Attachment 1 not found/);
  await assert.rejects(mail.updateDraft({ id: "d", changeKey: "k1" }), /Nothing to change/);
  await assert.rejects(new EwsMailClient(server(false)).updateDraft({ id: "d", changeKey: "k1", subject: "s" }), /not a draft/);
  assert.equal(ews.requests.filter((request) => request.mutates).length, 0);

  await mail.updateDraft({ id: "d", changeKey: "k1", subject: "New", to: ["b@example.test"], cc: [], removeAttachments: [0] });
  const update = ews.last("UpdateItem");
  assert.match(update, /ConflictResolution="NeverOverwrite"/);
  assert.match(update, /<t:Subject>New<.*<t:EmailAddress>b@example.test<.*<t:DeleteItemField><t:FieldURI FieldURI="message:CcRecipients"\/>/);
  assert.doesNotMatch(update, /item:Body|BccRecipients/);
  assert.match(ews.last("DeleteAttachment"), /Id="att0"/);
});

test("a new folder is created below its parent", async () => {
  const ews = new FakeEws((operation) => operation === "CreateFolder" ? ok(operation, `<m:Folders><t:Folder><t:FolderId Id="sub"/></t:Folder></m:Folders>`) : folders(operation));
  const mail = new EwsMailClient(ews);
  assert.deepEqual(await mail.createFolder("R&D", "inbox"), { path: "Posteingang/R&D" });
  assert.match(ews.last("CreateFolder"), /<t:DistinguishedFolderId Id="inbox"\/>.*<t:DisplayName>R&amp;D</);
  await assert.rejects(mail.createFolder("a/b"), /use parent/);
});

test("a partly failed change is reported", async () => {
  const item = (id: string) => ok("GetItem", `<m:Items><t:Message><t:ItemId Id="${id}" ChangeKey="k${id}"/></t:Message></m:Items>`);
  const ews = new FakeEws((operation) => operation === "GetItem" ? item("1") + item("2") : ok("UpdateItem") + `<m:UpdateItemResponseMessage ResponseClass="Error"><m:MessageText>Gone.</m:MessageText><m:ResponseCode>ErrorItemNotFound</m:ResponseCode></m:UpdateItemResponseMessage>`);
  await assert.rejects(new EwsMailClient(ews).mark(["1", "2"], "read"), /1 of 2 items failed.*Gone.*ErrorItemNotFound/);
  // Exchange rejects updates without a ChangeKey.
  assert.match(ews.last("UpdateItem"), /Id="1" ChangeKey="k1".*Id="2" ChangeKey="k2"/);
});

const draftServer = () => new FakeEws((operation) => {
  if (operation === "GetItem") return ok("GetItem", `<m:Items><t:Message><t:ItemId Id="orig" ChangeKey="ko"/></t:Message></m:Items>`);
  if (operation === "CreateItem") return ok("CreateItem", `<m:Items><t:Message><t:ItemId Id="draft" ChangeKey="k1"/></t:Message></m:Items>`);
  if (operation === "CreateAttachment") return ok("CreateAttachment", `<m:Attachments><t:FileAttachment><t:AttachmentId Id="att" RootItemId="draft" RootItemChangeKey="k2"/></t:FileAttachment></m:Attachments>`);
  return ok(operation);
});

test("a reply goes only to the given recipients and sends the version with its attachments", async () => {
  const dir = await mkdtemp(join(tmpdir(), "groupware-"));
  try {
    const path = join(dir, "a.txt");
    await writeFile(path, "hello");
    const ews = draftServer();
    await new EwsMailClient(ews).send({ to: ["Bob <bob@example.test>"], text: "Hi <you>", reference: { id: "orig", mode: "reply" }, attachments: [{ filename: "a.txt", path }] });
    const create = ews.last("CreateItem");
    assert.match(create, /MessageDisposition="SaveOnly"/);
    assert.match(create, /<t:ReplyToItem><t:ToRecipients><t:Mailbox><t:Name>Bob<\/t:Name><t:EmailAddress>bob@example.test<\/t:EmailAddress><\/t:Mailbox><\/t:ToRecipients><t:ReferenceItemId Id="orig" ChangeKey="ko"\/><t:NewBodyContent BodyType="Text">Hi &lt;you&gt;/);
    assert.match(ews.last("CreateAttachment"), /<t:Content>aGVsbG8=<\/t:Content>/);
    assert.match(ews.last("SendItem"), /Id="draft" ChangeKey="k2"/);
  } finally { await rm(dir, { recursive: true }); }
});

test("an unreadable attachment creates nothing", async () => {
  const ews = draftServer();
  await assert.rejects(new EwsMailClient(ews).send({ to: ["b@example.test"], subject: "s", text: "t", attachments: [{ filename: "x", path: join(tmpdir(), "does-not-exist-groupware") }] }));
  assert.equal(ews.requests.filter((request) => request.mutates).length, 0);
});

interface EventFixture { id?: string; key?: string; type?: string; response?: string; attendees?: boolean; recurrence?: boolean }
const eventItem = ({ id = "e", key = "k", type = "Single", response = "Organizer", attendees = false, recurrence = false }: EventFixture) => ok("GetItem", `<m:Items><t:CalendarItem><t:ItemId Id="${id}" ChangeKey="${key}"/><t:Start>2026-01-05T09:00:00Z</t:Start><t:End>2026-01-05T10:00:00Z</t:End><t:CalendarItemType>${type}</t:CalendarItemType><t:MyResponseType>${response}</t:MyResponseType><t:Organizer><t:Mailbox><t:EmailAddress>o@example.test</t:EmailAddress></t:Mailbox></t:Organizer>${attendees ? "<t:RequiredAttendees><t:Attendee><t:Mailbox><t:EmailAddress>b@example.test</t:EmailAddress></t:Mailbox></t:Attendee></t:RequiredAttendees>" : ""}${recurrence ? "<t:Recurrence><t:DailyRecurrence><t:Interval>1</t:Interval></t:DailyRecurrence></t:Recurrence>" : ""}</t:CalendarItem></m:Items>`);
const eventServer = (fixture: EventFixture) => new FakeEws((operation, body) => operation === "GetItem" ? body.includes("RecurringMasterItemId") ? eventItem({ ...fixture, id: "master", key: "km", type: "RecurringMaster", recurrence: true }) : eventItem(fixture) : ok(operation));
const mutations = (ews: FakeEws) => ews.requests.filter((request) => request.mutates).length;

test("a stale event is never changed or deleted", async () => {
  const ews = eventServer({ key: "newer" });
  const calendar = new EwsCalendarClient(ews);
  await assert.rejects(calendar.deleteEvent({ id: "e", etag: "old" }), /changed since it was read/);
  await assert.rejects(calendar.updateEvent({ id: "e", etag: "old", summary: "x" }), /changed since it was read/);
  assert.equal(mutations(ews), 0);
});

test("recurring events need a scope, and a series change targets the master", async () => {
  const ews = eventServer({ type: "Occurrence" });
  const calendar = new EwsCalendarClient(ews);
  await assert.rejects(calendar.updateEvent({ id: "e", etag: "k", summary: "x" }), /Set scope/);
  assert.equal(mutations(ews), 0);
  await calendar.updateEvent({ id: "e", etag: "k", scope: "occurrence", summary: "x" });
  assert.match(ews.last("UpdateItem"), /Id="e" ChangeKey="k"/);
  await calendar.updateEvent({ id: "e", etag: "k", scope: "series", summary: "x" });
  assert.match(ews.last("UpdateItem"), /Id="master" ChangeKey="km"/);
  assert.match(ews.last("UpdateItem"), /ConflictResolution="NeverOverwrite"/);
});

test("organizers must decide whether attendees are notified", async () => {
  const ews = eventServer({ attendees: true });
  const calendar = new EwsCalendarClient(ews);
  await assert.rejects(calendar.deleteEvent({ id: "e", etag: "k" }), /Set notifyAttendees/);
  assert.equal(mutations(ews), 0);
  await calendar.deleteEvent({ id: "e", etag: "k", notifyAttendees: true });
  assert.match(ews.last("DeleteItem"), /DeleteType="MoveToDeletedItems" SendMeetingCancellations="SendToAllAndSaveCopy"/);
  await calendar.updateEvent({ id: "e", etag: "k", location: "", notifyAttendees: false });
  assert.match(ews.last("UpdateItem"), /SendMeetingInvitationsOrCancellations="SendToNone".*<t:DeleteItemField><t:FieldURI FieldURI="calendar:Location"\/>/);
});

test("creating without attendees sends nothing, and inviting does", async () => {
  const ews = new FakeEws((operation) => ok(operation, `<m:Items><t:CalendarItem><t:ItemId Id="n" ChangeKey="k"/></t:CalendarItem></m:Items>`));
  const calendar = new EwsCalendarClient(ews);
  const event = { summary: "S", start: new Date("2026-01-05T09:00:00Z"), end: new Date("2026-01-05T10:00:00Z") };
  await calendar.createEvent(event);
  assert.match(ews.last("CreateItem"), /SendMeetingInvitations="SendToNone"/);
  await assert.rejects(calendar.createEvent({ ...event, attendees: ["b@example.test"] }), /calendar-invite/);
  await calendar.sendInvite({ ...event, attendees: ["b@example.test"] });
  assert.match(ews.last("CreateItem"), /SendMeetingInvitations="SendToAllAndSaveCopy".*b@example.test/);
});

test("recurrence uses the local start date and rejects a mismatched weekday", () => {
  // 23:30 UTC on Sunday is already Monday in Berlin.
  const start = new Date("2026-01-04T23:30:00Z");
  assert.equal(recurrenceXml({ frequency: "weekly", count: 3 }, start, "Europe/Berlin"), "<t:Recurrence><t:WeeklyRecurrence><t:Interval>1</t:Interval><t:DaysOfWeek>Monday</t:DaysOfWeek></t:WeeklyRecurrence><t:NumberedRecurrence><t:StartDate>2026-01-05</t:StartDate><t:NumberOfOccurrences>3</t:NumberOfOccurrences></t:NumberedRecurrence></t:Recurrence>");
  assert.throws(() => recurrenceXml({ frequency: "weekly", days: [2] }, start, "Europe/Berlin"), /start on one of its recurrence days/);
});
