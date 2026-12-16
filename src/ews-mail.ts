import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";

import { EwsClient, esc, fields, isoDate, isTrue, itemId, list, parseXml, responseMessages, text, type Xml } from "./ews.ts";
import { parseAddress, truncateUtf8, type AttachmentContent, type AttachmentInfo, type Contact, type DraftResult, type FolderInfo, type Label, type MailBackend, type MailQuery, type MarkAction, type MessageDetail, type MessageSummary, type SendOptions, type SendResult, type ThreadSummary } from "./types.ts";

const DISTINGUISHED: Record<string, string> = { inbox: "inbox", sent: "sentitems", drafts: "drafts", trash: "deleteditems", junk: "junkemail" };

const SUMMARY_FIELDS = fields("item:Subject", "item:ParentFolderId", "item:DateTimeReceived", "item:DateTimeCreated", "item:HasAttachments", "item:IsDraft", "item:Categories", "item:Flag", "item:DisplayTo", "message:From", "message:IsRead", "message:InternetMessageId", "item:ConversationId");
const DETAIL_FIELDS = fields("item:Subject", "item:ParentFolderId", "item:DateTimeReceived", "item:DateTimeCreated", "item:HasAttachments", "item:IsDraft", "item:Categories", "item:Flag", "item:Body", "item:InReplyTo", "item:ConversationId", "message:From", "message:IsRead", "message:InternetMessageId", "message:ToRecipients", "message:CcRecipients", "message:BccRecipients", "message:ReplyTo", "message:References");

export function mailbox(value: Xml): string | undefined {
  const box = value?.Mailbox ?? value;
  const name = text(box?.Name), email = text(box?.EmailAddress);
  // Search results identify internal senders by a directory name rather than an email address.
  if (!email || !email.includes("@")) return name;
  return name && name !== email ? `${name} <${email}>` : email;
}

function mailboxes(value: Xml): string[] {
  return list(value?.Mailbox).map(mailbox).filter((entry): entry is string => Boolean(entry));
}

function recipients(element: string, values: string[] | undefined): string {
  if (!values?.length) return "";
  return `<t:${element}>${values.map((value) => {
    const { name, email } = parseAddress(value);
    return `<t:Mailbox>${name ? `<t:Name>${esc(name)}</t:Name>` : ""}<t:EmailAddress>${esc(email)}</t:EmailAddress></t:Mailbox>`;
  }).join("")}</t:${element}>`;
}

/** Items of any class (messages, meeting requests, ...) inside an Items element. */
export function items(container: Xml): Xml[] {
  return Object.entries(container ?? {}).filter(([key]) => !key.startsWith("@") && key !== "#text").flatMap(([, value]) => list(value));
}

/**
 * Build an Advanced Query Syntax string; values are quoted so they cannot add operators.
 * Dates need the "received:>=" form: Exchange silently ignores "received>=".
 */
export function queryString(query: MailQuery): string {
  const quote = (value: string) => `"${value.replace(/["\r\n]/g, " ").trim()}"`;
  const day = (value: string, name: string) => {
    const date = /^\d{4}-\d{2}-\d{2}/.exec(value)?.[0];
    if (!date || Number.isNaN(Date.parse(date))) throw new Error(`${name} must be a date such as 2026-01-31.`);
    return date;
  };
  return [
    query.text && quote(query.text),
    query.from && `from:${quote(query.from)}`,
    query.to && `to:${quote(query.to)}`,
    query.subject && `subject:${quote(query.subject)}`,
    query.since && `received:>=${day(query.since, "since")}`,
    query.before && `received:<${day(query.before, "before")}`,
    query.unseen !== undefined && `isread:${query.unseen ? "false" : "true"}`,
    query.hasAttachments !== undefined && `hasattachments:${query.hasAttachments}`,
    query.label && `category:${quote(query.label)}`,
  ].filter(Boolean).join(" AND ");
}

interface FolderEntry extends FolderInfo { id: string }

function parseCategories(xml: string): Label[] {
  return list(parseXml(xml.replace(/^\uFEFF/, "")).categories?.category).map((category) => ({ name: text(category["@name"]) ?? "", color: Number(category["@color"]) }));
}

/** Insert one category as text, so everything Outlook stored for the others stays unchanged. */
export function addCategory(xml: string, name: string, color: number): string {
  // Outlook uses commas and semicolons to separate category names.
  if (!name.trim() || name !== name.trim() || name.length > 255 || /[,;\u0000-\u001f]/.test(name)) throw new Error("A label name must have 1 to 255 characters, without commas, semicolons, line breaks, or surrounding spaces.");
  const end = xml.lastIndexOf("</categories>");
  if (end < 0) throw new Error("This mailbox has no category list yet. Create one category in Outlook first.");
  const existing = parseCategories(xml).find((label) => label.name.toLowerCase() === name.toLowerCase());
  if (existing) throw new Error(`The label "${existing.name}" already exists.`);
  const now = new Date().toISOString();
  const used = ["Notes", "Journal", "Contacts", "Tasks", "Calendar", "Mail", ""].map((kind) => `lastTimeUsed${kind}="${now}"`).join(" ");
  const category = `<category name="${esc(name)}" color="${color}" keyboardShortcut="0" ${used} guid="{${randomUUID()}}" />`;
  return (xml.slice(0, end) + category + xml.slice(end)).replace(/(<categories\b[^>]*\blastSavedTime=")[^"]*/, `$1${now}`);
}

export class EwsMailClient implements MailBackend {
  private ews: EwsClient;
  private folderCache?: Promise<FolderEntry[]>;

  constructor(ews: EwsClient) { this.ews = ews; }

  private folders(): Promise<FolderEntry[]> {
    return this.folderCache ??= this.loadFolders();
  }

  private async loadFolders(): Promise<FolderEntry[]> {
    const known = responseMessages(await this.ews.call("GetFolder", `<m:GetFolder><m:FolderShape><t:BaseShape>IdOnly</t:BaseShape></m:FolderShape><m:FolderIds>${Object.values(DISTINGUISHED).map((id) => `<t:DistinguishedFolderId Id="${id}"/>`).join("")}</m:FolderIds></m:GetFolder>`));
    const special = new Map(known.map((message, i) => [items(message.Folders)[0]?.FolderId?.["@Id"], Object.keys(DISTINGUISHED)[i]]));
    const raw: Xml[] = [];
    for (let offset = 0, last = false; !last;) {
      const [page] = responseMessages(await this.ews.call("FindFolder", `<m:FindFolder Traversal="Deep"><m:FolderShape><t:BaseShape>Default</t:BaseShape>${fields("folder:ParentFolderId", "folder:FolderClass")}</m:FolderShape><m:IndexedPageFolderView MaxEntriesReturned="500" Offset="${offset}" BasePoint="Beginning"/><m:ParentFolderIds><t:DistinguishedFolderId Id="msgfolderroot"/></m:ParentFolderIds></m:FindFolder>`));
      const found = items(page.RootFolder?.Folders);
      raw.push(...found);
      offset += found.length;
      last = page.RootFolder?.["@IncludesLastItemInRange"] !== "false" || found.length === 0;
    }
    const byId = new Map(raw.map((folder) => [folder.FolderId["@Id"], folder]));
    const path = (folder: Xml): string => {
      const parent = byId.get(folder.ParentFolderId?.["@Id"]);
      return `${parent ? `${path(parent)}/` : ""}${text(folder.DisplayName) ?? ""}`;
    };
    return raw
      .filter((folder) => (text(folder.FolderClass) ?? "IPF.Note").startsWith("IPF.Note"))
      .map((folder) => ({ id: folder.FolderId["@Id"], path: path(folder), specialUse: special.get(folder.FolderId["@Id"]), total: Number(text(folder.TotalCount) ?? 0), unread: Number(text(folder.UnreadCount) ?? 0) }));
  }

  async listFolders(): Promise<FolderInfo[]> {
    return (await this.folders()).map(({ id: _id, ...folder }) => folder);
  }

  private async folderXml(name: string): Promise<string> {
    const key = name.toLowerCase();
    if (DISTINGUISHED[key]) return `<t:DistinguishedFolderId Id="${DISTINGUISHED[key]}"/>`;
    const folders = await this.folders();
    const found = folders.find((folder) => folder.path === name) ?? folders.find((folder) => folder.path.toLowerCase() === key)
      ?? (key === "archive" ? folders.find((folder) => ["archive", "archiv"].includes(folder.path.toLowerCase())) : undefined);
    if (!found) throw new Error(key === "archive" ? "This mailbox has no archive folder. Run groupware mail-folders and supply a literal path." : `Folder not found: ${name}. Run groupware mail-folders for available paths.`);
    return `<t:FolderId Id="${esc(found.id)}"/>`;
  }

  private async summarize(item: Xml): Promise<MessageSummary> {
    const folder = (await this.folders()).find((entry) => entry.id === item.ParentFolderId?.["@Id"]);
    const to = item.ToRecipients ? mailboxes(item.ToRecipients) : text(item.DisplayTo)?.split(/;\s*/);
    return {
      id: item.ItemId["@Id"],
      folder: folder?.specialUse ?? folder?.path,
      from: mailbox(item.From),
      to: to ?? [],
      subject: text(item.Subject),
      date: isoDate(item.DateTimeReceived) ?? isoDate(item.DateTimeCreated),
      isRead: isTrue(item.IsRead),
      isFlagged: text(item.Flag?.FlagStatus) === "Flagged",
      isDraft: isTrue(item.IsDraft) || undefined,
      labels: list(item.Categories?.String).map((label) => text(label)).filter((label): label is string => Boolean(label)),
      hasAttachments: isTrue(item.HasAttachments),
      messageId: text(item.InternetMessageId),
    };
  }

  private async find(folder: string, query: MailQuery, limit: number, offset: number): Promise<Xml[]> {
    const search = queryString(query);
    const [page] = responseMessages(await this.ews.call("FindItem", `<m:FindItem Traversal="Shallow"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape>${SUMMARY_FIELDS}</m:ItemShape><m:IndexedPageItemView MaxEntriesReturned="${limit}" Offset="${offset}" BasePoint="Beginning"/><m:SortOrder><t:FieldOrder Order="Descending"><t:FieldURI FieldURI="item:DateTimeReceived"/></t:FieldOrder></m:SortOrder><m:ParentFolderIds>${await this.folderXml(folder)}</m:ParentFolderIds>${search ? `<m:QueryString>${esc(search)}</m:QueryString>` : ""}</m:FindItem>`));
    // Parsing groups items by element name (Message, MeetingRequest, ...), so restore the date order.
    return items(page.RootFolder?.Items).sort((a, b) => (isoDate(b.DateTimeReceived) ?? "").localeCompare(isoDate(a.DateTimeReceived) ?? ""));
  }

  async listMessages(folder: string, limit: number, offset: number): Promise<MessageSummary[]> {
    return this.search(folder, {}, limit, offset);
  }

  async search(folder: string, query: MailQuery, limit: number, offset: number): Promise<MessageSummary[]> {
    return Promise.all((await this.find(folder, query, limit, offset)).map((item) => this.summarize(item)));
  }

  async searchThreads(query: MailQuery, limit: number): Promise<ThreadSummary[]> {
    const folders = ["inbox", "sent"];
    if (await this.folderXml("archive").then(() => true, () => false)) folders.push("archive");
    const threads = new Map<string, ThreadSummary>();
    for (const folder of folders) {
      for (const item of await this.find(folder, query, limit, 0)) {
        const key = item.ConversationId?.["@Id"] ?? item.ItemId["@Id"];
        const thread = threads.get(key) ?? { subject: (text(item.Subject) ?? "(no subject)").replace(/^(?:(?:re|fw|fwd|aw|wg):\s*)+/i, "").trim(), messages: [] };
        thread.messages.push(await this.summarize(item));
        threads.set(key, thread);
      }
    }
    const date = (message?: MessageSummary) => message?.date ?? "";
    for (const thread of threads.values()) thread.messages.sort((a, b) => date(a).localeCompare(date(b)));
    return [...threads.values()].sort((a, b) => date(b.messages.at(-1)).localeCompare(date(a.messages.at(-1)))).slice(0, limit);
  }

  private async getItems(ids: string[], shape: string): Promise<Xml[]> {
    const messages = responseMessages(await this.ews.call("GetItem", `<m:GetItem><m:ItemShape>${shape}</m:ItemShape><m:ItemIds>${ids.map((id) => itemId(id)).join("")}</m:ItemIds></m:GetItem>`));
    return messages.map((message) => items(message.Items)[0]);
  }

  async readMessage(id: string, includeHtml: boolean, maxBytes: number): Promise<MessageDetail> {
    const shape = (type: string, extra: string) => `<t:BaseShape>IdOnly</t:BaseShape><t:BodyType>${type}</t:BodyType>${extra}`;
    const [item] = await this.getItems([id], shape("Text", DETAIL_FIELDS));
    const body = truncateUtf8(text(item.Body), maxBytes);
    const html = includeHtml ? truncateUtf8(text((await this.getItems([id], shape("HTML", fields("item:Body"))))[0].Body), maxBytes) : undefined;
    return {
      ...await this.summarize(item),
      text: body.value,
      html: html?.value,
      bodyTruncated: body.truncated || html?.truncated || undefined,
      cc: mailboxes(item.CcRecipients),
      bcc: item.BccRecipients ? mailboxes(item.BccRecipients) : undefined,
      replyTo: item.ReplyTo ? mailboxes(item.ReplyTo) : undefined,
      inReplyTo: text(item.InReplyTo),
      references: text(item.References)?.split(/\s+/).filter(Boolean),
      changeKey: item.ItemId["@ChangeKey"],
    };
  }

  async getThread(id: string, limit: number): Promise<MessageSummary[]> {
    const [original] = await this.getItems([id], `<t:BaseShape>IdOnly</t:BaseShape>${fields("item:ConversationId")}`);
    const conversation = original.ConversationId?.["@Id"];
    if (!conversation) throw new Error("This message does not belong to a conversation.");
    const [message] = responseMessages(await this.ews.call("GetConversationItems", `<m:GetConversationItems><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape>${SUMMARY_FIELDS}</m:ItemShape><m:SortOrder>TreeOrderDescending</m:SortOrder><m:MaxItemsToReturn>${Math.min(limit, 100)}</m:MaxItemsToReturn><m:Conversations><t:Conversation><t:ConversationId Id="${esc(conversation)}"/></t:Conversation></m:Conversations></m:GetConversationItems>`));
    const found = list(message.Conversation?.ConversationNodes?.ConversationNode).flatMap((node) => items(node.Items));
    return (await Promise.all(found.map((item) => this.summarize(item)))).sort((a, b) => (a.date ?? "").localeCompare(b.date ?? ""));
  }

  private async attachments(id: string): Promise<Array<AttachmentInfo & { attachmentId: string }>> {
    const [item] = await this.getItems([id], `<t:BaseShape>IdOnly</t:BaseShape>${fields("item:Attachments")}`);
    return items(item.Attachments).map((attachment, index) => ({ index, filename: text(attachment.Name), contentType: text(attachment.ContentType) ?? (attachment.ItemId || !attachment.ContentType && !attachment.Size ? "message/rfc822" : undefined), size: Number(text(attachment.Size) ?? 0), attachmentId: attachment.AttachmentId["@Id"] }));
  }

  async listAttachments(id: string): Promise<AttachmentInfo[]> {
    return (await this.attachments(id)).map(({ attachmentId: _id, ...info }) => info);
  }

  async downloadAttachment(id: string, index: number, maxBytes: number): Promise<AttachmentContent> {
    const found = (await this.attachments(id))[index];
    if (!found) throw new Error(`Attachment ${index} not found on this message.`);
    const { attachmentId, ...info } = found;
    if (info.size > maxBytes) return { ...info, contentOmitted: true };
    const [message] = responseMessages(await this.ews.call("GetAttachment", `<m:GetAttachment><m:AttachmentShape><t:IncludeMimeContent>true</t:IncludeMimeContent></m:AttachmentShape><m:AttachmentIds><t:AttachmentId Id="${esc(attachmentId)}"/></m:AttachmentIds></m:GetAttachment>`));
    const attachment = items(message.Attachments)[0];
    // Attached emails carry their original MIME source instead of file content.
    const content = text(attachment.Content) ?? items(attachment).map((item) => text(item?.MimeContent)).find(Boolean) ?? "";
    const size = Buffer.byteLength(content, "base64");
    return size > maxBytes ? { ...info, size, contentOmitted: true } : { ...info, size, contentBase64: content };
  }

  async labels(): Promise<Label[]> { return parseCategories(await this.categoryList()); }

  async createLabel(name: string, color: number): Promise<Label> {
    const updated = addCategory(await this.categoryList(), name, color);
    responseMessages(await this.ews.call("UpdateUserConfiguration", `<m:UpdateUserConfiguration><m:UserConfiguration><t:UserConfigurationName Name="CategoryList"><t:DistinguishedFolderId Id="calendar"/></t:UserConfigurationName><t:XmlData>${Buffer.from(updated, "utf8").toString("base64")}</t:XmlData></m:UserConfiguration></m:UpdateUserConfiguration>`, { mutates: true }));
    return { name, color };
  }

  /** The mailbox's category list as Outlook stores it, or "" if it is empty. */
  private async categoryList(): Promise<string> {
    const [message] = responseMessages(await this.ews.call("GetUserConfiguration", `<m:GetUserConfiguration><m:UserConfigurationName Name="CategoryList"><t:DistinguishedFolderId Id="calendar"/></m:UserConfigurationName><m:UserConfigurationProperties>XmlData</m:UserConfigurationProperties></m:GetUserConfiguration>`));
    return Buffer.from(text(message.UserConfiguration?.XmlData) ?? "", "base64").toString("utf8");
  }

  async mark(ids: string[], action: MarkAction, label?: string): Promise<void> {
    const set = (uri: string, content: string) => `<t:SetItemField><t:FieldURI FieldURI="${uri}"/><t:Message>${content}</t:Message></t:SetItemField>`;
    let changes: Array<{ id: string; changeKey: string; update: string }>;
    // Exchange requires the current ChangeKey for every update, including read state and flags.
    const current = await this.getItems(ids, `<t:BaseShape>IdOnly</t:BaseShape>${fields("item:Categories")}`);
    if (action === "label" || action === "unlabel") {
      if (!label) throw new Error("label is required.");
      const same = (value: string) => value.toLowerCase() === label.toLowerCase();
      changes = current.flatMap((item) => {
        const before = list(item.Categories?.String).map((value) => text(value) ?? "");
        if (before.some(same) === (action === "label")) return [];
        const after = action === "label" ? [...before, label] : before.filter((value) => !same(value));
        const update = after.length
          ? set("item:Categories", `<t:Categories>${after.map((value) => `<t:String>${esc(value)}</t:String>`).join("")}</t:Categories>`)
          : `<t:DeleteItemField><t:FieldURI FieldURI="item:Categories"/></t:DeleteItemField>`;
        return [{ id: item.ItemId["@Id"], changeKey: item.ItemId["@ChangeKey"], update }];
      });
    } else {
      const update = action === "read" || action === "unread"
        ? set("message:IsRead", `<t:IsRead>${action === "read"}</t:IsRead>`)
        : set("item:Flag", `<t:Flag><t:FlagStatus>${action === "flag" ? "Flagged" : "NotFlagged"}</t:FlagStatus></t:Flag>`);
      changes = current.map((item) => ({ id: item.ItemId["@Id"], changeKey: item.ItemId["@ChangeKey"], update }));
    }
    if (!changes.length) return;
    responseMessages(await this.ews.call("UpdateItem", `<m:UpdateItem MessageDisposition="SaveOnly" ConflictResolution="AutoResolve" SuppressReadReceipts="true"><m:ItemChanges>${changes.map((change) => `<t:ItemChange>${itemId(change.id, change.changeKey)}<t:Updates>${change.update}</t:Updates></t:ItemChange>`).join("")}</m:ItemChanges></m:UpdateItem>`, { mutates: true }));
  }

  async move(ids: string[], destination: string): Promise<{ ids?: string[] }> {
    const messages = responseMessages(await this.ews.call("MoveItem", `<m:MoveItem><m:ToFolderId>${await this.folderXml(destination)}</m:ToFolderId><m:ItemIds>${ids.map((id) => itemId(id)).join("")}</m:ItemIds><m:ReturnNewItemIds>true</m:ReturnNewItemIds></m:MoveItem>`, { mutates: true }));
    const moved = messages.map((message) => items(message.Items)[0]?.ItemId?.["@Id"]).filter((id): id is string => Boolean(id));
    return { ids: moved.length === ids.length ? moved : undefined };
  }

  private async saveDraft(options: SendOptions): Promise<{ id: string; changeKey: string }> {
    const addresses = recipients("ToRecipients", options.to) + recipients("CcRecipients", options.cc) + recipients("BccRecipients", options.bcc);
    const subject = options.subject ? `<t:Subject>${esc(options.subject)}</t:Subject>` : "";
    // Read files before creating anything, so an unreadable attachment leaves no draft behind.
    const files = await Promise.all((options.attachments ?? []).map(async (file) => ({ name: file.filename, content: (await readFile(file.path)).toString("base64") })));
    let content: string;
    if (options.reference) {
      const [original] = await this.getItems([options.reference.id], "<t:BaseShape>IdOnly</t:BaseShape>");
      const element = options.reference.mode === "reply" ? "ReplyToItem" : "ForwardItem";
      const { "@Id": id, "@ChangeKey": changeKey } = original.ItemId;
      content = `<t:${element}>${subject}${addresses}<t:ReferenceItemId Id="${esc(id)}" ChangeKey="${esc(changeKey)}"/><t:NewBodyContent BodyType="Text">${esc(options.text)}</t:NewBodyContent></t:${element}>`;
    } else {
      if (!subject) throw new Error("subject is required for a new message.");
      content = `<t:Message>${subject}<t:Body BodyType="Text">${esc(options.text)}</t:Body>${addresses}</t:Message>`;
    }
    const [created] = responseMessages(await this.ews.call("CreateItem", `<m:CreateItem MessageDisposition="SaveOnly"><m:SavedItemFolderId><t:DistinguishedFolderId Id="drafts"/></m:SavedItemFolderId><m:Items>${content}</m:Items></m:CreateItem>`, { mutates: true }));
    const draft = items(created.Items)[0]?.ItemId;
    if (!draft) throw new Error("Exchange did not return the saved draft. Check the Drafts folder before retrying.");
    let changeKey: string = draft["@ChangeKey"];
    if (files.length) {
      try {
        const added = responseMessages(await this.ews.call("CreateAttachment", `<m:CreateAttachment><m:ParentItemId Id="${esc(draft["@Id"])}" ChangeKey="${esc(changeKey)}"/><m:Attachments>${files.map((file) => `<t:FileAttachment><t:Name>${esc(file.name)}</t:Name><t:Content>${file.content}</t:Content></t:FileAttachment>`).join("")}</m:Attachments></m:CreateAttachment>`, { mutates: true }));
        changeKey = items(added.at(-1)?.Attachments)[0]?.AttachmentId?.["@RootItemChangeKey"] ?? changeKey;
      } catch (error) {
        throw new Error(`Nothing was sent. An incomplete draft remains in Drafts because attaching files failed: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
    return { id: draft["@Id"], changeKey };
  }

  async createDraft(options: SendOptions): Promise<DraftResult> {
    const { id } = await this.saveDraft(options);
    const saved = await this.readMessage(id, false, 0);
    return { id: saved.id, changeKey: saved.changeKey, folder: "drafts", to: saved.to, cc: saved.cc, bcc: saved.bcc, subject: saved.subject };
  }

  async send(options: SendOptions): Promise<SendResult> {
    const draft = await this.saveDraft(options);
    try {
      return await this.sendDraft(draft.id, draft.changeKey);
    } catch (error) {
      throw new Error(`${error instanceof Error ? error.message : String(error)} The message was saved in Drafts; check Drafts and Sent before retrying.`);
    }
  }

  async sendDraft(id: string, changeKey: string): Promise<SendResult> {
    responseMessages(await this.ews.call("SendItem", `<m:SendItem SaveItemToFolder="true"><m:ItemIds>${itemId(id, changeKey)}</m:ItemIds><m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId></m:SendItem>`, { mutates: true }));
    return { sent: true, savedTo: "sent" };
  }

  async searchContacts(query: string): Promise<Contact[]> {
    let messages: Xml[];
    try {
      messages = responseMessages(await this.ews.call("ResolveNames", `<m:ResolveNames ReturnFullContactData="true" SearchScope="ActiveDirectoryContacts"><m:UnresolvedEntry>${esc(query)}</m:UnresolvedEntry></m:ResolveNames>`));
    } catch (error) {
      if ((error as { code?: string }).code === "ErrorNameResolutionNoResults") return [];
      throw error;
    }
    return list(messages[0]?.ResolutionSet?.Resolution).map((entry) => ({
      name: text(entry.Mailbox?.Name), email: text(entry.Mailbox?.EmailAddress),
      department: text(entry.Contact?.Department), title: text(entry.Contact?.JobTitle),
      phone: list(entry.Contact?.PhoneNumbers?.Entry).find((phone) => phone["@Key"] === "BusinessPhone" && text(phone))?.["#text"],
    }));
  }
}
