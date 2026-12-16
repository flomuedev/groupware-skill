import { readFile } from "node:fs/promises";

import { addCategory, changeCategory, parseCategories, removeCategory } from "./ews-categories.ts";
import { getAutoReply, listRules, ruleXml, setAutoReply, updateRules } from "./ews-rules.ts";
import { EwsClient, esc, fields, isoDate, isTrue, itemId, list, responseMessages, text, type Xml } from "./ews.ts";
import { parseAddress, truncateUtf8, type AttachmentContent, type AttachmentInfo, type AutoReply, type AutoReplyUpdate, type Contact, type DraftResult, type DraftUpdate, type FolderInfo, type Label, type LabelUsage, type MailBackend, type MailQuery, type MailRule, type MarkAction, type MessageDetail, type MessageSummary, type NewMailRule, type SendOptions, type SendResult, type ThreadSummary } from "./types.ts";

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

/** Set one message property, or clear it when there is no content. */
function setField(uri: string, content: string): string {
  return content ? `<t:SetItemField><t:FieldURI FieldURI="${uri}"/><t:Message>${content}</t:Message></t:SetItemField>` : `<t:DeleteItemField><t:FieldURI FieldURI="${uri}"/></t:DeleteItemField>`;
}

interface FolderEntry extends FolderInfo { id: string }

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
    await this.saveCategoryList(addCategory(await this.categoryList(), name, color));
    return { name, color };
  }

  async labelUsage(name: string): Promise<LabelUsage[]> {
    return (await this.labelled(name)).map(({ folder, ids }) => ({ folder, messages: ids.length }));
  }

  async updateLabel(name: string, change: { newName?: string; color?: number }): Promise<Label & { messagesChanged?: number }> {
    const { newName } = change;
    const current = changeCategory(await this.categoryList(), name, change).name; // checks the change before anything is modified
    const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
    let messagesChanged: number | undefined;
    if (newName !== undefined) {
      messagesChanged = 0;
      const ids = (await this.labelled(current)).flatMap((entry) => entry.ids);
      const rename = (labels: string[]) => labels.map((label) => same(label, current) ? newName : label).filter((label, i, all) => all.findIndex((other) => same(other, label)) === i);
      try {
        for (let i = 0; i < ids.length; i += 100) messagesChanged += await this.relabel(ids.slice(i, i + 100), rename);
      } catch (error) {
        // The list is renamed last, so repeating the command finishes the job.
        throw new Error(`Renaming stopped after at least ${messagesChanged} of ${ids.length} messages; run the same command again to continue. ${error instanceof Error ? error.message : String(error)}`);
      }
    }
    // Read the list again: relabelling can take a while, and Outlook may have changed it meanwhile.
    const { xml } = changeCategory(await this.categoryList(), current, change);
    await this.saveCategoryList(xml);
    return { ...parseCategories(xml).find((label) => same(label.name, newName ?? current))!, messagesChanged };
  }

  async deleteLabel(name: string): Promise<void> {
    await this.saveCategoryList(removeCategory(await this.categoryList(), name));
  }

  /** Every message with exactly this label (ignoring case), per mail folder. */
  private async labelled(name: string): Promise<Array<{ folder: string; ids: string[] }>> {
    const found: Array<{ folder: string; ids: string[] }> = [];
    for (const folder of await this.folders()) {
      if (!folder.total) continue;
      const ids: string[] = [];
      for (let last = false; !last;) {
        const [page] = responseMessages(await this.ews.call("FindItem", `<m:FindItem Traversal="Shallow"><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape></m:ItemShape><m:IndexedPageItemView MaxEntriesReturned="500" Offset="${ids.length}" BasePoint="Beginning"/><m:Restriction><t:IsEqualTo><t:FieldURI FieldURI="item:Categories"/><t:FieldURIOrConstant><t:Constant Value="${esc(name)}"/></t:FieldURIOrConstant></t:IsEqualTo></m:Restriction><m:ParentFolderIds><t:FolderId Id="${esc(folder.id)}"/></m:ParentFolderIds></m:FindItem>`));
        const batch = items(page.RootFolder?.Items).map((item) => item.ItemId["@Id"] as string);
        ids.push(...batch);
        last = page.RootFolder?.["@IncludesLastItemInRange"] !== "false" || batch.length === 0;
      }
      if (ids.length) found.push({ folder: folder.path, ids });
    }
    return found;
  }

  async createFolder(name: string, parent?: string): Promise<{ path: string }> {
    if (name.includes("/")) throw new Error('A folder name cannot contain "/"; use parent for nested folders.');
    const target = parent === undefined ? '<t:DistinguishedFolderId Id="msgfolderroot"/>' : await this.folderXml(parent);
    const [message] = responseMessages(await this.ews.call("CreateFolder", `<m:CreateFolder><m:ParentFolderId>${target}</m:ParentFolderId><m:Folders><t:Folder><t:FolderClass>IPF.Note</t:FolderClass><t:DisplayName>${esc(name)}</t:DisplayName></t:Folder></m:Folders></m:CreateFolder>`, { mutates: true }));
    this.folderCache = undefined;
    const id = items(message.Folders)[0]?.FolderId?.["@Id"];
    return { path: (await this.folders()).find((folder) => folder.id === id)?.path ?? name };
  }

  async rules(): Promise<{ rules: MailRule[]; outlookOnlyRules: boolean }> {
    const folders = await this.folders();
    return listRules(this.ews, (id) => folders.find((folder) => folder.id === id)?.path);
  }

  async createRule(rule: NewMailRule, discardOutlookRules: boolean): Promise<MailRule | undefined> {
    const before = await this.rules();
    if (before.rules.some((existing) => existing.name === rule.name)) throw new Error(`A rule named "${rule.name}" already exists.`);
    const priority = Math.max(0, ...before.rules.map((existing) => existing.priority)) + 1;
    const xml = ruleXml(rule, priority, rule.moveTo === undefined ? undefined : await this.folderXml(rule.moveTo));
    await updateRules(this.ews, `<t:CreateRuleOperation>${xml}</t:CreateRuleOperation>`, before.outlookOnlyRules, discardOutlookRules);
    return (await this.rules()).rules.find((created) => created.name === rule.name);
  }

  async deleteRule(id: string, discardOutlookRules: boolean): Promise<MailRule> {
    const { rules, outlookOnlyRules } = await this.rules();
    const rule = rules.find((existing) => existing.id === id);
    if (!rule) throw new Error("Rule not found. Run groupware mail-rules for current rules.");
    await updateRules(this.ews, `<t:DeleteRuleOperation><t:RuleId>${esc(id)}</t:RuleId></t:DeleteRuleOperation>`, outlookOnlyRules, discardOutlookRules);
    return rule;
  }

  autoReply(): Promise<AutoReply> { return getAutoReply(this.ews); }
  setAutoReply(update: AutoReplyUpdate): Promise<AutoReply> { return setAutoReply(this.ews, update); }

  private async saveCategoryList(xml: string): Promise<void> {
    responseMessages(await this.ews.call("UpdateUserConfiguration", `<m:UpdateUserConfiguration><m:UserConfiguration><t:UserConfigurationName Name="CategoryList"><t:DistinguishedFolderId Id="calendar"/></t:UserConfigurationName><t:XmlData>${Buffer.from(xml, "utf8").toString("base64")}</t:XmlData></m:UserConfiguration></m:UpdateUserConfiguration>`, { mutates: true }));
  }

  /** The mailbox's category list as Outlook stores it, or "" if it is empty. */
  private async categoryList(): Promise<string> {
    const [message] = responseMessages(await this.ews.call("GetUserConfiguration", `<m:GetUserConfiguration><m:UserConfigurationName Name="CategoryList"><t:DistinguishedFolderId Id="calendar"/></m:UserConfigurationName><m:UserConfigurationProperties>XmlData</m:UserConfigurationProperties></m:GetUserConfiguration>`));
    return Buffer.from(text(message.UserConfiguration?.XmlData) ?? "", "base64").toString("utf8");
  }

  async mark(ids: string[], action: MarkAction, label?: string): Promise<void> {
    if (action === "label" || action === "unlabel") {
      if (!label) throw new Error("label is required.");
      const same = (value: string) => value.toLowerCase() === label.toLowerCase();
      await this.relabel(ids, (labels) => action === "unlabel" ? labels.filter((value) => !same(value)) : labels.some(same) ? labels : [...labels, label]);
      return;
    }
    // Exchange requires the current ChangeKey for every update, including read state and flags.
    const current = await this.getItems(ids, "<t:BaseShape>IdOnly</t:BaseShape>");
    const update = action === "read" || action === "unread"
      ? setField("message:IsRead", `<t:IsRead>${action === "read"}</t:IsRead>`)
      : setField("item:Flag", `<t:Flag><t:FlagStatus>${action === "flag" ? "Flagged" : "NotFlagged"}</t:FlagStatus></t:Flag>`);
    await this.updateMessages(current.map((item) => ({ id: item.ItemId["@Id"], changeKey: item.ItemId["@ChangeKey"], update })));
  }

  /** Change the labels of messages and return how many changed; the others are not touched. */
  private async relabel(ids: string[], change: (labels: string[]) => string[]): Promise<number> {
    const current = await this.getItems(ids, `<t:BaseShape>IdOnly</t:BaseShape>${fields("item:Categories")}`);
    const changes = current.flatMap((item) => {
      const before = list(item.Categories?.String).map((value) => text(value) ?? "");
      const after = change(before);
      if (after.length === before.length && after.every((label, i) => label === before[i])) return [];
      const update = setField("item:Categories", after.length ? `<t:Categories>${after.map((value) => `<t:String>${esc(value)}</t:String>`).join("")}</t:Categories>` : "");
      return [{ id: item.ItemId["@Id"], changeKey: item.ItemId["@ChangeKey"], update }];
    });
    await this.updateMessages(changes);
    return changes.length;
  }

  private async updateMessages(changes: Array<{ id: string; changeKey: string; update: string }>, conflicts = "AutoResolve"): Promise<void> {
    if (!changes.length) return;
    responseMessages(await this.ews.call("UpdateItem", `<m:UpdateItem MessageDisposition="SaveOnly" ConflictResolution="${conflicts}" SuppressReadReceipts="true"><m:ItemChanges>${changes.map((change) => `<t:ItemChange>${itemId(change.id, change.changeKey)}<t:Updates>${change.update}</t:Updates></t:ItemChange>`).join("")}</m:ItemChanges></m:UpdateItem>`, { mutates: true }));
  }

  async move(ids: string[], destination: string): Promise<{ ids?: string[] }> {
    const messages = responseMessages(await this.ews.call("MoveItem", `<m:MoveItem><m:ToFolderId>${await this.folderXml(destination)}</m:ToFolderId><m:ItemIds>${ids.map((id) => itemId(id)).join("")}</m:ItemIds><m:ReturnNewItemIds>true</m:ReturnNewItemIds></m:MoveItem>`, { mutates: true }));
    const moved = messages.map((message) => items(message.Items)[0]?.ItemId?.["@Id"]).filter((id): id is string => Boolean(id));
    return { ids: moved.length === ids.length ? moved : undefined };
  }

  private async readFiles(attachments: SendOptions["attachments"]): Promise<Array<{ name: string; content: string }>> {
    return Promise.all((attachments ?? []).map(async (file) => ({ name: file.filename, content: (await readFile(file.path)).toString("base64") })));
  }

  /** Attach files to a draft and return its new ChangeKey. */
  private async attach(id: string, changeKey: string, files: Array<{ name: string; content: string }>): Promise<string> {
    const added = responseMessages(await this.ews.call("CreateAttachment", `<m:CreateAttachment><m:ParentItemId Id="${esc(id)}" ChangeKey="${esc(changeKey)}"/><m:Attachments>${files.map((file) => `<t:FileAttachment><t:Name>${esc(file.name)}</t:Name><t:Content>${file.content}</t:Content></t:FileAttachment>`).join("")}</m:Attachments></m:CreateAttachment>`, { mutates: true }));
    return items(added.at(-1)?.Attachments)[0]?.AttachmentId?.["@RootItemChangeKey"] ?? changeKey;
  }

  private async saveDraft(options: SendOptions): Promise<{ id: string; changeKey: string }> {
    const addresses = recipients("ToRecipients", options.to) + recipients("CcRecipients", options.cc) + recipients("BccRecipients", options.bcc);
    const subject = options.subject ? `<t:Subject>${esc(options.subject)}</t:Subject>` : "";
    // Read files before creating anything, so an unreadable attachment leaves no draft behind.
    const files = await this.readFiles(options.attachments);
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
        changeKey = await this.attach(draft["@Id"], changeKey, files);
      } catch (error) {
        throw new Error(`Nothing was sent. An incomplete draft remains in Drafts because attaching files failed: ${error instanceof Error ? error.message : String(error)}`);
      }
    }
    return { id: draft["@Id"], changeKey };
  }

  async createDraft(options: SendOptions): Promise<DraftResult> {
    return this.draftResult((await this.saveDraft(options)).id);
  }

  async updateDraft(update: DraftUpdate): Promise<DraftResult> {
    const { id, changeKey } = update;
    const files = await this.readFiles(update.attachments);
    const [current] = await this.getItems([id], `<t:BaseShape>IdOnly</t:BaseShape>${fields("item:IsDraft")}`);
    if (!isTrue(current.IsDraft)) throw new Error("This message is not a draft.");
    if (current.ItemId["@ChangeKey"] !== changeKey) throw new Error("The draft changed since it was read. Read it again and confirm the change with the user.");
    const existing = update.removeAttachments?.length ? await this.attachments(id) : [];
    const removed = [...new Set(update.removeAttachments)].map((index) => {
      if (!existing[index]) throw new Error(`Attachment ${index} not found on this draft.`);
      return existing[index].attachmentId;
    });
    const updates = [
      update.subject !== undefined && setField("item:Subject", update.subject && `<t:Subject>${esc(update.subject)}</t:Subject>`),
      update.text !== undefined && setField("item:Body", `<t:Body BodyType="Text">${esc(update.text)}</t:Body>`),
      update.to && setField("message:ToRecipients", recipients("ToRecipients", update.to)),
      update.cc && setField("message:CcRecipients", recipients("CcRecipients", update.cc)),
      update.bcc && setField("message:BccRecipients", recipients("BccRecipients", update.bcc)),
    ].filter(Boolean).join("");
    if (!updates && !removed.length && !files.length) throw new Error("Nothing to change.");
    if (updates) await this.updateMessages([{ id, changeKey, update: updates }], "NeverOverwrite");
    try {
      if (removed.length) responseMessages(await this.ews.call("DeleteAttachment", `<m:DeleteAttachment><m:AttachmentIds>${removed.map((attachment) => `<t:AttachmentId Id="${esc(attachment)}"/>`).join("")}</m:AttachmentIds></m:DeleteAttachment>`, { mutates: true }));
      if (files.length) {
        const [latest] = await this.getItems([id], "<t:BaseShape>IdOnly</t:BaseShape>");
        await this.attach(id, latest.ItemId["@ChangeKey"], files);
      }
    } catch (error) {
      throw new Error(`The draft may be only partly changed; read it again before continuing. ${error instanceof Error ? error.message : String(error)}`);
    }
    return this.draftResult(id);
  }

  private async draftResult(id: string): Promise<DraftResult> {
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
