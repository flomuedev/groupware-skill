import { randomUUID } from "node:crypto";
import { ImapFlow, type FetchMessageObject, type ListResponse, type SearchObject } from "imapflow";
import nodemailer from "nodemailer";
import MailComposer from "nodemailer/lib/mail-composer/index.js";

import type { AccountConfig } from "./config.ts";
import { resolveAccount } from "./config.ts";
import { UnsupportedError, parseAddress, truncateUtf8, type AttachmentContent, type AttachmentInfo, type Contact, type DraftResult, type FolderInfo, type Label, type MailBackend, type MailQuery, type MarkAction, type MessageDetail, type MessageSummary, type SendOptions, type SendResult, type ThreadSummary } from "./types.ts";

/** Message ids carry their folder because an IMAP UID is only valid inside it. */
export function encodeMessageId(folder: string, uid: number): string {
  return `imap:${uid}:${encodeURIComponent(folder)}`;
}

export function decodeMessageId(id: string): { folder: string; uid: number } {
  const match = /^imap:([1-9]\d*):(.+)$/.exec(id);
  if (!match) throw new Error("Invalid message id for this account. Use an id returned by mail-list, mail-search or mail-thread.");
  return { uid: Number(match[1]), folder: decodeURIComponent(match[2]) };
}

function envelopeToAddresses(list?: Array<{ address?: string; name?: string }>): string[] {
  if (!list) return [];
  return list
    .filter((a) => a.address)
    .map((a) => (a.name ? `${a.name} <${a.address}>` : (a.address as string)));
}

function summarize(msg: FetchMessageObject, folder: string): MessageSummary {
  const flags = [...(msg.flags ?? [])];
  return {
    id: encodeMessageId(folder, msg.uid),
    folder,
    from: envelopeToAddresses(msg.envelope?.from)[0],
    to: envelopeToAddresses(msg.envelope?.to),
    subject: msg.envelope?.subject ?? undefined,
    date: msg.envelope?.date ? new Date(msg.envelope.date).toISOString() : undefined,
    isRead: flags.includes("\\Seen"),
    isFlagged: flags.includes("\\Flagged"),
    isDraft: flags.includes("\\Draft") || undefined,
    labels: flags.filter((flag) => !flag.startsWith("\\")),
    hasAttachments: Boolean(msg.bodyStructure && JSON.stringify(msg.bodyStructure).includes('"attachment"')),
    messageId: msg.envelope?.messageId ?? undefined,
  };
}

const newestFirst = (a: MessageSummary, b: MessageSummary) => (b.date ?? "").localeCompare(a.date ?? "");

export class MailClient implements MailBackend {
  private account: AccountConfig;
  private password: string;

  constructor(account: AccountConfig, password: string) {
    this.account = account;
    this.password = password;
  }

  private async withImap<T>(fn: (client: ImapFlow) => Promise<T>): Promise<T> {
    const resolved = resolveAccount(this.account);
    const client = new ImapFlow({
      host: this.account.imapHost,
      port: this.account.imapPort,
      secure: true,
      auth: { user: resolved.imapUser, pass: this.password },
      logger: false,
    });
    try {
      await client.connect();
      return await fn(client);
    } catch (error) {
      const response = (error as { response?: { attributes?: Array<{ type?: string; value?: unknown }> } }).response;
      const detail = response?.attributes
        ?.filter((attribute) => attribute.type === "TEXT" && typeof attribute.value === "string")
        .map((attribute) => String(attribute.value).trim())
        .filter(Boolean)
        .join(" ");
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(detail ? `IMAP request rejected: ${detail}` : message === "Command failed" ? "IMAP authentication was rejected. Check the TU-ID and password." : message);
    } finally {
      await client.logout().catch(() => client.close());
    }
  }

  async listFolders(): Promise<FolderInfo[]> {
    return this.withImap(async (client) => {
      const list = await client.list();
      return list.map((mb: ListResponse) => ({
        path: mb.path,
        specialUse: mb.specialUse,
        flags: mb.flags ? Array.from(mb.flags) : [],
      }));
    });
  }

  /** Resolve a logical folder name ("inbox" | "sent" | "drafts" | "trash") or a literal path. */
  async resolveFolder(name: string): Promise<string> {
    const configured = this.account.folders as Record<string, string | undefined> | undefined;
    const key = name.toLowerCase();
    if (configured?.[key]) return configured[key] as string;

    const specialUseMap: Record<string, string> = {
      inbox: "\\Inbox",
      sent: "\\Sent",
      drafts: "\\Drafts",
      trash: "\\Trash",
      archive: "\\Archive",
    };
    const wanted = specialUseMap[key];
    if (wanted) {
      const folders = await this.listFolders();
      const found = folders.find((f) => f.specialUse === wanted);
      if (found) return found.path;
      throw new Error(`The logical ${key} mailbox is not configured. Run groupware mail-folders and supply its literal path.`);
    }
    return name; // treat as a literal path
  }

  async listMessages(folder: string, limit = 20, offset = 0): Promise<MessageSummary[]> {
    const path = await this.resolveFolder(folder);
    return this.withImap(async (client) => {
      const mailbox = await client.mailboxOpen(path);
      const total = mailbox.exists - offset;
      if (total <= 0) return [];
      const start = Math.max(1, total - limit + 1);
      const results: MessageSummary[] = [];
      for await (const msg of client.fetch(`${start}:${total}`, { envelope: true, flags: true, bodyStructure: true })) {
        results.push(summarize(msg, path));
      }
      return results.reverse();
    });
  }

  async search(
    folder: string,
    query: MailQuery,
    limit = 20,
    offset = 0,
  ): Promise<MessageSummary[]> {
    if (query.hasAttachments !== undefined) throw new UnsupportedError("Searching by attachment");
    const path = await this.resolveFolder(folder);
    return this.withImap(async (client) => {
      await client.mailboxOpen(path);
      const searchQuery: SearchObject = {};
      if (query.text) searchQuery.or = [{ subject: query.text }, { body: query.text }];
      if (query.from) searchQuery.from = query.from;
      if (query.subject) searchQuery.subject = query.subject;
      if (query.since) searchQuery.since = new Date(query.since);
      if (query.to) searchQuery.to = query.to;
      if (query.before) searchQuery.before = new Date(query.before);
      if (query.label) searchQuery.keyword = query.label;
      if (query.unseen !== undefined) searchQuery.seen = !query.unseen;

      const uids = (await client.search(searchQuery, { uid: true })) || [];
      const wanted = uids.slice(0, uids.length - offset).slice(-limit);
      if (wanted.length === 0) return [];
      const results: MessageSummary[] = [];
      for await (const msg of client.fetch(wanted, { envelope: true, flags: true, bodyStructure: true }, { uid: true })) {
        results.push(summarize(msg, path));
      }
      return results.sort(newestFirst);
    });
  }

  async readMessage(id: string, includeHtml = false, maxBytes = 1_000_000): Promise<MessageDetail> {
    const { folder: path, uid } = decodeMessageId(id);
    return this.withImap(async (client) => {
      await client.mailboxOpen(path);
      const msg = await client.fetchOne(String(uid), { envelope: true, flags: true, bodyStructure: true, source: true }, { uid: true });
      if (!msg) throw new Error(`Message uid ${uid} not found in ${path}`);

      let text: string | undefined;
      let html: string | undefined;
      let references: string[] | undefined;
      let bodyTruncated = false;
      const truncate = (value: string | undefined) => {
        const result = truncateUtf8(value, maxBytes);
        bodyTruncated ||= result.truncated;
        return result.value;
      };
      if (msg.source) {
        const { simpleParser } = await import("mailparser");
        const parsed = await simpleParser(msg.source);
        text = truncate(parsed.text ?? undefined);
        html = includeHtml && typeof parsed.html === "string" ? truncate(parsed.html) : undefined;
        const value = parsed.headers.get("references");
        const parsedReferences = (typeof value === "string" ? value.split(/\s+/) : Array.isArray(value) ? value.flatMap((item) => String(item).split(/\s+/)) : []).filter(Boolean);
        references = parsedReferences.length ? parsedReferences : undefined;
      }

      return {
        ...summarize(msg, path),
        text,
        html,
        cc: envelopeToAddresses(msg.envelope?.cc),
        replyTo: envelopeToAddresses(msg.envelope?.replyTo),
        inReplyTo: msg.envelope?.inReplyTo ?? undefined,
        references,
        bodyTruncated: bodyTruncated || undefined,
      };
    });
  }

  /** Inbox, sent and, when the server has one, archive. */
  private async conversationFolders(): Promise<string[]> {
    const paths = await Promise.all(["inbox", "sent"].map((name) => this.resolveFolder(name)));
    try {
      paths.push(await this.resolveFolder("archive"));
    } catch (error) {
      if (!(error instanceof Error) || !error.message.includes("logical archive mailbox is not configured")) throw error;
      // Archive is optional; other failures must be visible rather than looking like no results.
    }
    return [...new Set(paths)];
  }

  async searchThreads(query: MailQuery, limit = 20): Promise<ThreadSummary[]> {
    const threads = new Map<string, ThreadSummary>();
    for (const folder of await this.conversationFolders()) {
      for (const message of await this.search(folder, query, limit)) {
        const subject = (message.subject ?? "(no subject)").replace(/^(?:(?:re|fw|fwd|aw|wg):\s*)+/i, "").trim();
        const thread = threads.get(subject.toLowerCase()) ?? { subject, messages: [] };
        thread.messages.push(message);
        threads.set(subject.toLowerCase(), thread);
      }
    }
    return [...threads.values()]
      .map((thread) => ({ ...thread, messages: thread.messages.sort((a, b) => newestFirst(b, a)) }))
      .sort((a, b) => newestFirst(a.messages.at(-1)!, b.messages.at(-1)!))
      .slice(0, limit);
  }

  /** Run one change per folder, since a selected mailbox only knows its own UIDs. */
  private async byFolder(ids: string[], change: (client: ImapFlow, uids: number[], path: string) => Promise<void>): Promise<void> {
    if (!ids.length) throw new Error("At least one message id is required.");
    const groups = new Map<string, number[]>();
    for (const { folder, uid } of ids.map(decodeMessageId)) groups.set(folder, [...(groups.get(folder) ?? []), uid]);
    await this.withImap(async (client) => {
      for (const [path, uids] of groups) {
        await client.mailboxOpen(path);
        await change(client, uids, path);
      }
    });
  }

  async labels(): Promise<Label[]> { throw new UnsupportedError("Listing defined labels"); }

  async createLabel(): Promise<Label> { throw new UnsupportedError("Creating labels with a colour"); }
  async labelUsage(): Promise<never> { throw new UnsupportedError("Counting labelled messages"); }
  async updateLabel(): Promise<never> { throw new UnsupportedError("Changing defined labels"); }
  async deleteLabel(): Promise<never> { throw new UnsupportedError("Deleting defined labels"); }
  async rules(): Promise<never> { throw new UnsupportedError("Managing inbox rules"); }
  async createRule(): Promise<never> { throw new UnsupportedError("Managing inbox rules"); }
  async deleteRule(): Promise<never> { throw new UnsupportedError("Managing inbox rules"); }
  async autoReply(): Promise<never> { throw new UnsupportedError("Managing automatic replies"); }
  async setAutoReply(): Promise<never> { throw new UnsupportedError("Managing automatic replies"); }

  async createFolder(name: string, parent?: string): Promise<{ path: string }> {
    const parentPath = parent === undefined ? undefined : await this.resolveFolder(parent);
    return this.withImap(async (client) => {
      const delimiter = (await client.list())[0]?.delimiter;
      if (delimiter && name.includes(delimiter)) throw new Error(`A folder name cannot contain "${delimiter}" on this server; use parent for nested folders.`);
      // The client joins the parts with the server's own delimiter.
      const result = await client.mailboxCreate(parentPath === undefined ? [name] : [parentPath, name]);
      if (!result?.created) throw new Error(`The folder already exists: ${result?.path ?? name}`);
      return { path: result.path };
    });
  }

  async mark(ids: string[], action: MarkAction, label?: string): Promise<void> {
    const keyword = action === "label" || action === "unlabel";
    if (keyword && (!label || !/^[^\s(){%*"\\\]\x00-\x1f\x7f-\uffff]+$/.test(label))) throw new Error("IMAP labels must be one ASCII word without spaces or quotes.");
    const flag = keyword ? label! : action === "read" || action === "unread" ? "\\Seen" : "\\Flagged";
    await this.byFolder(ids, async (client, uids) => {
      const permanent = client.mailbox ? client.mailbox.permanentFlags : undefined;
      if (action === "label" && !permanent?.has("\\*") && !permanent?.has(flag)) throw new Error("This mail server does not allow custom labels over IMAP.");
      const ok = ["read", "flag", "label"].includes(action) ? await client.messageFlagsAdd(uids, [flag], { uid: true }) : await client.messageFlagsRemove(uids, [flag], { uid: true });
      if (!ok) throw new Error("The mail server did not confirm the flag update.");
    });
  }

  async move(ids: string[], destination: string): Promise<{ ids?: string[] }> {
    const target = await this.resolveFolder(destination);
    const moved = new Map<string, string>();
    await this.byFolder(ids, async (client, uids, path) => {
      const result = await client.messageMove(uids, target, { uid: true });
      if (!result) throw new Error("The mail server did not confirm the move.");
      for (const [from, to] of result.uidMap ?? []) moved.set(encodeMessageId(path, from), encodeMessageId(target, to));
    });
    const newIds = ids.map((id) => moved.get(id)).filter((id): id is string => Boolean(id));
    return { ids: newIds.length === ids.length ? newIds : undefined };
  }

  async listAttachments(id: string): Promise<AttachmentInfo[]> {
    const message = await this.readParsed(id);
    return message.attachments.map((attachment, index) => ({ index, filename: attachment.filename || undefined, contentType: attachment.contentType, size: attachment.size }));
  }

  async downloadAttachment(id: string, index: number, maxBytes = 1_000_000): Promise<AttachmentContent> {
    const message = await this.readParsed(id);
    const attachment = message.attachments[index];
    if (!attachment) throw new Error(`Attachment ${index} not found on this message.`);
    const info = { index, filename: attachment.filename || undefined, contentType: attachment.contentType, size: attachment.size };
    if (attachment.size > maxBytes) return { ...info, contentOmitted: true };
    return { ...info, contentBase64: attachment.content.toString("base64") };
  }

  async getThread(id: string, limit = 100): Promise<MessageSummary[]> {
    const original = await this.readMessage(id);
    const ids = [...new Set([original.messageId, original.inReplyTo, ...(original.references ?? [])])].filter((value): value is string => Boolean(value));
    const paths = [...new Set([decodeMessageId(id).folder, ...await this.conversationFolders()])];
    return this.withImap(async (client) => {
      const found = new Map<string, MessageSummary>([[id, original]]);
      for (const path of paths) {
        await client.mailboxOpen(path);
        const uids = new Set<number>();
        for (const messageId of ids) {
          // Ancestors by their own id, and everything that refers to them, which includes later replies.
          for (const header of ["message-id", "references"]) {
            for (const uid of (await client.search({ header: { [header]: messageId } }, { uid: true })) || []) uids.add(uid);
          }
        }
        if (!uids.size) continue;
        for await (const msg of client.fetch([...uids], { envelope: true, flags: true, bodyStructure: true }, { uid: true })) {
          const message = summarize(msg, path);
          found.set(message.id, message);
        }
      }
      const { text: _text, html: _html, ...self } = original;
      if (found.get(id) === original) found.set(id, self);
      return [...found.values()].sort((a, b) => newestFirst(b, a)).slice(-limit);
    });
  }

  private async readParsed(id: string) {
    const { simpleParser } = await import("mailparser");
    return simpleParser(await this.readSource(id));
  }

  private async readSource(id: string): Promise<Buffer> {
    const { folder: path, uid } = decodeMessageId(id);
    return this.withImap(async (client) => {
      await client.mailboxOpen(path);
      const msg = await client.fetchOne(String(uid), { source: true }, { uid: true });
      if (!msg || !msg.source) throw new Error(`Message uid ${uid} not found in ${path}`);
      return msg.source;
    });
  }

  /** Build the MIME message. Bcc recipients are only written into drafts, never into a sent message. */
  private async compose(opts: SendOptions, keepBcc = false): Promise<{ raw: Buffer; messageId: string; subject: string }> {
    const resolved = resolveAccount(this.account);
    const messageId = `<${randomUUID()}@${resolved.fromAddress.split("@")[1]}>`;
    let { subject, text } = opts;
    let inReplyTo: string | undefined, references: string[] | undefined;
    const attachments: Array<{ filename: string; path?: string; content?: Buffer; contentType?: string }> = [...(opts.attachments ?? [])];
    if (opts.reference) {
      const { id, mode } = opts.reference;
      const original = await this.readMessage(id, false, 200_000);
      const prefix = mode === "reply" ? "Re" : "Fwd";
      subject ??= new RegExp(`^${prefix}:`, "i").test(original.subject ?? "") ? original.subject : `${prefix}: ${original.subject ?? ""}`;
      if (mode === "reply") {
        inReplyTo = original.messageId;
        references = [...(original.references ?? []), ...(original.messageId ? [original.messageId] : [])];
        text += `\n\nOn ${original.date ?? "an unknown date"}, ${original.from ?? "someone"} wrote:\n${(original.text ?? "").trimEnd().split("\n").map((line) => `> ${line}`).join("\n")}`;
      } else {
        attachments.push({ filename: "forwarded-message.eml", content: await this.readSource(id), contentType: "message/rfc822" });
      }
    }
    if (!subject) throw new Error("subject is required for a new message.");
    const node = new MailComposer({
      from: resolved.fromAddress, to: opts.to, cc: opts.cc, bcc: opts.bcc, subject,
      text, inReplyTo, references, attachments, messageId,
    }).compile();
    (node as unknown as { keepBcc: boolean }).keepBcc = keepBcc;
    const raw = await new Promise<Buffer>((resolve, reject) => node.build((err: Error | null, message: Buffer) => err ? reject(err) : resolve(message)));
    return { raw, messageId, subject };
  }

  async createDraft(opts: SendOptions): Promise<DraftResult> {
    const { raw, subject } = await this.compose(opts, true);
    const path = await this.resolveFolder("drafts");
    const saved = await this.withImap((client) => client.append(path, raw, ["\\Draft", "\\Seen"]));
    if (!saved) throw new Error("The mail server did not confirm saving the draft.");
    return { id: saved.uid ? encodeMessageId(path, saved.uid) : undefined, folder: path, to: opts.to, cc: opts.cc, bcc: opts.bcc, subject };
  }

  async updateDraft(): Promise<never> { throw new UnsupportedError("Changing a saved draft"); }

  async sendDraft(): Promise<SendResult> { throw new UnsupportedError("Sending a saved draft"); }

  async searchContacts(): Promise<Contact[]> { throw new UnsupportedError("Searching the directory"); }

  /** Compose a message once, send it via SMTP, and append the exact same bytes to Sent. */
  async send(opts: SendOptions): Promise<SendResult> {
    const { raw, messageId } = await this.compose(opts);
    const resolved = resolveAccount(this.account);
    const transport = nodemailer.createTransport({
      host: this.account.smtpHost,
      port: this.account.smtpPort,
      secure: true,
      auth: { user: resolved.smtpUser, pass: this.password },
    });
    // Nodemailer cannot reliably infer recipients from a raw MIME message;
    // provide the SMTP envelope explicitly while retaining the exact bytes saved to Sent.
    await transport.sendMail({ raw, envelope: { from: resolved.fromAddress, to: [...opts.to, ...(opts.cc ?? []), ...(opts.bcc ?? [])].map((value) => parseAddress(value).email) } });
    transport.close();

    try {
      const path = await this.resolveFolder("sent");
      await this.withImap((client) => client.append(path, raw, ["\\Seen"]));
      return { sent: true, messageId, savedTo: path };
    } catch (error) {
      return { sent: true, messageId, saveWarning: `Email was sent, but saving a copy to Sent failed: ${error instanceof Error ? error.message : String(error)}` };
    }
  }
}
