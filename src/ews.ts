import https from "node:https";
import type { TLSSocket } from "node:tls";
import { XMLParser } from "fast-xml-parser";

import type { AccountConfig } from "./config.ts";
import { resolveEws } from "./config.ts";
import { authenticateMessage, negotiateMessage } from "./ntlm.ts";

/** Parsed XML element: attributes are prefixed with "@", and text of mixed elements is "#text". */
export type Xml = any; // eslint-disable-line @typescript-eslint/no-explicit-any

// Entities are decoded by decodeEntities, so document-defined entities are never expanded.
const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: "@", removeNSPrefix: true, parseTagValue: false, parseAttributeValue: false, trimValues: false, processEntities: false });

export function decodeEntities(value: string): string {
  return value.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi, (whole, hex, decimal, name) => {
    if (name) return { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" }[String(name).toLowerCase()] ?? whole;
    const code = hex ? parseInt(hex, 16) : Number(decimal);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
  });
}

export function parseXml(xml: string): Xml { return parser.parse(xml); }

/** Escape text or attribute content, dropping characters XML 1.0 cannot represent. */
export function esc(value: string | number | boolean): string {
  return String(value)
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function list(value: Xml): Xml[] {
  return value === undefined || value === null || (typeof value === "string" && !value.trim()) ? [] : Array.isArray(value) ? value : [value];
}

export function text(value: Xml): string | undefined {
  const raw = typeof value === "object" && value !== null ? value["#text"] : value;
  return raw === undefined || raw === null || raw === "" ? undefined : decodeEntities(String(raw));
}

export function isTrue(value: Xml): boolean { return text(value) === "true"; }

export function isoDate(value: Xml): string | undefined {
  const raw = text(value);
  return raw ? new Date(raw).toISOString() : undefined;
}

export function itemId(id: string, changeKey?: string): string {
  return `<t:ItemId Id="${esc(id)}"${changeKey ? ` ChangeKey="${esc(changeKey)}"` : ""}/>`;
}

export function fields(...uris: string[]): string {
  return `<t:AdditionalProperties>${uris.map((uri) => `<t:FieldURI FieldURI="${uri}"/>`).join("")}</t:AdditionalProperties>`;
}

export class EwsError extends Error {
  code: string;
  constructor(code: string, message: string) { super(`${message} (${code})`); this.code = code; }
}

/** Read every response message, throwing a useful error if any of them failed. */
export function responseMessages(response: Xml): Xml[] {
  const container = response?.ResponseMessages;
  if (!container) throw new Error("Unexpected response from the Exchange server.");
  const messages = Object.entries(container).filter(([key]) => key.endsWith("ResponseMessage")).flatMap(([, value]) => list(value));
  const failed = messages.filter((message) => message["@ResponseClass"] === "Error");
  if (failed.length) {
    const detail = text(failed[0].MessageText) ?? "Exchange rejected the request.";
    const partial = messages.length > 1 ? `${failed.length} of ${messages.length} items failed; the others were changed. First error: ` : "";
    throw new EwsError(text(failed[0].ResponseCode) ?? "Unknown", partial + detail);
  }
  return messages;
}

const WINDOWS_TIMEZONES: Record<string, string> = {
  "UTC": "UTC", "Etc/UTC": "UTC",
  "Europe/Berlin": "W. Europe Standard Time", "Europe/Vienna": "W. Europe Standard Time", "Europe/Zurich": "W. Europe Standard Time",
  "Europe/Amsterdam": "W. Europe Standard Time", "Europe/Rome": "W. Europe Standard Time", "Europe/Stockholm": "W. Europe Standard Time", "Europe/Oslo": "W. Europe Standard Time",
  "Europe/Paris": "Romance Standard Time", "Europe/Madrid": "Romance Standard Time", "Europe/Brussels": "Romance Standard Time", "Europe/Copenhagen": "Romance Standard Time",
  "Europe/Prague": "Central Europe Standard Time", "Europe/Budapest": "Central Europe Standard Time", "Europe/Warsaw": "Central European Standard Time",
  "Europe/London": "GMT Standard Time", "Europe/Dublin": "GMT Standard Time", "Europe/Lisbon": "GMT Standard Time",
  "Europe/Helsinki": "FLE Standard Time", "Europe/Kyiv": "FLE Standard Time", "Europe/Athens": "GTB Standard Time", "Europe/Istanbul": "Turkey Standard Time",
  "America/New_York": "Eastern Standard Time", "America/Chicago": "Central Standard Time", "America/Denver": "Mountain Standard Time", "America/Los_Angeles": "Pacific Standard Time",
  "Asia/Tokyo": "Tokyo Standard Time", "Asia/Shanghai": "China Standard Time", "Asia/Singapore": "Singapore Standard Time", "Asia/Kolkata": "India Standard Time", "Australia/Sydney": "AUS Eastern Standard Time",
};

export function windowsTimezone(account: AccountConfig): string {
  const zone = account.windowsTimezone ?? WINDOWS_TIMEZONES[account.timezone];
  if (!zone) throw new Error(`No Windows timezone is known for ${account.timezone}; set windowsTimezone in the account configuration.`);
  return zone;
}

interface HttpResult { status: number; authenticate: string; body: string; certificate?: Buffer }

/** Sends SOAP requests over one NTLM-authenticated connection. */
export class EwsClient {
  readonly account: AccountConfig;
  private password: string;
  private agent = new https.Agent({ keepAlive: true, maxSockets: 1 });
  private authenticated = false;
  private queue: Promise<unknown> = Promise.resolve();

  constructor(account: AccountConfig, password: string) {
    this.account = account;
    this.password = password;
  }

  /**
   * Send one operation and return its response element. NTLM authenticates the
   * connection, so calls must not interleave. Nothing is retried after the
   * server may have processed it.
   */
  call(operation: string, body: string, options: { mutates?: boolean; timezone?: string } = {}): Promise<Xml> {
    const result = this.queue.then(() => this.execute(operation, body, options.mutates ?? false, options.timezone ?? windowsTimezone(this.account)));
    this.queue = result.catch(() => undefined);
    return result;
  }

  private async execute(operation: string, body: string, mutates: boolean, timezone: string): Promise<Xml> {
    const envelope = `<?xml version="1.0" encoding="utf-8"?><s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types" xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"><s:Header><t:RequestServerVersion Version="Exchange2016"/><t:TimeZoneContext><t:TimeZoneDefinition Id="${esc(timezone)}"/></t:TimeZoneContext></s:Header><s:Body>${body}</s:Body></s:Envelope>`;
    let response: HttpResult;
    try {
      response = await this.send(envelope);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(mutates ? `Connection to Exchange failed during a change: ${message}. It may already have taken effect; check before retrying.` : `Connection to Exchange failed: ${message}`);
    }
    if (response.status === 401) throw new Error("Exchange rejected the login. Check the login id and password.");
    let soap: Xml;
    try { soap = parseXml(response.body)?.Envelope?.Body; } catch { /* handled below */ }
    if (soap?.Fault) throw new EwsError(text(soap.Fault.detail?.ResponseCode) ?? "SoapFault", text(soap.Fault.faultstring) ?? "Exchange rejected the request.");
    const result = soap?.[`${operation}Response`];
    if (response.status !== 200 || result === undefined) throw new Error(`Exchange returned an unexpected response: HTTP ${response.status}`);
    return result;
  }

  private async send(envelope: string): Promise<HttpResult> {
    if (this.authenticated) {
      const direct = await this.post(envelope);
      if (direct.status !== 401) return direct;
      this.authenticated = false; // a new connection was opened; the server did not process the request
    }
    const { url: _url, domain, user } = resolveEws(this.account);
    const first = await this.post("", negotiateMessage());
    const challenge = /NTLM ([A-Za-z0-9+/=]+)/.exec(first.authenticate)?.[1];
    if (!challenge) throw new Error(`the server did not offer NTLM login (HTTP ${first.status})`);
    const response = await this.post(envelope, authenticateMessage(Buffer.from(challenge, "base64"), user, this.password, domain, first.certificate));
    this.authenticated = response.status !== 401;
    return response;
  }

  protected post(body: string, authorization?: Buffer): Promise<HttpResult> {
    return new Promise((resolve, reject) => {
      const request = https.request(resolveEws(this.account).url, {
        method: "POST", agent: this.agent, timeout: 60_000,
        headers: {
          "Content-Type": "text/xml; charset=utf-8", "Content-Length": Buffer.byteLength(body), "User-Agent": "groupware-cli",
          ...(authorization ? { Authorization: `NTLM ${authorization.toString("base64")}` } : {}),
        },
      }, (response) => {
        const certificate = (response.socket as TLSSocket).getPeerCertificate()?.raw;
        const chunks: Buffer[] = [];
        response.on("data", (chunk: Buffer) => chunks.push(chunk));
        response.on("error", reject);
        response.on("end", () => resolve({ status: response.statusCode ?? 0, authenticate: String(response.headers["www-authenticate"] ?? ""), body: Buffer.concat(chunks).toString("utf8"), certificate }));
      });
      request.on("timeout", () => request.destroy(new Error("timed out")));
      request.on("error", reject);
      request.end(body);
    });
  }

  close(): void { this.agent.destroy(); }
}
