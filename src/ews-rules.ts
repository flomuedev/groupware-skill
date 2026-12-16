import { EwsClient, EwsError, esc, isTrue, isoDate, list, text, type Xml } from "./ews.ts";
import { parseAddress, type AutoReply, type AutoReplyUpdate, type MailRule, type NewMailRule } from "./types.ts";

/** These operations report one result directly instead of a list of response messages. */
function check(response: Xml): Xml {
  if (response?.["@ResponseClass"] === "Success") return response;
  const details = list(response?.RuleOperationErrors?.RuleOperationError).flatMap((operation) => list(operation.ValidationErrors?.Error)).map((error) => text(error.ErrorMessage)).filter(Boolean);
  throw new EwsError(text(response?.ResponseCode) ?? "Unknown", [text(response?.MessageText) ?? "Exchange rejected the request.", ...details].join(" "));
}

type FolderPath = (id: string) => string | undefined;

/** Show every condition and action under its Exchange name, so nothing a rule does is hidden. */
function plain(value: Xml, folderPath: FolderPath): unknown {
  if (typeof value !== "object" || value === null) {
    const raw = text(value);
    return raw === "true" ? true : raw === "false" ? false : raw;
  }
  if (Array.isArray(value)) return value.map((entry) => plain(entry, folderPath));
  if (value.EmailAddress !== undefined || value.RoutingType !== undefined) {
    const name = text(value.Name), email = text(value.EmailAddress);
    return name && email && name !== email ? `${name} <${email}>` : email ?? name;
  }
  if (value.FolderId) return folderPath(value.FolderId["@Id"]) ?? "(unknown folder)";
  if (value.DistinguishedFolderId) return value.DistinguishedFolderId["@Id"];
  const entries = Object.entries(value).filter(([key]) => !key.startsWith("@") && key !== "#text");
  if (entries.length === 1 && ["Address", "String"].includes(entries[0][0])) return list(entries[0][1]).map((entry) => plain(entry, folderPath));
  return Object.fromEntries(entries.map(([key, entry]) => [key, plain(entry, folderPath)]));
}

export async function listRules(ews: EwsClient, folderPath: FolderPath): Promise<{ rules: MailRule[]; outlookOnlyRules: boolean }> {
  const response = check(await ews.call("GetInboxRules", `<m:GetInboxRules><m:MailboxSmtpAddress>${esc(ews.account.primaryEmail)}</m:MailboxSmtpAddress></m:GetInboxRules>`));
  const group = (value: Xml) => typeof value === "object" ? plain(value, folderPath) as Record<string, unknown> : undefined;
  return {
    outlookOnlyRules: isTrue(response.OutlookRuleBlobExists),
    rules: list(response.InboxRules?.Rule).map((rule) => ({
      id: text(rule.RuleId) ?? "", name: text(rule.DisplayName), priority: Number(text(rule.Priority)), enabled: isTrue(rule.IsEnabled),
      hasError: isTrue(rule.IsInError) || undefined,
      conditions: group(rule.Conditions) ?? {}, exceptions: group(rule.Exceptions), actions: group(rule.Actions) ?? {},
    })),
  };
}

/** The schema fixes the element order inside conditions and actions. */
export function ruleXml(rule: NewMailRule, priority: number, folderXml?: string): string {
  const strings = (element: string, values?: string[]) => values?.length ? `<t:${element}>${values.map((value) => `<t:String>${esc(value)}</t:String>`).join("")}</t:${element}>` : "";
  const addresses = (element: string, values?: string[]) => values?.length ? `<t:${element}>${values.map((value) => `<t:Address><t:EmailAddress>${esc(parseAddress(value).email)}</t:EmailAddress></t:Address>`).join("")}</t:${element}>` : "";
  const conditions = strings("ContainsSenderStrings", rule.senderContains) + strings("ContainsSubjectOrBodyStrings", rule.subjectOrBodyContains) + strings("ContainsSubjectStrings", rule.subjectContains)
    + addresses("FromAddresses", rule.from) + (rule.hasAttachments ? "<t:HasAttachments>true</t:HasAttachments>" : "") + addresses("SentToAddresses", rule.sentTo);
  if (!conditions) throw new Error("A rule needs at least one condition; otherwise it would apply to every message.");
  const actions = strings("AssignCategories", rule.labels) + (rule.markRead ? "<t:MarkAsRead>true</t:MarkAsRead>" : "") + (folderXml ? `<t:MoveToFolder>${folderXml}</t:MoveToFolder>` : "");
  if (!actions) throw new Error("A rule needs at least one action: labels, moveTo, or markRead.");
  return `<t:Rule><t:DisplayName>${esc(rule.name)}</t:DisplayName><t:Priority>${priority}</t:Priority><t:IsEnabled>true</t:IsEnabled><t:Conditions>${conditions}</t:Conditions><t:Actions>${actions}${rule.stopProcessing ? "<t:StopProcessingRules>true</t:StopProcessingRules>" : ""}</t:Actions></t:Rule>`;
}

/** Exchange can only change rules after discarding the ones Outlook keeps for itself, such as switched-off rules. */
export async function updateRules(ews: EwsClient, operation: string, outlookOnlyRules: boolean, discardOutlookRules: boolean): Promise<void> {
  if (outlookOnlyRules && !discardOutlookRules) throw new Error("Nothing was changed. Outlook stores rules in this mailbox that this change would delete, such as rules switched off in Outlook. Ask the user, then set discardOutlookRules to true, or have them change the rule in Outlook.");
  check(await ews.call("UpdateInboxRules", `<m:UpdateInboxRules><m:MailboxSmtpAddress>${esc(ews.account.primaryEmail)}</m:MailboxSmtpAddress><m:RemoveOutlookRuleBlob>${outlookOnlyRules}</m:RemoveOutlookRuleBlob><m:Operations>${operation}</m:Operations></m:UpdateInboxRules>`, { mutates: true }));
}

const STATES: Record<string, AutoReply["state"]> = { Disabled: "disabled", Enabled: "enabled", Scheduled: "scheduled" };
const AUDIENCES: Record<string, AutoReply["externalAudience"]> = { None: "none", Known: "known", All: "all" };
const exchangeName = (names: Record<string, string>, value: string) => Object.keys(names).find((key) => names[key] === value)!;

async function oofSettings(ews: EwsClient): Promise<Xml> {
  const response = await ews.call("GetUserOofSettings", `<m:GetUserOofSettingsRequest><t:Mailbox><t:Address>${esc(ews.account.primaryEmail)}</t:Address></t:Mailbox></m:GetUserOofSettingsRequest>`);
  check(response.ResponseMessage);
  return response.OofSettings;
}

async function htmlText(html: string | undefined): Promise<string | undefined> {
  if (!html) return undefined;
  const { simpleParser } = await import("mailparser");
  return (await simpleParser(Buffer.from(`Content-Type: text/html; charset=utf-8\r\n\r\n${html}`))).text?.trim() || undefined;
}

export async function getAutoReply(ews: EwsClient): Promise<AutoReply> {
  const settings = await oofSettings(ews);
  const state = STATES[text(settings.OofState) ?? ""];
  const scheduled = state === "scheduled";
  return {
    state,
    start: scheduled ? isoDate(settings.Duration?.StartTime) : undefined,
    end: scheduled ? isoDate(settings.Duration?.EndTime) : undefined,
    externalAudience: AUDIENCES[text(settings.ExternalAudience) ?? ""],
    internalReply: await htmlText(text(settings.InternalReply?.Message)),
    externalReply: await htmlText(text(settings.ExternalReply?.Message)),
  };
}

export async function setAutoReply(ews: EwsClient, update: AutoReplyUpdate): Promise<AutoReply> {
  // Stored texts are often from a past absence, so they are never switched on unseen.
  if (update.state !== "disabled" && (!update.internalReply || (update.externalAudience !== "none" && !update.externalReply))) throw new Error("Switching automatic replies on needs the reply texts.");
  const current = await oofSettings(ews);
  // Texts that are not replaced are kept exactly as stored, including their formatting and language.
  const reply = (element: string, value: string | undefined) => {
    const stored = current[element], lang = value === undefined ? stored?.["@lang"] : undefined;
    const html = value === undefined ? text(stored?.Message) ?? "" : `<div>${esc(value).replace(/\r?\n/g, "<br>")}</div>`;
    return `<t:${element}${lang ? ` xml:lang="${esc(lang)}"` : ""}><t:Message>${esc(html)}</t:Message></t:${element}>`;
  };
  const audience = update.externalAudience ? exchangeName(AUDIENCES, update.externalAudience) : text(current.ExternalAudience) ?? "None";
  const start = update.start?.toISOString() ?? isoDate(current.Duration?.StartTime), end = update.end?.toISOString() ?? isoDate(current.Duration?.EndTime);
  const duration = start && end ? `<t:Duration><t:StartTime>${start}</t:StartTime><t:EndTime>${end}</t:EndTime></t:Duration>` : "";
  const response = await ews.call("SetUserOofSettings", `<m:SetUserOofSettingsRequest><t:Mailbox><t:Address>${esc(ews.account.primaryEmail)}</t:Address></t:Mailbox><t:UserOofSettings><t:OofState>${exchangeName(STATES, update.state)}</t:OofState><t:ExternalAudience>${audience}</t:ExternalAudience>${duration}${reply("InternalReply", update.internalReply)}${reply("ExternalReply", update.externalReply)}</t:UserOofSettings></m:SetUserOofSettingsRequest>`, { mutates: true });
  check(response.ResponseMessage);
  return getAutoReply(ews);
}
