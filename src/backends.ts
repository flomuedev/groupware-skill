import type { AccountConfig } from "./config.ts";
import { CalendarClient } from "./calendar.ts";
import { EwsCalendarClient } from "./ews-calendar.ts";
import { EwsMailClient } from "./ews-mail.ts";
import { EwsClient } from "./ews.ts";
import { MailClient } from "./mail.ts";
import type { CalendarBackend, MailBackend } from "./types.ts";

export interface Backends { mail: MailBackend; calendar: CalendarBackend; close(): void }

export function createBackends(account: AccountConfig, password: string): Backends {
  if (account.backend === "ews") {
    const ews = new EwsClient(account, password);
    return { mail: new EwsMailClient(ews), calendar: new EwsCalendarClient(ews), close: () => ews.close() };
  }
  return { mail: new MailClient(account, password), calendar: new CalendarClient(account, password), close: () => undefined };
}
