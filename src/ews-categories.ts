import { randomUUID } from "node:crypto";

import { esc, list, parseXml, text } from "./ews.ts";
import type { Label } from "./types.ts";

/*
 * Outlook's category list is edited as text, so everything stored for the
 * other categories (ids, usage times, unknown attributes) stays unchanged.
 */

const CATEGORY = /<category\b(?:[^>"]|"[^"]*")*>/g;
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

export function parseCategories(xml: string): Label[] {
  return list(parseXml(xml.replace(/^﻿/, "")).categories?.category).map((category) => ({ name: text(category["@name"]) ?? "", color: Number(category["@color"]) }));
}

function checkName(xml: string, name: string, renamed?: string): void {
  // Outlook uses commas and semicolons to separate category names.
  if (!name.trim() || name !== name.trim() || name.length > 255 || /[,;\u0000-\u001f]/.test(name)) throw new Error("A label name must have 1 to 255 characters, without commas, semicolons, line breaks, or surrounding spaces.");
  const existing = parseCategories(xml).find((label) => same(label.name, name) && !(renamed !== undefined && same(label.name, renamed)));
  if (existing) throw new Error(`The label "${existing.name}" already exists.`);
}

const touch = (xml: string) => xml.replace(/(<categories\b[^>]*\blastSavedTime=")[^"]*/, `$1${new Date().toISOString()}`);

export function addCategory(xml: string, name: string, color: number): string {
  checkName(xml, name);
  const end = xml.lastIndexOf("</categories>");
  if (end < 0) throw new Error("This mailbox has no category list yet. Create one category in Outlook first.");
  const now = new Date().toISOString();
  const used = ["Notes", "Journal", "Contacts", "Tasks", "Calendar", "Mail", ""].map((kind) => `lastTimeUsed${kind}="${now}"`).join(" ");
  const category = `<category name="${esc(name)}" color="${color}" keyboardShortcut="0" ${used} guid="{${randomUUID()}}" />`;
  return touch(xml.slice(0, end) + category + xml.slice(end));
}

/** Replace the element of one category; returns its stored name and the new list. */
function edit(xml: string, name: string, change: (element: string) => string): { name: string; xml: string } {
  for (const match of xml.matchAll(CATEGORY)) {
    const stored = text(parseXml(match[0].replace(/\/?>$/, "/>")).category["@name"]) ?? "";
    if (!same(stored, name)) continue;
    if (!match[0].endsWith("/>")) throw new Error("The stored category list has an unexpected format; change this label in Outlook.");
    return { name: stored, xml: touch(xml.slice(0, match.index) + change(match[0]) + xml.slice(match.index + match[0].length)) };
  }
  throw new Error(`Label not found: ${name}. Run groupware mail-labels for defined labels.`);
}

export function removeCategory(xml: string, name: string): string {
  return edit(xml, name, () => "").xml;
}

export function changeCategory(xml: string, name: string, change: { newName?: string; color?: number }): { name: string; xml: string } {
  const { newName, color } = change;
  if (newName !== undefined) checkName(xml, newName, name);
  const set = (element: string, attribute: string, value: string) => element.replace(new RegExp(`(\\s${attribute}=")[^"]*`), (_, start) => start + value);
  return edit(xml, name, (element) => {
    let result = element;
    if (color !== undefined) result = set(result, "color", String(color));
    // Without removing renameOnFirstUse, Outlook would ask for another name at the next use.
    if (newName !== undefined) result = set(result, "name", esc(newName)).replace(/\srenameOnFirstUse="[^"]*"/, "");
    return result;
  });
}
