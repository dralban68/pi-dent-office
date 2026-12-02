/**
 * Cleaning of untrusted text from Graph (specs/office.md#result).
 *
 * Copied from pi-dent-web-search `lib/text.ts`, MIT licensed, same copyright holder.
 */

import { parseHTML } from "linkedom";

/** Cc except tab and line feed, all of Cf, and the variation selectors. */
const INVISIBLE = /(?![\t\n])[\p{Cc}\p{Cf}\u{FE00}-\u{FE0F}\u{E0100}-\u{E01EF}]/gu;
const WHITE_SPACE = /\p{White_Space}+/gu;
const NOT_TEXT = "script, style, template, noscript";

export const BODY_CHARS = 20_000;
const BREAKS = /<br(?:\s[^>]*)?\/?>|<\/(?:p|div|li|tr|h[1-6]|blockquote)>/gi;

/** Step 1: tags removed and character references decoded once, as an HTML body's text. */
export function stripHtml(text: string): string {
  if (!/[<&]/.test(text)) return text;
  const { document } = parseHTML(`<!doctype html><html><head></head><body></body></html>`);
  const body = document.body;
  body.innerHTML = text;
  for (const element of body.querySelectorAll(NOT_TEXT)) element.remove();
  return body.textContent ?? "";
}

/** Invisible characters removed, nothing else changed. */
export function removeInvisible(text: string): string {
  return text.replace(INVISIBLE, "");
}

/** Steps 2 and 3: invisible characters removed, white space collapsed, trimmed. */
export function cleanLine(text: string): string {
  return text.replace(INVISIBLE, "").replace(WHITE_SPACE, " ").trim();
}

/** A single-line field: HTML reduced to text, invisible characters removed, white space collapsed. */
export function cleanHtmlText(text: string): string {
  return cleanLine(stripHtml(text));
}

/** A body: HTML reduced to text with its line breaks, invisible characters removed, cut at BODY_CHARS. */
export function cleanBody(text: string, html: boolean): string {
  const plain = html ? stripHtml(text.replace(BREAKS, (tag) => `${tag}\n`)) : text;
  const cleaned = plain
    .replace(/\r\n?/g, "\n")
    .replace(INVISIBLE, "")
    .replace(/[^\S\n]+/gu, " ")
    .replace(/ ?\n ?/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  return cutBody(cleaned);
}

/** File content: line endings normalised and invisible characters removed, white space kept, cut at BODY_CHARS. */
export function cleanFile(text: string): string {
  return cutBody(text.replace(/\r\n?/g, "\n").replace(INVISIBLE, ""));
}

export function cutBody(text: string): string {
  if (text.length <= BODY_CHARS) return text;
  const code = text.charCodeAt(BODY_CHARS - 1);
  const end = code >= 0xd800 && code <= 0xdbff ? BODY_CHARS - 1 : BODY_CHARS;
  return `${text.slice(0, end)}\n[cut at ${BODY_CHARS} characters]`;
}
