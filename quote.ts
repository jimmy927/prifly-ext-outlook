/**
 * Our HTML and the quoted mail in one draft. Outlook makes a reply's draft
 * with the quoted mail in its body; the text is put just inside `<body>`,
 * above it, with a marker between the two, so that a later rewrite of the
 * draft changes the text and leaves the quote. Pure, and by position in the
 * source: what is quoted is never parsed and written out again.
 */

import { mailText } from "./mail-layout";
import { ownText } from "./names";

const MARKER_ID = "prifly-quoted";
const MARKER = `<div id="${MARKER_ID}"></div>`;

/** The ids that stand where the quoted mail starts: ours, and the two Outlook writes. */
const QUOTE_IDS = new Set([MARKER_ID, "appendonsend", "divRplyFwdMsg"]);

type Tag = { name: string; attributes: string; start: number; end: number };

/** A comment, an element whose content is not markup, or a tag (its quoted attributes may hold a `>`). */
const TOKEN =
  /<!--[\s\S]*?(?:-->|$)|<(style|script|title|textarea)\b[\s\S]*?(?:<\/\1\s*>|$)|<(\/?[a-z][^\s>/]*)((?:"[^"]*"|'[^']*'|[^'">])*)>/gi;

/** The tags of a page, without those in comments, styles and scripts. */
function tagsOf(html: string): Tag[] {
  return [...html.matchAll(TOKEN)].flatMap((found) => {
    const name = found[2];
    if (name === undefined) return [];
    const { index: start } = found;
    const attributes = found[3] ?? "";
    return [{ name: name.toLowerCase(), attributes, start, end: start + found[0].length }];
  });
}

/** Where the content of a page starts: inside `<body>`, else after its head, else at its start. */
function contentStart(html: string, tags: Tag[]): number {
  for (const name of ["body", "/head", "html"]) {
    const tag = tags.find((each) => each.name === name);
    if (tag !== undefined) return tag.end;
  }
  return /^\s*<!doctype[^>]*>/i.exec(html)?.[0].length ?? 0;
}

const idOf = (tag: Tag): string => {
  const found = /(?:^|\s)id\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))/i.exec(tag.attributes);
  return found?.[1] ?? found?.[2] ?? found?.[3] ?? "";
};

/**
 * HTML that can stand inside another page: a whole page's styles and the
 * inside of its body, in a `<div>` with the body's attributes.
 */
export function fragment(html: string): string {
  const tags = tagsOf(html);
  const start = contentStart(html, tags);
  if (start === 0) return html;
  const ending = tags.find((each) => each.start >= start && /^\/(body|html)$/.test(each.name));
  const styles = html.slice(0, start).match(/<style\b[\s\S]*?<\/style\s*>/gi) ?? [];
  const attributes = tags.find((each) => each.name === "body")?.attributes ?? "";
  return `${styles.join("")}<div${attributes}>${html.slice(start, ending?.start)}</div>`;
}

/** The draft Outlook made for an answer, with our HTML above the mail it quotes. */
export function aboveQuote(draft: string, html: string): string {
  const start = contentStart(draft, tagsOf(draft));
  return `${draft.slice(0, start)}${fragment(html)}${MARKER}${draft.slice(start)}`;
}

/** A draft's page before its text, and from the quoted mail on. */
export type QuotedDraft = { before: string; quote: string };

/**
 * The quoted mail in a draft made earlier, or null when it cannot be told from
 * the draft's own text. The first marker counts, and only when nothing above
 * it reads like a quoted mail: a marker can also stand deeper in the quote.
 */
export function quotedIn(draft: string): QuotedDraft | null {
  const tags = tagsOf(draft);
  const start = contentStart(draft, tags);
  const mark = tags.find((each) => each.start >= start && QUOTE_IDS.has(idOf(each)));
  if (mark === undefined) return null;
  // Outlook's line over the quoted mail goes with it.
  const above = draft.slice(start, mark.start).replace(/<hr\b[^>]*>\s*$/i, "");
  const text = mailText(above);
  if (ownText(text) !== text) return null;
  return { before: draft.slice(0, start), quote: draft.slice(start + above.length) };
}

/** A draft made earlier with its text replaced by our HTML, the quoted mail untouched. */
export function rewritten({ before, quote }: QuotedDraft, html: string): string {
  const marked = tagsOf(quote)
    .slice(0, 1)
    .some((each) => idOf(each) === MARKER_ID);
  return `${before}${fragment(html)}${marked ? "" : MARKER}${quote}`;
}
