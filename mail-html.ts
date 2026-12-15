/**
 * A mail's text as it goes out: plain, or HTML with the pictures its
 * `[image:name]` markers place, and what is left of it after the reader's
 * edit. Pure; the files are read in mail-content.ts.
 */

import type { MailEdit } from "./common";
import { mailText, styledMail } from "./mail-layout";

/** A picture as the tool read it, before it gets its content id. */
export type ImageFile = {
  /** The name its `[image:name]` marker uses. */
  name: string;
  filename: string;
  mimeType: string;
  bytes: Uint8Array;
  /** Its own width in pixels. */
  width: number;
};

/** A picture in a mail; the HTML shows it as `cid:<id>`. */
export type InlineImage = ImageFile & { id: string };

/** What a mail says. Without `html` it is plain text and has no pictures. */
export type MailContent = {
  /** The plain text, or the HTML's text. */
  text: string;
  html?: string;
  images: InlineImage[];
};

/** What every content id of ours starts with, so a later rewrite of a draft knows its own pictures. */
const OUR_PICTURES = "prifly_";

/** Whether an attachment's content id is one this extension made. */
export const isOurPicture = (contentId: string): boolean =>
  contentId.replace(/^</, "").startsWith(OUR_PICTURES);

/** A content id that is in no other mail, the quoted one included. */
const newImageId = (): string =>
  `${OUR_PICTURES}${Buffer.from(crypto.getRandomValues(new Uint8Array(12))).toString("hex")}`;

export function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

/** Plain text as HTML that reads the same: a blank line parts paragraphs, a line break is a `<br>`. */
export function textToHtml(text: string): string {
  return text
    .split(/(?:\r?\n[ \t]*){2,}/)
    .filter((part) => part.trim() !== "")
    .map((part) => `<p>${part.split(/\r?\n/).map(escapeHtml).join("<br>")}</p>`)
    .join("\n");
}

/** The widest a picture is shown, in CSS pixels: a screenshot's text is then about as large as the mail's. */
const MAX_WIDTH = 680;

/**
 * The picture at its own width, at most 680. The size is given twice: Outlook
 * for Windows reads only the `width` attribute, Apple Mail only the CSS, and
 * `max-width` shrinks it on a phone.
 */
function imageTag(image: InlineImage): string {
  const width = Math.min(MAX_WIDTH, image.width);
  return `<img src="cid:${image.id}" alt="${escapeHtml(image.name)}" width="${width}" style="width:${width}px;max-width:100%;height:auto">`;
}

const MARKER = /\[image:\s*([^\]\r\n]+?)\s*\]/g;

/** Why the markers and the pictures do not fit together, or null. */
function markerProblem(marked: string[], names: string[]): string | null {
  const twice = names.find((name, at) => names.indexOf(name) !== at);
  if (twice !== undefined) return `Not done: two inline images are named "${twice}".`;
  const unknown = marked.find((name) => !names.includes(name));
  if (unknown !== undefined) {
    return `Not done: [image:${unknown}] names no picture in inline_images (there: ${names.join(", ") || "none"}).`;
  }
  const unused = names.find((name) => !marked.includes(name));
  if (unused === undefined) return null;
  return `Not done: the inline image "${unused}" is placed nowhere: put [image:${unused}] in the mail's text where it should show.`;
}

/**
 * The mail a session wrote, ready to show and send, or why its markers do not
 * fit its pictures. `html` ("" for none) wins over `body`; a `body` with
 * pictures becomes HTML, since plain text cannot show them.
 */
export function mailOf(body: string, html: string, files: ImageFile[]): MailContent | string {
  const names = files.map((each) => each.name);
  const written = html === "" ? textToHtml(body) : html;
  // A name is looked up as written, and as it is escaped in HTML.
  const nameOf = (marked: string) => names.find((name) => escapeHtml(name) === marked) ?? marked;
  const marked = [...written.matchAll(MARKER)].map((found) => nameOf(found[1] ?? ""));
  const problem = markerProblem(marked, names);
  if (problem !== null) return problem;
  if (html === "" && files.length === 0) return { text: body, images: [] };
  const images = files.map((each) => ({ ...each, id: newImageId() }));
  const placed = written.replace(MARKER, (marker, name: string) => {
    const image = images.find((each) => each.name === nameOf(name));
    return image === undefined ? marker : imageTag(image);
  });
  const styled = styledMail(placed);
  return { text: mailText(styled), html: styled, images };
}

/** The words of a mail for the name check: a picture's name is not one, and each table cell stands alone. */
export function wordsOf(content: MailContent): string {
  if (content.html === undefined) return content.text;
  const bare = new HTMLRewriter()
    .on("img", { element: (element) => void element.replace("<br>", { html: true }) })
    .transform(content.html);
  return mailText(bare).replaceAll(" | ", "\n");
}

/**
 * The mail as the reader left it. Their HTML goes out as it is, without the
 * pictures they took out; their plain text goes out as plain text. With only
 * the subject changed, the mail is the one proposed.
 */
export function finalContent(proposed: MailContent, edited: MailEdit | undefined): MailContent {
  if (edited === undefined) return proposed;
  const { html, text } = edited;
  if (html !== undefined) {
    return { text, html, images: proposed.images.filter((each) => html.includes(each.id)) };
  }
  return proposed.html !== undefined && edited.plain !== true ? proposed : { text, images: [] };
}
