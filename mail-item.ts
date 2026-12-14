/**
 * A conversation opened on the board: every message, oldest first, with the
 * mail each reply quotes left out. A mail's text is shown as it was written:
 * its Markdown characters are escaped, and nothing is loaded from the web.
 */

import type { LaunchItem, LaunchItemFile } from "@prifly/extension-api";
import { downloadAttachment, type GraphContext } from "./graph";
import { mailTime, nameOf } from "./mail-face";
import type { ThreadMail } from "./mail-read";
import type { Attachment } from "./model";

/** What a session's first message and the opened mail can show. */
const PICTURE_TYPES = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
} as const;
type PictureType = (typeof PICTURE_TYPES)[keyof typeof PICTURE_TYPES];

export type MailPicture = { attachment: Attachment; mediaType: PictureType; data: string };

const MOST_PICTURES = 20;
/** Of base64, together: what fits in one message. */
const PICTURES_LIMIT = 16_000_000;

/** A picture's type; by its name when Outlook calls it only a file. */
function pictureType(file: Attachment): PictureType | undefined {
  if (file.kind !== "file") return undefined;
  const type = file.contentType.toLowerCase();
  const ending = file.name.split(".").at(-1)?.toLowerCase() ?? "";
  const found = Object.entries(PICTURE_TYPES).find(([name, mediaType]) =>
    type === "application/octet-stream" || type === "" ? name === ending : mediaType === type,
  );
  return found?.[1];
}

/**
 * The conversation's files, in order. A picture inside the text comes again
 * with every reply (a logo, an earlier screenshot): the same one is listed once.
 */
export function mailFiles(mails: ThreadMail[]): { mail: ThreadMail; file: Attachment }[] {
  const seen = new Set<string>();
  return mails.flatMap((mail) =>
    mail.files
      .filter((file) => {
        const same = `${file.name} ${file.size}`;
        if (file.isInline && seen.has(same)) return false;
        seen.add(same);
        return true;
      })
      .map((file) => ({ mail, file })),
  );
}

/** The conversation's pictures, as base64: the first twenty that fit; one that cannot be read is left out. */
export async function mailPictures(
  graph: GraphContext,
  mails: ThreadMail[],
): Promise<MailPicture[]> {
  const out: MailPicture[] = [];
  let carried = 0;
  for (const { mail, file } of mailFiles(mails)) {
    const mediaType = pictureType(file);
    if (mediaType === undefined || out.length >= MOST_PICTURES) continue;
    if (carried + Math.ceil(file.size / 3) * 4 > PICTURES_LIMIT) continue;
    const got = await downloadAttachment(graph, mail.id, file.id);
    if (!got.ok || got.value.length === 0) continue;
    const data = Buffer.from(got.value).toString("base64");
    carried += data.length;
    out.push({ attachment: file, mediaType, data });
  }
  return out;
}

/** Escapes what Markdown would read as formatting, HTML or a picture. */
const escapeText = (text: string): string => text.replace(/[\\`*_[\]<>#|~&!$]/g, "\\$&");

/** The same, and what it would read as a list, an underline or a code block at a line's start. */
const escapeStart = (text: string): string =>
  escapeText(text)
    .replace(/^(\s*)([-+=])/, "$1\\$2")
    .replace(/^(\s*\d+)([.)])/, "$1\\$2")
    // Four leading spaces would make a code block; no-break spaces do not.
    .replace(/^[ \t]+/, (space) => " ".repeat(space.length));

/**
 * One line of a mail as Markdown: its web addresses stay links, the rest is
 * plain text. Outlook writes a link as "its words<address>".
 */
function lineMarkdown(line: string): string {
  const [start = "", ...rest] = line.split(/<?(https?:\/\/[^\s<>"]+)>?/);
  // The split alternates: text, address, text, …
  const tail = rest.map((part, index) => (index % 2 === 0 ? ` <${part}>` : escapeText(part)));
  return [escapeStart(start).trimEnd(), ...tail].join("").replace(/^ (?=<http)/, "");
}

/** A mail's plain text as Markdown that shows it unchanged, line breaks included. */
export function mailMarkdown(text: string): string {
  return text
    .trim()
    .split(/\r?\n/)
    .map((line) => line.trimEnd())
    .map((line) => (line === "" ? "" : lineMarkdown(line)))
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .replace(/([^\n])\n(?=[^\n])/g, "$1\\\n");
}

/**
 * What each message says: the first whole, since what it quotes may be in no
 * message here, and the others without it. Where a picture stood in the text
 * Outlook leaves "[cid:…]".
 */
export function mailTexts(mails: ThreadMail[]): string[] {
  return mails.map((mail, index) =>
    (index === 0 ? mail.body : mail.own).replace(/\[cid:[^\]\s]+\]/g, "[picture]").trim(),
  );
}

export function mailItem(mails: ThreadMail[], pictures: MailPicture[]): LaunchItem {
  const texts = mailTexts(mails).map((text, index) => {
    const mail = mails[index];
    return {
      by: mail === undefined ? "" : nameOf(mail.from),
      at: mail === undefined ? "" : mailTime(Date.parse(mail.received) || 0),
      text: text === "" ? "(no text)" : mailMarkdown(text),
    };
  });
  const [first, ...rest] = texts;
  const people = mails.flatMap((mail) => [mail.from, ...mail.to, ...mail.cc].map(nameOf));
  const files: LaunchItemFile[] = mailFiles(mails).map(({ mail, file }) => {
    const picture = pictures.find((each) => each.attachment.id === file.id);
    return {
      id: `${mail.id}/${file.id}`,
      name: file.name || "(no name)",
      ...(picture === undefined
        ? { url: mail.webLink }
        : { data: `data:${picture.mediaType};base64,${picture.data}` }),
    };
  });
  return {
    title: mails[0]?.subject.trim() || "(no subject)",
    url: mails.at(-1)?.webLink ?? "",
    labels: [
      ...(mails.some((mail) => !mail.isRead) ? [{ colour: "blue" as const, name: "Unread" }] : []),
      ...(mails.some((mail) => mail.flag.status === "flagged")
        ? [{ colour: "red" as const, name: "Flagged" }]
        : []),
    ],
    people: [...new Set(people)].filter((name) => name !== ""),
    markdown:
      first === undefined ? "" : `**${escapeText(first.by)}** · ${first.at}\n\n${first.text}`,
    files,
    notes: rest,
  };
}
