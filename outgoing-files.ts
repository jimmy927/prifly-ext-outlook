/** The local files a mail attaches: reading them, and how a card names them and the pictures in its text. */

import { readFile, stat } from "node:fs/promises";
import { basename, extname, resolve } from "node:path";
import type { CardMail } from "./common";
import type { OutgoingFile } from "./graph-drafts";
import type { MailContent } from "./mail-html";

/** Graph takes a file in one request up to about 4 MB, base64 included: 3 MB of file. */
export const MAX_FILE_BYTES = 3 * 1024 * 1024;

const TYPES: Record<string, string> = {
  ".pdf": "application/pdf",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".txt": "text/plain",
  ".csv": "text/csv",
  ".md": "text/markdown",
  ".html": "text/html",
  ".json": "application/json",
  ".zip": "application/zip",
  ".eml": "message/rfc822",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

export function megabytes(bytes: number): string {
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
}

function kilobytes(bytes: number): string {
  return `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

/** The files to attach, read from disk; or why not, in which case nothing is sent. */
export async function readFiles(paths: string[]): Promise<OutgoingFile[] | string> {
  const files: OutgoingFile[] = [];
  let total = 0;
  for (const given of paths) {
    const path = resolve(given);
    const info = await stat(path).catch(() => null);
    if (info === null || !info.isFile()) return `Not done: there is no file at ${path}.`;
    total += info.size;
    if (info.size > MAX_FILE_BYTES || total > MAX_FILE_BYTES) {
      return (
        `Not done: ${basename(path)} is ${megabytes(info.size)}, and attachments can be at most ` +
        `${megabytes(MAX_FILE_BYTES)} in all here. Share a link to the file instead. Nothing was sent.`
      );
    }
    const bytes = new Uint8Array(await readFile(path));
    const contentType = TYPES[extname(path).toLowerCase()] ?? "application/octet-stream";
    files.push({ name: basename(path), contentType, bytes });
  }
  return files;
}

/** The line of a confirm card that lists the files; none without files. */
export function fileLines(files: OutgoingFile[]): string[] {
  return files.length === 0
    ? []
    : [`Attachments: ${files.map((f) => `${f.name} (${kilobytes(f.bytes.length)})`).join(", ")}`];
}

/** The lines of a confirm card that say a mail is formatted and list its pictures; none for a plain mail. */
export function pictureLines({ html, images }: MailContent): string[] {
  if (html === undefined) return [];
  const named = images.map((each) => `${each.name} (${kilobytes(each.bytes.length)})`);
  return [
    ...(named.length === 0 ? [] : [`Pictures in the text: ${named.join(", ")}`]),
    "Formatted as HTML; this is its text.",
  ];
}

/** The files as the card draws them, bytes included. */
export function cardFiles(files: OutgoingFile[]): NonNullable<CardMail["attachments"]> {
  return files.map((file) => ({
    filename: file.name,
    mimeType: file.contentType,
    size: file.bytes.length,
    bytes: file.bytes,
  }));
}
