/**
 * What a mail tool's `body`, `html` and `inline_images` arguments make of a
 * mail: read, checked and ready for the card, or the sentence that says why
 * not. Every refusal comes before any card and any request.
 */

import { readFile, stat } from "node:fs/promises";
import { basename, resolve } from "node:path";
import { list, str } from "./common";
import type { OutgoingFile } from "./graph-drafts";
import { pictureOf } from "./image-kind";
import { type ImageFile, type MailContent, mailOf } from "./mail-html";
import { mailText, tooWide } from "./mail-layout";
import { BODY_DESCRIPTION, refuseMarkdown } from "./markdown";
import { record } from "./model";
import { MAX_FILE_BYTES, megabytes, readFiles } from "./outgoing-files";

type Args = Record<string, unknown>;

/** The arguments every mail tool takes for what the mail says. */
export const TEXT_PROPERTIES = {
  body: { type: "string", description: BODY_DESCRIPTION },
  html: {
    type: "string",
    description:
      "Instead of `body`, for a mail with any formatting or picture: plain tags with no style, class or colour (`<p>`, `<br>`, `<b>`, `<i>`, `<a href>`, `<ul>`, `<ol>`, `<li>`, `<h3>`, `<table>`, `<tr>`, `<th>`, `<td>`), and [image:name] where a picture of inline_images goes. The tool adds the style and the plain-text copy. A table has at most 4 columns. When both are given, `html` is the mail.",
  },
  inline_images: {
    type: "array",
    items: {
      type: "object",
      properties: {
        name: { type: "string", description: "The name its [image:name] marker uses." },
        path: { type: "string", description: "Path of a local png, jpeg or gif file." },
      },
      required: ["name", "path"],
      additionalProperties: false,
    },
    description:
      "Pictures that show inside the mail, each where [image:name] stands in `html`. At most 3 MB in all, attachments included. Shown at most 680 px wide and never enlarged: crop a screenshot to the part that matters, at most about 950 CSS px wide, and do not size it yourself. No webp: classic Outlook cannot draw it. With `body` instead of `html`, the text goes out as HTML that reads the same.",
  },
};

/** What the session wrote: `html` when it says anything, else `body`; both "" when neither does. */
export type Written = { body: string; html: string };

export const isBlank = ({ body, html }: Written): boolean => body === "" && html === "";

/** Reads `body` and `html`, or says why what they hold cannot go out. */
export function writtenOf(args: Args): Written | string {
  const html = str(args["html"]);
  if (mailText(html) !== "" || /<img\b/i.test(html)) {
    return tooWide(html) ?? { body: "", html };
  }
  const body = str(args["body"]);
  return refuseMarkdown(body) ?? { body: body.trim() === "" ? "" : body, html: "" };
}

/** One entry of `inline_images` with its file read, or why it cannot be shown. */
async function readImage(entry: Args, left: number): Promise<ImageFile | string> {
  const name = str(entry["name"]).trim();
  const given = str(entry["path"]).trim();
  if (name === "" || given === "") return "Not done: every inline image needs a name and a path.";
  const path = resolve(given);
  const info = await stat(path).catch(() => null);
  if (info === null || !info.isFile()) return `Not done: there is no file at ${path}.`;
  if (info.size > left) {
    return (
      `Not done: with ${basename(path)} (${megabytes(info.size)}) the pictures and attachments come to more than ` +
      `${megabytes(MAX_FILE_BYTES)} in all. Crop or shrink it. Nothing was sent.`
    );
  }
  const bytes = new Uint8Array(await readFile(path));
  const picture = pictureOf(bytes);
  if (picture === "webp") {
    return `Not done: ${path} is a webp picture, which classic Outlook cannot draw. Save it as png or jpeg.`;
  }
  if (picture === null) {
    return `Not done: ${path} is not a png, jpeg or gif picture, or it is damaged.`;
  }
  return { name, filename: basename(path), bytes, ...picture };
}

/** The mail the arguments make, its pictures read beside the attachments in `files`; or why it cannot go. */
export async function contentOf(
  args: Args,
  written: Written,
  files: OutgoingFile[] = [],
): Promise<MailContent | string> {
  const given = args["inline_images"] ?? [];
  if (!Array.isArray(given)) return "Not done: inline_images must be a list of { name, path }.";
  let left = files.reduce((rest, each) => rest - each.bytes.length, MAX_FILE_BYTES);
  const images: ImageFile[] = [];
  for (const each of given) {
    const image = await readImage(record(each), left);
    if (typeof image === "string") return image;
    left -= image.bytes.length;
    images.push(image);
  }
  return mailOf(written.body, written.html, images);
}

/** What a mail carries: its content, and the files attached to it. */
export type Carried = { content: MailContent; files: OutgoingFile[] };

/** The `attachments` and the mail itself, read from disk; or why it cannot go. */
export async function carriedOf(args: Args, written: Written): Promise<Carried | string> {
  const files = await readFiles(list(args["attachments"]));
  if (typeof files === "string") return files;
  const content = await contentOf(args, written, files);
  return typeof content === "string" ? content : { content, files };
}
