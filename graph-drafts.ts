/**
 * The Graph calls that write mail: a new one sent or saved, and the draft of
 * an answer made, filled and sent. Plain functions over graph.ts; the tools
 * ask the reader on a card before they call any of them.
 */

import {
  type GraphContext,
  type GraphResult,
  patchMessage,
  query,
  send,
  sendJson,
  sendNoContent,
} from "./graph";
import { type InlineImage, type MailContent, textToHtml } from "./mail-html";
import { type Attachment, type Json, type Mail, record, text, toAttachment, toMail } from "./model";

const id = encodeURIComponent;

/** A recipient as Graph writes one. */
function recipient(address: string): Json {
  return { emailAddress: { address } };
}

/** A file to attach, read from disk already. */
export type OutgoingFile = { name: string; contentType: string; bytes: Uint8Array };

function fileAttachment(file: OutgoingFile): Json {
  return {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: file.name,
    contentType: file.contentType,
    contentBytes: Buffer.from(file.bytes).toString("base64"),
  };
}

/** A picture in the text: an attachment the HTML names by its content id. */
const inlineAttachment = (image: InlineImage): Json => ({
  ...fileAttachment({ name: image.filename, contentType: image.mimeType, bytes: image.bytes }),
  isInline: true,
  contentId: image.id,
});

export type NewMail = {
  to: string[];
  cc: string[];
  bcc: string[];
  subject: string;
  content: MailContent;
  files: OutgoingFile[];
};

const messageJson = ({ content, ...mail }: NewMail): Json => ({
  subject: mail.subject,
  body:
    content.html === undefined
      ? { contentType: "Text", content: content.text }
      : { contentType: "HTML", content: content.html },
  toRecipients: mail.to.map(recipient),
  ccRecipients: mail.cc.map(recipient),
  bccRecipients: mail.bcc.map(recipient),
  attachments: [...mail.files.map(fileAttachment), ...content.images.map(inlineAttachment)],
});

/** Sends a new mail at once (`sendMail`), saved to Sent Items. */
export function sendMail(ctx: GraphContext, mail: NewMail): Promise<GraphResult<null>> {
  return sendNoContent(ctx, "/me/sendMail", { message: messageJson(mail), saveToSentItems: true });
}

/** Saves a new mail in Drafts (`POST /me/messages`); nothing is sent. */
export async function saveMail(ctx: GraphContext, mail: NewMail): Promise<GraphResult<Mail>> {
  const body = JSON.stringify(messageJson(mail));
  const answer = await sendJson(ctx, "/me/messages", { method: "POST", body });
  return answer.ok ? { ok: true, value: toMail(answer.value) } : answer;
}

export type ReplyKind = "reply" | "replyAll" | "forward";

const CREATE_ACTION: Record<ReplyKind, string> = {
  reply: "createReply",
  replyAll: "createReplyAll",
  forward: "createForward",
};

/**
 * A threaded draft in Drafts, `comment` above the quoted mail: a reply, a
 * reply to all, or a forward to `to`. A comment is plain text; null leaves it
 * out, for a draft whose HTML is put in after. Nothing is sent until `sendDraft`.
 */
export async function createDraft(
  ctx: GraphContext,
  messageId: string,
  kind: ReplyKind,
  comment: string | null,
  to: string[] = [],
): Promise<GraphResult<Mail>> {
  const body = {
    ...(comment === null ? {} : { comment }),
    ...(kind === "forward" ? { toRecipients: to.map(recipient) } : {}),
  };
  const answer = await sendJson(ctx, `/me/messages/${id(messageId)}/${CREATE_ACTION[kind]}`, {
    method: "POST",
    body: JSON.stringify(body),
  });
  return answer.ok ? { ok: true, value: toMail(answer.value) } : answer;
}

/**
 * A draft's body as HTML, whole. Asked for as HTML: the text every other call
 * asks for would lose the quoted mail's look when it is written back. A body
 * Graph still gives as text is made HTML that reads the same.
 */
export async function draftHtml(ctx: GraphContext, draftId: string): Promise<GraphResult<string>> {
  const answer = await sendJson(ctx, `/me/messages/${id(draftId)}?${query({ $select: "body" })}`, {
    headers: { Prefer: 'outlook.body-content-type="html"' },
  });
  if (!answer.ok) return answer;
  const { contentType, content } = record(answer.value["body"]);
  if (typeof content !== "string") {
    const message = "Graph gave the draft without its body.";
    return { ok: false, failure: { kind: "http", status: 200, message } };
  }
  const isHtml = text(contentType).toLowerCase() === "html";
  return { ok: true, value: isHtml ? content : textToHtml(content) };
}

/** Adds a file (up to 3 MB) to a draft. */
export function addAttachment(
  ctx: GraphContext,
  draftId: string,
  file: OutgoingFile,
): Promise<GraphResult<null>> {
  return attach(ctx, draftId, fileAttachment(file));
}

/** Adds a picture its HTML shows to a draft. */
export function addPicture(
  ctx: GraphContext,
  draftId: string,
  image: InlineImage,
): Promise<GraphResult<null>> {
  return attach(ctx, draftId, inlineAttachment(image));
}

const attach = (ctx: GraphContext, draftId: string, attachment: Json) =>
  sendNoContent(ctx, `/me/messages/${id(draftId)}/attachments`, attachment);

/** A file on a draft, with the content id its HTML shows it by ("" for none). */
export type DraftFile = Attachment & { contentId: string };

/**
 * Every file on a draft, the pictures in its text included. The content id is
 * a file attachment's own property, so it is selected through that type; a
 * Graph that refuses that (400) is asked for the whole attachments instead.
 */
export async function draftFiles(
  ctx: GraphContext,
  draftId: string,
): Promise<GraphResult<DraftFile[]>> {
  const path = `/me/messages/${id(draftId)}/attachments`;
  const $select = "id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId";
  let answer = await sendJson(ctx, `${path}?${query({ $select })}`);
  if (!answer.ok && answer.failure.kind === "http" && answer.failure.status === 400) {
    answer = await sendJson(ctx, path);
  }
  if (!answer.ok) return answer;
  const rows = answer.value["value"];
  const files = (Array.isArray(rows) ? rows : []).map((row) => ({
    ...toAttachment(row),
    // The HTML names it without the angle brackets a content id may come with.
    contentId: text(record(row)["contentId"]).replace(/^<|>$/g, ""),
  }));
  return { ok: true, value: files };
}

/** Takes a file off a draft. */
export async function removeAttachment(
  ctx: GraphContext,
  draftId: string,
  attachmentId: string,
): Promise<GraphResult<null>> {
  const path = `/me/messages/${id(draftId)}/attachments/${id(attachmentId)}`;
  const sent = await send(ctx, path, { method: "DELETE" });
  return sent.ok ? { ok: true, value: null } : sent;
}

/** Sends a draft. */
export function sendDraft(ctx: GraphContext, draftId: string): Promise<GraphResult<null>> {
  return sendNoContent(ctx, `/me/messages/${id(draftId)}/send`, {});
}

/** Replaces a draft's whole body with text or HTML, and its subject when one is given. */
export function updateDraft(
  ctx: GraphContext,
  draftId: string,
  written: { text: string } | { html: string },
  subject?: string,
): Promise<GraphResult<Mail>> {
  const body =
    "html" in written
      ? { contentType: "html", content: written.html }
      : { contentType: "text", content: written.text };
  return patchMessage(ctx, draftId, subject === undefined ? { body } : { subject, body });
}
