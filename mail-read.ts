/**
 * What the board reads from Graph: which conversations are unread or flagged,
 * the messages of a conversation, and a mark that tells whether anything in
 * the mailbox changed. Lists carry no bodies.
 *
 * Microsoft documents that a filtered list can be sorted only by what its
 * filter starts with, so those filters start with `receivedDateTime` (the
 * mailbox below did not insist). Checked read-only against a real mailbox:
 * - one filter takes several `conversationId eq` joined by `or`, but no
 *   `$orderby`, and a malformed id makes the whole request a 400;
 * - `$expand=attachments` with a `$select` works on a list;
 * - marking a mail as read does not seem to move its `lastModifiedDateTime`,
 *   so the mark also counts the unread mail.
 */

import { type GraphContext, type GraphResult, query, sendJson } from "./graph";
import {
  type Attachment,
  type Json,
  type Mail,
  oldestFirst,
  record,
  text,
  toAttachment,
  toMail,
} from "./model";

/** A message with its folder and files; `own` is its text without the mail it quotes. */
export type ThreadMail = Mail & { folder: string; files: Attachment[]; own: string };

/** The ids of the folders the board treats apart. */
export type MailFolders = { inbox: string; sent: string; deleted: string; junk: string };

/** The conversations of a column, newest first; `more` when the mailbox has others. */
export type Found = { conversations: string[]; more: boolean };

const PAGE = 100;
const MOST_PAGES = 10;

/** Conversations asked for in one request, and requests at once: Graph takes 4 per mailbox. */
const CONVERSATIONS_AT_ONCE = 10;
const REQUESTS_AT_ONCE = 3;

/** Matches everything: the start a filter needs for its list to be sorted by `receivedDateTime`. */
const ANY_TIME = "receivedDateTime ge 1900-01-01T00:00:00Z";

const FACE_SELECT =
  "id,conversationId,subject,from,receivedDateTime,isRead,isDraft,hasAttachments,webLink,flag,parentFolderId";
const WHOLE_SELECT = `${FACE_SELECT},toRecipients,ccRecipients,body,uniqueBody`;
const FILES = "attachments($select=id,name,contentType,size,isInline)";

const rowsOf = (page: Json): Json[] => {
  const rows = page["value"];
  return Array.isArray(rows) ? rows.map(record) : [];
};

/**
 * Reads a list page by page until `take` says it has enough or it ends.
 * Answers whether there was more to read.
 */
async function eachPage(
  ctx: GraphContext,
  first: string,
  take: (rows: Json[]) => boolean,
  most: number,
): Promise<GraphResult<boolean>> {
  let next = first;
  for (let page = 0; page < most && next !== ""; page++) {
    const got = await sendJson(ctx, next);
    if (!got.ok) return got;
    if (take(rowsOf(got.value))) return { ok: true, value: true };
    next = text(got.value["@odata.nextLink"]);
  }
  return { ok: true, value: next !== "" };
}

export async function mailFolders(ctx: GraphContext): Promise<GraphResult<MailFolders>> {
  const ids: string[] = [];
  for (const name of ["inbox", "sentitems", "deleteditems", "junkemail"]) {
    const got = await sendJson(ctx, `/me/mailFolders/${name}?${query({ $select: "id" })}`);
    if (!got.ok) return got;
    ids.push(text(got.value["id"]));
  }
  const [inbox = "", sent = "", deleted = "", junk = ""] = ids;
  return { ok: true, value: { inbox, sent, deleted, junk } };
}

/** Whether a message counts: a draft, and mail in Deleted Items or Junk, does not. */
export const isLive = (mail: { isDraft: boolean; folder: string }, folders: MailFolders): boolean =>
  !mail.isDraft && mail.folder !== folders.deleted && mail.folder !== folders.junk;

/**
 * The newest conversations with a message that `filter` matches: up to `max`
 * besides the ones in `apart`, which are listed too.
 */
async function newest(
  ctx: GraphContext,
  path: string,
  filter: string,
  options: { max: number; apart: Set<string>; folders: MailFolders },
): Promise<GraphResult<Found>> {
  const found = new Set<string>();
  let own = 0;
  const take = (rows: Json[]): boolean => {
    for (const row of rows) {
      const conversation = text(row["conversationId"]);
      const mail = { isDraft: row["isDraft"] === true, folder: text(row["parentFolderId"]) };
      if (conversation === "" || found.has(conversation) || !isLive(mail, options.folders)) {
        continue;
      }
      if (!options.apart.has(conversation) && own++ >= options.max) return true;
      found.add(conversation);
    }
    return false;
  };
  const first = `${path}?${query({
    $filter: `${ANY_TIME} and ${filter}`,
    $orderby: "receivedDateTime desc",
    $top: PAGE,
    $select: "conversationId,receivedDateTime,isDraft,parentFolderId",
  })}`;
  const more = await eachPage(ctx, first, take, MOST_PAGES);
  return more.ok ? { ok: true, value: { conversations: [...found], more: more.value } } : more;
}

/** Flagged mail in any folder. */
export const flaggedConversations = (ctx: GraphContext, folders: MailFolders, max: number) =>
  newest(ctx, "/me/messages", "flag/flagStatus eq 'flagged'", { max, apart: new Set(), folders });

/** Unread mail in the inbox: `max` conversations besides the flagged ones in `apart`. */
export const unreadConversations = (
  ctx: GraphContext,
  folders: MailFolders,
  max: number,
  apart: Set<string>,
) => newest(ctx, "/me/mailFolders/inbox/messages", "isRead eq false", { max, apart, folders });

/** The mail's own words, as Graph cut them from what it quotes; null when Graph did not say. */
function ownText(row: Json): string | null {
  const unique = record(row["uniqueBody"])["content"];
  return typeof unique === "string" ? unique : null;
}

function threadMail(row: Json): ThreadMail {
  const mail = toMail(row);
  const files = row["attachments"];
  return {
    ...mail,
    folder: text(row["parentFolderId"]),
    files: Array.isArray(files) ? files.map(toAttachment) : [],
    own: ownText(row) ?? mail.body,
  };
}

async function messagesOf(
  ctx: GraphContext,
  conversations: string[],
  select: string,
): Promise<GraphResult<ThreadMail[]>> {
  const mails: ThreadMail[] = [];
  const filter = conversations
    .map((each) => `conversationId eq '${each.replace(/'/g, "''")}'`)
    .join(" or ");
  const first = `/me/messages?${query({ $filter: filter, $top: PAGE, $select: select, $expand: FILES })}`;
  const read = await eachPage(
    ctx,
    first,
    (rows) => {
      mails.push(...rows.map(threadMail));
      return false;
    },
    2 * MOST_PAGES,
  );
  return read.ok ? { ok: true, value: mails } : read;
}

/** A conversation's messages without their text, oldest first. */
export async function conversationHeads(
  ctx: GraphContext,
  conversation: string,
): Promise<GraphResult<ThreadMail[]>> {
  const got = await messagesOf(ctx, [conversation], FACE_SELECT);
  return got.ok ? { ok: true, value: oldestFirst(got.value) as ThreadMail[] } : got;
}

/** A conversation read whole, oldest first. */
export async function conversationWhole(
  ctx: GraphContext,
  conversation: string,
): Promise<GraphResult<ThreadMail[]>> {
  const got = await messagesOf(ctx, [conversation], WHOLE_SELECT);
  return got.ok ? { ok: true, value: oldestFirst(got.value) as ThreadMail[] } : got;
}

/** One message read whole, without its files. */
export async function messageWhole(
  ctx: GraphContext,
  messageId: string,
): Promise<GraphResult<ThreadMail>> {
  const path = `/me/messages/${encodeURIComponent(messageId)}?${query({ $select: WHOLE_SELECT })}`;
  const got = await sendJson(ctx, path);
  return got.ok ? { ok: true, value: threadMail(got.value) } : got;
}

/** The messages of many conversations without their text, by conversation, oldest first. */
export async function manyConversations(
  ctx: GraphContext,
  conversations: string[],
): Promise<GraphResult<Map<string, ThreadMail[]>>> {
  const chunks: string[][] = [];
  for (let at = 0; at < conversations.length; at += CONVERSATIONS_AT_ONCE) {
    chunks.push(conversations.slice(at, at + CONVERSATIONS_AT_ONCE));
  }
  const all: ThreadMail[] = [];
  for (let at = 0; at < chunks.length; at += REQUESTS_AT_ONCE) {
    const some = chunks.slice(at, at + REQUESTS_AT_ONCE);
    for (const got of await Promise.all(some.map((ids) => messagesOf(ctx, ids, FACE_SELECT)))) {
      if (!got.ok) return got;
      all.push(...got.value);
    }
  }
  const byConversation = new Map<string, ThreadMail[]>();
  for (const mail of oldestFirst(all) as ThreadMail[]) {
    byConversation.set(mail.conversationId, [
      ...(byConversation.get(mail.conversationId) ?? []),
      mail,
    ]);
  }
  return { ok: true, value: byConversation };
}

/**
 * A text that differs once a mail came, moved, was flagged or was deleted (the
 * message changed last, and how many there are) or read (how many are unread).
 * One mail read and another marked unread between two looks leaves it the same.
 */
export async function mailboxMark(ctx: GraphContext): Promise<GraphResult<string>> {
  const [changed, unread] = await Promise.all([
    sendJson(
      ctx,
      `/me/messages?${query({ $orderby: "lastModifiedDateTime desc", $count: "true", $top: 1, $select: "lastModifiedDateTime" })}`,
    ),
    sendJson(
      ctx,
      `/me/messages?${query({ $filter: "isRead eq false", $count: "true", $top: 1, $select: "id" })}`,
    ),
  ]);
  if (!changed.ok) return changed;
  if (!unread.ok) return unread;
  const [last = {}] = rowsOf(changed.value);
  const mark = [
    last["id"],
    last["@odata.etag"],
    last["lastModifiedDateTime"],
    changed.value["@odata.count"],
    unread.value["@odata.count"],
  ];
  return { ok: true, value: JSON.stringify(mark) };
}
