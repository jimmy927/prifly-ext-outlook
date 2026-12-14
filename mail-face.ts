/**
 * A conversation as the board and a session's chip show it: who, what, when,
 * and whether it is unread or flagged. Made from its messages without their
 * text.
 */

import { failureText } from "./auth";
import type { GraphContext, GraphResult } from "./graph";
import {
  conversationHeads,
  isLive,
  type MailFolders,
  mailFolders,
  type ThreadMail,
} from "./mail-read";
import type { Person } from "./model";

export type MailFace = {
  conversation: string;
  subject: string;
  /** Who wrote last, the reader's own answers apart: a name, else the address. */
  from: string;
  /** When the last message came, in epoch ms. */
  at: number;
  /** When the newest unread message came, in epoch ms; 0 when there is none. */
  newAt: number;
  messages: number;
  files: number;
  unread: boolean;
  flagged: boolean;
  inbox: boolean;
  /** The last message in Outlook on the web. */
  url: string;
};

/** The messages of a conversation that count; all but the drafts when every one is deleted. */
export function shownMails(mails: ThreadMail[], folders: MailFolders): ThreadMail[] {
  const live = mails.filter((each) => isLive(each, folders));
  return live.length > 0 ? live : mails.filter((each) => !each.isDraft);
}

export const nameOf = (person: Person): string => person.name || person.address;

/** Whether the reader wrote it: it is in Sent Items or from their own address. */
export const isOwn = (mail: ThreadMail, folders: MailFolders, account: string): boolean =>
  mail.folder === folders.sent || mail.from.address.toLowerCase() === account.toLowerCase();

/** The face of a conversation from its messages, oldest first; null when none is left. */
export function mailFace(
  mails: ThreadMail[],
  folders: MailFolders,
  account: string,
): MailFace | null {
  const shown = shownMails(mails, folders);
  const [first] = shown;
  const last = shown.at(-1);
  if (first === undefined || last === undefined) return null;
  const live = shown.filter((each) => isLive(each, folders));
  const unread = live.filter((each) => !each.isRead);
  const writer = shown.findLast((each) => !isOwn(each, folders, account)) ?? last;
  return {
    conversation: last.conversationId,
    subject: first.subject.trim() || "(no subject)",
    from: nameOf(writer.from) || "(unknown sender)",
    at: Date.parse(last.received) || 0,
    newAt: Math.max(0, ...unread.map((each) => Date.parse(each.received) || 0)),
    messages: shown.length,
    files: shown.reduce((sum, each) => sum + each.files.filter((f) => !f.isInline).length, 0),
    unread: unread.length > 0,
    flagged: live.some((each) => each.flag.status === "flagged"),
    inbox: shown.some((each) => each.folder === folders.inbox),
    url: last.webLink,
  };
}

/** The value, or a throw with the sentence for the reader, which prifly shows. */
export function done<T>(got: GraphResult<T>, account: string): T {
  if (!got.ok) throw new Error(failureText(got.failure, account));
  return got.value;
}

export const GONE = "That mail is no longer in Outlook.";

/** A conversation's messages without their text, read now, with its face; throws when it cannot. */
export async function readNow(graph: GraphContext, account: string, conversation: string) {
  const folders = done(await mailFolders(graph), account);
  const mails = done(await conversationHeads(graph, conversation), account);
  const face = mailFace(mails, folders, account);
  if (face === null) throw new Error(GONE);
  return { mails, folders, face };
}

export function short(text: string, max: number): string {
  return text.length <= max ? text : `${text.slice(0, max - 1)}…`;
}

/** "09:43" today, "Yesterday", "11 Dec", and with the year when it is another one. */
export function mailTime(at: number, now: number = Date.now()): string {
  const then = new Date(at);
  const today = new Date(now);
  if (then.toDateString() === today.toDateString()) {
    const two = (value: number) => String(value).padStart(2, "0");
    return `${two(then.getHours())}:${two(then.getMinutes())}`;
  }
  const yesterday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1);
  if (then.toDateString() === yesterday.toDateString()) return "Yesterday";
  const day = `${then.getDate()} ${then.toLocaleString("en", { month: "short" })}`;
  return then.getFullYear() === today.getFullYear() ? day : `${day} ${then.getFullYear()}`;
}
