/**
 * What a model is told of a conversation: its newest messages as plain text,
 * with no attachments. Read with a GET, which does not mark anything as read.
 * Nothing here is logged: it is mail text.
 */

import type { GraphContext } from "./graph";
import { done, isOwn, type MailFace, mailFace, nameOf } from "./mail-face";
import {
  conversationWhole,
  isLive,
  type MailFolders,
  mailFolders,
  type ThreadMail,
} from "./mail-read";

/** The newest messages one mail sends. */
export const NEWEST_MESSAGES = 4;
/** The most characters of one message. */
export const MESSAGE_CHARS = 1500;
/** The most characters of a name that goes with a message. */
const NAME_CHARS = 100;

/** One message as the model reads it. */
export type AskMessage = { by: string; at: string; text: string };

/** The text cut to `max` characters, never in the middle of one. */
export const cut = (text: string, max: number): string => Array.from(text).slice(0, max).join("");

/** The newest live messages, oldest first; the reader's own as "the reader". */
export function askMessages(
  mails: readonly ThreadMail[],
  folders: MailFolders,
  account: string,
): AskMessage[] {
  return mails
    .filter((each) => isLive(each, folders))
    .slice(-NEWEST_MESSAGES)
    .map((each) => ({
      by: isOwn(each, folders, account) ? "the reader" : cut(nameOf(each.from), NAME_CHARS),
      at: Number.isNaN(Date.parse(each.received)) ? "" : new Date(each.received).toISOString(),
      // The mail's own words: what it quotes of the ones before is in the messages before it.
      text: cut(each.own.trim(), MESSAGE_CHARS),
    }));
}

/**
 * The conversation's face and newest messages; null when Graph will not say.
 * The text is Graph's plain text (`graph.ts` asks for it on every request).
 */
export async function readConversationText(
  graph: GraphContext,
  account: string,
  conversation: string,
): Promise<{ face: MailFace | null; messages: AskMessage[] } | null> {
  try {
    const folders = done(await mailFolders(graph), account);
    const mails = done(await conversationWhole(graph, conversation), account);
    return {
      face: mailFace(mails, folders, account),
      messages: askMessages(mails, folders, account),
    };
  } catch {
    return null;
  }
}
