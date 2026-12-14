/**
 * What the board remembers between runs, in prifly's database (`api.state`):
 * which mail each session is about, and when the reader last opened the board.
 */

import type { ExtensionApi, ExtensionSession } from "@prifly/extension-api";
import { record, text } from "./model";

/**
 * A mail a session is linked to, by its conversation: a message gets a new id
 * when it moves, the conversation keeps its own. The subject and sender are
 * kept with it, so its chip can be drawn before Graph has answered, or when it
 * cannot.
 */
export type MailLink = { account: string; conversation: string; subject: string; from: string };

/** Which mail, without its words. */
export type MailRef = { account: string; conversation: string };

export type MailState = {
  /** By session id: its mails, oldest link first. */
  links: Record<string, MailLink[]>;
  /**
   * By session id: the mails (as `unlinkedKey` writes them) that session is
   * not to be suggested for again, because the reader said no to it or
   * unlinked the pair by hand. Linking the pair again clears it.
   */
  unlinked: Record<string, string[]>;
  /** When the board was last opened, in epoch ms: unread mail after it lights the button. */
  openedAt: number;
};

const DOC = "mail-board";

/** A mail's key on the board and on a chip: its account and conversation. */
export const mailKey = (account: string, conversation: string): string =>
  `${account}/${conversation}`;

/** Split at the first slash: an account has none. */
export function parseKey(key: string): MailRef {
  const at = key.indexOf("/");
  return { account: key.slice(0, Math.max(0, at)), conversation: key.slice(at + 1) };
}

/** The state a stored document holds; what is missing or does not read is empty. */
export function parseState(value: unknown): MailState {
  const raw = record(value);
  const links: MailState["links"] = {};
  for (const [session, given] of Object.entries(record(raw["links"]))) {
    const mails = (Array.isArray(given) ? given : [])
      .map(record)
      .map((each) => ({
        account: text(each["account"]),
        conversation: text(each["conversation"]),
        subject: text(each["subject"]),
        from: text(each["from"]),
      }))
      .filter((each) => each.account !== "" && each.conversation !== "");
    if (mails.length > 0) links[session] = mails;
  }
  const openedAt = raw["openedAt"];
  return {
    links,
    unlinked: parseUnlinked(raw["unlinked"]),
    openedAt: typeof openedAt === "number" ? openedAt : 0,
  };
}

/** The pairs a stored document says were refused; a document from before this field has none. */
function parseUnlinked(value: unknown): MailState["unlinked"] {
  const out: MailState["unlinked"] = {};
  for (const [session, given] of Object.entries(record(value))) {
    const keys = [
      ...new Set((Array.isArray(given) ? given : []).map(text).filter((key) => key !== "")),
    ];
    if (keys.length > 0) out[session] = keys;
  }
  return out;
}

const sameMail = (one: MailRef, other: MailRef): boolean =>
  one.conversation === other.conversation &&
  one.account.toLowerCase() === other.account.toLowerCase();

/**
 * A mail as `unlinked` holds it: the account does not tell two spellings
 * apart, and the conversation id may hold a slash or an equals sign.
 */
const unlinkedKey = (mail: MailRef): string =>
  mailKey(mail.account.toLowerCase(), mail.conversation);

/** Whether the reader said this session is not this mail's. */
export const isUnlinked = (state: MailState, session: string, mail: MailRef): boolean =>
  state.unlinked[session]?.includes(unlinkedKey(mail)) === true;

/** Remembers that this session is not this mail's, so no search suggests it for it again. */
export function rejectSession(state: MailState, session: string, mail: MailRef): void {
  if (isUnlinked(state, session, mail)) return;
  state.unlinked[session] = [...(state.unlinked[session] ?? []), unlinkedKey(mail)];
}

function forgetUnlinked(state: MailState, session: string, mail: MailRef): void {
  const rest = (state.unlinked[session] ?? []).filter((key) => key !== unlinkedKey(mail));
  if (rest.length === 0) delete state.unlinked[session];
  else state.unlinked[session] = rest;
}

/**
 * The mail added to the session's, once; linking it again refreshes its
 * subject and sender. A refusal of the pair is lifted: the reader linked it.
 */
export function addLink(state: MailState, session: string, link: MailLink): void {
  forgetUnlinked(state, session, link);
  const kept = state.links[session] ?? [];
  state.links[session] = kept.some((each) => sameMail(each, link))
    ? kept.map((each) => (sameMail(each, link) ? link : each))
    : [...kept, link];
}

/**
 * The mail taken off the session, and remembered as taken off by hand; a
 * session left with none is forgotten.
 */
export function removeLink(state: MailState, session: string, mail: MailRef): void {
  rejectSession(state, session, mail);
  const kept = (state.links[session] ?? []).filter((each) => !sameMail(each, mail));
  if (kept.length === 0) delete state.links[session];
  else state.links[session] = kept;
}

/** Whether this prifly keeps extension state; without it there is no board and no chip. */
export const canRemember = (api: ExtensionApi): boolean =>
  api.state !== undefined && (api.features?.includes("state") ?? false);

export async function readState(api: ExtensionApi): Promise<MailState> {
  return parseState(await api.state?.get(DOC));
}

/** Changes the stored document inside `update`, so two changes at once both hold. */
export async function changeState(
  api: ExtensionApi,
  change: (state: MailState) => void,
): Promise<MailState> {
  if (api.state === undefined) throw new Error("This prifly keeps no extension state: update it.");
  const kept = await api.state.update<unknown>(DOC, (current) => {
    const next = parseState(current);
    change(next);
    return next;
  });
  return parseState(kept);
}

/** The session with this id; null when prifly does not know it. */
export function sessionOf(api: ExtensionApi, id: string): ExtensionSession | null {
  if (api.features?.includes("session-lookup")) return api.session(id);
  return api.sessions().find((each) => each.id === id) ?? null;
}

/** The sessions linked to this mail. */
export function sessionsOf(api: ExtensionApi, state: MailState, key: string): ExtensionSession[] {
  const mail = parseKey(key);
  return Object.entries(state.links)
    .filter(([, links]) => links.some((each) => sameMail(each, mail)))
    .flatMap(([id]) => sessionOf(api, id) ?? []);
}

export const sessionName = (api: ExtensionApi, id: string): string =>
  sessionOf(api, id)?.title || id.slice(0, 8);
