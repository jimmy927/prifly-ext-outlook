/**
 * The menu of a mail, on the board and on a session's chip: flag, read,
 * archive, link and unlink. The reader chose the item, so it is done at once
 * with no confirm card; only a session's own changes wait for one.
 */

import type { ActionPicked, DecorationAction } from "@prifly/extension-api";
import { resolveAccess } from "./auth";
import { ACCEPT_PREFIX, FIND_ID, OPEN_PREFIX, REJECT_PREFIX } from "./find-ids";
import { canOpen, FIND_OLD, SESSION_GONE } from "./find-session";
import { type GraphContext, moveMessage, patchMessage } from "./graph";
import { done, type MailFace, readNow, short } from "./mail-face";
import { isLive, type MailFolders, type ThreadMail } from "./mail-read";
import { addLink, parseKey, rejectSession, removeLink, sessionName, sessionOf } from "./mail-state";
import type { MailWorld } from "./mail-world";

const UNLINK = "unlink:";

/** Items that do not apply now are greyed out, so the menu keeps its shape. */
function outlookActions(face: MailFace | undefined): DecorationAction[] {
  return [
    face?.flagged
      ? { id: "unflag", label: "Remove the flag" }
      : { id: "flag", label: "Flag", disabled: face === undefined },
    { id: "read", label: "Mark as read", disabled: face?.unread !== true },
    { id: "archive", label: "Archive in Outlook", disabled: face?.inbox !== true },
  ];
}

/**
 * The menu of a mail on the board. `search` is "Find its session" for a mail
 * no session is on, which stands above "Link to session…"; once the mail asks
 * about a session it found, opening that one and the two answers come first
 * instead.
 */
export function cardActions(face: MailFace, search: DecorationAction[] = []): DecorationAction[] {
  const link: DecorationAction = { id: "link", label: "Link to session…", pick: "session" };
  const asks = search.some((row) => row.id.startsWith(ACCEPT_PREFIX));
  return asks
    ? [...search, ...outlookActions(face), link]
    : [...outlookActions(face), ...search, link];
}

export const chipActions = (face: MailFace | undefined, sessionId: string): DecorationAction[] => [
  ...outlookActions(face),
  { id: `${UNLINK}${sessionId}`, label: "Unlink from this session" },
];

type Change = {
  /** The messages it changes: Outlook flags, reads and files one message, never a conversation. */
  of: (mails: ThreadMail[], folders: MailFolders) => ThreadMail[];
  apply: (graph: GraphContext, mail: ThreadMail) => ReturnType<typeof patchMessage>;
  said: (name: string) => string;
};

const flag = (status: string) => ({ flag: { flagStatus: status } });

/** A new flag goes on the last message, and removing takes every one. */
const CHANGES: Record<string, Change> = {
  flag: {
    of: (mails) => mails.slice(-1),
    apply: (graph, mail) => patchMessage(graph, mail.id, flag("flagged")),
    said: (name) => `Flagged ${name}.`,
  },
  unflag: {
    of: (mails) => mails.filter((mail) => mail.flag.status === "flagged"),
    apply: (graph, mail) => patchMessage(graph, mail.id, flag("notFlagged")),
    said: (name) => `Removed the flag from ${name}.`,
  },
  read: {
    of: (mails) => mails.filter((mail) => !mail.isRead),
    apply: (graph, mail) => patchMessage(graph, mail.id, { isRead: true }),
    said: (name) => `Marked ${name} as read.`,
  },
  archive: {
    // Sent mail and mail the reader filed elsewhere stay where they are.
    of: (mails, folders) => mails.filter((mail) => mail.folder === folders.inbox),
    apply: (graph, mail) => moveMessage(graph, mail.id, "archive"),
    said: (name) => `Archived ${name}.`,
  },
};

/** Graph for changing mail; the reader clicked, so a missing approval may open the browser. */
async function writer(world: MailWorld, account: string): Promise<GraphContext> {
  const access = await resolveAccess(world.api.connections, {
    account,
    scopes: ["Mail.ReadWrite"],
    ...(world.deps.wait === undefined ? {} : { wait: world.deps.wait }),
  });
  if (!access.ok) throw new Error(access.problem.text);
  return access.ctx;
}

async function changeMail(world: MailWorld, key: string, change: Change): Promise<string> {
  const { account, conversation } = parseKey(key);
  const graph = await writer(world, account);
  // Read afresh: a reply may have come since the board was drawn, and a moved message has a new id.
  const { mails, folders, face } = await readNow(graph, account, conversation);
  const live = mails.filter((mail) => isLive(mail, folders));
  const name = `“${short(face.subject, 60)}”`;
  const targets = change.of(live, folders);
  try {
    for (const mail of targets) done(await change.apply(graph, mail), account);
  } finally {
    // Also after a failure: some of the messages may have changed.
    await world.refresh(true);
  }
  return targets.length === 0
    ? `Nothing left to change in ${name}: it was changed in Outlook.`
    : change.said(name);
}

/** Links the mail to the session, as the reader's pick and a found session's "Link to" both do. */
async function linkSession(world: MailWorld, key: string, session: string): Promise<string> {
  const { account, conversation } = parseKey(key);
  const { face } = await readNow(world.graphOf(account), account, conversation);
  await world.change((state) => addLink(state, session, world.linkTo(key, face)));
  // The chip's colour and counts come with the conversation, if the board did not have it.
  void world.refresh();
  return `Linked to ${sessionName(world.api, session)}.`;
}

/**
 * Throws when prifly no longer has a suggested session. The question ends,
 * so the mail goes back to offering a search.
 */
function liveSession(world: MailWorld, key: string, session: string): void {
  if (sessionOf(world.api, session) !== null) return;
  world.finder?.gone(key, session);
  throw new Error(SESSION_GONE);
}

/**
 * The suggested session shown, so the reader can tell whether it is the
 * mail's. Nothing is linked and the mail keeps asking. prifly leaves the
 * board open on top of the session, so the answer says how to see it. It
 * allows this only within the reader's click: nothing here, nor before this
 * is called, may be awaited.
 */
function openFound(world: MailWorld, key: string, session: string): string {
  const { api } = world;
  if (!canOpen(api)) throw new Error("This prifly cannot open a session from here yet: update it.");
  liveSession(world, key, session);
  api.openSession?.(session);
  api.log("find_session_opened", { session: session.slice(0, 8) });
  return `“${sessionName(api, session)}” is open behind the board: press Escape to see it.`;
}

/** A suggested session that is not the mail's: remembered, so no search suggests it for this mail again. */
async function reject(world: MailWorld, key: string, session: string): Promise<string> {
  await world.change((state) => rejectSession(state, session, parseKey(key)));
  world.finder?.clear(key);
  world.api.log("find_session_rejected", { session: session.slice(0, 8) });
  const subject = short(world.face(key)?.subject ?? "this mail", 60);
  return `“${sessionName(world.api, session)}” will not be suggested for “${subject}” again.`;
}

/** Carries out a menu item, and answers what to tell the reader; a throw is shown as the failure. */
export async function runAction(
  world: MailWorld,
  key: string,
  id: string,
  picked?: ActionPicked,
): Promise<string> {
  if (id.startsWith(UNLINK)) {
    const session = id.slice(UNLINK.length);
    await world.change((state) => removeLink(state, session, parseKey(key)));
    return `Unlinked the mail from ${sessionName(world.api, session)}.`;
  }
  // Nothing may be awaited before `openFound`: prifly allows `openSession` only in the click itself.
  if (id.startsWith(OPEN_PREFIX)) return openFound(world, key, id.slice(OPEN_PREFIX.length));
  if (id === FIND_ID) {
    if (world.finder === null) throw new Error(FIND_OLD);
    return world.finder.start(key);
  }
  if (id.startsWith(REJECT_PREFIX)) return await reject(world, key, id.slice(REJECT_PREFIX.length));
  if (id === "link" || id.startsWith(ACCEPT_PREFIX)) {
    const session = id === "link" ? picked?.sessionId : id.slice(ACCEPT_PREFIX.length);
    if (session === undefined) throw new Error("This prifly cannot pick a session yet: update it.");
    if (id !== "link") liveSession(world, key, session);
    return await linkSession(world, key, session);
  }
  const change = CHANGES[id];
  if (change === undefined) throw new Error(`Nothing to do for ${id}`);
  return await changeMail(world, key, change);
}
