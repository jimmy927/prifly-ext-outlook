/**
 * The menu of a mail, on the board and on a session's chip: flag, read,
 * archive, link and unlink. The reader chose the item, so it is done at once
 * with no confirm card; only a session's own changes wait for one.
 */

import type { ActionPicked, DecorationAction } from "@prifly/extension-api";
import { resolveAccess } from "./auth";
import { type GraphContext, moveMessage, patchMessage } from "./graph";
import { done, type MailFace, readNow, short } from "./mail-face";
import { isLive, type MailFolders, type ThreadMail } from "./mail-read";
import { addLink, parseKey, removeLink, sessionName } from "./mail-state";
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

export const cardActions = (face: MailFace): DecorationAction[] => [
  ...outlookActions(face),
  { id: "link", label: "Link to session…", pick: "session" },
];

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
  if (id === "link") {
    if (picked === undefined) throw new Error("This prifly cannot pick a session yet: update it.");
    const { account, conversation } = parseKey(key);
    const { face } = await readNow(world.graphOf(account), account, conversation);
    await world.change((state) => addLink(state, picked.sessionId, world.linkTo(key, face)));
    // The chip's colour and counts come with the conversation, if the board did not have it.
    void world.refresh();
    return `Linked to ${sessionName(world.api, picked.sessionId)}.`;
  }
  const change = CHANGES[id];
  if (change === undefined) throw new Error(`Nothing to do for ${id}`);
  return await changeMail(world, key, change);
}
