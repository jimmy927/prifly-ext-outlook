/**
 * What prifly calls for the launcher: list the board, open a mail, start a
 * session from it, and remember which session it became. The module's
 * exports in `index.ts` hand over to these.
 */

import type { Launch, LaunchItem } from "@prifly/extension-api";
import { isSetupRow, runSetup } from "./board";
import type { GraphContext } from "./graph";
import { done, GONE, type MailFace, readNow, short, shownMails } from "./mail-face";
import { mailItem, mailPictures } from "./mail-item";
import { mailLaunch } from "./mail-prompt";
import { conversationWhole, mailFolders, type ThreadMail } from "./mail-read";
import { addLink, parseKey, sessionsOf } from "./mail-state";
import type { MailWorld } from "./mail-world";

type Opened = { graph: GraphContext; account: string; conversation: string; mails: ThreadMail[] };

/** A conversation read whole: what counts of it, oldest first. */
async function read(world: MailWorld, key: string): Promise<Opened> {
  const { account, conversation } = parseKey(key);
  const graph = world.graphOf(account);
  const folders = done(await mailFolders(graph), account);
  const mails = shownMails(done(await conversationWhole(graph, conversation), account), folders);
  if (mails.length === 0) throw new Error(GONE);
  return { graph, account, conversation, mails };
}

export async function openMail(world: MailWorld, key: string): Promise<LaunchItem> {
  const { graph, mails } = await read(world, key);
  return mailItem(mails, await mailPictures(graph, mails));
}

/**
 * A mail as a session starts from it. One that already has a session starts
 * another only when the reader answered the row that asks, or asked for it
 * from that session (`again`).
 */
export async function launchMail(
  world: MailWorld,
  key: string,
  input: string,
  again: boolean,
): Promise<Launch> {
  if (isSetupRow(key)) return { prompt: "", message: await runSetup(world, key) };
  const [already] = sessionsOf(world.api, world.state, key);
  if (already !== undefined && input === "" && !again) {
    const subject = short(world.face(key)?.subject ?? "This mail", 60);
    return {
      prompt: "",
      message: `“${subject}” is already a session: “${already.title}”. Pick it on the board to start another one anyway.`,
    };
  }
  const { graph, account, conversation, mails } = await read(world, key);
  const pictures = await mailPictures(graph, mails);
  const cwd = String(world.api.settings?.["cwd"] ?? "").trim();
  world.api.log("launch", { messages: mails.length, pictures: pictures.length });
  return mailLaunch({ account, conversation }, mails, pictures, cwd);
}

/** The face in hand, else read now; undefined when it cannot be read. */
async function faceOf(world: MailWorld, key: string): Promise<MailFace | undefined> {
  const known = world.face(key);
  if (known !== undefined) return known;
  const { account, conversation } = parseKey(key);
  try {
    return (await readNow(world.graphOf(account), account, conversation)).face;
  } catch (caught) {
    world.api.log("link_unread", { why: String(caught) });
    return undefined;
  }
}

/** Links the mail to a session, reading its subject and sender when the board does not have them. */
export async function linkMail(world: MailWorld, key: string, session: string): Promise<void> {
  const mail = parseKey(key);
  const face = await faceOf(world, key);
  // The session exists already: it keeps its mail even when the words for the chip cannot be read.
  const link =
    face === undefined
      ? { ...mail, subject: "(no subject)", from: mail.account }
      : world.linkTo(key, face);
  await world.change((state) => addLink(state, session, link));
  void world.refresh();
}
