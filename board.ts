/**
 * The board behind "From an Outlook mail…": Unread and Flagged, or the one row
 * that says what is missing (a sign-in, a newer prifly, Graph not answering).
 */

import type { LaunchBoard, LaunchChoice } from "@prifly/extension-api";
import { findOf } from "./find-session";
import type { StatusChoice } from "./launch-status";
import { cardActions } from "./mail-actions";
import { type MailFace, mailTime, short } from "./mail-face";
import { canRemember, mailKey, sessionsOf } from "./mail-state";
import { COLUMN_MAX, type MailWorld, type Trouble } from "./mail-world";
import { signIn } from "./sign-in";

const SIGN_IN = "setup:sign-in";
const RETRY = "setup:retry";
const UPDATE = "setup:update";

/** Opening the board with mail older than this asks Outlook first. */
const STALE_MS = 15_000;

export const isSetupRow = (key: string): boolean => key.startsWith("setup:");

function troubleRow(trouble: Trouble): LaunchChoice {
  switch (trouble.kind) {
    case "not-connected":
      return {
        key: SIGN_IN,
        title: "Sign in to Microsoft",
        detail:
          trouble.text === ""
            ? "Opens your browser. Your unread and flagged mail then shows here."
            : `${trouble.text} Opens your browser to add another account.`,
      };
    case "signed-out":
      return {
        key: SIGN_IN,
        title: `Sign in to Microsoft again as ${trouble.account}`,
        detail: "Microsoft ended the sign-in. Opens your browser.",
        tone: "warning",
      };
    case "not-approved":
      return {
        key: SIGN_IN,
        title: `Let prifly read the mail of ${trouble.account}`,
        detail: "The account is connected without access to mail. Opens your browser.",
        tone: "warning",
      };
    case "failed":
      return {
        key: RETRY,
        title: "Outlook could not be read. Try again",
        detail: short(trouble.message, 300),
        tone: "warning",
      };
  }
}

/** Takes the step a row stands for, and answers what to tell the reader. */
export async function runSetup(world: MailWorld, key: string): Promise<string> {
  if (key === SIGN_IN) {
    const said = await signIn(world.api, {});
    await world.refresh(true);
    return said;
  }
  if (key === RETRY) {
    await world.refresh(true);
    return world.trouble === null ? "" : "Outlook still does not answer.";
  }
  return "Update prifly to see your mail here.";
}

/** Sender, subject: what a person would search by. */
function matches(face: MailFace, words: string[]): boolean {
  const text = `${face.from} ${face.subject}`.toLowerCase();
  return words.every((word) => text.includes(word));
}

function card(world: MailWorld, account: string, face: MailFace, group: string): StatusChoice {
  const key = mailKey(account, face.conversation);
  const sessions = sessionsOf(world.api, world.state, key);
  const names = sessions.map((session) => `“${short(session.title, 50)}”`).join(", ");
  // A mail with a session has no search; one being searched for says so, in place of nothing.
  const find = findOf(world, key);
  const choice: StatusChoice = {
    key,
    title: face.subject,
    group,
    detail: `${face.from} · ${mailTime(face.at)}`,
    url: face.url,
    actions: cardActions(face, find.actions),
    ...(find.status === null ? {} : { status: find.status }),
    badges: {
      ...(face.messages > 1 ? { comments: face.messages } : {}),
      attachments: face.files,
    },
    ...(group === "flagged" && face.unread ? { stripes: ["blue" as const] } : {}),
  };
  if (sessions.length === 0) return choice;
  return {
    ...choice,
    started: true,
    input: {
      title: `Already a session: ${names}. Type “again” to start another one anyway.`,
      placeholder: "again",
    },
  };
}

const columnName = (name: string, more: boolean): string =>
  more ? `${name} (newest ${COLUMN_MAX})` : name;

export async function boardChoices(
  world: MailWorld,
  query: string,
): Promise<LaunchChoice[] | LaunchBoard> {
  if (!canRemember(world.api)) {
    return [{ key: UPDATE, title: "Update prifly to see your mail here", tone: "warning" }];
  }
  // Typing in the filter answers from what is in hand.
  if (query.trim() === "" || !world.loaded()) await world.fresherThan(STALE_MS);
  const { trouble } = world;
  const account = world.connection()?.account;
  // Graph failing once leaves the mail last read on the board, with the way to try again under it.
  const readable = trouble === null || trouble.kind === "failed";
  if (account === undefined || !readable || !world.loaded()) {
    return [troubleRow(trouble ?? { kind: "not-connected", text: "" })];
  }
  await world.opened();
  const words = query.toLowerCase().split(/\s+/).filter(Boolean);
  const { unread, flagged, more } = world.columns();
  const cards = (faces: MailFace[], group: string): StatusChoice[] =>
    faces.filter((face) => matches(face, words)).map((face) => card(world, account, face, group));
  return {
    columns: [
      { id: "unread", name: columnName("Unread", more.unread) },
      { id: "flagged", name: columnName("Flagged", more.flagged) },
    ],
    items: [...cards(unread, "unread"), ...cards(flagged, "flagged")],
    ...(trouble === null ? {} : { actions: [troubleRow(trouble)] }),
  };
}
