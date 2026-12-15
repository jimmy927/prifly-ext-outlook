/**
 * The tools that write mail: a new mail (`sendMail`, or `POST /me/messages`
 * for a draft), and a reply, a reply to all or a forward of a mail
 * (`createReply` / `createReplyAll` / `createForward`, HTML and files put in
 * that draft, then `send` when it is sent). Each shows the reader exactly who gets
 * what on a card before the first write. Where prifly has the two-way mail
 * card, the reader chooses there to save it in Drafts or send it, whatever
 * the tool is called; an older prifly's confirm card does what the tool's
 * name says. A reply is sent only when the draft Outlook made is addressed to
 * the people the card showed.
 */

import type { ExtensionApi } from "@prifly/extension-api";
import { failureText, type Scope } from "./auth";
import {
  ACCOUNT_PROPERTY,
  askMail,
  canChooseMail,
  inDrafts,
  list,
  type MailChoice,
  type Opened,
  open,
  str,
  type ToolDeps,
  type ToolSpec,
  told,
  unsavedEdit,
} from "./common";
import { message, patchMessage } from "./graph";
import {
  addAttachment,
  addPicture,
  createDraft,
  draftHtml,
  type NewMail,
  type OutgoingFile,
  type ReplyKind,
  saveMail,
  sendDraft,
  sendMail,
  updateDraft,
} from "./graph-drafts";
import { ACTION, type Answer, answerCard, newMailCard, planAnswer, quotedNote } from "./mail-cards";
import { carriedOf, isBlank, TEXT_PROPERTIES, writtenOf } from "./mail-content";
import { finalContent, type MailContent, wordsOf } from "./mail-html";
import { addresses, type Mail, personLabel } from "./model";
import { NAMES_PROPERTY, NOT_NAMES_PROPERTY } from "./name-args";
import { checkMailNames, readsMail } from "./names";
import { fileLines, pictureLines } from "./outgoing-files";
import { aboveQuote } from "./quote";

const looksLikeAddress = (value: string) => /^[^\s@<>]+@[^\s@<>]+$/.test(value);

/**
 * The scopes a mail tool opens with: `own` for what its name does, and both
 * Mail.ReadWrite and Mail.Send where the reader may choose either.
 */
export function mailScopes(api: ExtensionApi, own: Scope[]): Scope[] {
  // Mail.ReadWrite covers Mail.Read, so the two-way card's pair is enough for a mail source too.
  return canChooseMail(api) ? ["Mail.ReadWrite", "Mail.Send"] : own;
}

/** Writes a new mail as the reader chose: saved in Drafts, or sent at once. */
async function writeNew(opened: Opened, mail: NewMail, choice: MailChoice): Promise<string> {
  const everyone = [...mail.to, ...mail.cc, ...mail.bcc];
  if (choice.kind === "draft") {
    const saved = await saveMail(opened.ctx, mail);
    if (!saved.ok) return `${failureText(saved.failure, opened.account)}${unsavedEdit(choice)}`;
    return told(choice, inDrafts(saved.value, everyone));
  }
  const sent = await sendMail(opened.ctx, mail);
  if (!sent.ok) return `${failureText(sent.failure, opened.account)}${unsavedEdit(choice)}`;
  return told(
    choice,
    `Sent "${mail.subject}" to ${everyone.join(", ")} from ${opened.account}. A copy is in Sent Items.`,
  );
}

async function sendNew(api: ExtensionApi, args: Record<string, unknown>, deps: ToolDeps) {
  const to = list(args["to"]);
  const cc = list(args["cc"]);
  const bcc = list(args["bcc"]);
  const subject = str(args["subject"]);
  const written = writtenOf(args);
  if (typeof written === "string") return written;
  if (to.length === 0) return "Give at least one address in to.";
  const wrong = [...to, ...cc, ...bcc].filter((each) => !looksLikeAddress(each));
  if (wrong.length > 0) return `Not done: not an email address: ${wrong.join(", ")}.`;
  // A mail may be its subject alone, but only when the blank body was meant: a left-out one is a slip.
  const subjectAlone = subject.trim() !== "" && typeof args["body"] === "string";
  if (isBlank(written) && !subjectAlone) {
    return 'Not done: give the mail\'s text in body (plain) or html (formatted). For a mail that is its subject alone, give a subject and body "".';
  }
  const carried = await carriedOf(args, written);
  if (typeof carried === "string") return carried;
  const { content, files } = carried;
  // A mail source has to be read, which Mail.Send alone does not allow.
  const own: Scope[] = readsMail(args) ? ["Mail.Send", "Mail.Read"] : ["Mail.Send"];
  const opened = await open(api, args, mailScopes(api, own), deps);
  if (typeof opened === "string") return opened;
  const unnamed = await checkMailNames(opened, args, { subject, body: wordsOf(content) });
  if (unnamed !== null) return unnamed;
  const lines = [
    `To: ${to.join(", ")}`,
    ...(cc.length > 0 ? [`Cc: ${cc.join(", ")}`] : []),
    ...(bcc.length > 0 ? [`Bcc: ${bcc.join(", ")}`] : []),
    `Subject: ${subject}`,
    ...fileLines(files),
    ...pictureLines(content),
    "",
    content.text,
  ];
  const mail: NewMail = { to, cc, bcc, subject, content, files };
  const choice = await askMail(
    api,
    {
      title: "Send an email",
      summary: `Send this mail to ${[...to, ...cc, ...bcc].join(", ")}.`,
      content: lines.join("\n"),
      details: `POST /me/sendMail as ${opened.account}`,
    },
    "send",
    newMailCard(mail, opened.account),
  );
  if (typeof choice === "string") return choice;
  // What the reader edited on the card is what is saved or sent.
  const { edited } = choice;
  const final = { subject: edited?.subject ?? subject, content: finalContent(content, edited) };
  return writeNew(opened, { ...mail, ...final }, choice);
}

const TITLE: Record<ReplyKind, string> = {
  reply: "Send a reply",
  replyAll: "Send a reply to all",
  forward: "Forward an email",
};

const SUMMARY: Record<ReplyKind, string> = {
  reply: "Send this reply to",
  replyAll: "Send this reply to",
  forward: "Forward this mail to",
};

function sameSet(a: string[], b: string[]): boolean {
  const left = new Set(a);
  const right = new Set(b);
  return left.size === right.size && [...left].every((each) => right.has(each));
}

/** The answer for an answer left in Drafts: where it is, and what to check when Outlook addressed it otherwise. */
function savedAnswer(draft: Mail, actual: string[], shown: string[], choice: MailChoice): string {
  const differs = sameSet(actual, shown)
    ? ""
    : ` Outlook addressed it to ${actual.join(", ")}, not to the ${shown.join(", ")} on the card: check it before it is sent.`;
  return told(choice, `${inDrafts(draft, actual)}${differs}`);
}

/**
 * Puts the reader's edited subject on a draft and adds the files; null when
 * both worked, else why one failed and whether the subject is still the
 * reader's (it is not when the PATCH itself failed).
 */
async function finishDraft(
  { ctx, account }: Opened,
  draftId: string,
  files: OutgoingFile[],
  edited: MailChoice["edited"],
  left: string,
): Promise<{ why: string; renamed: boolean } | null> {
  if (edited?.subjectChanged) {
    const renamed = await patchMessage(ctx, draftId, { subject: edited.subject });
    if (!renamed.ok) {
      const why = `its subject could not be changed: ${failureText(renamed.failure, account)} ${left}`;
      return { why, renamed: false };
    }
  }
  for (const file of files) {
    const added = await addAttachment(ctx, draftId, file);
    if (!added.ok) {
      const why = `${file.name} could not be attached: ${failureText(added.failure, account)} ${left}`;
      return { why, renamed: true };
    }
  }
  return null;
}

/** The choice as it stands when the reader's subject did not reach the draft: only their text is left of the edit. */
function unrenamed(choice: MailChoice, subject: string, proposed: MailContent): MailChoice {
  const { edited, ...rest } = choice;
  if (edited === undefined || (edited.html === undefined && edited.text === proposed.text)) {
    return rest;
  }
  return { ...rest, edited: { ...edited, subject, subjectChanged: false } };
}

/**
 * Puts HTML in a draft Outlook just made, above the mail it quotes, and then
 * its pictures; null when that worked, else what failed and how the draft
 * stands. Graph takes a comment as plain text only, so the draft's own HTML
 * is read and written back with ours inside it.
 */
async function fillHtml(
  { ctx, account }: Opened,
  draftId: string,
  html: string,
  images: MailContent["images"],
): Promise<string | null> {
  const bare = `Nothing was sent. The draft is in Drafts (id ${draftId}) with only the quoted mail, without the text.`;
  const body = await draftHtml(ctx, draftId);
  if (!body.ok) {
    return `the draft Outlook made could not be read: ${failureText(body.failure, account)} ${bare}`;
  }
  const filled = await updateDraft(ctx, draftId, { html: aboveQuote(body.value, html) });
  if (!filled.ok) {
    return `the text could not be put in the draft: ${failureText(filled.failure, account)} ${bare}`;
  }
  for (const image of images) {
    const added = await addPicture(ctx, draftId, image);
    if (!added.ok) {
      return `the picture "${image.name}" could not be added: ${failureText(added.failure, account)} Nothing was sent. The draft is in Drafts (id ${draftId}) with the text but not all its pictures and files.`;
    }
  }
  return null;
}

/**
 * Makes the draft of an answer with its text and pictures in it. The text why
 * there is none, or the draft with what failed after it was made (null for
 * nothing). Only called once the reader said yes on a card.
 */
export async function writeDraft(
  opened: Opened,
  original: Mail,
  kind: ReplyKind,
  content: MailContent,
  forwardTo: string[] = [],
): Promise<{ draft: Mail; failed: string | null } | string> {
  const { html, text, images } = content;
  const comment = html === undefined ? text : null;
  const created = await createDraft(opened.ctx, original.id, kind, comment, forwardTo);
  if (!created.ok) return failureText(created.failure, opened.account);
  const draft = created.value;
  const failed = html === undefined ? null : await fillHtml(opened, draft.id, html, images);
  return { draft, failed };
}

/**
 * Makes the draft, checks its recipients against the card, adds the files,
 * and sends it when that is what the reader chose (or the tool's name says).
 */
export async function writeAnswer(
  opened: Opened,
  answer: Answer,
  choice: MailChoice,
): Promise<string> {
  const { ctx, account } = opened;
  const { original, kind, forwardTo, shown } = answer;
  // What the reader edited on the card is what the draft says.
  const content = finalContent(answer.content, choice.edited);
  const created = await writeDraft(opened, original, kind, content, forwardTo);
  if (typeof created === "string") return `${created}${unsavedEdit(choice)}`;
  const sending = choice.kind === "send";
  if (created.failed !== null) {
    const why = `${created.failed}${unsavedEdit(choice)}`;
    if (sending) return `Not sent: ${why}`;
    return told({ kind: "draft", chosen: choice.chosen }, `Not finished: ${why}`);
  }
  // The subject Outlook gave the draft, or the reader's, which is patched in below.
  const subject = choice.edited?.subjectChanged ? choice.edited.subject : created.draft.subject;
  const draft = { ...created.draft, subject };
  const left = `The draft is in Drafts (id ${draft.id}) to check and send from Outlook.`;
  const actual = addresses([...draft.to, ...draft.cc]);
  if (sending && !sameSet(actual, shown)) {
    return `Not sent: Outlook addressed it to ${actual.join(", ")}, not to the ${shown.join(", ")} you confirmed. ${left}`;
  }
  const failed = await finishDraft(opened, draft.id, answer.files, choice.edited, left);
  if (failed !== null) {
    if (sending) return `Not sent: ${failed.why}`;
    // The draft keeps Outlook's subject when the PATCH failed: do not report the reader's.
    const kept = failed.renamed ? choice : unrenamed(choice, created.draft.subject, answer.content);
    return told(kept, `Saved in Drafts, but ${failed.why}`);
  }
  if (!sending) return savedAnswer(draft, actual, shown, choice);
  const sent = await sendDraft(ctx, draft.id);
  if (!sent.ok) return `Not sent: ${failureText(sent.failure, account)} ${left}`;
  return told(
    choice,
    `Sent "${draft.subject}" to ${actual.join(", ")} from ${account}. A copy is in Sent Items.`,
  );
}

async function answerText(
  api: ExtensionApi,
  args: Record<string, unknown>,
  deps: ToolDeps,
  kind: ReplyKind,
) {
  const id = str(args["id"]);
  const written = writtenOf(args);
  if (typeof written === "string") return written;
  const forwardTo = kind === "forward" ? list(args["to"]) : [];
  if (id === "") return "Give the id of the message (outlook_search lists them).";
  if (kind !== "forward" && isBlank(written)) {
    return "Not done: give the text of the reply in body (plain) or html (formatted).";
  }
  if (kind === "forward" && forwardTo.length === 0) return "Give at least one address in to.";
  const wrong = forwardTo.filter((each) => !looksLikeAddress(each));
  if (wrong.length > 0) return `Not done: not an email address: ${wrong.join(", ")}.`;
  const carried = await carriedOf(args, written);
  if (typeof carried === "string") return carried;
  const { content, files } = carried;
  const opened = await open(api, args, ["Mail.ReadWrite", "Mail.Send"], deps);
  if (typeof opened === "string") return opened;
  const original = await message(opened.ctx, id);
  if (!original.ok) return failureText(original.failure, opened.account);
  const answer = planAnswer(original.value, { kind, content, files, forwardTo }, opened.account);
  if (typeof answer === "string") return answer;
  // Only what the session wrote is scanned: not the inherited subject or recipients, nor the quoted mail.
  const unnamed = await checkMailNames(opened, args, { body: wordsOf(content) }, original.value);
  if (unnamed !== null) return unnamed;
  const { people, shown, subject } = answer;
  const lines = [
    `To: ${people.to.map(personLabel).join(", ")}`,
    ...(people.cc.length > 0 ? [`Cc: ${people.cc.map(personLabel).join(", ")}`] : []),
    `Subject: ${subject}`,
    ...fileLines(files),
    ...pictureLines(content),
    "",
    content.text,
    "",
    quotedNote(original.value),
  ];
  const choice = await askMail(
    api,
    {
      title: TITLE[kind],
      summary: `${SUMMARY[kind]} ${shown.join(", ")}.`,
      content: lines.join("\n"),
      details: `Answers message id ${id}: POST /me/messages/${id}/${ACTION[kind]}, then POST /me/messages/<draft id>/send, as ${opened.account}`,
    },
    "send",
    answerCard(answer, opened.account),
  );
  if (typeof choice === "string") return choice;
  return writeAnswer(opened, answer, choice);
}

const ATTACHMENTS = {
  type: "array",
  items: { type: "string" },
  description: "Paths of local files to attach, at most 3 MB in all, inline_images included.",
};

const ADDRESSES = (what: string) => ({
  type: "array",
  items: { type: "string" },
  description: `${what}: email addresses.`,
});

function replySpec(name: string, kind: ReplyKind, description: string): ToolSpec {
  return {
    name,
    description,
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "The id of the message, from outlook_search." },
        ...(kind === "forward" ? { to: ADDRESSES("Who to forward it to") } : {}),
        ...TEXT_PROPERTIES,
        attachments: ATTACHMENTS,
        names: NAMES_PROPERTY,
        not_names: NOT_NAMES_PROPERTY,
        account: ACCOUNT_PROPERTY,
      },
      required: kind === "forward" ? ["id", "to", "names"] : ["id", "names"],
      additionalProperties: false,
    },
    run: (api, args, _ctx, deps) => answerText(api, args, deps, kind),
  };
}

/** What every mail tool's description ends with: who decides, and that there is no other way. */
export const READER_DECIDES =
  "The reader sees the mail (recipients, subject, text, pictures, files) on a card and chooses there to save it in Drafts or send it now, whatever this tool is called; the answer says which they chose, and when they edited the subject or text first, the final subject and text that went out (an older prifly's card only confirms what the tool's name says). Never try another way to send mail.";

export const composeTools: ToolSpec[] = [
  {
    name: "outlook_send",
    description: `Proposes a new Outlook mail, with optional local files attached. ${READER_DECIDES}`,
    inputSchema: {
      type: "object",
      properties: {
        to: ADDRESSES("Recipients"),
        cc: ADDRESSES("Cc"),
        bcc: ADDRESSES("Bcc"),
        subject: { type: "string" },
        ...TEXT_PROPERTIES,
        attachments: ATTACHMENTS,
        names: NAMES_PROPERTY,
        not_names: NOT_NAMES_PROPERTY,
        account: ACCOUNT_PROPERTY,
      },
      required: ["to", "subject", "names"],
      additionalProperties: false,
    },
    run: (api, args, _ctx, deps) => sendNew(api, args, deps),
  },
  replySpec(
    "outlook_reply",
    "reply",
    `Proposes a reply to the sender of an Outlook mail, threaded, the original quoted below. ${READER_DECIDES}`,
  ),
  replySpec(
    "outlook_reply_all",
    "replyAll",
    `Proposes a reply to everyone on an Outlook mail (sender, To and Cc), threaded. ${READER_DECIDES}`,
  ),
  replySpec(
    "outlook_forward",
    "forward",
    `Proposes forwarding an Outlook mail, with its attachments, to new recipients. ${READER_DECIDES}`,
  ),
];
