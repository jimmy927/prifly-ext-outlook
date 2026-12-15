/**
 * The two-way card of every mail a tool proposes: a new mail, an answer, and
 * a draft whose text is replaced. Pure: what the reader sees, worked out from
 * the mail alone.
 */

import { type CardMail, choiceSummary, type MailCard, personName } from "./common";
import type { NewMail, OutgoingFile, ReplyKind } from "./graph-drafts";
import type { MailContent } from "./mail-html";
import { type Attachment, addresses, type Mail, type Person, personLabel } from "./model";
import { cardFiles } from "./outgoing-files";

/** Who a mail goes to, as the card's mail fields: To always, Cc and Bcc when there are any. */
function cardPeople(
  to: string[],
  cc: string[],
  bcc: string[],
): Pick<CardMail, "to" | "cc" | "bcc"> {
  return {
    to: to.join(", "),
    ...(cc.length > 0 ? { cc: cc.join(", ") } : {}),
    ...(bcc.length > 0 ? { bcc: bcc.join(", ") } : {}),
  };
}

/** What the mail says, as the card's mail fields: its text, and its HTML and pictures when it is HTML. */
function cardContent({
  text,
  html,
  images,
}: MailContent): Pick<CardMail, "text" | "html" | "images"> {
  if (html === undefined) return { text };
  const drawn = images.map(({ id, mimeType, bytes, name }) => ({ id, mimeType, bytes, name }));
  return { text, html, images: drawn };
}

/** The two-way card for a new mail. */
export function newMailCard(mail: NewMail, account: string): MailCard {
  const { to, cc, bcc, subject, content, files } = mail;
  return {
    title: "Write an email",
    summary: choiceSummary(subject, [...to, ...cc, ...bcc], files.length, content.images.length),
    details: `Save as draft: POST /me/messages. Send now: POST /me/sendMail. As ${account}`,
    mail: {
      ...cardPeople(to, cc, bcc),
      subject,
      ...cardContent(content),
      attachments: cardFiles(files),
    },
  };
}

const notMe = (account: string) => (person: Person) =>
  person.address.toLowerCase() !== account.toLowerCase();

/** Who Outlook will address a reply to, worked out from the original as Outlook does. */
export function replyRecipients(
  original: Mail,
  kind: ReplyKind,
  account: string,
): { to: Person[]; cc: Person[] } {
  const sender = original.replyTo.length > 0 ? original.replyTo : [original.from];
  if (kind === "reply") return { to: sender, cc: [] };
  const to = [...sender, ...original.to].filter(notMe(account));
  return { to: unique(to), cc: unique(original.cc.filter(notMe(account))) };
}

function unique(people: Person[]): Person[] {
  const seen = new Set<string>();
  return people.filter((person) => {
    const key = person.address.toLowerCase();
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

const PREFIX: Record<ReplyKind, string> = { reply: "RE", replyAll: "RE", forward: "FW" };

/** The Graph action that makes an answer's draft, as the cards' details name it. */
export const ACTION: Record<ReplyKind, string> = {
  reply: "createReply",
  replyAll: "createReplyAll",
  forward: "createForward",
};

/** A reply, reply to all or forward, worked out and ready to show and write. */
export type Answer = {
  kind: ReplyKind;
  original: Mail;
  content: MailContent;
  files: OutgoingFile[];
  forwardTo: string[];
  /** Who it goes to, as the card shows them. */
  people: { to: Person[]; cc: Person[] };
  /** Their addresses, lower-cased, to check the draft Outlook makes against. */
  shown: string[];
  subject: string;
};

/** The subject Outlook gives an answer. */
export const answerSubject = (original: Mail, kind: ReplyKind): string =>
  `${PREFIX[kind]}: ${original.subject.replace(/^(re|fw|fwd|aw|sv|vs):\s*/i, "")}`;

/** Works out who an answer goes to and its subject, or says why it cannot be written. */
export function planAnswer(
  original: Mail,
  given: { kind: ReplyKind; content: MailContent; files: OutgoingFile[]; forwardTo: string[] },
  account: string,
): Answer | string {
  const { kind } = given;
  const people =
    kind === "forward"
      ? { to: given.forwardTo.map((address) => ({ name: "", address })), cc: [] }
      : replyRecipients(original, kind, account);
  const shown = addresses([...people.to, ...people.cc]);
  if (shown.length === 0) return "Not done: that mail has nobody to reply to.";
  return { ...given, original, people, shown, subject: answerSubject(original, kind) };
}

/** The line that says the original is quoted below the text. */
export const quotedNote = (original: Mail) =>
  `(Below it: the quoted mail from ${personLabel(original.from)}, "${original.subject}".)`;

/**
 * The two-way card for an answer: a neutral title, the mail, and the calls
 * either way makes. The note about the quoted mail is under a plain text, and
 * for HTML in the summary: never in the HTML, which the reader may edit and
 * which goes out as they leave it.
 */
export function answerCard(answer: Answer, account: string): MailCard {
  const { kind, original, people, files, content } = answer;
  const note = quotedNote(original);
  const names = [...people.to, ...people.cc].map(personName);
  const summary = choiceSummary(answer.subject, names, files.length, content.images.length);
  const isHtml = content.html !== undefined;
  return {
    title: kind === "forward" ? "Forward an email" : "Reply",
    summary: isHtml ? `${summary} ${note}` : summary,
    details: `Answers message id ${original.id}: POST /me/messages/${original.id}/${ACTION[kind]}, then for Send now POST /me/messages/<draft id>/send, as ${account}`,
    mail: {
      ...cardPeople(people.to.map(personLabel), people.cc.map(personLabel), []),
      subject: answer.subject,
      ...cardContent(content),
      ...(isHtml ? {} : { text: `${content.text}\n\n${note}` }),
      attachments: cardFiles(files),
    },
    note,
  };
}

/** The two-way card for a draft whose text is replaced: the draft as it will be. `note` says what becomes of its quote. */
export function rewriteCard(
  draft: Mail,
  content: MailContent,
  files: Attachment[],
  note?: string,
): MailCard {
  const people = [...draft.to, ...draft.cc, ...draft.bcc].map(personName);
  const summary = choiceSummary(draft.subject, people, files.length, content.images.length);
  const attachments = files.map((each) => ({
    filename: each.name,
    mimeType: each.contentType,
    size: each.size,
  }));
  return {
    title: "Reply",
    summary: note === undefined ? summary : `${summary} ${note}`,
    details: `PATCH /me/messages/${draft.id}, then for Send now POST /me/messages/${draft.id}/send`,
    mail: {
      ...cardPeople(
        draft.to.map(personLabel),
        draft.cc.map(personLabel),
        draft.bcc.map(personLabel),
      ),
      subject: draft.subject,
      ...cardContent(content),
      ...(attachments.length === 0 ? {} : { attachments }),
    },
    ...(note === undefined ? {} : { note }),
  };
}
