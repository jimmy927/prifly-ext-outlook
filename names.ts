/**
 * The name check for a proposed mail. Sessions are dictated to, so names in
 * them are often misspelled; every first name and surname in a mail needs a
 * written source that is not dictation, or the mail never reaches the
 * reader's card.
 *
 * Pure parts: the evidence a message gives, matching a name against it, and
 * finding the capitalised words and full names a mail leaves uncovered.
 * `checkMailNames` fetches the mail sources and answers the problems in one
 * text, or null when the mail may be shown.
 */

import { failureText } from "./auth";
import type { Opened } from "./common";
import { type GraphFailure, type GraphResult, query, sendJson } from "./graph";
import { conversationWhole, messageWhole, type ThreadMail } from "./mail-read";
import { type Mail, type Person, text } from "./model";
import { type NameEntry, parseNameArgs } from "./name-args";
import {
  capitalisedRuns,
  capitalisedWords,
  cleaned,
  close,
  forms,
  normal,
  type Token,
  tokenise,
  UPPER,
} from "./name-words";

// ----------------------------------------------------------------- evidence

/** What a source holds: texts to read names from, each tokenised on its own. */
export type Evidence = Token[][];

const textsOf = (texts: string[]): Evidence => texts.map((each) => tokenise(each));

/**
 * Text as evidence: addresses, links and bare domains ("linkedin.com/in/goran")
 * spell names without their diacritics and are no written source. Each becomes
 * " | ", so the words around it are not read as adjacent. Whole links go before
 * the bare domains in them. `cleaned` is left as it is for the scan.
 */
const prose = (text: string): string =>
  cleaned(
    text
      .replace(/\b(?:https?:\/\/|www\.)\S+/gi, " | ")
      .replace(/[^\s<>()[\],;]*@[^\s<>()[\],;]+/g, " | ")
      .replace(
        /[\p{L}\p{N}_-]+(?:\.[\p{L}\p{N}_-]+)*\.[a-z]{2,}(?![\p{L}\p{N}])(?::\d+)?(?:[/?#]\S*)?/gu,
        " | ",
      ),
  );

/**
 * Display names as evidence. Graph gives a person without a display name their
 * address as one: that is no written name.
 */
const displayNames = (people: Person[]): string[] =>
  people.map((person) => prose(person.name)).filter((name) => name.trim() !== "");

const QUOTE_START: RegExp[] = [
  /^-{2,}\s*(original message|ursprungligt meddelande|ursprüngliche nachricht|forwarded message|vidarebefordrat meddelande|weitergeleitete nachricht)/i,
  /^_{8,}\s*$/,
];
const QUOTE_ATTRIBUTION = /^(on|den|am)\s[\s\S]*\b(wrote|skrev|schrieb)\b[^\n]*:\s*$/i;
const HEADER_BLOCK = /^(from|från|von):\s/i;
const HEADER_NEXT = /^(sent|skickat|gesendet|date|datum):/i;

/** What a sender wrote themselves: the text without quoted lines and everything after "On … wrote:". */
export function ownText(body: string): string {
  const lines = body.split(/\r?\n/);
  const kept: string[] = [];
  for (let at = 0; at < lines.length; at++) {
    const line = lines[at] ?? "";
    const next = `${line} ${lines[at + 1] ?? ""}`;
    if (
      QUOTE_START.some((each) => each.test(line.trim())) ||
      (/^(on|den|am)\s/i.test(line.trim()) &&
        (QUOTE_ATTRIBUTION.test(line.trim()) || QUOTE_ATTRIBUTION.test(next.trim()))) ||
      (HEADER_BLOCK.test(line.trim()) &&
        lines.slice(at + 1, at + 4).some((each) => HEADER_NEXT.test(each.trim())))
    ) {
      break;
    }
    if (!line.trimStart().startsWith(">")) kept.push(line);
  }
  return kept.join("\n");
}

/** Who the reader is in their mailbox: their addresses, lower-cased, and the Sent Items folder. */
export type Reader = { addresses: Set<string>; sentFolder: string };

/** Whether the reader wrote the message, or it is a draft of theirs. */
const byReader = (mail: ThreadMail, reader: Reader): boolean =>
  mail.isDraft ||
  mail.folder === reader.sentFolder ||
  reader.addresses.has(mail.from.address.toLowerCase());

/**
 * The names a message may be a source for: the display name of its From; and,
 * for a message the reader did not write, its To and Cc display names and the
 * body its sender wrote (Graph's `uniqueBody`, cut again at any quote left in
 * it). Never the body, subject or recipients of the reader's own mail or a draft.
 */
export function messageEvidence(mail: ThreadMail, reader: Reader): string[] {
  const texts = displayNames([mail.from]);
  if (byReader(mail, reader)) return texts;
  return [...texts, ...displayNames(mail.to), ...displayNames(mail.cc), prose(ownText(mail.own))];
}

/**
 * The reader of `account`. The profile adds their other addresses and aliases
 * (`proxyAddresses`); where Graph refuses that question, the account's address,
 * Sent Items and the draft flag still mark their own mail.
 */
async function readerOf({ ctx, account }: Opened): Promise<GraphResult<Reader>> {
  const sent = await sendJson(ctx, `/me/mailFolders/sentitems?${query({ $select: "id" })}`);
  if (!sent.ok) return sent;
  const select = query({ $select: "mail,userPrincipalName,proxyAddresses" });
  const profile = await sendJson(ctx, `/me?${select}`);
  const { mail, userPrincipalName, proxyAddresses } = profile.ok ? profile.value : {};
  const aliases = Array.isArray(proxyAddresses) ? proxyAddresses.map(text) : [];
  const addresses = [account, text(mail), text(userPrincipalName), ...aliases]
    .map((each) => each.replace(/^smtp:/i, "").toLowerCase())
    .filter((each) => each !== "");
  return {
    ok: true,
    value: { addresses: new Set(addresses), sentFolder: text(sent.value["id"]) },
  };
}

/** Why a Graph call failed, in one line. */
const why = (failure: GraphFailure, account: string): string =>
  failureText(failure, account).split("\n")[0] ?? "";

/** A mail source's evidence, or why it could not be read. The id is a conversation's or a message's. */
async function fetchSource(opened: Opened, id: string, reader: Reader): Promise<Evidence | string> {
  const { ctx, account } = opened;
  const thread = await conversationWhole(ctx, id);
  if (thread.ok && thread.value.length > 0) {
    return textsOf(thread.value.flatMap((each) => messageEvidence(each, reader)));
  }
  const message = await messageWhole(ctx, id);
  if (message.ok) return textsOf(messageEvidence(message.value, reader));
  return why(message.failure, account);
}

/**
 * The From display names of the conversation a reply or forward answers: its
 * evidence without an entry. A string when the conversation could not be read.
 */
async function threadSenders(opened: Opened, answered: Mail): Promise<string[] | string> {
  if (answered.conversationId === "") return displayNames([answered.from]);
  const thread = await conversationWhole(opened.ctx, answered.conversationId);
  if (!thread.ok) return why(thread.failure, opened.account);
  return displayNames([answered.from, ...thread.value.map((each) => each.from)]);
}

// ----------------------------------------------------------------- matching

/** Whether the words of `name` occur in a text as adjacent words, or as "Surname, First". */
function occurs(name: Token[], words: Token[]): boolean {
  const n = name.length;
  for (let at = 0; at + n <= words.length; at++) {
    const forward = name.every(
      (word, i) => words[at + i]?.norm === word.norm && (i === 0 || words[at + i]?.gap === "space"),
    );
    if (forward) return true;
  }
  if (n < 2) return false;
  const last = name[n - 1] as Token;
  for (let at = 0; at + n <= words.length; at++) {
    if (words[at]?.norm !== last.norm) continue;
    const rest = name.slice(0, n - 1);
    const rotated = rest.every(
      (word, i) =>
        words[at + 1 + i]?.norm === word.norm &&
        words[at + 1 + i]?.gap === (i === 0 ? "comma" : "space"),
    );
    if (rotated) return true;
  }
  return false;
}

/** Why a name is not in a source: what was looked for, and any close spelling there. */
function mismatch(entry: NameEntry, label: string, evidence: Evidence): string {
  const looked = tokenise(entry.name);
  const all = evidence.flat();
  const candidates = new Set<string>();
  for (const word of looked) {
    for (const token of all) {
      if (UPPER.test(token.word) && close(word.norm, token.norm)) candidates.add(token.word);
    }
  }
  const have = looked.every((word) => all.some((token) => token.norm === word.norm));
  const base = have
    ? `"${entry.name}" is not written as one name (adjacent words, or "Surname, First") in ${label}`
    : `"${entry.name}" is not in ${label}`;
  return candidates.size === 0
    ? `${base}`
    : `${base}; a close spelling there is ${[...candidates]
        .slice(0, 3)
        .map((each) => `"${each}"`)
        .join(", ")} (a candidate to check, not to adopt unchecked)`;
}

// -------------------------------------------------------------------- check

/**
 * What the session wrote of a mail, to be scanned for names. Recipients are
 * not here: the mail tools take bare addresses only, so no display name can be passed.
 */
export type MailText = {
  /** The subject, only when the session wrote it. */
  subject?: string;
  body: string;
};

/** Whether the call names a mail source, which the tool then has to be able to read. */
export function readsMail(args: Record<string, unknown>): boolean {
  const parsed = parseNameArgs(args);
  return typeof parsed !== "string" && parsed.entries.some((each) => each.source.kind === "mail");
}

/** What a mail's words are: the prose to scan, and every word in it as a set. */
function mailWordsOf(mail: MailText): { prose: string[]; present: Set<string> } {
  const prose = [mail.subject ?? "", mail.body].filter((each) => each.trim() !== "");
  const present = new Set(
    prose.flatMap((each) => tokenise(cleaned(each)).flatMap((token) => forms(token.norm))),
  );
  return { prose, present };
}

/** The problems of the entries whose names the mail uses: unreadable or mismatching mail sources. */
async function verify(
  opened: Opened,
  entries: NameEntry[],
  present: Set<string>,
): Promise<string[]> {
  const problems: string[] = [];
  const fetched = new Map<string, Promise<Evidence | string>>();
  let asked: Promise<GraphResult<Reader>> | undefined;
  const read = async (id: string): Promise<Evidence | string> => {
    asked ??= readerOf(opened);
    const reader = await asked;
    return reader.ok ? fetchSource(opened, id, reader.value) : why(reader.failure, opened.account);
  };
  for (const entry of entries) {
    const looked = tokenise(entry.name);
    // A listed name that appears nowhere in the mail is harmless.
    if (entry.source.kind !== "mail" || !looked.some((word) => present.has(word.norm))) continue;
    const id = entry.source.id;
    const pending = fetched.get(id) ?? read(id);
    fetched.set(id, pending);
    const evidence = await pending;
    if (typeof evidence === "string") {
      problems.push(
        `the mail source ${id} for "${entry.name}" could not be read (${evidence}), so the name is not verified`,
      );
    } else if (!evidence.some((each) => occurs(looked, each))) {
      problems.push(mismatch(entry, `mail ${id}`, evidence));
    }
  }
  return problems;
}

/** The capitalised words nothing covers, as one problem; null when all are covered. */
function uncoveredProblem(prose: string[], covered: Set<string>): string | null {
  const found = new Map<string, string>();
  for (const each of prose) {
    for (const word of capitalisedWords(each)) found.set(normal(word), word);
  }
  const uncovered = [...found.entries()].filter(
    ([norm]) => !forms(norm).some((form) => covered.has(form)),
  );
  if (uncovered.length === 0) return null;
  const listed = [...covered];
  const lines = uncovered.map(([norm, word]) => {
    const near = listed.find((each) => close(norm, each));
    return near === undefined
      ? `"${word}"`
      : `"${word}" (close to "${near}" in names or not_names: is the spelling right?)`;
  });
  return `these capitalised words have no source: ${lines.join(", ")}. Give each person's name a written source in \`names\` (not dictation), or put the word in \`not_names\` if it is not a person's name`;
}

/**
 * The full names a mail writes whose words are each known but never together:
 * each run of two or more adjacent capitalised words must occur whole (or as
 * "Surname, First", the last word possibly in the genitive) inside one
 * covering text, a `names` entry or a From display name of the conversation.
 */
function recombinedNames(
  prose: string[],
  stop: Set<string>,
  covered: Set<string>,
  texts: string[],
): string | null {
  const known = texts.map(tokenise);
  const found = new Map<string, string>();
  for (const run of prose.flatMap((each) => capitalisedRuns(each, false, stop))) {
    if (!run.every((token) => forms(token.norm).some((form) => covered.has(form)))) continue;
    const last = run[run.length - 1] as Token;
    const together = forms(last.norm).some((form) =>
      known.some((each) => occurs([...run.slice(0, -1), { ...last, norm: form }], each)),
    );
    if (!together)
      found.set(run.map((token) => token.norm).join(" "), run.map((t) => t.word).join(" "));
  }
  if (found.size === 0) return null;
  const listed = [...found.values()].map((each) => `"${each}"`).join(", ");
  return `these full names are made of words that are each known but not together as one name in any single source: ${listed}. Give each full name a written source of its own in \`names\``;
}

/**
 * Checks every first name and surname of a mail. Null when the mail may be
 * shown; else the "Not done: ..." text listing every problem at once.
 * `answered` is the mail a reply or forward answers: the From display names
 * of its conversation count as evidence without an entry in `names`.
 */
export async function checkMailNames(
  opened: Opened,
  args: Record<string, unknown>,
  mail: MailText,
  answered?: Mail,
): Promise<string | null> {
  const parsed = parseNameArgs(args);
  if (typeof parsed === "string") return parsed;
  const senders = answered === undefined ? [] : await threadSenders(opened, answered);
  if (typeof senders === "string") {
    return `Not done: the conversation being answered could not be read (${senders}), so its names cannot be verified. Nothing was shown to the reader.`;
  }
  const words = mailWordsOf(mail);
  const covered = new Set<string>();
  const given = [...parsed.notNames, ...parsed.entries.map((each) => each.name), ...senders];
  for (const each of given) for (const token of tokenise(each)) covered.add(token.norm);
  const stop = new Set(parsed.notNames.flatMap((each) => tokenise(each).map((t) => t.norm)));

  const problems = await verify(opened, parsed.entries, words.present);
  const uncovered = uncoveredProblem(words.prose, covered);
  if (uncovered !== null) problems.push(uncovered);
  const together = [...parsed.entries.map((each) => each.name), ...senders];
  const recombined = recombinedNames(words.prose, stop, covered, together);
  if (recombined !== null) problems.push(recombined);
  if (problems.length === 0) return null;
  return `Not done: ${problems.join("; ")}. Nothing was shown to the reader. Fix everything above and call again.`;
}
