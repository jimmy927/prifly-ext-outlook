/**
 * `outlook_draft_reply` with `replace_draft_id`: new text for a draft already
 * in Drafts. With HTML the mail the draft quotes is kept where it can be told
 * from the old text, and the pictures this extension put in earlier go when
 * nothing shows them any more. The new pictures are added before the text that
 * shows them, and the old ones removed after it, so a write that fails leaves
 * the draft whole, as it was or as it should be.
 */

import type { ExtensionApi } from "@prifly/extension-api";
import { failureText } from "./auth";
import {
  askMail,
  canChooseMail,
  draftSaved,
  inDrafts,
  type MailChoice,
  type Opened,
  quoted,
  told,
  unsavedEdit,
} from "./common";
import { message } from "./graph";
import {
  addPicture,
  type DraftFile,
  draftFiles,
  draftHtml,
  removeAttachment,
  sendDraft,
  updateDraft,
} from "./graph-drafts";
import { rewriteCard } from "./mail-cards";
import { finalContent, isOurPicture, type MailContent, textToHtml, wordsOf } from "./mail-html";
import { styledMail } from "./mail-layout";
import { addresses, type Mail } from "./model";
import { checkMailNames } from "./names";
import { pictureLines } from "./outgoing-files";
import { type QuotedDraft, quotedIn, rewritten } from "./quote";

const QUOTE_KEPT = "(Below it: the mail the draft quotes, kept as it is.)";
const QUOTE_LOST =
  "(The draft's whole text is replaced: no quoted mail could be told from it, so if it quotes one, that goes too.)";
const QUOTE_GONE =
  "The draft's whole text was replaced: no quoted mail could be told from it, so if it quoted one, that is gone.";

/** The draft as it stands before the change. `quote` is null when no quoted mail can be told from its text. */
type Before = { draft: Mail; files: DraftFile[]; quote: QuotedDraft | null };

/** Reads the draft to change, or says why it is not changed: only a draft's text is ours to replace. */
async function readDraft(
  { ctx, account }: Opened,
  draftId: string,
  isHtml: boolean,
): Promise<Before | string> {
  const current = await message(ctx, draftId);
  if (!current.ok) return failureText(current.failure, account);
  if (!current.value.isDraft) return "That id is not a draft; nothing was changed.";
  const files = await draftFiles(ctx, draftId);
  if (!files.ok) {
    return `Not done: the draft's files could not be read: ${failureText(files.failure, account)} Nothing was changed or sent.`;
  }
  const before = { draft: current.value, files: files.value };
  if (!isHtml) return { ...before, quote: null };
  const html = await draftHtml(ctx, draftId);
  if (!html.ok) {
    return `Not done: the draft's text could not be read: ${failureText(html.failure, account)} Nothing was changed or sent.`;
  }
  return { ...before, quote: quotedIn(html.value) };
}

/** The draft's whole new body. A text the reader made plain still goes above a quote that is kept. */
function newBody(content: MailContent, quote: QuotedDraft | null) {
  if (quote !== null) {
    return { html: rewritten(quote, content.html ?? styledMail(textToHtml(content.text))) };
  }
  return content.html === undefined ? { text: content.text } : { html: content.html };
}

/**
 * The quoted mail as it stands once the reader has answered the card, which
 * may have been open for long: what they changed in Outlook meanwhile is kept.
 * Null when the whole text is replaced, or why it cannot be written.
 */
async function quoteNow(
  { ctx, account }: Opened,
  before: Before,
): Promise<QuotedDraft | string | null> {
  if (before.quote === null) return null;
  const html = await draftHtml(ctx, before.draft.id);
  if (!html.ok) {
    return `Not done: the draft's text could not be read: ${failureText(html.failure, account)}`;
  }
  return (
    quotedIn(html.value) ??
    "Not done: the draft changed while the card was open, and the mail it quotes can no longer be told from its text."
  );
}

/** Writes the new text and its pictures: the changed draft, or what failed and how the draft stands. */
async function writeText(
  { ctx, account }: Opened,
  before: Before,
  content: MailContent,
  subject: string | undefined,
): Promise<{ draft: Mail; failed: string | null } | string> {
  const { id } = before.draft;
  const unchanged = `Nothing was sent, and the draft in Drafts (id ${id}) still has its old text.`;
  const quote = await quoteNow({ ctx, account }, before);
  if (typeof quote === "string") return `${quote} ${unchanged}`;
  let added = 0;
  const left = () =>
    added === 0
      ? unchanged
      : `${unchanged} It also carries ${added} of the new pictures, which nothing shows yet: the next rewrite takes them off, or remove them in Outlook before sending it.`;
  for (const image of content.images) {
    const picture = await addPicture(ctx, id, image);
    if (!picture.ok) {
      return `Not done: the picture "${image.name}" could not be added: ${failureText(picture.failure, account)} ${left()}`;
    }
    added++;
  }
  const body = newBody(content, quote);
  const updated = await updateDraft(ctx, id, body, subject);
  if (!updated.ok) {
    return `Not done: the text could not be changed: ${failureText(updated.failure, account)} ${left()}`;
  }
  const shown = "html" in body ? body.html : "";
  for (const file of before.files) {
    if (!isOurPicture(file.contentId) || shown.includes(file.contentId)) continue;
    const removed = await removeAttachment(ctx, id, file.id);
    if (!removed.ok) {
      const failed = `the old picture ${file.name}, which the new text does not show, could not be removed: ${failureText(removed.failure, account)}`;
      return { draft: updated.value, failed };
    }
  }
  return { draft: updated.value, failed: null };
}

/** The answer once the text is written: the draft is kept, or sent. */
async function finish(
  { ctx, account }: Opened,
  { draft, failed }: { draft: Mail; failed: string | null },
  choice: MailChoice,
): Promise<string> {
  const everyone = addresses([...draft.to, ...draft.cc, ...draft.bcc]);
  const stands = `The draft is in Drafts (id ${draft.id}) with the new text.`;
  if (choice.kind === "draft") {
    const saved = choice.chosen ? inDrafts(draft, everyone) : draftSaved("Draft updated", draft);
    return told(choice, failed === null ? saved : `${saved}\nBut ${failed}`);
  }
  if (failed !== null) return `Not sent: ${failed} ${stands}`;
  const sent = await sendDraft(ctx, draft.id);
  if (!sent.ok) return `Not sent: ${failureText(sent.failure, account)} ${stands}`;
  return told(
    choice,
    `Sent "${draft.subject}" to ${everyone.join(", ")} from ${account}. A copy is in Sent Items.`,
  );
}

/** Shows the draft as it will be and writes it as the reader chose, or says why not. */
export async function replaceDraft(
  api: ExtensionApi,
  opened: Opened,
  draftId: string,
  args: Record<string, unknown>,
  content: MailContent,
): Promise<string> {
  const isHtml = content.html !== undefined;
  const before = await readDraft(opened, draftId, isHtml);
  if (typeof before === "string") return before;
  const { draft, quote } = before;
  const unnamed = await checkMailNames(opened, args, { body: wordsOf(content) }, draft);
  if (unnamed !== null) return unnamed;
  const note = quote === null ? QUOTE_LOST : QUOTE_KEPT;
  // Our own pictures show in the text or are about to go: they are not files of the mail.
  const files = canChooseMail(api)
    ? before.files.filter((each) => !isOurPicture(each.contentId))
    : [];
  const lines = [...pictureLines(content), ...(isHtml ? [note] : [])];
  const choice = await askMail(
    api,
    {
      title: "Change a draft",
      summary: `Replace the text of the draft ${quoted(draft.subject)} in Drafts.`,
      content: [...lines, `New text:\n${content.text}`].join("\n"),
      details: `PATCH /me/messages/${draftId}`,
    },
    "draft",
    rewriteCard(draft, content, files, isHtml ? note : undefined),
  );
  if (typeof choice === "string") return choice;
  // What the reader edited on the card is what the draft says; the subject is only touched when they changed it.
  const { edited } = choice;
  const subject = edited?.subjectChanged ? edited.subject : undefined;
  const written = await writeText(opened, before, finalContent(content, edited), subject);
  if (typeof written === "string") return `${written}${unsavedEdit(choice)}`;
  const answer = await finish(opened, written, choice);
  return isHtml && quote === null ? `${answer}\n${QUOTE_GONE}` : answer;
}
