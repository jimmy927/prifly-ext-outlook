/**
 * The MCP tools every session sees as `mcp__prifly__outlook_*`. Reads run at
 * once; every write shows the reader a card first (`ask`, or for a mail
 * `askMail`, where the reader chooses draft or send) and makes no write call
 * when they cancel. This file holds the reads and the draft reply,
 * and puts every tool together; the writes live in compose.ts (send, reply,
 * forward), replace-draft.ts (new text for a draft) and changes.ts (move, flag, categories, read state, delete), the
 * generic Graph call in api-tool.ts and the reference reader in docs.ts.
 */

import type { ExtensionApi, ExtensionTool, ExtensionToolContext } from "@prifly/extension-api";
import { apiTools } from "./api-tool";
import { failureText } from "./auth";
import { changeTools } from "./changes";
import {
  ACCOUNT_PROPERTY,
  askBody,
  askMail,
  canChooseMail,
  clamp,
  DATA_NOTE,
  draftSaved,
  HTML_EDIT_NOTE,
  type MailChoice,
  type Opened,
  open,
  quoted,
  str,
  type ToolDeps,
  type ToolSpec,
  told,
  unsavedEdit,
  when,
} from "./common";
import { composeTools, mailScopes, READER_DECIDES, writeAnswer, writeDraft } from "./compose";
import { docsTool } from "./docs";
import { conversation, folders, inbox, message, search } from "./graph";
import type { ReplyKind } from "./graph-drafts";
import { linkTool } from "./link-tool";
import { answerCard, answerSubject, planAnswer } from "./mail-cards";
import { contentOf, isBlank, TEXT_PROPERTIES, writtenOf } from "./mail-content";
import { finalContent, type MailContent, wordsOf } from "./mail-html";
import { type Mail, oldestFirst, personLabel } from "./model";
import { NAMES_PROPERTY, NOT_NAMES_PROPERTY } from "./name-args";
import { checkMailNames } from "./names";
import { pictureLines } from "./outgoing-files";
import { replaceDraft } from "./replace-draft";
import { attachmentDir, saveAttachments } from "./save-attachments";
import { signInTool } from "./sign-in";

export type { ToolDeps } from "./common";

async function searchText(api: ExtensionApi, args: Record<string, unknown>, deps: ToolDeps) {
  const opened = await open(api, args, ["Mail.Read"], deps);
  if (typeof opened === "string") return opened;
  const query = str(args["query"]).trim();
  const max = clamp(args["max"], 15, 50);
  const found = query === "" ? await inbox(opened.ctx, max) : await search(opened.ctx, query, max);
  if (!found.ok) return failureText(found.failure, opened.account);
  if (found.value.length === 0) return "No mail matched.";
  const rows = found.value.map((mail) =>
    [
      mail.id,
      when(mail.received),
      personLabel(mail.from),
      mail.subject.replaceAll("|", "/"),
      mail.hasAttachments ? "attachments" : "-",
      mail.isRead ? "read" : "unread",
    ].join(" | "),
  );
  return [DATA_NOTE, "id | date | from | subject | attachments | read", ...rows].join("\n");
}

function header(mail: Mail): string[] {
  const lines = [`From: ${personLabel(mail.from)}`, `To: ${mail.to.map(personLabel).join(", ")}`];
  if (mail.cc.length > 0) lines.push(`Cc: ${mail.cc.map(personLabel).join(", ")}`);
  lines.push(`Date: ${when(mail.received)}`, `Subject: ${mail.subject}`, `Id: ${mail.id}`);
  if (mail.conversationId !== "") lines.push(`Conversation: ${mail.conversationId}`);
  if (mail.categories.length > 0) lines.push(`Categories: ${mail.categories.join(", ")}`);
  if (mail.flag.status !== "notFlagged") lines.push(`Flag: ${mail.flag.status}`);
  if (mail.webLink !== "") lines.push(`Open in Outlook: ${mail.webLink}`);
  return lines;
}

/** The mail a call names: one message, or a conversation oldest first; or why there is none. */
async function askedMails(
  { ctx, account }: Opened,
  args: Record<string, unknown>,
): Promise<[Mail, ...Mail[]] | string> {
  let conversationId = str(args["conversation_id"]).trim();
  let one: Mail | undefined;
  if (conversationId === "") {
    const found = await message(ctx, str(args["id"]));
    if (!found.ok) return failureText(found.failure, account);
    if (args["conversation"] !== true) return [found.value];
    one = found.value;
    conversationId = one.conversationId;
  }
  const all = await conversation(ctx, conversationId);
  if (!all.ok) return failureText(all.failure, account);
  const [first = one, ...rest] = oldestFirst(all.value);
  return first === undefined ? "There is no mail in that conversation." : [first, ...rest];
}

async function readText(
  api: ExtensionApi,
  args: Record<string, unknown>,
  ctx: ExtensionToolContext,
  deps: ToolDeps,
) {
  if (str(args["id"]) === "" && str(args["conversation_id"]).trim() === "") {
    return "Give the id of a message (outlook_search lists them), or a conversation_id.";
  }
  const opened = await open(api, args, ["Mail.Read"], deps);
  if (typeof opened === "string") return opened;
  const mails = await askedMails(opened, args);
  if (typeof mails === "string") return mails;
  const dir = attachmentDir(api, ctx, mails[0].conversationId);
  const counter = { next: 1 };
  const parts = [DATA_NOTE];
  for (const mail of mails) {
    const files = await saveAttachments(opened.ctx, opened.account, dir, mail, counter);
    const attached = files.length > 0 ? ["", "Attachments:", ...files] : [];
    parts.push(["", "---", ...header(mail), "", mail.body.trim(), ...attached].join("\n"));
  }
  return parts.join("\n");
}

async function foldersText(api: ExtensionApi, args: Record<string, unknown>, deps: ToolDeps) {
  const opened = await open(api, args, ["Mail.Read"], deps);
  if (typeof opened === "string") return opened;
  const found = await folders(opened.ctx);
  if (!found.ok) return failureText(found.failure, opened.account);
  const rows = found.value.map((f) => `${f.path} | ${f.unread} | ${f.total} | ${f.id}`);
  return ["folder | unread | total | id", ...rows].join("\n");
}

async function draftText(api: ExtensionApi, args: Record<string, unknown>, deps: ToolDeps) {
  const id = str(args["id"]);
  const replace = str(args["replace_draft_id"]);
  const written = writtenOf(args);
  if (typeof written === "string") return written;
  if (isBlank(written) || (id === "" && replace === "")) {
    return "Not done. Give the id of the message to answer, and the text of the reply in body (plain) or html (formatted).";
  }
  const content = await contentOf(args, written);
  if (typeof content === "string") return content;
  const opened = await open(api, args, mailScopes(api, ["Mail.ReadWrite"]), deps);
  if (typeof opened === "string") return opened;
  if (replace !== "") return replaceDraft(api, opened, replace, args, content);
  const original = await message(opened.ctx, id);
  if (!original.ok) return failureText(original.failure, opened.account);
  const unnamed = await checkMailNames(opened, args, { body: wordsOf(content) }, original.value);
  if (unnamed !== null) return unnamed;
  const all = args["all"] === true;
  const reply = canChooseMail(api) ? chosenReply : confirmedReply;
  return reply(api, opened, original.value, all, content);
}

/** A reply draft on an older prifly's confirm card: saved in Drafts when the reader confirms. */
async function confirmedReply(
  api: ExtensionApi,
  opened: Opened,
  original: Mail,
  all: boolean,
  content: MailContent,
): Promise<string> {
  const isHtml = content.html !== undefined;
  const inReplyTo = `In reply to: ${personLabel(original.from)}, ${quoted(original.subject)}`;
  const asked = await askBody(
    api,
    {
      title: "Save a reply draft",
      summary: `Save a ${all ? "reply-all" : "reply"} to ${quoted(original.subject)} in Drafts, not sent.`,
      content: [inReplyTo, ...pictureLines(content), "", content.text].join("\n"),
      details: `POST /me/messages/${original.id}/${all ? "createReplyAll" : "createReply"}`,
    },
    content.text,
    [inReplyTo, ...pictureLines(content), ...(isHtml ? [HTML_EDIT_NOTE] : [])],
  );
  if (typeof asked === "string") return asked;
  const { text } = asked;
  const plain = isHtml ? { plain: true as const } : {};
  const kind = all ? "replyAll" : "reply";
  const subject = answerSubject(original, kind);
  const changed = { subject, text, subjectChanged: false, ...plain };
  const edited = text === content.text ? {} : { edited: changed };
  const choice: MailChoice = { kind: "draft", chosen: false, ...edited };
  const made = await writeDraft(opened, original, kind, finalContent(content, choice.edited));
  if (typeof made === "string") return `${made}${unsavedEdit(choice)}`;
  if (made.failed !== null) return `Not finished: ${made.failed}${unsavedEdit(choice)}`;
  const saved = draftSaved("Reply draft saved", made.draft);
  if (choice.edited === undefined) return saved;
  return told({ ...choice, edited: { ...changed, subject: made.draft.subject } }, saved);
}

/**
 * A reply draft on prifly's two-way card: the reader chooses Save as draft
 * or Send now, and it is written as outlook_reply writes it, sent only on
 * their Send.
 */
async function chosenReply(
  api: ExtensionApi,
  opened: Opened,
  original: Mail,
  all: boolean,
  content: MailContent,
): Promise<string> {
  const kind: ReplyKind = all ? "replyAll" : "reply";
  const answer = planAnswer(original, { kind, content, files: [], forwardTo: [] }, opened.account);
  if (typeof answer === "string") return answer;
  const card = answerCard(answer, opened.account);
  // Without "choose-mail" this spec would be a confirm card; askMail is only reached with it.
  const choice = await askMail(
    api,
    { title: card.title, summary: card.summary, details: card.details },
    "draft",
    card,
  );
  if (typeof choice === "string") return choice;
  return writeAnswer(opened, answer, choice);
}

const readTools: ToolSpec[] = [
  {
    name: "outlook_search",
    description:
      "Search the reader's Outlook mail with KQL (from:ada subject:invoice received>=2026-10-01 hasattachments:true isread:false). " +
      "An empty query lists the newest inbox mail. Answers id | date | from | subject | attachments | read, newest first.",
    inputSchema: {
      type: "object",
      properties: {
        query: { type: "string", description: "A KQL search; empty for the newest inbox mail." },
        max: { type: "number", description: "How many results, 1 to 50 (default 15)." },
        account: ACCOUNT_PROPERTY,
      },
      additionalProperties: false,
    },
    run: (api, args, _ctx, deps) => searchText(api, args, deps),
  },
  {
    name: "outlook_read",
    description:
      "Read one Outlook mail by id (from outlook_search), or with conversation true the whole conversation, oldest first. " +
      "conversation_id reads a conversation too, and stays right when its mail is moved. " +
      "Attachments are saved to disk and their paths listed.",
    inputSchema: {
      type: "object",
      properties: {
        id: { type: "string", description: "The message id outlook_search gave." },
        conversation: { type: "boolean", description: "Read every message of its conversation." },
        conversation_id: {
          type: "string",
          description: "Instead of id: the conversation to read whole, from outlook_read.",
        },
        account: ACCOUNT_PROPERTY,
      },
      additionalProperties: false,
    },
    run: readText,
  },
  {
    name: "outlook_folders",
    description:
      "List the reader's mail folders (three levels deep) as folder path | unread | total | id. " +
      "outlook_move takes a folder's id, its path or name, or a well-known name such as archive.",
    inputSchema: {
      type: "object",
      properties: { account: ACCOUNT_PROPERTY },
      additionalProperties: false,
    },
    run: (api, args, _ctx, deps) => foldersText(api, args, deps),
  },
  {
    name: "outlook_draft_reply",
    description:
      "Proposes a reply to an Outlook mail, threaded under it, to keep in Drafts. To change a draft made earlier, pass its id as replace_draft_id. " +
      READER_DECIDES,
    inputSchema: {
      type: "object",
      properties: {
        id: {
          type: "string",
          description: "The id of the message to answer; ignored when replace_draft_id is given.",
        },
        ...TEXT_PROPERTIES,
        all: {
          type: "boolean",
          description: "Reply to everyone on the mail (default: the sender).",
        },
        replace_draft_id: {
          type: "string",
          description:
            "The id of a draft: its text is replaced instead of a new draft made. With html the mail it quotes is kept where it can be told from the old text (the answer says when not); with body the whole text is replaced.",
        },
        names: NAMES_PROPERTY,
        not_names: NOT_NAMES_PROPERTY,
        account: ACCOUNT_PROPERTY,
      },
      required: ["names"],
      additionalProperties: false,
    },
    run: (api, args, _ctx, deps) => draftText(api, args, deps),
  },
];

/** Runs one tool's work, and turns anything it throws into text. */
async function guarded(work: () => Promise<string>): Promise<string> {
  try {
    return await work();
  } catch (error) {
    return `Outlook could not do that: ${error instanceof Error ? error.message : String(error)}`;
  }
}

export function outlookTools(
  getApi: () => ExtensionApi | null,
  deps: ToolDeps = {},
): ExtensionTool[] {
  const specs = [
    ...readTools,
    ...composeTools,
    ...changeTools,
    ...apiTools,
    docsTool,
    linkTool,
    signInTool,
  ];
  return specs.map((spec) => ({
    name: spec.name,
    description: spec.description,
    inputSchema: spec.inputSchema,
    call: (args, ctx) =>
      guarded(async () => {
        const api = getApi();
        return api === null
          ? "The Outlook extension is not running."
          : spec.run(api, args, ctx, deps);
      }),
  }));
}
