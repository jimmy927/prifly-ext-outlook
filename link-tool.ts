/**
 * `outlook_link`: the calling session says which mail it works on, and the
 * mail then shows on its banner. It changes only what prifly remembers, never
 * the mailbox, so there is no confirm card.
 */

import type { ExtensionApi, ExtensionToolContext } from "@prifly/extension-api";
import { failureText } from "./auth";
import { ACCOUNT_PROPERTY, type Opened, open, str, type ToolDeps, type ToolSpec } from "./common";
import { message } from "./graph";
import { readNow } from "./mail-face";
import { addLink, canRemember, mailKey, removeLink } from "./mail-state";

const TOO_OLD = "Not linked: this prifly cannot keep links between sessions and mail. Update it.";

/** The conversation a call names, by its own id or one of its messages'; or why there is none. */
async function conversationOf(
  opened: Opened,
  args: Record<string, unknown>,
): Promise<{ conversation: string } | string> {
  const conversation = str(args["conversation_id"]).trim();
  if (conversation !== "") return { conversation };
  const found = await message(opened.ctx, str(args["id"]).trim());
  return found.ok
    ? { conversation: found.value.conversationId }
    : failureText(found.failure, opened.account);
}

async function linkText(
  api: ExtensionApi,
  args: Record<string, unknown>,
  ctx: ExtensionToolContext,
  deps: ToolDeps,
): Promise<string> {
  if (str(args["id"]).trim() === "" && str(args["conversation_id"]).trim() === "") {
    return "Give the id of a message (outlook_search lists them), or a conversation_id.";
  }
  const world = deps.getWorld?.() ?? null;
  if (world === null || !canRemember(api)) return TOO_OLD;
  const opened = await open(api, args, ["Mail.Read"], deps);
  if (typeof opened === "string") return opened;
  const { account } = opened;
  const named = await conversationOf(opened, args);
  if (typeof named === "string") return named;
  const { conversation } = named;
  if (args["unlink"] === true) {
    await world.change((state) => removeLink(state, ctx.session, { account, conversation }));
    return "This session is no longer linked to that mail.";
  }
  const { face } = await readNow(opened.ctx, account, conversation);
  const link = world.linkTo(mailKey(account, conversation), face);
  await world.change((state) => addLink(state, ctx.session, link));
  void world.refresh();
  return `This session is linked to “${link.subject}” from ${link.from}.`;
}

export const linkTool: ToolSpec = {
  name: "outlook_link",
  description:
    "Links this session to the Outlook conversation it works on, so the mail shows on the session's banner and turns blue when a new message comes; `unlink: true` takes it off again. Changes only what prifly shows, never the mailbox.",
  inputSchema: {
    type: "object",
    properties: {
      id: {
        type: "string",
        description: "The id of any message of the conversation, from outlook_search.",
      },
      conversation_id: {
        type: "string",
        description: "The conversation itself, from outlook_read; used instead of id.",
      },
      unlink: { type: "boolean", description: "Take the link away instead (default false)." },
      account: ACCOUNT_PROPERTY,
    },
    additionalProperties: false,
  },
  run: linkText,
};
