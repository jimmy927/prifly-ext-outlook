/**
 * What the fake Graph does to one message: a draft made of it, its files
 * added, read and removed, sent, moved and changed; and a body in the type
 * the request prefers, as the real Graph gives it.
 */

import { mailText } from "../mail-layout";
import { ADA, type FakeGraph, mail, WELL_KNOWN, who } from "./fake-graph";
import { type Entry, error, type StoredAttachment } from "./fake-list";

type Person = { emailAddress: { address: string } };
const addressOf = (entry: unknown) => (entry as Person).emailAddress.address;
const notAda = (entry: unknown) => addressOf(entry) !== ADA.address;

/** A body as `Prefer: outlook.body-content-type` asks for it; text is what Graph gives for HTML then. */
function bodyAs(stored: Entry, type: "html" | "text"): Entry {
  const content = String(stored["content"]);
  const isHtml = String(stored["contentType"]).toLowerCase() === "html";
  if (isHtml === (type === "html")) return { contentType: type, content };
  if (isHtml) return { contentType: type, content: mailText(content) };
  const escaped = content.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/\r?\n/g, "<br>");
  return { contentType: type, content: `<html><head></head><body>${escaped}</body></html>` };
}

/** The HTML a draft of an answer has when it is made: the comment, then Outlook's quote of the original. */
export const quoteHtml = (original: Entry): string =>
  `<hr style="display:inline-block; width:98%"><div id="divRplyFwdMsg" dir="ltr"><b>From:</b> ${String(
    (original["from"] as Person & { emailAddress: { name: string } }).emailAddress.name,
  )}<br><b>Sent:</b> Friday<br><b>Subject:</b> ${String(original["subject"])}</div>` +
  `<div>${String((original["body"] as Entry)["content"])} Costs $& and $1.<img src="cid:logo@quoted"></div>`;

/** One message's body in the type the request asked for, as the real Graph gives it. */
export const asPreferred = async (answered: Response, type: "html" | "text"): Promise<Response> => {
  if (!answered.ok || answered.headers.get("Content-Type")?.includes("json") !== true) {
    return answered;
  }
  const json = (await answered.json()) as Entry;
  const stored = json["body"] as Entry | undefined;
  const given = stored === undefined ? json : { ...json, body: bodyAs(stored, type) };
  return Response.json(given, { status: answered.status, headers: answered.headers });
};

/** A new mail as Graph saves it in Drafts from `POST /me/messages`, the `n`th draft made. */
export const savedDraft = (json: Entry, n: number): Entry =>
  mail({
    ...json,
    id: `draft${n}`,
    conversationId: `conv-draft${n}`,
    isDraft: true,
    parentFolderId: "f-drafts",
    from: who(ADA),
    receivedDateTime: "2026-10-11T10:00:00Z",
  });

/** The draft `createReply`, `createReplyAll` or `createForward` makes, the `n`th; `draftTo` overrides its recipients. */
function answerDraft(
  original: Entry,
  kind: string,
  json: Entry,
  n: number,
  draftTo: Entry[] | null,
): Entry {
  const replyTo = original["replyTo"] as Entry[];
  const sender = replyTo.length > 0 ? replyTo : [original["from"] as Entry];
  const others = (field: string) => (original[field] as Entry[]).filter(notAda);
  const to: Record<string, () => Entry[]> = {
    createReply: () => sender,
    createReplyAll: () => [...sender, ...others("toRecipients")],
    createForward: () => json["toRecipients"] as Entry[],
  };
  const cc = kind === "createReplyAll" && draftTo === null ? others("ccRecipients") : [];
  return mail({
    id: `draft${n}`,
    conversationId: original["conversationId"],
    subject: `${kind === "createForward" ? "FW" : "RE"}: ${String(original["subject"]).replace(/^RE: /, "")}`,
    isDraft: true,
    parentFolderId: "f-drafts",
    from: who(ADA),
    toRecipients: draftTo ?? to[kind]?.(),
    ccRecipients: cc,
    receivedDateTime: "2026-10-11T10:00:00Z",
    body: {
      contentType: "html",
      content: `<html><head><style>p {margin:0}</style></head><body dir="ltr">${String(json["comment"] ?? "")}${quoteHtml(original)}</body></html>`,
    },
  });
}

/** Answers "METHOD /me/messages/{id}/rest" for a message that was found. */
export function messageRoutes(
  graph: FakeGraph,
  tools: {
    touch: (message: Entry) => void;
    filesOf: (id: string) => StoredAttachment[];
    /** The number of the next draft. */
    count: () => number;
  },
) {
  const { touch, filesOf, count } = tools;
  let attachCount = 0;
  const createDraft = (found: Entry, rest: string, json: Entry): Response => {
    const draft = answerDraft(found, rest, json, count(), graph.draftTo);
    if (graph.draftBody !== null) draft["body"] = graph.draftBody;
    // The pictures the original shows in its text come along with the quote.
    const id = String(draft["id"]);
    graph.files.set(
      id,
      filesOf(String(found["id"])).filter((each) => each.meta["isInline"]),
    );
    graph.messages.push(draft);
    return Response.json(draft, { status: 201 });
  };

  /** What can be done to one message, by "METHOD rest-of-path". */
  const onMessage: Record<string, (found: Entry, json: Entry) => Response> = {
    "PATCH ": (found, json) => {
      graph.change(String(found["id"]), json);
      return Response.json(found);
    },
    "POST createReply": (found, json) => createDraft(found, "createReply", json),
    "POST createReplyAll": (found, json) => createDraft(found, "createReplyAll", json),
    "POST createForward": (found, json) => createDraft(found, "createForward", json),
    "POST attachments": (found, json) => {
      const list = graph.attached.get(String(found["id"])) ?? [];
      list.push(json);
      graph.attached.set(String(found["id"]), list);
      const { contentBytes, ...meta } = json;
      const bytes = new Uint8Array(Buffer.from(String(contentBytes), "base64"));
      const id = `att${++attachCount}`;
      const stored = { meta: { isInline: false, ...meta, id, size: bytes.length }, bytes };
      graph.files.set(String(found["id"]), [...filesOf(String(found["id"])), stored]);
      return Response.json({ id, ...json }, { status: 201 });
    },
    "POST send": (found) => {
      Object.assign(found, { isDraft: false, parentFolderId: "f-sent" });
      touch(found);
      graph.sent.push(found);
      return new Response(null, { status: 202 });
    },
    "POST move": (found, json) => {
      const old = String(found["id"]);
      const to = String(json["destinationId"]);
      found["id"] = `${old}-moved`;
      found["parentFolderId"] = WELL_KNOWN[to] ?? to;
      graph.files.set(`${old}-moved`, filesOf(old));
      graph.files.delete(old);
      touch(found);
      return Response.json(found, { status: 201 });
    },
  };

  const messageAnswer = (method: string, found: Entry, rest: string, json: Entry): Response => {
    const route = onMessage[`${method} ${rest}`];
    const file = method === "DELETE" ? /^attachments\/([^/]+)$/.exec(rest)?.[1] : undefined;
    if (file !== undefined) {
      const id = String(found["id"]);
      graph.files.set(
        id,
        filesOf(id).filter((each) => each.meta["id"] !== file),
      );
      return new Response(null, { status: 204 });
    }
    return route === undefined ? attachmentAnswer(String(found["id"]), rest) : route(found, json);
  };

  const attachmentAnswer = (id: string, rest: string): Response => {
    const stored = filesOf(id);
    if (rest === "attachments") return Response.json({ value: stored.map((s) => s.meta) });
    const one = /^attachments\/([^/]+)(\/\$value)?$/.exec(rest);
    const found = stored.find((s) => s.meta["id"] === one?.[1]);
    if (one === null || found === undefined) return error(404, "NotFound", `No route ${rest}`);
    return one[2] === undefined ? Response.json(found.meta) : new Response(found.bytes);
  };
  return messageAnswer;
}
