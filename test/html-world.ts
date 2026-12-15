/** What the HTML mail tests share: a draft to rewrite, and reading what Graph was given. */

import { record } from "../model";
import { ADA, BOB, type FakeGraph, mail, who } from "./fake-graph";
import type { Entry } from "./fake-list";

/** A draft in the mailbox, for replace_draft_id. */
export const DRAFT = mail({
  id: "d1",
  conversationId: "convA",
  subject: "RE: Contract for review",
  isDraft: true,
  from: who(ADA),
  toRecipients: [who(BOB)],
  receivedDateTime: "2026-10-11T10:00:00Z",
  body: { contentType: "text", content: "Old" },
});

/** A message's stored body. */
export const bodyOf = (graph: FakeGraph, id: string): string =>
  String(record(graph.messages.find((each) => each["id"] === id)?.["body"])["content"]);

/** The files on a message, as Graph keeps them. */
export const filesOf = (graph: FakeGraph, id: string): Entry[] =>
  (graph.files.get(id) ?? []).map((each) => each.meta);

/** The calls that changed the mailbox. */
export const writesOf = (graph: FakeGraph): string[] =>
  graph.calls.filter((call) => !call.startsWith("GET "));
