import { expect, test } from "bun:test";
import { markdownInBody, refuseMarkdown } from "../markdown";
import { mail, who } from "./fake-graph";
import { isWrite, setup } from "./harness";

const REFUSED: [string, string, string][] = [
  ["bold stars", "Hej **viktigt** idag", "**viktigt**"],
  ["bold underscores", "Hej __viktigt__ idag", "__viktigt__"],
  ["italic star", "Hej *viktigt* idag", "*viktigt*"],
  ["heading", "Hej\n\n## Agenda\nmer", "## Agenda"],
  ["link", "Se [sidan](https://example.com/a) nu", "[sidan](https://example.com/a)"],
  ["table", "a | b\n|---|---|\n1 | 2", "|---|---|"],
];

for (const [name, body, snippet] of REFUSED) {
  test(`markdownInBody flags ${name}`, () => {
    expect(markdownInBody(body)).toBe(snippet);
  });
}

const PLAIN: [string, string][] = [
  ["dash bullets", "Att göra:\n- ett\n- två"],
  ["star bullets", "Att göra:\n* ett\n* två"],
  ["multiplication", "Det blir 5 * 3 totalt, och 2 * 4 också."],
  ["snake_case", "Kolla fältet user_profile_id och my_var_name."],
  ["single underscores", "Det var _precis_ så."],
  ["hash without space", "Ärende #1234 är löst."],
  ["bare url", "Se https://example.com/a?b=1 för mer."],
  ["brackets without a url", "Se [bilaga] och (kopia)."],
];

for (const [name, body] of PLAIN) {
  test(`markdownInBody passes ${name}`, () => {
    expect(markdownInBody(body)).toBeNull();
  });
}

test("the snippet is trimmed and at most 60 characters", () => {
  const found = markdownInBody(`start **${"ord ".repeat(40)}slut** end`) ?? "";
  expect(found.length).toBeLessThanOrEqual(60);
  expect(found.startsWith("**ord")).toBe(true);
});

const FIXTURE =
  "**Luncher och träffar med folk i nätverket** — de är precis det **Inte ett bolag** är till för.";

test("the Swedish mail that went out with bold stars is refused, with the refusal text", () => {
  expect(refuseMarkdown(FIXTURE)).toBe(
    "Not done: `body` holds Markdown (`**Luncher och träffar med folk i nätverket**`), which no mail client draws: the recipient would see the asterisks and brackets. Pass the formatting as HTML in `html` instead (<b>, <h3>, <a href>, <ul>, <table>), or write `body` as the words alone (emphasis from the sentence, a heading as a line of its own, a link as the bare URL).",
  );
  expect(refuseMarkdown("Ingen markdown här.")).toBeNull();
});

const DRAFT = mail({
  id: "d1",
  conversationId: "convA",
  subject: "RE: Contract for review",
  isDraft: true,
  from: who({ name: "Ada Lovelace", address: "ada@example.com" }),
  toRecipients: [who({ name: "Bob Builder", address: "bob@example.com" })],
  receivedDateTime: "2026-10-11T10:00:00Z",
});

const TOOLS: [string, Record<string, unknown>][] = [
  ["outlook_send", { to: ["bob@example.com"], subject: "Lunch?", body: FIXTURE }],
  ["outlook_reply", { id: "m1", body: FIXTURE }],
  ["outlook_reply_all", { id: "m3", body: FIXTURE }],
  ["outlook_forward", { id: "m1", to: ["dana@example.com"], body: FIXTURE }],
  ["outlook_draft_reply", { id: "m1", body: FIXTURE }],
  ["outlook_draft_reply", { id: "m1", body: FIXTURE, replace_draft_id: "d1" }],
];

test("every mail tool answers Not done for a Markdown body: no card, no Graph write", async () => {
  for (const [tool, args] of TOOLS) {
    const { fake, graph, chooses } = setup({ choose: "send" });
    graph.messages.push({ ...DRAFT });
    const answer = await fake.callTool(tool, args);
    expect(answer, tool).toStartWith("Not done: `body` holds Markdown");
    expect(fake.confirms.length, tool).toBe(0);
    expect(chooses.length, tool).toBe(0);
    expect(graph.calls.filter(isWrite), tool).toEqual([]);
  }
});

test("a body the reader edits on the card is never refused", async () => {
  const { fake, graph } = setup({
    edit: (shown) => ({ choice: "draft", subject: shown.subject, text: FIXTURE }),
  });
  const answer = await fake.callTool("outlook_send", {
    to: ["bob@example.com"],
    subject: "Lunch?",
    body: "Noon?",
    not_names: ["Lunch", "Noon"],
  });
  expect(answer).not.toStartWith("Not done");
  expect(graph.calls.filter(isWrite).length).toBe(1);
});
