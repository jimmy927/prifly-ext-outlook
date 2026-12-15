import { beforeAll, expect, test } from "bun:test";
import { body, fileOn, mailbox, quoteHtml } from "./fake-graph";
import { setup } from "./harness";
import { bodyOf, DRAFT, filesOf, writesOf } from "./html-world";
import { onDisk, png } from "./pictures";

let paths: Record<string, string> = {};
beforeAll(async () => {
  paths = await onDisk({ "a.png": png(50), "b.png": png(60) });
});

const MARK = '<div id="prifly-quoted"></div>';
const QUOTE = quoteHtml(mailbox()[0] ?? {});
const image = (name: string) => ({ name, path: paths[`${name}.png`] });
const SECOND = () => ({
  replace_draft_id: "draft1",
  html: "<p>second $& [image:b]</p>",
  inline_images: [image("b")],
});

/** A reply draft made with html and one picture, quoting a mail that shows one of its own. */
async function drafted(options: Parameters<typeof setup>[0] = { choose: "draft" }) {
  const w = setup(options);
  const logo = fileOn("a9", "logo.png", "image/png", { inline: true });
  w.graph.files.set("m1", [{ ...logo, meta: { ...logo.meta, contentId: "logo@quoted" } }]);
  await w.fake.callTool("outlook_draft_reply", {
    id: "m1",
    html: "<p>first [image:a]</p>",
    inline_images: [image("a")],
  });
  w.graph.calls.length = 0;
  return w;
}

const names = (w: { graph: Parameters<typeof filesOf>[0] }) =>
  filesOf(w.graph, "draft1").map((each) => each["name"]);

test("a rewrite keeps the quote and its picture, adds the new picture and removes our old one", async () => {
  const w = await drafted();
  const answer = await w.fake.callTool("outlook_draft_reply", SECOND());
  expect(writesOf(w.graph).map((call) => call.replace(/att\d+/, "att"))).toEqual([
    "POST /me/messages/draft1/attachments",
    "PATCH /me/messages/draft1",
    "DELETE /me/messages/draft1/attachments/att",
  ]);
  const card = w.chooses[1]?.spec;
  expect(card?.summary).toContain("the mail the draft quotes, kept as it is");
  // Our old picture is not shown as a file of the mail; the quoted mail's is, as before.
  expect(card?.mail.attachments?.map((each) => each.filename)).toEqual(["logo.png"]);
  expect(bodyOf(w.graph, "draft1")).toContain(
    `<body dir="ltr">${card?.mail.html}${MARK}${QUOTE}</body>`,
  );
  expect(bodyOf(w.graph, "draft1")).not.toContain("first");
  expect(names(w)).toEqual(["logo.png", "b.png"]);
  expect(answer).not.toContain("told from it");
});

for (const contentId of ["prifly_earlier", "<prifly_earlier>"]) {
  test(`a picture of ours that the quote shows stays: ${contentId}`, async () => {
    const w = await drafted();
    const own = fileOn("q1", "earlier.png", "image/png", { inline: true });
    const files = w.graph.files.get("draft1") ?? [];
    files.push({ ...own, meta: { ...own.meta, contentId } });
    w.graph.change("draft1", {
      body: {
        contentType: "html",
        content: `<body>Old${MARK}${QUOTE}<img src="cid:prifly_earlier"></body>`,
      },
    });
    await w.fake.callTool("outlook_draft_reply", SECOND());
    expect(names(w)).toEqual(["logo.png", "earlier.png", "b.png"]);
  });
}

test("a draft whose quote cannot be told is replaced whole, and the card and the answer say so", async () => {
  const w = await drafted();
  w.graph.messages.push({ ...DRAFT });
  const answer = await w.fake.callTool("outlook_draft_reply", {
    replace_draft_id: "d1",
    html: "<p>new</p>",
  });
  const card = w.chooses[1]?.spec;
  expect(card?.summary).toContain("no quoted mail could be told from it");
  expect(bodyOf(w.graph, "d1")).toBe(card?.mail.html ?? "");
  expect(answer).toContain("no quoted mail could be told from it");
});

test("a rewrite with body replaces the whole text as before, and our picture goes", async () => {
  const w = await drafted();
  await w.fake.callTool("outlook_draft_reply", { replace_draft_id: "draft1", body: "plain" });
  expect(w.graph.messages.find((each) => each["id"] === "draft1")?.["body"]).toEqual(body("plain"));
  expect(names(w)).toEqual(["logo.png"]);
});

test("a text the reader made plain still goes above the quote the card said is kept", async () => {
  const w = await drafted({
    edit: (mail) => ({
      choice: "send",
      subject: mail.subject,
      text: mail.text.includes("second") ? "1 < 2\nbye" : mail.text,
    }),
  });
  w.graph.messages.forEach(
    (each) => void Object.assign(each, { isDraft: each["id"] === "draft1" }),
  );
  w.graph.sent.length = 0;
  const answer = await w.fake.callTool("outlook_draft_reply", SECOND());
  expect(bodyOf(w.graph, "draft1")).toMatch(/1 &lt; 2<br>bye<\/p><\/div><div id="prifly-quoted">/);
  expect(bodyOf(w.graph, "draft1")).toContain(QUOTE);
  expect(names(w)).toEqual(["logo.png"]);
  expect(answer).toContain("were dropped");
});

const FAILS: [string, RegExp, string, boolean][] = [
  ["the files cannot be read", /^GET .*attachments$/, "Nothing was changed or sent", false],
  ["a picture cannot be added", /^POST .*attachments$/, "still has its old text", false],
  ["the text cannot be changed", /^PATCH/, "still has its old text", false],
  ["an old picture cannot be removed", /^DELETE/, "could not be removed", true],
  ["it cannot be sent", /\/send$/, "with the new text", true],
];

for (const [what, failOn, why, written] of FAILS) {
  test(`${what}: the answer says how the draft stands, and nothing is sent`, async () => {
    const w = await drafted();
    Object.assign(w.fake.api, { chooseMail: async () => "send" });
    w.graph.failOn = failOn;
    const answer = await w.fake.callTool("outlook_draft_reply", SECOND());
    expect(answer).toStartWith("Not ");
    expect(answer).toContain(why);
    expect(w.graph.sent).toEqual([]);
    expect(bodyOf(w.graph, "draft1")).toContain(written ? "second" : "first");
    expect(names(w)).toContain(what.startsWith("it") ? "b.png" : "a.png");
  });
}

test("a Graph that refuses to select the content id is asked for the whole files", async () => {
  const w = await drafted();
  const { provider } = w.graph;
  w.connections.connections.fetch = async (_id, request) => {
    const given = request as Request;
    if (given.url.includes("contentId")) {
      return Response.json({ error: { code: "BadRequest", message: "no" } }, { status: 400 });
    }
    return provider(given);
  };
  await w.fake.callTool("outlook_draft_reply", SECOND());
  expect(names(w)).toEqual(["logo.png", "b.png"]);
});

test("a picture or text that fails after some pictures were added says they are on the draft", async () => {
  const w = await drafted();
  w.graph.failOn = /^PATCH/;
  const answer = await w.fake.callTool("outlook_draft_reply", SECOND());
  expect(names(w)).toEqual(["logo.png", "a.png", "b.png"]);
  expect(answer).toContain("It also carries 1 of the new pictures");
  w.graph.failOn = null;
  await w.fake.callTool("outlook_draft_reply", SECOND());
  expect(names(w)).toEqual(["logo.png", "b.png"]);
});

test("what changes in the quote while the card is open is kept, and a quote lost meanwhile stops the write", async () => {
  for (const [now, written] of [
    [`<body>Old${MARK}${QUOTE}<p>added in Outlook</p></body>`, true],
    ["<body>All new text</body>", false],
  ] as const) {
    const w = await drafted();
    Object.assign(w.fake.api, {
      chooseMail: async () => {
        w.graph.change("draft1", { body: { contentType: "html", content: now } });
        return "draft";
      },
    });
    const answer = await w.fake.callTool("outlook_draft_reply", SECOND());
    if (written) {
      expect(bodyOf(w.graph, "draft1")).toContain("second");
      expect(bodyOf(w.graph, "draft1")).toEndWith(`${MARK}${QUOTE}<p>added in Outlook</p></body>`);
    } else {
      expect(answer).toStartWith("Not done: the draft changed while the card was open");
      expect(bodyOf(w.graph, "draft1")).toBe(now);
      expect(writesOf(w.graph)).toEqual([]);
    }
  }
});
