import { beforeAll, expect, test } from "bun:test";
import { fileOn, mailbox, quoteHtml, who } from "./fake-graph";
import { setup } from "./harness";
import { bodyOf, filesOf, writesOf } from "./html-world";
import { onDisk, png } from "./pictures";

let pool = "";
beforeAll(async () => {
  pool = (await onDisk({ "pool.png": png(50) }))["pool.png"] ?? "";
});

const MARK = '<div id="prifly-quoted"></div>';
const ORIGINAL = mailbox()[0] ?? {};
const args = () => ({
  id: "m1",
  html: "<p>costs $& and $1 [image:pool]</p>",
  inline_images: [{ name: "pool", path: pool }],
});

/** A world where the mail answered shows a picture of its own. */
function world(options: Parameters<typeof setup>[0]) {
  const w = setup(options);
  const meta = { contentId: "logo@quoted" };
  const logo = fileOn("a9", "logo.png", "image/png", { inline: true });
  w.graph.files.set("m1", [{ ...logo, meta: { ...logo.meta, ...meta } }]);
  return w;
}

const WAYS: [string, Record<string, unknown>, string][] = [
  ["outlook_reply", {}, "createReply"],
  ["outlook_reply_all", {}, "createReplyAll"],
  ["outlook_forward", { to: ["dana@example.com"] }, "createForward"],
  ["outlook_draft_reply", {}, "createReply"],
  ["outlook_draft_reply", { all: true }, "createReplyAll"],
];

for (const [tool, extra, action] of WAYS) {
  test(`${tool} ${JSON.stringify(extra)}: the HTML stands above Outlook's quote, which is untouched`, async () => {
    const w = world({ choose: "send" });
    const answer = await w.fake.callTool(tool, { ...args(), ...extra });
    expect(answer).toStartWith("The reader sent it");
    expect(writesOf(w.graph)).toEqual([
      `POST /me/messages/m1/${action}`,
      "PATCH /me/messages/draft1",
      "POST /me/messages/draft1/attachments",
      "POST /me/messages/draft1/send",
    ]);
    const created = w.graph.bodies[0]?.body ?? {};
    expect(created).not.toHaveProperty("comment");
    expect(created).not.toHaveProperty("message");
    const card = w.chooses[0]?.spec.mail;
    expect(bodyOf(w.graph, "draft1")).toBe(
      `<html><head><style>p {margin:0}</style></head><body dir="ltr">${card?.html}${MARK}${quoteHtml(ORIGINAL)}</body></html>`,
    );
    const ids = filesOf(w.graph, "draft1").map((each) => each["contentId"]);
    expect(ids).toEqual(["logo@quoted", card?.images?.[0]?.id]);
    expect(filesOf(w.graph, "draft1")[1]).toMatchObject({ isInline: true });
  });
}

test("the quoted-mail note is in the summary, not in the card's HTML or text, nor in the mail", async () => {
  const w = world({ choose: "send" });
  await w.fake.callTool("outlook_reply", args());
  const spec = w.chooses[0]?.spec;
  expect(spec?.summary).toContain("(Below it: the quoted mail from Bob Builder");
  expect(spec?.mail.html).not.toContain("Below it");
  expect(spec?.mail.text).not.toContain("Below it");
  expect(bodyOf(w.graph, "draft1")).not.toContain("Below it");
});

test("a draft Graph gives as text is quoted as HTML that reads the same", async () => {
  const w = world({ choose: "draft" });
  const provider = w.graph.provider;
  // A Graph that ignores the preference.
  w.connections.connections.fetch = async (_id, request) => {
    const answer = await provider(request as Request);
    if (!(request as Request).url.includes("draft1?") || (request as Request).method !== "GET")
      return answer;
    return Response.json({ body: { contentType: "text", content: "From: Bob\n\n1 < 2" } });
  };
  await w.fake.callTool("outlook_reply", { id: "m1", html: "<p>ok</p>" });
  expect(bodyOf(w.graph, "draft1")).toEndWith(`${MARK}<p>From: Bob</p>\n<p>1 &lt; 2</p>`);
});

test("a draft Outlook addresses otherwise is not sent, and has the text", async () => {
  const w = world({ choose: "send" });
  w.graph.draftTo = [who({ name: "Eve", address: "eve@example.com" })];
  const answer = await w.fake.callTool("outlook_reply", args());
  expect(answer).toStartWith("Not sent: Outlook addressed it to eve@example.com");
  expect(w.graph.sent).toEqual([]);
  expect(bodyOf(w.graph, "draft1")).toContain("costs $& and $1");
});

const FAILS: [string, RegExp, string][] = [
  ["reading the draft", /^GET \/me\/messages\/draft1$/, "could not be read"],
  ["writing the text", /^PATCH/, "could not be put in the draft"],
  ["a picture", /attachments$/, 'the picture "pool" could not be added'],
  ["sending", /\/send$/, "It broke"],
];

for (const [what, failOn, why] of FAILS) {
  test(`${what} fails after the draft is made: the answer says what, that nothing was sent, and where the draft is`, async () => {
    for (const [tool, choose] of [
      ["outlook_reply", "send"],
      ["outlook_reply", "draft"],
      ["outlook_draft_reply", undefined],
    ] as const) {
      const w = world(choose === undefined ? {} : { choose });
      w.graph.failOn = failOn;
      const answer = await w.fake.callTool(tool, args());
      expect(w.graph.sent).toEqual([]);
      if (what === "sending" && choose !== "send") continue;
      expect(answer).toContain(why);
      expect(answer).toMatch(/Not sent|Nothing was sent/);
      expect(answer).toContain("draft1");
      expect(answer).not.toMatch(/reader sent|Reply draft saved/);
    }
  });
}
