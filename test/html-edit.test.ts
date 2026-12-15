import { beforeAll, expect, test } from "bun:test";
import type { CardMail } from "../common";
import { type EditAnswer, setup } from "./harness";
import { bodyOf, DRAFT, filesOf } from "./html-world";
import { onDisk, png } from "./pictures";

let paths: Record<string, string> = {};
beforeAll(async () => {
  paths = await onDisk({ "a.png": png(50), "b.png": png(60) });
});

const TEXT = () => ({
  html: "<p>one <b>two</b> [image:a] [image:b]</p>",
  inline_images: ["a", "b"].map((name) => ({ name, path: paths[`${name}.png`] })),
});
const SEND = () => ({ to: ["bob@example.com"], subject: "Hi", ...TEXT() });

type Change = Partial<NonNullable<EditAnswer>>;

function world(change: (mail: CardMail) => Change, editHtml = true) {
  const w = setup({
    editHtml,
    edit: (mail) => ({ choice: "send", subject: mail.subject, text: mail.text, ...change(mail) }),
  });
  w.graph.messages.push({ ...DRAFT });
  return w;
}

const sentBody = (w: ReturnType<typeof setup>) => w.graph.sent[0]?.["body"];
const editHtmlOf = (w: ReturnType<typeof setup>) =>
  (w.chooses[0]?.spec.mail as { editHtml?: boolean } | undefined)?.editHtml;

test("editHtml is passed only where prifly has it, and only for an HTML mail", async () => {
  const withIt = world(() => ({}));
  await withIt.fake.callTool("outlook_send", SEND());
  expect(editHtmlOf(withIt)).toBe(true);
  const plain = world(() => ({}));
  await plain.fake.callTool("outlook_reply", { id: "m1", body: "ok" });
  expect(plain.chooses[0]?.spec.mail).not.toHaveProperty("editHtml");
  const without = world(() => ({}), false);
  await without.fake.callTool("outlook_send", SEND());
  expect(without.chooses[0]?.spec.mail).not.toHaveProperty("editHtml");
});

test("HTML the reader changed goes out exactly, without the picture they took out, and the answer has its text", async () => {
  let left = "";
  const w = world((mail) => {
    const second = mail.images?.[1]?.id ?? "";
    left = `<div>ONE $& <i>two</i> <img src="cid:${second}"></div><table><tr><td>x</td></tr></table>`;
    return { html: left };
  });
  const answer = await w.fake.callTool("outlook_send", SEND());
  expect(sentBody(w)).toEqual({ contentType: "HTML", content: left });
  const files = w.graph.sent[0]?.["attachments"] as { name: string }[];
  expect(files.map((each) => each.name)).toEqual(["b.png"]);
  expect(answer).toContain("The reader edited the mail first.");
  expect(answer).toEndWith("Its text now:\nONE $& two\n\nx");
});

test("a reply's changed HTML goes above the quote as the reader left it, with no note in it", async () => {
  for (const [tool, args] of [
    ["outlook_reply", { id: "m1" }],
    ["outlook_draft_reply", { id: "m1" }],
  ] as const) {
    const w = world((mail) => ({ html: `${mail.html}<p>more</p>` }));
    await w.fake.callTool(tool, { ...args, ...TEXT() });
    const html = `${w.chooses[0]?.spec.mail.html}<p>more</p>`;
    expect(bodyOf(w.graph, "draft1")).toContain(`<body dir="ltr">${html}<div id="prifly-quoted">`);
    expect(bodyOf(w.graph, "draft1")).not.toContain("Below it");
    expect(filesOf(w.graph, "draft1").length).toBe(2);
  }
});

test("a changed text without html goes out as plain text without pictures, with the feature and without", async () => {
  for (const editHtml of [true, false]) {
    const w = world(() => ({ text: "Just\nthis" }), editHtml);
    const answer = await w.fake.callTool("outlook_send", SEND());
    expect(sentBody(w)).toEqual({ contentType: "Text", content: "Just\nthis" });
    expect(w.graph.sent[0]?.["attachments"]).toEqual([]);
    expect(answer).toContain("its formatting and any pictures were dropped");
    expect(answer).toEndWith("Its text now:\nJust\nthis");

    const reply = world(() => ({ text: "Just this" }), editHtml);
    await reply.fake.callTool("outlook_reply", { id: "m1", ...TEXT() });
    expect(reply.graph.bodies[0]?.body).toEqual({ comment: "Just this" });
    expect(bodyOf(reply.graph, "draft1")).toContain("divRplyFwdMsg");
    expect(reply.graph.attached.size).toBe(0);
  }
});

test("a changed subject alone keeps the HTML and its pictures", async () => {
  const w = world(() => ({ subject: "Other" }));
  const answer = await w.fake.callTool("outlook_send", SEND());
  expect(w.graph.sent[0]?.["subject"]).toBe("Other");
  expect(sentBody(w)).toEqual({ contentType: "HTML", content: w.chooses[0]?.spec.mail.html });
  expect(w.graph.sent[0]?.["attachments"]).toBeArrayOfSize(2);
  expect(answer).not.toContain("dropped");
  const reply = world(() => ({ subject: "RE: Other" }));
  await reply.fake.callTool("outlook_reply", { id: "m1", ...TEXT() });
  expect(reply.graph.sent[0]?.["subject"]).toBe("RE: Other");
  expect(bodyOf(reply.graph, "draft1")).toContain("<b>two</b>");
});

test("an untouched card is never an edit, also when it answers the same html", async () => {
  for (const change of [() => ({}), (mail: CardMail) => ({ html: mail.html ?? "" })]) {
    for (const [tool, args] of [
      ["outlook_send", SEND()],
      ["outlook_reply", { id: "m1", ...TEXT() }],
      ["outlook_draft_reply", { replace_draft_id: "d1", ...TEXT() }],
    ] as const) {
      const w = world(change);
      expect(await w.fake.callTool(tool, args)).not.toContain("edited");
    }
  }
});

test("an answered html is not read where the edit was not asked for", async () => {
  const w = world(() => ({ html: "<p>x</p>" }), false);
  await w.fake.callTool("outlook_send", SEND());
  expect(sentBody(w)).toEqual({ contentType: "HTML", content: w.chooses[0]?.spec.mail.html });
});

test("confirm-edit: unedited the HTML goes out, edited the text alone", async () => {
  for (const [tool, args] of [
    ["outlook_reply", { id: "m1" }],
    ["outlook_draft_reply", { id: "m1" }],
  ] as const) {
    const same = setup({ confirmEdit: (content) => content });
    await same.fake.callTool(tool, { ...args, ...TEXT() });
    expect((same.fake.confirms[0] as { summary: string }).summary).toContain(
      "Pictures in the text: a",
    );
    expect(bodyOf(same.graph, "draft1")).toContain("<b>two</b>");
    const other = setup({ confirmEdit: () => "Short" });
    const answer = await other.fake.callTool(tool, { ...args, ...TEXT() });
    expect(other.graph.bodies[0]?.body).toEqual({ comment: "Short" });
    expect(answer).toContain("were dropped");
  }
});

test("when the text cannot be written, the answer keeps the words the reader had edited", async () => {
  for (const args of [{ id: "m1" }, { replace_draft_id: "d1" }]) {
    const w = world(() => ({ html: "<p>my own words</p>" }));
    w.graph.failOn = /^PATCH/;
    const answer = await w.fake.callTool("outlook_draft_reply", { ...args, ...TEXT() });
    expect(answer).toStartWith("Not ");
    expect(answer).toEndWith("Its text:\nmy own words");
  }
});

test("when the mail or its draft cannot be made, the answer keeps the words the reader had edited", async () => {
  const cases: [string, Record<string, unknown>, RegExp][] = [
    ["outlook_send", SEND(), /sendMail$/],
    ["outlook_reply", { id: "m1", ...TEXT() }, /createReply$/],
    ["outlook_reply", { id: "m1", body: "plain" }, /createReply$/],
    ["outlook_reply_all", { id: "m3", ...TEXT() }, /createReplyAll$/],
    ["outlook_forward", { id: "m1", to: ["dana@example.com"], ...TEXT() }, /createForward$/],
    ["outlook_draft_reply", { id: "m1", ...TEXT() }, /createReply$/],
  ];
  for (const [tool, args, failOn] of cases) {
    const w = world(() => ({ text: "my own words" }));
    w.graph.failOn = failOn;
    const answer = await w.fake.callTool(tool, args);
    expect(answer, tool).toContain("It broke");
    expect(answer, tool).toEndWith("Its text:\nmy own words");
  }
  const saved = world(() => ({ choice: "draft", text: "my own words" }));
  saved.graph.failOn = /^POST \/me\/messages$/;
  expect(await saved.fake.callTool("outlook_send", SEND())).toEndWith("Its text:\nmy own words");
});

test("confirm-edit: a reply draft that cannot be made or filled keeps the edited words in the answer", async () => {
  const w = setup({ confirmEdit: () => "my own words" });
  w.graph.failOn = /createReply$/;
  const answer = await w.fake.callTool("outlook_draft_reply", { id: "m1", ...TEXT() });
  expect(answer).toEndWith('Its subject: "RE: Contract for review". Its text:\nmy own words');
});
