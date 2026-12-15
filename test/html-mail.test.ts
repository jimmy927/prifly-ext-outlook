import { beforeAll, expect, test } from "bun:test";
import { mailText, styledMail } from "../mail-layout";
import { isWrite, setup } from "./harness";
import { DRAFT } from "./html-world";
import { gif, jpeg, onDisk, png, webp } from "./pictures";

let at: Record<string, string> = {};

beforeAll(async () => {
  at = await onDisk({
    "pool.png": png(1200),
    "pier.jpg": jpeg(400, 300),
    "dot.gif": gif(16),
    "new.webp": webp(),
    "hidden.png": webp(),
    "cut.png": png(100).subarray(0, 40),
    "text.png": "not a picture",
    "big.png": new Uint8Array([...png(10), ...new Uint8Array(2 * 1024 * 1024)]),
    "big.pdf": new Uint8Array(2 * 1024 * 1024),
    "note.txt": "a small note",
  });
});

const picture = (name: string, file: string) => ({ name, path: at[file] });
const HTML = "<p>see <b>this</b>:</p><p>[image:pool]</p>";
const SEND = { to: ["bob@example.com"], subject: "Lunch?", not_names: ["Lunch"] };

/** Every way to propose a mail, without what it says. */
const TOOLS: [string, Record<string, unknown>][] = [
  ["outlook_send", SEND],
  ["outlook_reply", { id: "m1" }],
  ["outlook_reply_all", { id: "m3" }],
  ["outlook_forward", { id: "m1", to: ["dana@example.com"] }],
  ["outlook_draft_reply", { id: "m1" }],
  ["outlook_draft_reply", { replace_draft_id: "d1" }],
];

function world(options: Parameters<typeof setup>[0]) {
  const w = setup(options);
  w.graph.messages.push({ ...DRAFT });
  return w;
}

for (const [tool, args] of TOOLS) {
  const label = `${tool} ${JSON.stringify(args)}`;
  const isForward = tool === "outlook_forward";

  test(`${label}: html wins over body, and the card has the styled HTML, its text and its pictures`, async () => {
    const w = world({ choose: "draft" });
    await w.fake.callTool(tool, {
      ...args,
      body: "the **other** one",
      html: HTML,
      inline_images: [picture("pool", "pool.png")],
    });
    const card = w.chooses[0]?.spec.mail;
    const [image] = card?.images ?? [];
    expect(image).toMatchObject({ name: "pool", mimeType: "image/png" });
    expect(image?.bytes).toEqual(png(1200));
    expect(card?.html).toBe(
      styledMail(
        `<p>see <b>this</b>:</p><p><img src="cid:${image?.id}" alt="pool" width="680" style="width:680px;max-width:100%;height:auto"></p>`,
      ),
    );
    expect(card?.text).toBe("see this:\n\n[image: pool]");
    expect(card?.text).toBe(mailText(card?.html ?? ""));
    expect(w.chooses[0]?.spec.summary).toContain("with 1 picture");
  });

  test(`${label}: neither body nor html is refused before any card${isForward ? ", but a forward may be bare" : ""}`, async () => {
    for (const blank of [{}, { html: " " }, { body: " ", html: "<p> </p>" }]) {
      if (tool === "outlook_send" && "body" in blank) continue; // Its subject alone, below.
      const w = world({ choose: "draft" });
      const answer = await w.fake.callTool(tool, { ...args, ...blank });
      if (isForward) {
        expect(answer).toStartWith("The reader saved it in Drafts");
        expect(w.graph.bodies[0]?.body["comment"]).toBe("");
        continue;
      }
      expect(answer).toStartWith("Not done");
      expect(answer).toContain("html");
      expect(w.chooses).toEqual([]);
      expect(w.graph.calls.filter(isWrite)).toEqual([]);
    }
  });

  test(`${label}: a bad picture, marker or table is refused before any card`, async () => {
    const image = picture("pool", "pool.png");
    const bad: [Record<string, unknown>, string][] = [
      [{ html: HTML }, "[image:pool] names no picture"],
      [{ body: "see [image:pool]" }, "[image:pool] names no picture"],
      [{ html: "<p>hi</p>", inline_images: [image] }, '"pool" is placed nowhere'],
      [{ body: "hi", inline_images: [image] }, '"pool" is placed nowhere'],
      [
        { html: HTML, inline_images: [image, picture("pool", "dot.gif")] },
        'two inline images are named "pool"',
      ],
      [{ html: HTML, inline_images: [picture("pool", "new.webp")] }, "classic Outlook cannot draw"],
      [
        { html: HTML, inline_images: [picture("pool", "hidden.png")] },
        "classic Outlook cannot draw",
      ],
      [{ html: HTML, inline_images: [picture("pool", "cut.png")] }, "damaged"],
      [{ html: HTML, inline_images: [picture("pool", "text.png")] }, "not a png, jpeg or gif"],
      [
        { html: HTML, inline_images: [{ name: "pool", path: "/nowhere/x.png" }] },
        "there is no file at",
      ],
      [{ html: HTML, inline_images: [{ name: "pool" }] }, "needs a name and a path"],
      [{ html: HTML, inline_images: "x" }, "must be a list"],
      [{ html: `<table><tr>${"<td>x</td>".repeat(5)}</tr></table>` }, "5 columns"],
      [{ body: "**bold**" }, "in `html`"],
    ];
    for (const [given, why] of bad) {
      const w = world({ choose: "send" });
      const answer = await w.fake.callTool(tool, { ...args, ...given });
      expect(answer).toStartWith("Not done");
      expect(answer).toContain(why);
      expect(w.chooses).toEqual([]);
      expect(w.fake.confirms).toEqual([]);
      expect(w.graph.calls.filter(isWrite)).toEqual([]);
    }
  });

  test(`${label}: a name in html is checked as in body; a picture's name is not one`, async () => {
    const w = world({ choose: "draft" });
    const named = await w.fake.callTool(tool, {
      ...args,
      html: "<table><tr><td>The plan</td><td>Hej G&ouml;<b>ran</b></td></tr></table>",
    });
    expect(named).toContain('have no source: "Göran"');
    expect(named).not.toContain('"The"');
    expect(w.chooses).toEqual([]);
    const pictured = await w.fake.callTool(tool, {
      ...args,
      html: "<p>[image:Göran Persson]The plan</p>",
      inline_images: [picture("Göran Persson", "dot.gif")],
    });
    expect(pictured).not.toStartWith("Not done");
  });
}

test("outlook_send: a subject alone goes out only with an explicit blank body", async () => {
  const w = world({ choose: "draft" });
  expect(await w.fake.callTool("outlook_send", SEND)).toStartWith("Not done");
  expect(await w.fake.callTool("outlook_send", { ...SEND, body: "" })).toStartWith("The reader");
  expect(await w.fake.callTool("outlook_send", { ...SEND, subject: "", body: "" })).toStartWith(
    "Not done",
  );
});

test("outlook_send: sent and saved, the mail is HTML with its pictures inline and its files beside them", async () => {
  for (const choose of ["send", "draft"]) {
    const w = world({ choose });
    await w.fake.callTool("outlook_send", {
      ...SEND,
      html: "<p>[image:pool] and [image:pier]</p>",
      inline_images: [picture("pool", "pool.png"), picture("pier", "pier.jpg")],
      attachments: [at["note.txt"]],
    });
    const body = w.graph.bodies[0]?.body ?? {};
    const mail = (choose === "send" ? body["message"] : body) as Record<string, unknown>;
    const card = w.chooses[0]?.spec.mail;
    expect(mail["body"]).toEqual({ contentType: "HTML", content: card?.html });
    const files = mail["attachments"] as Record<string, unknown>[];
    expect(files.map((each) => [each["name"], each["isInline"], each["contentId"]])).toEqual([
      ["note.txt", undefined, undefined],
      ["pool.png", true, card?.images?.[0]?.id],
      ["pier.jpg", true, card?.images?.[1]?.id],
    ]);
    expect(files[2]).toMatchObject({
      "@odata.type": "#microsoft.graph.fileAttachment",
      contentType: "image/jpeg",
      contentBytes: Buffer.from(jpeg(400, 300)).toString("base64"),
    });
  }
});

test("outlook_send: a body with pictures goes out as HTML that reads the same", async () => {
  const w = world({ choose: "send" });
  await w.fake.callTool("outlook_send", {
    ...SEND,
    body: "a < b & c\n- one\n\n[image:a & b]\n\nbye",
    inline_images: [picture("a & b", "dot.gif")],
  });
  const card = w.chooses[0]?.spec.mail;
  expect(card?.text).toBe("a < b & c\n- one\n\n[image: a & b]\n\nbye");
  expect(card?.html).toContain(`alt="a &amp; b" width="16"`);
});

test("pictures and attachments share the 3 MB", async () => {
  const w = world({ choose: "send" });
  const big = { ...SEND, html: "[image:big]", inline_images: [picture("big", "big.png")] };
  expect(await w.fake.callTool("outlook_send", big)).toStartWith("The reader sent it");
  const both = await w.fake.callTool("outlook_send", { ...big, attachments: [at["big.pdf"]] });
  expect(both).toContain("more than 3.0 MB in all");
  expect(w.graph.sent.length).toBe(1);
});

test("an older prifly's confirm card lists the pictures and shows the text, for every tool", async () => {
  for (const [tool, args] of TOOLS) {
    const w = world({});
    await w.fake.callTool(tool, {
      ...args,
      html: HTML,
      inline_images: [picture("pool", "pool.png")],
    });
    const card = w.fake.confirms[0];
    expect(card?.content, tool).toContain("Pictures in the text: pool (1 KB)");
    expect(card?.content, tool).toContain("see this:\n\n[image: pool]");
    expect(card?.content, tool).not.toContain("<p");
    expect(JSON.stringify(w.graph.bodies), tool).toContain("see <b>this</b>");
  }
});

test("no mail tool's schema requires body, and every one takes html and inline_images", () => {
  const { fake } = setup();
  for (const name of new Set(TOOLS.map(([tool]) => tool))) {
    const schema = fake.tools().find((each) => each.name === name)?.inputSchema as {
      properties: Record<string, unknown>;
      required: string[];
    };
    expect(schema.required).not.toContain("body");
    expect(Object.keys(schema.properties)).toEqual(
      expect.arrayContaining(["body", "html", "inline_images"]),
    );
  }
});
