import { expect, test } from "bun:test";
import type { Opened } from "../common";
import { parseNameArgs } from "../name-args";
import { capitalisedRuns, capitalisedWords } from "../name-words";
import { checkMailNames, ownText } from "../names";
import { body, mail, who } from "./fake-graph";
import { ACCOUNT, setup } from "./harness";

/** An opened mailbox holding these messages, each as its own conversation. */
function mailbox(...messages: [id: string, from: string, text: string][]): Opened {
  const w = setup();
  for (const [id, name, text] of messages) {
    w.graph.messages.push(
      mail({
        id,
        conversationId: `conv-${id}`,
        subject: "Topic",
        from: who({ name, address: `${id}@example.com` }),
        toRecipients: [],
        receivedDateTime: "2026-10-05T07:00:00Z",
        body: body(text),
      }),
    );
  }
  const ctx = { connections: w.connections.connections, connection: ACCOUNT.id };
  return { ctx, account: ACCOUNT.account };
}

const check = (opened: Opened, text: string, names: unknown) =>
  checkMailNames(opened, { names }, { body: text });

const source = (id: string) => ({ kind: "mail", id });

test("whole words, case-insensitive, diacritics significant", async () => {
  const opened = mailbox(["a", "André Göransson", "x"]);
  const ok = (name: string, text: string) => check(opened, text, [{ name, source: source("a") }]);
  expect(await ok("André Göransson", "Hej André")).toBeNull();
  expect(await ok("andré göransson", "Hej André")).toBeNull();
  expect(await ok("Andre", "Hej Andre")).toContain('"Andre" is not in mail a');
  expect(await ok("Andre", "Hej Andre")).toContain('"André"');
  expect(await ok("Goransson", "Hej Goransson")).toContain('"Göransson"');
  // A prefix of a word is not the word.
  expect(await ok("And", "Hej And")).toContain('"And" is not in mail a');
  // NFC: a decomposed name matches the composed one.
  expect(await ok("André", "Hej André")).toBeNull();
});

test("addresses and links in a sender's body are no written names", async () => {
  const opened = mailbox([
    "a",
    "Göran Persson",
    "Regards\nGöran Persson\ngoran.persson@example.com\nlinkedin.com/in/goran\nhttps://example.com/goran\ngöran.persson@exempel.se, goran.se",
  ]);
  const ok = (name: string) => check(opened, `Hej ${name}`, [{ name, source: source("a") }]);
  const refused = await ok("Goran");
  expect(refused).toContain('"Goran" is not in mail a');
  expect(refused).toContain('"Göran"');
  expect(await ok("Göran")).toBeNull();
});

test("links with a query, port or fragment, and non-ASCII addresses, are no written name", async () => {
  const opened = mailbox([
    "a",
    "Dana",
    "https://example.com?contact=goran https://example.com:8080/goran https://example.com#goran https://goran_p.example.com/\nexample.com?contact=goran goran_p.example.com:8080#goran\nandré.berg@example.com\nAnna anna@example.com Karlsson",
  ]);
  for (const name of ["Goran", "Andre", "André", "Berg", "Anna Karlsson"]) {
    const answer = await check(opened, `Hej ${name}`, [{ name, source: source("a") }]);
    expect(answer).toContain(`"${name}" is not`);
  }
});

test("a name joined to an address by a comma or semicolon stays evidence", async () => {
  const opened = mailbox([
    "a",
    "Dana",
    "Göran Persson,goran@example.com\nÅke Lind;ake.lind@example.com",
  ]);
  for (const name of ["Göran Persson", "Åke Lind"]) {
    expect(await check(opened, `Hej ${name}`, [{ name, source: source("a") }])).toBeNull();
  }
});

test("a link or bare domain as a display name is no written name", async () => {
  const opened = mailbox(
    ["a", "linkedin.com/in/goran", "x"],
    ["b", "Ulrika Holm (goran@example.com)", "x"],
  );
  const ok = (name: string, id: string) =>
    check(opened, `Hej ${name}`, [{ name, source: source(id) }]);
  expect(await ok("Goran", "a")).toContain('"Goran" is not in mail a');
  expect(await ok("Goran", "b")).toContain('"Goran" is not in mail b');
  expect(await ok("Ulrika Holm", "b")).toBeNull();
});

test("a full name is adjacent words or Surname, First; hyphens and apostrophes stay inside names", async () => {
  const opened = mailbox(["a", "Ek, Kerstin", "Anna-Lena O'Brien is on it. Anna and Ek."]);
  const ok = (name: string) => check(opened, `Hej ${name}`, [{ name, source: source("a") }]);
  expect(await ok("Kerstin Ek")).toBeNull();
  expect(await ok("Ek Kerstin")).toContain("is not written as one name");
  expect(await ok("Anna-Lena O'Brien")).toBeNull();
  expect(await ok("Anna Lena")).toContain('"Anna Lena" is not');
  expect(await ok("Anna Ek")).toContain("is not written as one name");
});

test("ownText drops quoted lines and everything after an attribution line", () => {
  expect(ownText("Hi\n> quoted\nBye")).toBe("Hi\nBye");
  expect(ownText("Hi\nOn Mon, 5 Oct 2026 at 09:00, Ada\n<a@example.com> wrote:\n> x")).toBe("Hi");
  expect(ownText("Hej\nDen mån 5 okt skrev Ada:\nHej Anna")).toBe("Hej");
  expect(ownText("Hallo\nAm 5. Okt. schrieb Ada:\nHallo Anna")).toBe("Hallo");
  expect(ownText("Hi\n-----Original Message-----\nFrom: A")).toBe("Hi");
  expect(ownText("Hi\nFrom: A\nSent: Monday\nTo: B")).toBe("Hi");
});

test("capitalisedWords: greeting names and sentence starts are found, function words and noise skipped", () => {
  expect(capitalisedWords("Hej Anna,\n\nMaryam sa det. Tack, Kalle")).toEqual([
    "Anna",
    "Maryam",
    "Kalle",
  ]);
  expect(capitalisedWords("Dear Anna,\nBest Regards, Bob")).toEqual(["Anna", "Bob"]);
  expect(capitalisedWords("Guten Morgen Herr Müller")).toEqual(["Herr", "Müller"]);
  expect(
    capitalisedWords(
      "On Monday and Tuesday in March, see https://X.com/Anna, mail Bo@x.se, PDF, A4 and [image:Anna] Måndag Dezember",
    ),
  ).toEqual([]);
  // Mid-sentence capitals count; lowercase words do not.
  expect(capitalisedWords("we met anna and Peter")).toEqual(["Peter"]);
  expect(capitalisedWords("Anna-Lena och O'Brien")).toEqual(["Anna-Lena", "O'Brien"]);
});

test("a genitive ending is covered, and a name close to a given one is pointed out", async () => {
  const opened = mailbox();
  const names = [{ name: "Göran", source: { kind: "reader" } }];
  expect(await check(opened, "Hej Görans, Göran's och Görans'", names)).toBeNull();
  expect(await check(opened, "Hej Goran", names)).toContain('close to "göran"');
});

test("parseNameArgs reads every entry and names every malformed one", () => {
  expect(
    parseNameArgs({
      names: [
        { name: " Anna Sol ", source: { kind: "mail", id: " conv1 " } },
        { name: "Eva", source: { kind: "other", where: "LinkedIn profile of Eva" } },
        { name: "Ola", source: { kind: "reader" } },
      ],
      not_names: ["Acme"],
    }),
  ).toEqual({
    entries: [
      { name: "Anna Sol", source: { kind: "mail", id: "conv1" } },
      { name: "Eva", source: { kind: "other", where: "LinkedIn profile of Eva" } },
      { name: "Ola", source: { kind: "reader" } },
    ],
    notNames: ["Acme"],
  });
  expect(parseNameArgs({})).toContain("`names` is required");
  expect(parseNameArgs({ names: "Anna" })).toContain("`names` is required");
  const bad = parseNameArgs({
    names: [
      null,
      { name: "A" },
      { name: "B", source: { kind: "web" } },
      { name: "C", source: { kind: "other", where: "" } },
    ],
    not_names: [1],
  });
  expect(bad).toContain("names[0] is not an object");
  expect(bad).toContain("names[1] (A) has no source");
  expect(bad).toContain('names[2] (B): source.kind must be "mail", "other" or "reader"');
  expect(bad).toContain('names[3] (C): an "other" source needs `where`');
  expect(bad).toContain("`not_names` must be an array of strings");
});

test("English contractions are no names, but Anna's and O'Brien still are found", () => {
  for (const apostrophe of ["'", "’"]) {
    const text = `Hello,\nI${apostrophe}ll send it tomorrow, and I${apostrophe}m free. It${apostrophe}s fine. We${apostrophe}re set. Don${apostrophe}t worry. Here${apostrophe}s the plan. Also I${apostrophe}d like Anna${apostrophe}s help and O${apostrophe}Brien${apostrophe}s too.`;
    expect(capitalisedWords(text).map((each) => each.replaceAll("’", "'"))).toEqual([
      "Anna's",
      "O'Brien's",
    ]);
  }
  // A name that is a function word is still caught after a greeting.
  expect(capitalisedWords("Hi Will,\nHej Can")).toEqual(["Will", "Can"]);
});

test("a non-breaking space joins the words of a full name", () => {
  const runs = capitalisedRuns(`Hej Anna${String.fromCharCode(0xa0)}Berg`, false, new Set());
  expect(runs.map((run) => run.map((token) => token.word))).toEqual([["Anna", "Berg"]]);
});
