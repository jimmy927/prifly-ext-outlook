import { expect, test } from "bun:test";
import { body, mail, who } from "./fake-graph";
import { isWrite, setup } from "./harness";
import { withNames } from "./name-mail";

/** A draft in convA, for replace_draft_id. */
const DRAFT = mail({
  id: "d1",
  conversationId: "convA",
  subject: "RE: Contract for review",
  isDraft: true,
  parentFolderId: "f-drafts",
  from: who({ name: "Ada Lovelace", address: "ada@example.com" }),
  toRecipients: [who({ name: "Bob Builder", address: "bob@example.com" })],
  receivedDateTime: "2026-10-11T10:00:00Z",
  body: body("Old text."),
});

function started(options: Parameters<typeof setup>[0] = {}) {
  const w = setup(options);
  withNames(w.graph);
  w.graph.messages.push({ ...DRAFT });
  return w;
}

type World = ReturnType<typeof started>;
type Entry = { name: string; source: Record<string, unknown> };
const fromMail = (id: string): Entry["source"] => ({ kind: "mail", id });
const named = (name: string, id: string): Entry => ({ name, source: fromMail(id) });
const asked = (name: string): Entry => ({ name, source: { kind: "reader" } });

/** The five tools that propose a mail (six ways in), each given `text` as what the session wrote. */
const TOOLS: [string, string, (text: string) => Record<string, unknown>][] = [
  [
    "outlook_send",
    "outlook_send",
    (text) => ({ to: ["x@example.com"], subject: "Hej", body: text }),
  ],
  ["outlook_reply", "outlook_reply", (text) => ({ id: "m1", body: text })],
  ["outlook_reply_all", "outlook_reply_all", (text) => ({ id: "m1", body: text })],
  [
    "outlook_forward",
    "outlook_forward",
    (text) => ({ id: "m1", to: ["x@example.com"], body: text }),
  ],
  ["outlook_draft_reply", "outlook_draft_reply", (text) => ({ id: "m1", body: text })],
  [
    "outlook_draft_reply (replace)",
    "outlook_draft_reply",
    (text) => ({ replace_draft_id: "d1", body: text }),
  ],
];

const writes = (w: World) => w.graph.calls.filter(isWrite);

/** Nothing reached the reader or the mailbox. */
function untouched(w: World): void {
  expect(w.fake.confirms).toEqual([]);
  expect(w.chooses).toEqual([]);
  expect(writes(w)).toEqual([]);
  expect(w.graph.sent).toEqual([]);
}

/** A card was shown, once, and the answer is not a refusal. */
function shown(w: World, answer: string): void {
  expect(answer).not.toStartWith("Not done");
  expect(w.fake.confirms.length + w.chooses.length).toBe(1);
}

const SAVED = "The reader saved it in Drafts: ";

for (const [label, tool, args] of TOOLS) {
  const call = (w: World, text: string, extra: Record<string, unknown>) =>
    w.fake.callAsIs(tool, { ...args(text), ...extra });
  const isNew = tool === "outlook_send";

  test(`${label}: a misspelled name is refused with the close spelling, and no card appears`, async () => {
    const w = started({ choose: "send" });
    const answer = await call(w, "Hej Goran,\nSee you.", {
      names: [named("Goran Persson", "convGoran")],
    });
    expect(answer).toStartWith("Not done: ");
    expect(answer).toContain('"Goran Persson" is not in mail convGoran');
    expect(answer).toContain('"Göran"');
    expect(answer).toContain("candidate to check");
    untouched(w);
  });

  test(`${label}: a name with a source in the mailbox gets its card, unchanged`, async () => {
    const w = started({ choose: "send" });
    const answer = await call(w, "Hej Göran,\nSee you.", {
      names: [named("Göran Persson", "convGoran")],
    });
    expect(answer).toStartWith("The reader sent it: ");
    expect(w.chooses.length).toBe(1);
    expect(w.chooses[0]?.spec.mail.text).toStartWith("Hej Göran,\nSee you.");
  });

  test(`${label}: names is required, and a malformed entry is named`, async () => {
    const w = started();
    expect(await w.fake.callAsIs(tool, args("Hello"))).toStartWith("Not done: `names` is required");
    const bad = await call(w, "Hello", {
      names: [
        "Anna",
        { name: "", source: fromMail("convGoran") },
        { name: "Eva", source: { kind: "mail" } },
      ],
      not_names: "Acme",
    });
    expect(bad).toContain("names[0] is not an object");
    expect(bad).toContain("names[1] has no name");
    expect(bad).toContain("names[2] (Eva): a mail source needs the conversation or message id");
    expect(bad).toContain("`not_names` must be an array of strings");
    untouched(w);
  });

  test(`${label}: "other" without where is refused, with where it passes`, async () => {
    const w = started();
    for (const source of [{ kind: "other" }, { kind: "other", where: "  " }]) {
      const without = await call(w, "Hej Kalle,", { names: [{ name: "Kalle", source }] });
      expect(without).toContain('an "other" source needs `where`');
    }
    untouched(w);
    const given = await call(w, "Hej Kalle,", {
      names: [{ name: "Kalle", source: { kind: "other", where: "HubSpot contact 4711" } }],
    });
    shown(w, given);
  });

  test(`${label}: a name only in the reader's own mail or in quoted history is refused`, async () => {
    const w = started();
    for (const id of ["convSent", "convMoved", "convQuoted", "convHeader", "convUnique"]) {
      const answer = await call(w, "Hello Maryam Berg", { names: [named("Maryam Berg", id)] });
      expect(answer).toContain(`"Maryam Berg" is not in mail ${id}`);
    }
    const draft = await call(w, "Dear Zebediah Quux", {
      names: [named("Zebediah Quux", "convDraft")],
    });
    expect(draft).toContain('"Zebediah Quux" is not in mail convDraft');
    untouched(w);
  });

  test(`${label}: an address standing as a display name is no written name`, async () => {
    const w = started();
    const answer = await call(w, "Hej Kalle Anka", { names: [named("Kalle Anka", "convBare")] });
    expect(answer).toContain('"Kalle Anka" is not in mail convBare');
    untouched(w);
  });

  test(`${label}: what the sender wrote, their From and Cc names, and the reader's From are sources`, async () => {
    const w = started({ choose: "draft" });
    const answer = await call(w, "Hej Kerstin Ek, Maria Lind och Ada", {
      names: [
        named("Kerstin Ek", "convUnique"),
        named("Maria Lind", "convGoran"),
        named("Ada", "convSent"),
      ],
    });
    expect(answer).toStartWith(SAVED);
  });

  test(`${label}: a message id is a source, and "Surname, First" matches`, async () => {
    const w = started({ choose: "draft" });
    const answer = await call(w, "Hej Pär Öberg och Kerstin Ek", {
      names: [named("Pär Öberg", "m51"), named("Kerstin Ek", "convEk")],
    });
    expect(answer).toStartWith(SAVED);
    const before = writes(w).length;
    const wrong = await call(w, "Hej Eva Nord", { names: [named("Eva Nord", "m51")] });
    expect(wrong).toContain('"Eva Nord" is not in mail m51');
    expect(writes(w).length).toBe(before);
  });

  test(`${label}: diacritics are significant`, async () => {
    const w = started();
    const answer = await call(w, "Hej Pär Oberg", { names: [named("Pär Oberg", "m51")] });
    expect(answer).toContain('"Pär Oberg" is not in mail m51');
    expect(answer).toContain('"Öberg"');
    untouched(w);
  });

  test(`${label}: an unreadable source is refused, never taken as verified`, async () => {
    const w = started();
    const answer = await call(w, "Hej Göran,", { names: [named("Göran Persson", "nope")] });
    expect(answer).toContain('the mail source nope for "Göran Persson" could not be read');
    expect(answer).toContain("404");
    untouched(w);
  });

  test(`${label}: a capitalised word after a greeting or at the start of a sentence needs a source`, async () => {
    const w = started();
    const refused = await call(w, "Hej Anna,\n\nMaryam sa att det går bra. Sedan kom Kalle.", {
      names: [],
    });
    for (const word of ['"Anna"', '"Maryam"', '"Kalle"', "`names`", "`not_names`"]) {
      expect(refused).toContain(word);
    }
    untouched(w);
    const fine = await call(w, "Hej Anna,\n\nMaryam sa att det går bra.", {
      names: [asked("Anna"), asked("Maryam")],
    });
    shown(w, fine);
  });

  test(`${label}: a genitive ending is covered by the name`, async () => {
    const w = started();
    const answer = await call(w, "Annas bil, Anna's hus och Lars' båt.", {
      names: [asked("Anna"), asked("Lars")],
    });
    shown(w, answer);
  });

  test(`${label}: not_names covers a word that is no person`, async () => {
    const w = started();
    const refused = await call(w, "We meet at Acme in Stockholm.", { names: [] });
    expect(refused).toContain('"Acme"');
    expect(refused).toContain('"Stockholm"');
    untouched(w);
    const fine = await call(w, "We meet at Acme in Stockholm.", {
      names: [],
      not_names: ["Acme", "Stockholm"],
    });
    shown(w, fine);
  });

  test(`${label}: skipped words need nothing, and a listed name in no text is harmless`, async () => {
    const w = started();
    const answer = await call(
      w,
      "Hello,\nSee you on Tuesday 5 October. The PDF is at https://Example.com/Anna and mail Anna@example.com, ticket AB12. Tack, bästa hälsningar",
      { names: [named("Zed Zorro", "nope"), asked("Qux")] },
    );
    shown(w, answer);
  });

  test(`${label}: the reader's own edits on the card are not checked`, async () => {
    const w = started({
      edit: (card) => ({ choice: "send", subject: card.subject, text: "Hej Gorån, Qvux" }),
    });
    const answer = await call(w, "Hello", { names: [] });
    expect(answer).toStartWith("The reader sent it: ");
    expect(answer).toContain("Hej Gorån, Qvux");
  });

  test(`${label}: a recombined full name is refused with two names entries`, async () => {
    const w = started({ choose: "draft" });
    const names = [asked("Anna Berg"), asked("Per Karlsson")];
    const refused = await call(w, "Hej Anna Karlsson", { names });
    expect(refused).toContain('"Anna Karlsson"');
    expect(refused).toContain("not together as one name");
    untouched(w);
    const fine = await call(w, "Hej Anna Berg och Per", { names });
    expect(fine).toStartWith(SAVED);
  });

  if (isNew) {
    test(`${label}: names in the subject are checked`, async () => {
      const w = started();
      const answer = await w.fake.callAsIs(tool, {
        to: ["x@example.com"],
        subject: "Offer for Kalle",
        body: "Hello",
        names: [],
      });
      expect(answer).toContain('"Offer"');
      expect(answer).toContain('"Kalle"');
      untouched(w);
    });

    test(`${label}: a recipient with a display name is refused as no address`, async () => {
      const w = started();
      const answer = await w.fake.callAsIs(tool, {
        to: ["Kalle Anka <k@example.com>"],
        subject: "Hej",
        body: "Hello",
        names: [],
      });
      expect(answer).toStartWith("Not done: not an email address");
      untouched(w);
    });

    test(`${label}: a new mail has no conversation to read names from`, async () => {
      const w = started();
      const answer = await call(w, "Hej Ada Lovelace", { names: [] });
      expect(answer).toContain('"Ada"');
      expect(answer).toContain('"Lovelace"');
      untouched(w);
    });
  } else {
    test(`${label}: the From names of the conversation being answered need no entry`, async () => {
      const w = started({ choose: "draft" });
      const answer = await call(w, "Hej Ada Lovelace och Bob Builder", { names: [] });
      expect(answer).toStartWith(SAVED);
      const before = writes(w).length;
      // Dana is only on a Cc of that conversation.
      const other = await call(w, "Hej Dana", { names: [] });
      expect(other).toContain('"Dana"');
      expect(writes(w).length).toBe(before);
    });
  }
}

test("outlook_forward scans the session's note, never the forwarded text", async () => {
  const w = started({ choose: "send" });
  // m7 quotes Maryam Berg and names Ada, and m9 names Acme.
  for (const id of ["m7", "m9"]) {
    const answer = await w.fake.callAsIs("outlook_forward", {
      id,
      to: ["x@example.com"],
      body: "FYI",
      names: [],
    });
    expect(answer).toStartWith("The reader sent it: ");
  }
  const refused = await w.fake.callAsIs("outlook_forward", {
    id: "m9",
    to: ["x@example.com"],
    body: "FYI, ask Kalle",
    names: [],
  });
  expect(refused).toContain('"Kalle"');
  expect(w.graph.sent.length).toBe(2);
});

test("a reply's inherited subject and recipients are not scanned", async () => {
  const w = started({ choose: "send" });
  // m3's subject "Partner Center notice" and its recipients need no entry.
  const answer = await w.fake.callAsIs("outlook_reply_all", { id: "m3", body: "Yes.", names: [] });
  expect(answer).toStartWith("The reader sent it: ");
});

test("a conversation being answered that cannot be read is refused with a clear error", async () => {
  const w = started({ choose: "send" });
  const answer = await w.fake.callAsIs("outlook_reply", { id: "mbad", body: "Yes.", names: [] });
  expect(answer).toStartWith("Not done: the conversation being answered could not be read (");
  expect(answer).toContain("400");
  untouched(w);
});

test("every problem comes in one answer: sources, unreadable ones and uncovered words", async () => {
  const w = started();
  const answer = await w.fake.callAsIs("outlook_send", {
    to: ["x@example.com"],
    subject: "Hej",
    body: "Hej Goran, Anna and Mariam ask about Acme.",
    names: [named("Goran Persson", "convGoran"), named("Anna Sol", "nope")],
  });
  expect(answer).toContain('"Goran Persson" is not in mail convGoran');
  expect(answer).toContain("could not be read");
  expect(answer).toContain('"Mariam"');
  expect(answer).toContain('"Acme"');
  untouched(w);
});

test("a recombined full name is refused in a reply, though each word is known from the conversation", async () => {
  const w = started({ choose: "draft" });
  const reply = (text: string) =>
    w.fake.callAsIs("outlook_reply", { id: "m100", body: text, names: [] });
  const refused = await reply("Hej Anna Karlsson, tack.");
  expect(refused).toStartWith("Not done: ");
  expect(refused).toContain('"Anna Karlsson"');
  untouched(w);
  const both = await reply("Hej Anna Karlsson, Per Berg och Maryam.");
  expect(both).toContain('"Anna Karlsson", "Per Berg"');
  expect(both).toContain('"Maryam"');
  for (const fine of [
    "Hej Anna Berg",
    "Hej Per Karlsson och Anna Berg",
    "Hej Anna, hej Karlsson",
    "Anna Bergs bil",
    "Hej Anna.\nKarlsson sa nej.",
  ]) {
    expect(await reply(fine)).toStartWith(SAVED);
  }
});

test("Surname, First evidence, a not_names word and a greeting do not break a full name", async () => {
  const w = started({ choose: "draft" });
  // m40's sender is written "Ek, Kerstin".
  const reply = (text: string, extra = {}) =>
    w.fake.callAsIs("outlook_reply", { id: "m40", body: text, names: [], ...extra });
  expect(await reply("Hej Kerstin Ek")).toStartWith(SAVED);
  expect(await reply("Acme Kerstin Ek", { not_names: ["Acme"] })).toStartWith(SAVED);
  expect(await reply("Hello Kerstin Ek")).toStartWith(SAVED);
  expect(await reply("Kerstin and Ek")).toStartWith(SAVED);
});

test("a mail source asks for read access where the tool alone would ask only to send", async () => {
  const account = {
    id: "ms-1",
    provider: "microsoft" as const,
    account: "ada@example.com",
    scopes: ["User.Read", "Mail.Send"],
  };
  const w = started({ accounts: [account] });
  const answer = await w.fake.callAsIs("outlook_send", {
    to: ["x@example.com"],
    subject: "Hej",
    body: "Hej Göran",
    names: [named("Göran", "convGoran")],
  });
  shown(w, answer);
  // Asked for as Mail.ReadWrite, which covers Mail.Read.
  expect(w.connections.accounts[0]?.scopes).toContain("Mail.ReadWrite");
});
