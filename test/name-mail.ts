/** Invented mail for the name check's tests, added to the fake Outlook: messages with known names. */

import { ADA, body, type FakeGraph, mail, who } from "./fake-graph";
import type { Entry } from "./fake-list";

type Named = { name: string; address: string };

const person = (name: string, address = `${name.split(" ")[0]?.toLowerCase()}@example.com`) => ({
  name,
  address,
});

function written(
  id: string,
  conversationId: string,
  from: Named,
  content: string,
  fields: Entry = {},
): Entry {
  return mail({
    id,
    conversationId,
    subject: "Topic",
    from: who(from),
    toRecipients: [who(ADA)],
    receivedDateTime: "2026-10-05T07:00:00Z",
    body: body(content),
    ...fields,
  });
}

const to = (...people: Named[]) => people.map(who);

/** The mailbox of the name-check tests, on top of the fake's own conversations A and B. */
export function withNames(graph: FakeGraph): void {
  const maryam = person("Maryam Berg");
  graph.messages.push(
    // Göran Persson wrote this himself, and Maria Lind is on its Cc.
    written(
      "m9",
      "convGoran",
      person("Göran Persson", "goran@example.com"),
      "Hi,\nThe offer from Acme is fine.\nRegards\nGöran Persson, Sales",
      { ccRecipients: to(person("Maria Lind")) },
    ),
    // A mail the reader wrote, sent from an alias: only Sent Items says it is theirs.
    written(
      "m8",
      "convSent",
      person("Ada Lovelace", "ada.alias@example.com"),
      "Hello Maryam Berg, here is the plan.",
      { toRecipients: to(maryam), parentFolderId: "f-sent" },
    ),
    // The reader's own mail, moved out of Sent Items: the address says it is theirs.
    written("m8b", "convMoved", ADA, "Hello Maryam Berg, here is the plan.", {
      toRecipients: to(maryam),
      parentFolderId: "f-archive",
    }),
    // Someone else's mails that only quote the reader's dictated one.
    written(
      "m7",
      "convQuoted",
      person("Dana Scully"),
      "Thanks, that works.\n\nOn Mon, 5 Oct 2026 at 09:00, Ada <ada@example.com> wrote:\n> Hello Maryam Berg, here is the plan.",
    ),
    written(
      "m7b",
      "convHeader",
      person("Dana Scully"),
      "Works.\n\n________________________________\nFrom: Ada\nSent: Monday\n\nHello Maryam Berg",
    ),
    // Quoted history Graph flattened without any mark: only `uniqueBody` leaves it out.
    written(
      "m6",
      "convUnique",
      person("Dana Scully"),
      "Thanks, Kerstin Ek is the contact.\nHello Maryam Berg",
      { uniqueBody: body("Thanks, Kerstin Ek is the contact.") },
    ),
    // A conversation of two, to read one of them by its message id.
    written("m50", "convTwo", person("Eva Nord"), "First."),
    written("m51", "convTwo", person("Pär Öberg", "par@example.com"), "Second."),
    // A sender written "Surname, First", and one with no display name.
    written("m40", "convEk", person("Ek, Kerstin", "kerstin@example.com"), "Hej,\nDet blir bra."),
    written("m41", "convBare", person("kalle.anka@example.com", "kalle.anka@example.com"), "Ok."),
    // A draft of the reader's.
    written("m30", "convDraft", ADA, "Dear Zebediah Quux,", {
      toRecipients: to(person("Zebediah Quux")),
      isDraft: true,
      parentFolderId: "f-drafts",
    }),
    // Two people whose first names and surnames can be wrongly recombined.
    written("m100", "convPair", person("Anna Berg"), "One."),
    written("m101", "convPair", person("Per Karlsson"), "Two."),
    // A mail whose conversation the fake refuses to list.
    written("mbad", "weird", person("Bob Builder"), "Hi."),
  );
}
