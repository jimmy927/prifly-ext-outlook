/** The links between sessions and mail, the chips they draw, and the menu of a mail. */

import { afterEach, expect, test } from "bun:test";
import { type FakeGraph, mail } from "./fake-graph";
import { A, B, ONE, TWO, until, type World, world } from "./world";

let stop: (() => void) | undefined;
afterEach(() => stop?.());

function started(options: Parameters<typeof world>[0] = {}): World {
  stop?.();
  const w = world(options);
  stop = w.stop;
  return w;
}

const unreadA = (graph: FakeGraph) => graph.change("m1", { isRead: false });
const flagOf = (w: World, id: string) => w.mail(id)?.["flag"];

test("a session started from a mail gets its chip, and the mail asks before it starts another", async () => {
  const state = new Map<string, string>();
  const w = started({ state });
  await w.board();
  await w.extension.launched("mail", B, ONE.id);
  const [chip] = w.chips()[ONE.id] ?? [];
  expect(chip).toMatchObject({
    key: B,
    icon: "outlook",
    label: "New: Dana Scully: Partner Center notice",
    tone: "info",
    launcher: "mail",
    url: "https://outlook.office.com/mail/id/m4",
  });
  const [card] = (await w.board()).items;
  expect(card?.started).toBe(true);
  expect(card?.input?.title).toContain("“Plan Tuesday”");

  const refused = await w.launch(B, "");
  expect(refused.prompt).toBe("");
  expect(refused.message).toContain("already a session: “Plan Tuesday”");
  expect((await w.launch(B, "again")).prompt).toContain("convB");
  expect((await w.launch(B, "", { again: true })).prompt).toContain("convB");

  // Another start of prifly: the chip is there again, also for a mail in neither column.
  const again = started({
    state,
    mailbox: (graph) => {
      graph.change("m3", { flag: { flagStatus: "notFlagged" } });
      graph.change("m4", { isRead: true });
    },
  });
  await until(() => again.chips()[ONE.id] !== undefined);
  expect(again.chips()[ONE.id]?.[0]).toMatchObject({
    label: "Dana Scully: Partner Center notice",
    tone: "muted",
  });
  expect((await again.board()).items).toEqual([]);
});

test("a chip turns blue when a message comes in its conversation", async () => {
  const w = started();
  await w.board();
  await w.extension.action(A, "link", { sessionId: ONE.id });
  expect(w.chips()[ONE.id]?.[0]).toMatchObject({
    label: "Bob Builder: Contract for review",
    tone: "muted",
  });
  w.graph.messages.push(
    mail({
      ...w.mail("m1"),
      id: "m5",
      isRead: false,
      receivedDateTime: "2026-10-12T08:00:00Z",
      lastModifiedDateTime: "2026-10-12T08:00:00Z",
    }),
  );
  await w.look();
  expect(w.chips()[ONE.id]?.[0]).toMatchObject({
    label: "New: Bob Builder: Contract for review",
    tone: "info",
  });
});

test("when Outlook cannot be read a chip still says which mail it is", async () => {
  const state = new Map<string, string>();
  await started({ state }).extension.launched("mail", B, ONE.id);
  const w = started({ state, accounts: [] });
  await until(() => w.chips()[ONE.id] !== undefined);
  const [chip] = w.chips()[ONE.id] ?? [];
  expect(chip?.label).toBe("Dana Scully: Partner Center notice");
  expect(chip?.actions?.map((each) => each.disabled ?? false)).toEqual([true, true, true, false]);
});

test("a mail is linked to several sessions and a session to several mails, and unlinked one by one", async () => {
  const w = started();
  await w.board();
  expect(await w.extension.action(A, "link", { sessionId: ONE.id })).toBe(
    "Linked to Plan Tuesday.",
  );
  await w.extension.action(A, "link", { sessionId: TWO.id });
  await w.extension.action(B, "link", { sessionId: ONE.id });
  await w.extension.action(B, "link", { sessionId: ONE.id });
  expect(w.chips()[ONE.id]?.map((each) => each.key)).toEqual([A, B]);
  expect(w.chips()[TWO.id]?.map((each) => each.key)).toEqual([A]);
  const unlink = w.chips()[ONE.id]?.[0]?.actions?.at(-1);
  expect(unlink?.label).toBe("Unlink from this session");
  expect(await w.extension.action(A, unlink?.id ?? "")).toBe(
    "Unlinked the mail from Plan Tuesday.",
  );
  expect(w.chips()[ONE.id]?.map((each) => each.key)).toEqual([B]);
  expect(w.chips()[TWO.id]?.map((each) => each.key)).toEqual([A]);
  expect(w.writes()).toEqual([]);
});

test("the menu of a card offers what can still be done", async () => {
  const w = started({ mailbox: unreadA });
  const menu = async (key: string) =>
    (await w.board()).items
      .find((each) => each.key === key)
      ?.actions?.map((each) => [each.label, each.disabled ?? false]);
  expect(await menu(A)).toEqual([
    ["Flag", false],
    ["Mark as read", false],
    ["Archive in Outlook", false],
    ["Find its session", false],
    ["Link to session…", false],
  ]);
  await w.extension.action(B, "read");
  expect(await menu(B)).toEqual([
    ["Remove the flag", false],
    ["Mark as read", true],
    ["Archive in Outlook", false],
    ["Find its session", false],
    ["Link to session…", false],
  ]);
});

test("flag goes on the last message, and removing it takes every flag of the conversation", async () => {
  const w = started({ mailbox: unreadA });
  await w.board();
  expect(await w.extension.action(A, "flag")).toBe("Flagged “Contract for review”.");
  expect(flagOf(w, "m1")).toEqual({ flagStatus: "notFlagged" });
  expect(flagOf(w, "m2")).toEqual({ flagStatus: "flagged" });
  expect((await w.board()).items.map((each) => [each.key, each.group])).toContainEqual([
    A,
    "flagged",
  ]);
  w.graph.change("m1", { flag: { flagStatus: "flagged" } });
  expect(await w.extension.action(A, "unflag")).toBe(
    "Removed the flag from “Contract for review”.",
  );
  expect([flagOf(w, "m1"), flagOf(w, "m2")]).toEqual([
    { flagStatus: "notFlagged" },
    { flagStatus: "notFlagged" },
  ]);
  expect(w.writes()).toEqual([
    "PATCH /me/messages/m2",
    "PATCH /me/messages/m1",
    "PATCH /me/messages/m2",
  ]);
  expect(w.fake.confirms).toEqual([]);
});

test("mark as read reads every unread message, and no draft or deleted one", async () => {
  const w = started({
    mailbox: (graph) => {
      unreadA(graph);
      graph.change("m2", { isRead: false });
      graph.messages.push(
        mail({ ...graph.messages[0], id: "d1", isDraft: true, isRead: false }),
        mail({ ...graph.messages[0], id: "x1", parentFolderId: "f-deleted", isRead: false }),
      );
    },
  });
  await w.board();
  expect(await w.extension.action(A, "read")).toBe("Marked “Contract for review” as read.");
  expect(w.writes()).toEqual(["PATCH /me/messages/m1", "PATCH /me/messages/m2"]);
  expect(w.graph.bodies.map((each) => each.body)).toEqual([{ isRead: true }, { isRead: true }]);
  expect((await w.board()).items.map((each) => each.key)).toEqual([B]);
});

test("archiving moves the inbox's messages only, and the link lives on though their ids change", async () => {
  const w = started();
  await w.board();
  await w.extension.action(A, "link", { sessionId: ONE.id });
  expect(await w.extension.action(A, "archive")).toBe("Archived “Contract for review”.");
  expect(w.writes()).toEqual(["POST /me/messages/m1/move"]);
  expect(w.graph.bodies.at(-1)?.body).toEqual({ destinationId: "archive" });
  expect(w.mail("m1")).toBeUndefined();
  expect(w.mail("m1-moved")?.["parentFolderId"]).toBe("f-archive");
  expect(w.mail("m2")?.["parentFolderId"]).toBe("f-sent");
  const [chip] = w.chips()[ONE.id] ?? [];
  expect(chip?.label).toBe("Bob Builder: Contract for review");
  expect(chip?.actions?.map((each) => each.disabled ?? false)).toEqual([false, true, true, false]);
  // By its conversation the mail is still found: opened, and changed under its new id.
  expect((await w.extension.open("mail", A)).title).toBe("Contract for review");
  w.graph.change("m1-moved", { isRead: false });
  await w.extension.action(A, "read");
  expect(w.writes().at(-1)).toBe("PATCH /me/messages/m1-moved");
});

test("a change made in Outlook meanwhile is said, not done again", async () => {
  const w = started();
  await w.board();
  w.graph.change("m4", { isRead: true });
  expect(await w.extension.action(B, "read")).toBe(
    "Nothing left to change in “Partner Center notice”: it was changed in Outlook.",
  );
  expect(w.writes()).toEqual([]);
});

test("a menu item Outlook refuses is thrown, for prifly to show", async () => {
  const w = started();
  await w.board();
  w.graph.fault = { kind: "throttle", status: 500, retryAfter: null, times: 1 };
  await expect(w.extension.action(B, "archive")).rejects.toThrow("500");
  await expect(
    w.extension.action("ada@example.com/convGone", "link", { sessionId: ONE.id }),
  ).rejects.toThrow("no longer in Outlook");
  expect(w.chips()[ONE.id]).toBeUndefined();
});

test("outlook_link links the calling session with no card, and unlink takes it off", async () => {
  const w = started({ sessions: [{ ...ONE, id: "fake-session" }] });
  await w.board();
  const said = "This session is linked to “Contract for review” from Bob Builder.";
  expect(await w.fake.callTool("outlook_link", { id: "m2" })).toBe(said);
  expect(w.chips()["fake-session"]?.map((each) => each.key)).toEqual([A]);
  expect(await w.fake.callTool("outlook_link", { conversation_id: "convA" })).toBe(said);
  expect(w.chips()["fake-session"]?.length).toBe(1);
  expect(await w.fake.callTool("outlook_link", { id: "nope" })).toContain("ErrorItemNotFound");
  expect(await w.fake.callTool("outlook_link", { conversation_id: "convGone" })).toContain(
    "no longer in Outlook",
  );
  expect(await w.fake.callTool("outlook_link", {})).toContain("Give the id");
  expect(await w.fake.callTool("outlook_link", { id: "m1", unlink: true })).toContain(
    "no longer linked",
  );
  expect(w.chips()["fake-session"]).toBeUndefined();
  expect(w.fake.confirms).toEqual([]);
  expect(w.writes()).toEqual([]);
});
