/** The board: its columns, cards and filter, the button's glow, its states, and what a refresh asks. */

import { afterEach, expect, test } from "bun:test";
import { type FakeGraph, mail, who } from "./fake-graph";
import { ACCOUNT } from "./harness";
import { A, B, ONE, until, type World, world } from "./world";

let stop: (() => void) | undefined;
afterEach(() => stop?.());

function started(options: Parameters<typeof world>[0] = {}): World {
  stop?.();
  const w = world(options);
  stop = w.stop;
  return w;
}

const unreadA = (graph: FakeGraph) => graph.change("m1", { isRead: false });
const unflagB = (graph: FakeGraph) => graph.change("m3", { flag: { flagStatus: "notFlagged" } });
const path = (call: string) => call.split("?")[0] ?? "";

const GRACE = { name: "Grace Hopper", address: "grace@example.com" };

/** Unread mail in the inbox, each a conversation of its own, newest first. */
const many = (count: number, fields: Record<string, unknown> = {}) =>
  Array.from({ length: count }, (_, index) =>
    mail({
      id: `n${index}`,
      conversationId: `convN${index}`,
      subject: `Number ${index}`,
      from: who(GRACE),
      receivedDateTime: new Date(Date.UTC(2026, 9, 9) - index * 60_000).toISOString(),
      isRead: false,
      ...fields,
    }),
  );

test("unread and flagged mail are two columns; a mail that is both is under Flagged, with a stripe", async () => {
  const both = await started({ mailbox: unreadA }).board();
  expect(both.columns.map((each) => each.name)).toEqual(["Unread", "Flagged"]);
  expect(both.items.map((each) => [each.key, each.group, each.stripes])).toEqual([
    [A, "unread", undefined],
    [B, "flagged", ["blue"]],
  ]);
  const unread = await started({ mailbox: unflagB }).board();
  expect(unread.items.map((each) => [each.key, each.group, each.stripes])).toEqual([
    [B, "unread", undefined],
  ]);
  const read = started({ mailbox: (graph) => graph.change("m4", { isRead: true }) });
  expect((await read.board()).items.map((each) => [each.group, each.stripes])).toEqual([
    ["flagged", undefined],
  ]);
});

test("a card says who wrote last, the reader's own answer apart, and counts messages and files", async () => {
  const [card] = (await started({ mailbox: unreadA }).board()).items;
  expect(card?.title).toBe("Contract for review");
  expect(card?.detail).toStartWith("Bob Builder · ");
  expect(card?.badges).toEqual({ comments: 2, attachments: 2 });
  expect(card?.url).toBe("https://outlook.office.com/mail/id/m2");
});

test("each column shows the newest 50, however many of them are also flagged", async () => {
  const w = started({
    mailbox: (graph) => {
      graph.messages = [
        ...many(60),
        ...many(60, { flag: { flagStatus: "flagged" }, isRead: true }).map((each, index) => ({
          ...each,
          id: `f${index}`,
          conversationId: `convF${index}`,
        })),
      ];
      // Two are in both columns' lists: they are Flagged, and do not take a place under Unread.
      for (const id of ["n0", "n1"]) graph.change(id, { flag: { flagStatus: "flagged" } });
    },
  });
  await until(() => w.fake.flags.has("mail"));
  expect(w.fake.flags.get("mail")?.hint).toBe("50+ unread · 50+ flagged");
  const board = await w.board();
  expect(board.columns.map((each) => each.name)).toEqual([
    "Unread (newest 50)",
    "Flagged (newest 50)",
  ]);
  const keys = (group: string) =>
    board.items.filter((each) => each.group === group).map((each) => each.key.split("/")[1]);
  expect(keys("unread")).toEqual(Array.from({ length: 50 }, (_, index) => `convN${index + 2}`));
  expect(keys("flagged").length).toBe(50);
  expect(keys("flagged")).toContain("convN0");
});

test("drafts, and mail in Deleted Items or Junk, do not count", async () => {
  const w = started({
    mailbox: (graph) => {
      graph.change("m3", { parentFolderId: "f-deleted" });
      graph.messages.push(
        ...many(1, { parentFolderId: "f-junk", flag: { flagStatus: "flagged" } }),
        mail({ ...graph.messages[0], id: "d1", isDraft: true, isRead: false }),
      );
    },
  });
  const { items } = await w.board();
  // The deleted message's flag does not make B flagged, and its file is not counted.
  expect(items.map((each) => [each.key, each.group, each.badges])).toEqual([
    [B, "unread", { attachments: 1 }],
  ]);
});

test("the filter narrows by sender and subject without asking Outlook", async () => {
  const w = started({ mailbox: unreadA });
  await w.board();
  const before = w.graph.calls.length;
  expect((await w.board("dana NOTICE")).items.map((each) => each.key)).toEqual([B]);
  expect((await w.board("bob")).items.map((each) => each.key)).toEqual([A]);
  expect((await w.board("nobody")).items).toEqual([]);
  expect(w.graph.calls.length).toBe(before);
});

test("an inbox with nothing unread or flagged is two empty columns", async () => {
  const w = started({ mailbox: (graph) => graph.messages.splice(2) });
  const board = await w.board();
  expect(board.columns.length).toBe(2);
  expect(board.items).toEqual([]);
  expect(w.fake.flags.get("mail")).toBeNull();
});

test("unread mail lights the button until the board is opened, and newer mail lights it again", async () => {
  const state = new Map<string, string>();
  const w = started({ state, mailbox: unreadA });
  await until(() => w.fake.flags.has("mail"));
  expect(w.fake.flags.get("mail")).toEqual({ tone: "info", hint: "2 unread · 1 flagged" });
  await w.board();
  expect(w.fake.flags.get("mail")).toBeNull();

  const again = started({ state, mailbox: unreadA });
  await until(() => again.fake.flags.has("mail"));
  expect(again.fake.flags.get("mail")).toBeNull();

  // The reader's own answer is newer than the last opening, and is no reason to glow.
  const receivedDateTime = new Date(Date.now() + 60_000).toISOString();
  again.graph.change("m2", { receivedDateTime });
  await again.look();
  expect(again.fake.flags.get("mail")).toBeNull();
  again.graph.messages.push(...many(1, { receivedDateTime }));
  await again.look();
  expect(again.fake.flags.get("mail")?.hint).toBe("3 unread · 1 flagged");
});

test("with no account, or an ended grant, the board is the row that signs in", async () => {
  const none = started({ accounts: [] });
  expect((await none.rows()).map((each) => each.title)).toEqual(["Sign in to Microsoft"]);
  const signedIn = await none.launch("setup:sign-in", "");
  expect(signedIn.prompt).toBe("");
  expect(signedIn.message).toContain("microsoft-1@example.com");
  expect((await none.board()).items.map((each) => each.key)).toEqual([
    "microsoft-1@example.com/convB",
  ]);

  const w = started();
  await w.board();
  w.connections.endpoint.revoke(ACCOUNT.id);
  await w.launch("setup:retry", "");
  const [row] = await w.rows();
  expect(row?.title).toBe("Sign in to Microsoft again as ada@example.com");
  expect(w.fake.flags.get("mail")).toBeNull();
  await w.launch(row?.key ?? "", "");
  expect((await w.board()).items.length).toBe(1);
});

test("an account connected without mail gets the row that asks for it, and opens no browser by itself", async () => {
  const w = started({ accounts: [{ ...ACCOUNT, scopes: ["User.Read"] }] });
  const [row] = await w.rows();
  expect(row?.title).toBe("Let prifly read the mail of ada@example.com");
  expect(w.connections.accounts[0]?.scopes).toEqual(["User.Read"]);
  await w.launch(row?.key ?? "", "");
  expect((await w.board()).items.length).toBe(1);
});

test("Outlook failing keeps the mail last read, with a row to try again", async () => {
  const w = started();
  await w.board();
  const fail = (times: number) => {
    w.graph.fault = { kind: "throttle", status: 500, retryAfter: null, times };
  };
  fail(2);
  expect((await w.launch("setup:retry", "")).message).toBe("Outlook still does not answer.");
  const got = await w.board();
  expect(got.items.length).toBe(1);
  expect(got.actions?.map((each) => [each.key, each.title])).toEqual([
    ["setup:retry", "Outlook could not be read. Try again"],
  ]);
  expect(got.actions?.[0]?.detail).toContain("500");
  await w.launch("setup:retry", "");
  expect((await w.board()).actions).toBeUndefined();

  // Failing from the start there is no mail to keep: the row is all there is.
  const never = started({
    mailbox: (graph) => {
      graph.fault = { kind: "throttle", status: 500, retryAfter: null, times: 99 };
    },
  });
  expect((await never.rows()).map((each) => each.key)).toEqual(["setup:retry"]);
});

test("a prifly without api.state says to update, and no mail is read or drawn", async () => {
  const w = started({ state: null });
  expect((await w.rows()).map((each) => each.title)).toEqual([
    "Update prifly to see your mail here",
  ]);
  expect(w.fake.shown).toEqual([]);
  expect(w.graph.calls.filter((each) => each.includes("/messages"))).toEqual([]);
  expect(await w.fake.callTool("outlook_link", { id: "m1" })).toContain("Update it");
  expect(await w.fake.callTool("outlook_read", { id: "m1" })).toContain("Hi Ada");
});

test("while the mailbox has not changed, a look is two requests for one message each", async () => {
  const w = started();
  await w.board();
  const idle = await w.look();
  expect(idle.map(path)).toEqual(["GET /me/messages", "GET /me/messages"]);
  expect(idle.every((each) => each.includes("$top=1&"))).toBe(true);
});

test("new, flagged, moved and deleted mail shows at the next look, and so does mail read in Outlook", async () => {
  const w = started();
  expect((await w.board()).items.map((each) => each.key)).toEqual([B]);
  const shown = async () => {
    await w.look();
    return (await w.board("")).items.map((each) => [each.key, each.group]);
  };
  w.graph.change("m1", { flag: { flagStatus: "flagged" } });
  expect(await shown()).toEqual([
    [B, "flagged"],
    [A, "flagged"],
  ]);
  w.graph.change("m3", { flag: { flagStatus: "notFlagged" } });
  w.graph.change("m1", { parentFolderId: "f-deleted" });
  expect(await shown()).toEqual([[B, "unread"]]);
  // Reading leaves no trace on the message itself.
  w.graph.change("m4", { isRead: true });
  expect(await shown()).toEqual([]);
});

test("looks every refreshSeconds, and never more often than each minute", async () => {
  const pace = (settings?: Record<string, number>) =>
    started(settings === undefined ? {} : { settings }).timers.map((each) => each.ms);
  expect(pace()).toContain(120_000);
  expect(pace({ refreshSeconds: 300 })).toContain(300_000);
  expect(pace({ refreshSeconds: 5 })).toContain(60_000);
});

test("only the account chosen in settings is on the board", async () => {
  const second = { ...ACCOUNT, id: "ms-2", account: "bo@example.com" };
  const w = started({ accounts: [ACCOUNT, second], settings: { account: "bo@example.com" } });
  expect((await w.board()).items.map((each) => each.key)).toEqual(["bo@example.com/convB"]);
  expect(
    new Set(w.connections.requests.map((each) => each.headers.get("Authorization")?.slice(0, 17))),
  ).toEqual(new Set(["Bearer token-ms-2"]));
  // A mail of another account stays on its session, with its own colour.
  await w.extension.launched("mail", B, ONE.id);
  await until(() => w.chips()[ONE.id]?.[0]?.tone === "info");
});
