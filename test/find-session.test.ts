/** "Find its session": looking, found, none found, open, link, "Not its session", and never that session again. */

import { afterEach, expect, test } from "bun:test";
import type { LlmAnswer } from "@prifly/extension-api";
import { askQueue } from "../ask-queue";
import { parseFound } from "../find-session";
import { parseState } from "../mail-state";
import { deferred, fakeLlm, finds, inputOf, none, ok, type Prifly, refused } from "./fake-llm";
import { card, ids, PLAN, started, stateOf, stopAll, USUAL } from "./find-world";
import { A, B, ONE, TWO, until } from "./world";

afterEach(stopAll);

test("a mail with no session has Find its session above Link to session; one with a session has not", async () => {
  const llm = fakeLlm();
  const w = started(llm);
  expect(ids(await card(w, A))).toEqual([...USUAL, "find-session", "link"]);
  await w.extension.action(A, "link", { sessionId: PLAN.id });
  expect(ids(await card(w, A))).toEqual([...USUAL, "link"]);
  expect((await card(w, A))?.status).toBeUndefined();
  expect(llm.requests).toEqual([]);
  expect(w.writes()).toEqual([]);
});

test("nothing is asked before the reader chooses the row, however often the board is drawn", async () => {
  const llm = fakeLlm();
  const w = started(llm);
  await w.board();
  await w.board();
  await w.look();
  expect(llm.requests).toEqual([]);
});

test("looking, then the question with its answers first in the menu, and nothing linked yet", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(async (request) => {
    await gate.promise;
    return finds("Plan Tuesday")(request);
  });
  const w = started(llm);
  await w.board();
  const said = await w.extension.action(A, "find-session");
  expect(said).toBe("Looking for the session of “Contract for review”.");
  const looking = await card(w, A);
  expect(looking?.status).toEqual({ tone: "muted", text: "Looking for its session…" });
  expect(looking?.actions?.find((each) => each.id === "find-session")?.disabled).toBe(true);
  // the same click again does not ask twice
  await w.extension.action(A, "find-session");
  gate.resolve(ok(""));
  await until(() => llm.changed.length > 0);
  const found = await card(w, A);
  expect(found?.status).toEqual({ tone: "critical", text: "Is “Plan Tuesday” its session?" });
  expect(ids(found)).toEqual([
    "open-session:sess-one",
    "accept-session:sess-one",
    "reject-session:sess-one",
    ...USUAL,
    "link",
  ]);
  expect(found?.actions?.slice(0, 3).map((each) => each.label)).toEqual([
    "Open “Plan Tuesday”",
    "Link to “Plan Tuesday”",
    "Not its session",
  ]);
  expect(llm.requests.length).toBe(1);
  expect(stateOf(w.kept).links).toEqual({});
  expect(w.chips()[PLAN.id]).toBeUndefined();
  // another mail is not asked about
  expect((await card(w, B))?.status).toBeUndefined();
});

test("Open shows the session in the click itself, links nothing, and the mail keeps asking", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  const said = w.extension.action(A, "open-session:sess-one");
  // prifly allows it only within the click: it is called before anything is awaited
  expect(llm.opened).toEqual(["sess-one"]);
  expect(await said).toBe("“Plan Tuesday” is open behind the board: press Escape to see it.");
  expect(stateOf(w.kept).links).toEqual({});
  const after = await card(w, A);
  expect(after?.status).toEqual({ tone: "critical", text: "Is “Plan Tuesday” its session?" });
  expect(ids(after)?.[0]).toBe("open-session:sess-one");
});

test("Open of a session prifly lost says so, opens nothing and ends the question", async () => {
  const sessions = [{ ...PLAN }, TWO];
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm, { sessions });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  sessions.splice(0, 1);
  await expect(w.extension.action(A, "open-session:sess-one")).rejects.toThrow(
    "That session is no longer in prifly.",
  );
  expect(llm.opened).toEqual([]);
  const after = await card(w, A);
  expect(ids(after)).toContain("find-session");
  expect(ids(after)).not.toContain("open-session:sess-one");
  expect(ids(after)).not.toContain("accept-session:sess-one");
  expect(stateOf(w.kept).links).toEqual({});
});

test("a card drawn while the suggested session is gone does not keep asking about it", async () => {
  const sessions = [{ ...PLAN }, TWO];
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm, { sessions });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  sessions.splice(0, 1);
  const after = await card(w, A);
  expect(after?.status?.text).not.toContain("its session?");
  expect(ids(after)).toEqual([...USUAL, "find-session", "link"]);
});

test("a prifly without openSession leaves the Open row out, and an old menu's click says to update", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm, { has: { openSession: false } });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  expect(ids(await card(w, A))?.slice(0, 2)).toEqual([
    "accept-session:sess-one",
    "reject-session:sess-one",
  ]);
  await expect(w.extension.action(A, "open-session:sess-one")).rejects.toThrow(
    "This prifly cannot open a session from here yet: update it.",
  );
});

test("Link to “X” links exactly as Link to session… does, and the mail goes back to its usual line", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  expect(await w.extension.action(A, "accept-session:sess-one")).toBe("Linked to Plan Tuesday.");
  const viaFind = stateOf(w.kept).links;
  const by = started(fakeLlm());
  await by.extension.action(A, "link", { sessionId: PLAN.id });
  expect(viaFind).toEqual(stateOf(by.kept).links);
  expect(Object.keys(viaFind)).toEqual([PLAN.id]);
});

test("after Link to “X” the card has a session, no Find row and no finder status", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  await w.extension.action(A, "accept-session:sess-one");
  const after = await card(w, A);
  expect(after?.started).toBe(true);
  expect(after?.status).toBeUndefined();
  expect(ids(after)).toEqual([...USUAL, "link"]);
  expect(w.chips()[PLAN.id]?.[0]?.key).toBe(A);
});

test("Link to “X” of a session prifly lost links nothing and goes back to offering Find", async () => {
  const sessions = [{ ...PLAN }, TWO];
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm, { sessions });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  sessions.splice(0, 1);
  await expect(w.extension.action(A, "accept-session:sess-one")).rejects.toThrow(
    "That session is no longer in prifly.",
  );
  expect(stateOf(w.kept).links).toEqual({});
  expect(ids(await card(w, A))).toContain("find-session");
});

test("Not its session is remembered, also after a reload: that session is never suggested for that mail again", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm, { sessions: [PLAN] });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  expect(await w.extension.action(A, "reject-session:sess-one")).toBe(
    "“Plan Tuesday” will not be suggested for “Contract for review” again.",
  );
  expect(stateOf(w.kept).links).toEqual({});
  expect(stateOf(w.kept).unlinked).toEqual({ [PLAN.id]: ["ada@example.com/convA"] });
  const after = await card(w, A);
  expect(ids(after)).toContain("find-session");
  expect(after?.status).toBeUndefined();
  // another start of prifly, with what was stored: the only session is a no, so no model is asked
  const again = started(llm, { sessions: [PLAN], state: w.kept });
  const before = llm.requests.length;
  await again.board();
  await again.extension.action(A, "find-session");
  await until(() => llm.changed.length > 1);
  expect(llm.requests.length).toBe(before);
  expect((await card(again, A))?.status).toEqual({
    tone: "muted",
    text: "No session found for it",
  });
});

test("a session said no to is left out of the next ask, the others stay in", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  await w.extension.action(A, "reject-session:sess-one");
  llm.reply = finds("");
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 2);
  expect(inputOf(llm.requests[1]).sessions.map((each) => each.title)).toEqual(["Invoices"]);
  // and it is still a candidate for another mail
  await w.extension.action(B, "find-session");
  await until(() => llm.requests.length === 3);
  expect(inputOf(llm.requests[2]).sessions.map((each) => each.title)).toEqual([
    "Plan Tuesday",
    "Invoices",
  ]);
});

test("unlinking by hand counts as a no, and linking the pair by hand clears it", async () => {
  const llm = fakeLlm(finds(""));
  const w = started(llm);
  await w.extension.action(A, "link", { sessionId: PLAN.id });
  await w.extension.action(A, `unlink:${PLAN.id}`);
  expect(stateOf(w.kept).unlinked).toEqual({ [PLAN.id]: ["ada@example.com/convA"] });
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 1);
  expect(inputOf(llm.requests[0]).sessions.map((each) => each.title)).toEqual(["Invoices"]);
  await w.extension.action(A, "link", { sessionId: PLAN.id });
  expect(stateOf(w.kept).unlinked).toEqual({});
});

test("the account's case does not matter to a no, and a conversation id with / and = keeps its key", async () => {
  const state = parseState({
    unlinked: { s: ["ada@example.com/AAQk=/x"] },
  });
  expect(state.unlinked).toEqual({ s: ["ada@example.com/AAQk=/x"] });
  const llm = fakeLlm(finds(""));
  const w = started(llm);
  await w.extension.action(A, "link", { sessionId: PLAN.id });
  await w.extension.action("ADA@example.com/convA", `unlink:${PLAN.id}`);
  expect(stateOf(w.kept).unlinked).toEqual({ [PLAN.id]: ["ada@example.com/convA"] });
});

test("a state written by an older version, and a write of any kind, keep what is known", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const state = new Map([["mail-board", JSON.stringify({ links: {}, openedAt: 5 })]]);
  const w = started(llm, { state });
  await w.extension.action(A, "reject-session:sess-one");
  await w.extension.action(B, "link", { sessionId: TWO.id });
  expect(stateOf(w.kept).unlinked).toEqual({ "sess-one": ["ada@example.com/convA"] });
});

const failures: [string, () => LlmAnswer | Promise<LlmAnswer>, string][] = [
  [
    "the reader refused",
    () => refused("not-allowed"),
    "Allow Outlook to use models in Settings, Models",
  ],
  ["no model", () => refused("no-model"), "No model is set up in Settings, Models"],
  ["too many asks", () => refused("capped"), "Too many model calls this hour, try again later"],
  ["a failing model", () => refused("failed"), "Could not look for its session, try again"],
  [
    "a model that throws",
    () => Promise.reject(new Error("boom")),
    "Could not look for its session, try again",
  ],
  ["an answer that is not JSON", () => ok("nothing"), "Could not look for its session, try again"],
  [
    "a session that was not in the list",
    () => ok(JSON.stringify({ session: "sess-one" })),
    "Could not look for its session, try again",
  ],
  [
    "an id that is not in the list",
    () => ok(JSON.stringify({ session: "s99" })),
    "Could not look for its session, try again",
  ],
  ["no session", none, "No session found for it"],
];

for (const [name, answer, text] of failures) {
  test(`${name}: the mail says so in grey, and nothing is linked`, async () => {
    const llm = fakeLlm(answer);
    const w = started(llm);
    await w.extension.action(A, "find-session");
    await until(() => llm.changed.length > 0);
    const after = await card(w, A);
    expect(after?.status).toEqual({ tone: "muted", text });
    expect(after?.actions?.find((each) => each.id === "find-session")?.disabled).toBeUndefined();
    expect(stateOf(w.kept).links).toEqual({});
  });
}

test("a mail that has no candidate session is told so without asking the model", async () => {
  const llm = fakeLlm();
  const w = started(llm, { sessions: [] });
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  expect((await card(w, A))?.status?.text).toBe("No session found for it");
  expect(llm.requests).toEqual([]);
});

test("an answer after the mail was linked another way is dropped", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(() => gate.promise);
  const w = started(llm, {
    sessions: [PLAN, TWO, { ...TWO, id: "fake-session", title: "Caller" }],
  });
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 1);
  // a session links the mail with its own tool
  expect(await w.fake.callTool("outlook_link", { conversation_id: "convA" })).toContain("linked");
  gate.resolve(ok(JSON.stringify({ session: "s2" })));
  await Bun.sleep(20);
  const after = await card(w, A);
  expect(after?.status).toBeUndefined();
  expect(ids(after)).not.toContain("find-session");
  expect(ids(after)).not.toContain("accept-session:sess-two");
});

test("an answer after the mail was launched into a session is dropped", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(() => gate.promise);
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 1);
  await w.extension.launched("mail", A, PLAN.id);
  gate.resolve(ok(JSON.stringify({ session: "s2" })));
  await Bun.sleep(20);
  expect(ids(await card(w, A))).not.toContain("accept-session:sess-two");
  expect((await card(w, A))?.status).toBeUndefined();
});

test("an answer after the session was rejected another way is dropped", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(() => gate.promise);
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 1);
  await w.extension.action(A, "reject-session:sess-two");
  gate.resolve(ok(JSON.stringify({ session: "s2" })));
  await Bun.sleep(20);
  expect((await card(w, A))?.status).toBeUndefined();
  expect(ids(await card(w, A))).toContain("find-session");
});

test("an answer after the extension stopped, or started again, changes nothing", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(() => gate.promise);
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.requests.length === 1);
  w.stop();
  const again = started(fakeLlm(), { state: w.kept });
  const before = llm.changed.length;
  gate.resolve(ok(JSON.stringify({ session: "s1" })));
  await Bun.sleep(20);
  expect(llm.changed.length).toBe(before);
  expect((await card(again, A))?.status).toBeUndefined();
});

test("two searches at once are both answered, the model one at a time", async () => {
  const gate = deferred<LlmAnswer>();
  const llm = fakeLlm(async (request) => {
    if (llm.requests.length === 1) await gate.promise;
    return finds("Plan Tuesday")(request);
  });
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await w.extension.action(B, "find-session");
  await Bun.sleep(10);
  expect(llm.requests.length).toBe(1);
  gate.resolve(ok(""));
  await until(() => llm.requests.length === 2);
  await until(() => llm.changed.length >= 2);
  expect(llm.maxActive).toBe(1);
  expect((await card(w, A))?.status?.text).toBe("Is “Plan Tuesday” its session?");
  expect((await card(w, B))?.status?.text).toBe("Is “Plan Tuesday” its session?");
});

test("the ask queue gives a second ask its turn, and a failed one does not stop the next", async () => {
  const llm = fakeLlm(() => Promise.reject(new Error("boom")));
  const w = started(llm);
  const ask = askQueue(w.fake.api);
  const first = ask({ tier: "balanced", system: "", prompt: "" });
  await Bun.sleep(5);
  llm.reply = none;
  const second = ask({ tier: "balanced", system: "", prompt: "" });
  await expect(first).rejects.toThrow("boom");
  expect((await second).ok).toBe(true);
});

for (const [name, has] of [
  ["llm-ask", { llmAsk: false }],
  ["launch-status", { launchStatus: false }],
] as [string, Prifly][]) {
  test(`a prifly without ${name} shows the row anyway and a click says to update`, async () => {
    const llm = fakeLlm();
    const w = started(llm, { has });
    expect(ids(await card(w, A))).toEqual([...USUAL, "find-session", "link"]);
    await expect(w.extension.action(A, "find-session")).rejects.toThrow(
      "This prifly cannot ask a model yet: update it.",
    );
    expect(llm.requests).toEqual([]);
    expect(w.writes()).toEqual([]);
  });
}

test("no log line holds the mail, a session's words or the model's answer", async () => {
  const llm = fakeLlm(finds("Plan Tuesday"));
  const w = started(llm);
  await w.extension.action(A, "find-session");
  await until(() => llm.changed.length > 0);
  await w.extension.action(A, "open-session:sess-one");
  await w.extension.action(A, "reject-session:sess-one");
  const text = JSON.stringify(w.fake.logs);
  expect(w.fake.logs.some((each) => each.event === "find_session")).toBe(true);
  for (const secret of ["Plan", "Tuesday", "Contract", "Bob", "Booked the room", "Pick a time"]) {
    expect(text).not.toContain(secret);
  }
});

test("parseFound maps the short id back to the session, none to null and a stranger to undefined", () => {
  const sessions = [ONE, TWO];
  expect(parseFound(JSON.stringify({ session: "s2" }), sessions)).toBe(TWO);
  expect(parseFound(JSON.stringify({ session: "" }), sessions)).toBeNull();
  expect(parseFound(JSON.stringify({ session: "s3" }), sessions)).toBeUndefined();
  expect(parseFound(JSON.stringify({ session: 4 }), sessions)).toBeUndefined();
  expect(parseFound("nope", sessions)).toBeUndefined();
});
