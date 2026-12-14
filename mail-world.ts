/**
 * The mail the extension has in hand: the unread and flagged conversations of
 * the account in use, the conversations sessions are linked to, and what is
 * drawn from them (the button's glow and each session's chips). Read every
 * `refreshSeconds`; while nothing in the mailbox has changed (`mailboxMark`),
 * a refresh is two small requests.
 */

import type { ExtensionApi, ExtensionConnection } from "@prifly/extension-api";
import { failureText, type Problem, peekAccess, pickConnection } from "./auth";
import { accountOf, type ToolDeps } from "./common";
import type { Finder } from "./find-session";
import type { GraphContext, GraphResult } from "./graph";
import { mailChip } from "./mail-chip";
import { type MailFace, mailFace } from "./mail-face";
import {
  type Found,
  flaggedConversations,
  type MailFolders,
  mailboxMark,
  mailFolders,
  manyConversations,
  unreadConversations,
} from "./mail-read";
import {
  canRemember,
  changeState,
  type MailLink,
  type MailState,
  mailKey,
  parseKey,
  readState,
  sessionOf,
} from "./mail-state";
import { type Every, realEvery } from "./status";

export const LAUNCHER = "mail";

/** The most conversations a column shows. */
export const COLUMN_MAX = 50;

/** The mark can miss a change (see `mailboxMark`): the mail is read again at least this often. */
const WHOLE_EVERY_MS = 15 * 60 * 1000;

/** What one account's mailbox held when it was last read. */
type Mailbox = {
  mark: string;
  readAt: number;
  folders: MailFolders;
  /** Null when only linked conversations were read. */
  columns: { unread: Found; flagged: Found } | null;
  faces: Map<string, MailFace>;
  /** Every conversation asked for, also one that is gone and has no face. */
  asked: Set<string>;
};

/** Why there is no mail to show; null when there is. */
export type Trouble =
  | { kind: "not-connected"; text: string }
  | { kind: "signed-out"; account: string }
  | { kind: "not-approved"; account: string }
  | { kind: "failed"; message: string };

export type Columns = {
  unread: MailFace[];
  flagged: MailFace[];
  /** Whether Outlook has more than the column shows. */
  more: { unread: boolean; flagged: boolean };
  /** How many conversations have unread mail, the flagged ones included: "73", or "50+". */
  counts: { unread: string; flagged: string };
};

const NOTHING: Columns = {
  unread: [],
  flagged: [],
  more: { unread: false, flagged: false },
  counts: { unread: "0", flagged: "0" },
};

const newestFirst = (faces: MailFace[]): MailFace[] => [...faces].sort((a, b) => b.at - a.at);

function troubleOf(problem: Problem): Trouble {
  const account = problem.connection?.account ?? "";
  switch (problem.kind) {
    case "no-connection":
      return { kind: "not-connected", text: "" };
    case "unknown-account":
      return { kind: "not-connected", text: problem.text };
    case "needs-sign-in":
      return { kind: "signed-out", account };
    case "consent-needed":
      return { kind: "not-approved", account };
    default:
      return { kind: "failed", message: problem.text };
  }
}

export class MailWorld {
  readonly api: ExtensionApi;
  /** What the tools are given too: how a `Retry-After` is slept out. */
  readonly deps: ToolDeps;
  state: MailState = { links: {}, unlinked: {}, openedAt: 0 };
  /** Looks for the session of a mail; null where this prifly cannot ask a model or draw a status. */
  finder: Finder | null = null;
  trouble: Trouble | null = null;
  private readonly repeat: Every;
  private readonly boxes = new Map<string, Mailbox>();
  private cancel: (() => void) | null = null;
  private stopped = false;
  private running: Promise<void> = Promise.resolve();
  private readAt = 0;

  constructor(api: ExtensionApi, deps: ToolDeps = {}, repeat: Every = realEvery) {
    this.api = api;
    this.deps = deps;
    this.repeat = repeat;
  }

  /** Reads the links and the mail, then keeps both current until `stop`. */
  start(): void {
    if (!canRemember(this.api)) return;
    void this.refresh();
    this.arm();
  }

  stop(): void {
    this.stopped = true;
    this.cancel?.();
    this.finder?.stop();
  }

  /** The settings changed, or an account was signed in: another account or pace. */
  settingsChanged(): void {
    if (!canRemember(this.api) || this.stopped) return;
    this.arm();
    void this.refresh();
  }

  private arm(): void {
    this.cancel?.();
    const asked = Number(this.api.settings?.["refreshSeconds"] ?? 120);
    const seconds = Number.isFinite(asked) ? Math.max(60, asked) : 120;
    this.cancel = this.repeat(() => void this.refresh(), seconds * 1000);
  }

  /** The account the board shows: the setting's, else the first connected one. */
  connection(): ExtensionConnection | null {
    const { connections } = this.api;
    return connections === undefined ? null : pickConnection(connections, accountOf(this.api, {}));
  }

  /** Graph for an account, for reading; or what is in the way. It never opens the browser. */
  graph(account: string): GraphContext | Problem {
    const access = peekAccess(this.api.connections, {
      account,
      scopes: ["Mail.Read"],
      ...(this.deps.wait === undefined ? {} : { wait: this.deps.wait }),
    });
    return access.ok ? access.ctx : access.problem;
  }

  /** Graph for the account of a mail; throws what is in the way, for prifly to show. */
  graphOf(account: string): GraphContext {
    if (account === "") throw new Error("That mail names no account.");
    const graph = this.graph(account);
    if ("kind" in graph) throw new Error(graph.text);
    return graph;
  }

  private box(account: string): Mailbox | undefined {
    return this.boxes.get(account.toLowerCase());
  }

  face(key: string): MailFace | undefined {
    const { account, conversation } = parseKey(key);
    return this.box(account)?.faces.get(conversation);
  }

  /** The two columns of the account in use: a conversation that is both is under Flagged only. */
  columns(): Columns {
    const box = this.box(this.connection()?.account ?? "");
    if (box === undefined || box.columns === null) return NOTHING;
    const { unread, flagged } = box.columns;
    const faces = (ids: string[]) => newestFirst(ids.flatMap((id) => box.faces.get(id) ?? []));
    const both = new Set(flagged.conversations);
    const count = (found: Found) =>
      found.more ? `${COLUMN_MAX}+` : String(found.conversations.length);
    return {
      unread: faces(unread.conversations.filter((id) => !both.has(id))),
      flagged: faces(flagged.conversations),
      more: { unread: unread.more, flagged: flagged.more },
      counts: { unread: count(unread), flagged: count(flagged) },
    };
  }

  /** Whether the columns of the account in use have been read at all. */
  loaded(): boolean {
    return (this.box(this.connection()?.account ?? "")?.columns ?? null) !== null;
  }

  /** Reads again when what is in hand is older than `ms`. */
  async fresherThan(ms: number): Promise<void> {
    if (Date.now() - this.readAt > ms) await this.refresh();
  }

  /**
   * Reads the links and the mail again and draws them. One at a time, in
   * order; `force` reads the mail even when the mailbox says it has not
   * changed. Never throws: what went wrong is in `trouble` and the log.
   */
  refresh(force = false): Promise<void> {
    this.running = this.running.then(() => this.readAll(force));
    return this.running;
  }

  private async readAll(force: boolean): Promise<void> {
    if (this.stopped) return;
    try {
      this.state = await readState(this.api);
      this.trouble = await this.readMail(force);
    } catch (caught) {
      const message = caught instanceof Error ? caught.message : String(caught);
      this.trouble = { kind: "failed", message };
    }
    if (this.stopped) return;
    this.readAt = Date.now();
    if (this.trouble?.kind === "failed") {
      this.api.log("refresh_failed", { message: this.trouble.message });
    }
    this.draw();
  }

  private async readMail(force: boolean): Promise<Trouble | null> {
    const linked = this.linkedConversations();
    const main = this.connection();
    const own = main?.account.toLowerCase() ?? "";
    // Another account's linked mail only colours its chips: a failure there is not the board's.
    for (const [account, ids] of linked) {
      const graph = account === own ? null : this.graph(account);
      if (graph === null || "kind" in graph) continue;
      const got = await this.readBox(graph, account, ids, { columns: false, force });
      if (!got.ok) this.api.log("linked_failed", { why: failureText(got.failure, account) });
    }
    const graph = this.graph(accountOf(this.api, {}));
    if ("kind" in graph) return troubleOf(graph);
    const got = await this.readBox(graph, own, linked.get(own) ?? [], { columns: true, force });
    if (got.ok) return null;
    const { kind } = got.failure;
    const account = main?.account ?? "";
    return kind === "needs-sign-in" || kind === "unauthorized"
      ? { kind: "signed-out", account }
      : { kind: "failed", message: failureText(got.failure, account) };
  }

  /** The mail the sidebar's sessions are linked to, by account; an older session's chip waits. */
  private linkedConversations(): Map<string, string[]> {
    const out = new Map<string, string[]>();
    for (const { id } of this.api.sessions()) {
      for (const link of this.state.links[id] ?? []) {
        const account = link.account.toLowerCase();
        out.set(account, [...new Set([...(out.get(account) ?? []), link.conversation])]);
      }
    }
    return out;
  }

  private async readBox(
    graph: GraphContext,
    account: string,
    linked: string[],
    how: { columns: boolean; force: boolean },
  ): Promise<GraphResult<Mailbox>> {
    const before = this.boxes.get(account);
    // Read first: a change during the reads below then shows as another mark next time.
    const mark = await mailboxMark(graph);
    if (!mark.ok) return mark;
    const same =
      !how.force &&
      before?.mark === mark.value &&
      Date.now() - before.readAt < WHOLE_EVERY_MS &&
      (before.columns !== null || !how.columns);
    const box = same
      ? await withLinked(graph, account, before, linked)
      : await readWhole(graph, account, {
          mark: mark.value,
          linked,
          columns: how.columns,
          folders: before?.folders,
        });
    if (box.ok) this.boxes.set(account, box.value);
    return box;
  }

  /** The button's glow and the chips, from what is in hand. */
  draw(): void {
    // Whichever way a mail was linked, the question of its session is over.
    this.finder?.sweep();
    this.api.flag(LAUNCHER, this.glow());
    const known = Object.entries(this.state.links).filter(
      ([id]) => sessionOf(this.api, id) !== null,
    );
    this.api.show(
      Object.fromEntries(
        known.map(([id, links]) => [
          id,
          links.map((link) =>
            mailChip(link, this.face(mailKey(link.account, link.conversation)), id),
          ),
        ]),
      ),
      [],
    );
  }

  /** Lit by unread mail that came after the board was last opened. */
  private glow(): { tone: "info"; hint: string } | null {
    if (this.trouble !== null && this.trouble.kind !== "failed") return null;
    const { unread, flagged, counts } = this.columns();
    if (![...unread, ...flagged].some((face) => face.newAt > this.state.openedAt)) return null;
    return { tone: "info", hint: `${counts.unread} unread · ${counts.flagged} flagged` };
  }

  /** The board is open: the mail on it is seen, and the glow goes out until more comes. */
  async opened(): Promise<void> {
    if (this.glow() === null) return;
    const { unread, flagged } = this.columns();
    const newest = Math.max(Date.now(), ...[...unread, ...flagged].map((face) => face.newAt));
    await this.change((state) => {
      state.openedAt = newest;
    });
  }

  /** Changes what is remembered, and draws it. */
  async change(change: (state: MailState) => void): Promise<void> {
    this.state = await changeState(this.api, change);
    this.draw();
  }

  /** A link to this mail, with the words its chip shows before Graph is asked. */
  linkTo(key: string, face: MailFace): MailLink {
    return { ...parseKey(key), subject: face.subject, from: face.from };
  }
}

async function readFaces(
  graph: GraphContext,
  account: string,
  folders: MailFolders,
  conversations: string[],
): Promise<GraphResult<Map<string, MailFace>>> {
  const got = await manyConversations(graph, conversations);
  if (!got.ok) return got;
  const faces = new Map<string, MailFace>();
  for (const [id, mails] of got.value) {
    const face = mailFace(mails, folders, account);
    if (face !== null) faces.set(id, face);
  }
  return { ok: true, value: faces };
}

/** The mailbox has not changed: only conversations linked since are read. */
async function withLinked(
  graph: GraphContext,
  account: string,
  before: Mailbox,
  linked: string[],
): Promise<GraphResult<Mailbox>> {
  const missing = linked.filter((id) => !before.asked.has(id));
  if (missing.length === 0) return { ok: true, value: before };
  const got = await readFaces(graph, account, before.folders, missing);
  if (!got.ok) return got;
  return {
    ok: true,
    value: {
      ...before,
      faces: new Map([...before.faces, ...got.value]),
      asked: new Set([...before.asked, ...missing]),
    },
  };
}

async function readWhole(
  graph: GraphContext,
  account: string,
  ask: { mark: string; linked: string[]; columns: boolean; folders: MailFolders | undefined },
): Promise<GraphResult<Mailbox>> {
  let folders = ask.folders;
  if (folders === undefined) {
    const got = await mailFolders(graph);
    if (!got.ok) return got;
    folders = got.value;
  }
  let columns: Mailbox["columns"] = null;
  if (ask.columns) {
    const flagged = await flaggedConversations(graph, folders, COLUMN_MAX);
    if (!flagged.ok) return flagged;
    const apart = new Set(flagged.value.conversations);
    const unread = await unreadConversations(graph, folders, COLUMN_MAX, apart);
    if (!unread.ok) return unread;
    columns = { unread: unread.value, flagged: flagged.value };
  }
  const asked = new Set([
    ...(columns?.unread.conversations ?? []),
    ...(columns?.flagged.conversations ?? []),
    ...ask.linked,
  ]);
  const faces = await readFaces(graph, account, folders, [...asked]);
  if (!faces.ok) return faces;
  return {
    ok: true,
    value: { mark: ask.mark, readAt: Date.now(), folders, columns, faces: faces.value, asked },
  };
}
