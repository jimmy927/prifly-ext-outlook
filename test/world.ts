/** The extension running on a fake prifly and a fake Outlook, for the board's tests. */

import type {
  Decoration,
  ExtensionApi,
  ExtensionSession,
  LaunchBoard,
  LaunchChoice,
  SettingValues,
} from "@prifly/extension-api";
import { makeExtension } from "../extension";
import { STATUS_EVERY_MS } from "../status";
import { type FakeAccount, fakeApi, fakeConnections } from "./fake-api";
import { type FakeGraph, fakeGraph } from "./fake-graph";
import { ACCOUNT, isWrite, SCOPES } from "./harness";

export const ONE: ExtensionSession = {
  id: "sess-one",
  title: "Plan Tuesday",
  cwd: "/",
  state: "idle",
};
export const TWO: ExtensionSession = { id: "sess-two", title: "Invoices", cwd: "/", state: "idle" };

/** The fake mailbox's conversations, as the board names them: A is read, B is unread and flagged. */
export const A = "ada@example.com/convA";
export const B = "ada@example.com/convB";

export async function until(holds: () => boolean): Promise<void> {
  for (let tries = 0; tries < 500 && !holds(); tries++) await Bun.sleep(1);
  if (!holds()) throw new Error("It did not happen in time.");
}

export function world(
  options: {
    accounts?: FakeAccount[];
    settings?: SettingValues;
    /** What prifly keeps for the extension; `null` is a prifly without `api.state`. */
    state?: Map<string, string> | null;
    sessions?: ExtensionSession[];
    /** Changes the mailbox before the extension starts. */
    mailbox?: (graph: FakeGraph) => void;
    /** Gives the api what a newer prifly has, before the extension starts. */
    extend?: (api: ExtensionApi) => void;
  } = {},
) {
  const graph = fakeGraph();
  options.mailbox?.(graph);
  const connections = fakeConnections({
    accounts: options.accounts ?? [{ ...ACCOUNT, scopes: [...ACCOUNT.scopes] }],
    provider: graph.provider,
    scopes: SCOPES,
  });
  const { state = new Map<string, string>() } = options;
  const fake = fakeApi({
    connections: connections.connections,
    sessions: options.sessions ?? [ONE, TWO],
    ...(state === null ? {} : { state }),
    ...(options.settings === undefined ? {} : { settings: options.settings }),
  });
  options.extend?.(fake.api);
  const timers: { fn: () => void; ms: number }[] = [];
  const extension = makeExtension({
    wait: async () => undefined,
    every: (fn, ms) => {
      const timer = { fn, ms };
      timers.push(timer);
      return () => void timers.splice(timers.indexOf(timer), 1);
    },
  });
  const dispose = extension.activate(fake.api);

  /** What Graph is asked while `run` goes on and until it is asked no more. */
  const asked = async (run: () => unknown): Promise<string[]> => {
    const before = graph.calls.length;
    await run();
    for (let seen = -1; seen !== graph.calls.length; ) {
      seen = graph.calls.length;
      await Bun.sleep(5);
    }
    return graph.calls.slice(before);
  };

  const choices = async (query: string) => await extension.choices("mail", query);
  return {
    graph,
    connections,
    fake,
    extension,
    timers,
    asked,
    stop: () => {
      if (typeof dispose === "function") dispose();
    },
    /** The board's own timer, fired: the next look for new mail. */
    look: () => asked(() => timers.find((each) => each.ms !== STATUS_EVERY_MS)?.fn()),
    board: async (query = ""): Promise<LaunchBoard> => {
      const got = await choices(query);
      if (Array.isArray(got)) throw new Error(`a list, not a board: ${got[0]?.title}`);
      return got;
    },
    rows: async (): Promise<LaunchChoice[]> => {
      const got = await choices("");
      if (!Array.isArray(got)) throw new Error("a board, not a list");
      return got;
    },
    /** A card or row picked on the board, with what was typed in its box. */
    launch: async (key: string, input: string, how = { again: false }) =>
      await extension.launch("mail", key, input, how),
    /** The chips each session's banner has now. */
    chips: (): Record<string, Decoration[]> => fake.shown.at(-1)?.bySession ?? {},
    /** The calls that changed the mailbox. */
    writes: () => graph.calls.filter(isWrite),
    mail: (id: string) => graph.messages.find((each) => each["id"] === id),
  };
}

export type World = ReturnType<typeof world>;
