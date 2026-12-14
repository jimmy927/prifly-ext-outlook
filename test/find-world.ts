/** The extension on a fake prifly that has a model, for the tests of "Find its session". */

import type { ExtensionSession } from "@prifly/extension-api";
import type { StatusChoice } from "../launch-status";
import { parseState } from "../mail-state";
import { type FakeLlm, type Prifly, prifly } from "./fake-llm";
import { ONE, TWO, type World, world } from "./world";

export const PLAN: ExtensionSession = {
  ...ONE,
  cwd: "/home/jimmy/src/plans",
  branch: "plan-tuesday",
  brief: {
    done: ["Booked the room"],
    next: ["Send the agenda"],
    blocked: [],
    blockedOnYou: ["Pick a time"],
  },
};

let stop: (() => void) | undefined;

/** Stops the extension the last `started` made; each test file calls it after each test. */
export const stopAll = (): void => stop?.();

export function started(
  llm: FakeLlm,
  options: {
    has?: Prifly;
    sessions?: ExtensionSession[];
    state?: Map<string, string>;
    mailbox?: Parameters<typeof world>[0] extends infer O
      ? O extends { mailbox?: infer M }
        ? M
        : never
      : never;
  } = {},
) {
  stop?.();
  const state = options.state ?? new Map<string, string>();
  const w = world({
    state,
    sessions: options.sessions ?? [PLAN, TWO],
    // A is read: it is on the board only when unread.
    mailbox: (graph) => {
      graph.change("m1", { isRead: false });
      options.mailbox?.(graph);
    },
    extend: prifly(llm, options.has),
  });
  stop = w.stop;
  return { ...w, kept: state };
}

export const card = async (w: World, key: string): Promise<StatusChoice | undefined> =>
  ((await w.board()).items as StatusChoice[]).find((each) => each.key === key);

export const ids = (item: StatusChoice | undefined) => item?.actions?.map((each) => each.id);

export const stateOf = (kept: Map<string, string>) =>
  parseState(JSON.parse(kept.get("mail-board") ?? "{}"));

export const USUAL = ["flag", "read", "archive"];
