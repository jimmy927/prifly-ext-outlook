/** A fake model for the extension to ask, and the features of a prifly that has one. */

import type { ExtensionApi, LlmAnswer, LlmRequest } from "@prifly/extension-api";

export const ok = (text: string): LlmAnswer => ({
  ok: true,
  text,
  model: "fake-model",
  backend: "claude",
});

export const refused = (code: "no-model" | "not-allowed" | "capped" | "failed"): LlmAnswer => ({
  ok: false,
  code,
  reason: "No.",
});

export type FakeLlm = {
  /** Every ask the extension made, in order. */
  requests: LlmRequest[];
  /** What the model answers; swap it in a test. */
  reply: (request: LlmRequest) => LlmAnswer | Promise<LlmAnswer>;
  /** The launcher ids the extension told prifly to ask again, in order. */
  changed: string[];
  /** How many asks are under way now, and the most there were at once: prifly allows one. */
  active: number;
  maxActive: number;
  /** The sessions opened from a click. */
  opened: string[];
};

/** Finds no session. */
export const none = (): LlmAnswer => ok(JSON.stringify({ session: "" }));

export const fakeLlm = (reply: FakeLlm["reply"] = none): FakeLlm => ({
  requests: [],
  reply,
  changed: [],
  active: 0,
  maxActive: 0,
  opened: [],
});

/** The input of an ask. */
export type Found = {
  mail: { subject: string; from: string; messages: { by: string; at: string; text: string }[] };
  sessions: {
    id: string;
    title: string;
    folder: string;
    branch: string;
    done?: string[];
    next?: string[];
    blocked?: string[];
    onMails: string[];
  }[];
};

export const inputOf = (request: LlmRequest | undefined): Found => {
  if (request === undefined) throw new Error("no ask was made");
  return JSON.parse(request.prompt) as Found;
};

/** The answer naming the session with this title, or "" for none. */
export const finds =
  (title: string) =>
  (request: LlmRequest): LlmAnswer => {
    const found = inputOf(request).sessions.find((each) => each.title === title);
    return ok(JSON.stringify({ session: found?.id ?? "" }));
  };

export type Prifly = {
  launchStatus?: boolean;
  llmAsk?: boolean;
  openSession?: boolean;
};

/** Gives the api the features of a newer prifly, and `llm`, `launchChanged` and `openSession` where it has them. */
export const prifly =
  (llm: FakeLlm, has: Prifly = {}) =>
  (api: ExtensionApi): void => {
    const { launchStatus = true, llmAsk = true, openSession = true } = has;
    Object.assign(api, {
      features: [
        ...(api.features ?? []),
        ...(launchStatus ? ["launch-status"] : []),
        ...(llmAsk ? ["llm-ask"] : []),
        ...(openSession ? ["open-session"] : []),
      ],
    });
    if (llmAsk) {
      Object.assign(api, {
        llm: {
          ask: async (request: LlmRequest) => {
            llm.requests.push(request);
            llm.maxActive = Math.max(llm.maxActive, ++llm.active);
            try {
              return await llm.reply(request);
            } finally {
              llm.active--;
            }
          },
        },
      });
    }
    if (launchStatus) {
      Object.assign(api, { launchChanged: (id: string) => void llm.changed.push(id) });
    }
    if (openSession) Object.assign(api, { openSession: (id: string) => void llm.opened.push(id) });
  };

export type Deferred<T> = { promise: Promise<T>; resolve: (value: T) => void };

export function deferred<T>(): Deferred<T> {
  let resolve: (value: T) => void = () => undefined;
  const promise = new Promise<T>((done) => {
    resolve = done;
  });
  return { promise, resolve };
}
