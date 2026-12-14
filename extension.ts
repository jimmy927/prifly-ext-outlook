/**
 * The extension as one instance: `activate` is given the api, registers the
 * MCP tools, keeps the status line and reads the mail for the board and the
 * sessions' chips (`mail-world.ts`). The other members are what prifly calls
 * for the launcher "From an Outlook mail…" and a mail's menu. `index.ts`
 * exports one instance; tests make their own with timers and fetches of their
 * own.
 */

import type { ExtensionModule } from "@prifly/extension-api";
import { boardChoices } from "./board";
import type { ToolDeps } from "./common";
import { canFind, createFinder } from "./find-session";
import { launchMail, linkMail, openMail } from "./launcher";
import { runAction } from "./mail-actions";
import { MailWorld } from "./mail-world";
import { type Every, startStatus } from "./status";
import { outlookTools } from "./tools";

export type ExtensionDeps = ToolDeps & {
  /** The timers of the status line and the board; tests fire them by hand. */
  every?: Every;
};

export type Extension = Required<
  Pick<ExtensionModule, "activate" | "choices" | "open" | "launch" | "launched" | "action">
> & {
  /** Sets the status line again now; tests await it. */
  refreshStatus: () => Promise<void>;
};

export function makeExtension(deps: ExtensionDeps = {}): Extension {
  let refresh: () => Promise<void> = () => Promise.resolve();
  let world: MailWorld | null = null;
  const here = (): MailWorld => {
    if (world === null) throw new Error("The Outlook extension is not running.");
    return world;
  };
  return {
    // The board: unread and flagged mail, or the one step that is missing.
    choices: (_launchId, query) => boardChoices(here(), query),
    open: (_launchId, key) => openMail(here(), key),
    launch: (_launchId, key, input, how) => launchMail(here(), key, input, how?.again === true),
    // The session that mail became: the mail stays on its banner.
    launched: (_launchId, key, sessionId) => linkMail(here(), key, sessionId),
    action: (key, actionId, picked) => runAction(here(), key, actionId, picked),
    refreshStatus: () => refresh(),
    activate(given) {
      let api: typeof given | null = given;
      const { every, ...toolDeps } = deps;
      const mail = new MailWorld(given, toolDeps, every);
      world = mail;
      // Searching for a mail's session needs a prifly that asks a model and draws a status.
      if (canFind(given)) mail.finder = createFinder(mail);
      // A new account or setting shows at once, in the status line and on the board.
      const changed = () => {
        void refresh();
        mail.settingsChanged();
      };
      // Absent on an older prifly: optional, like every part added after the first version.
      given.tools?.register(
        outlookTools(() => api, { ...toolDeps, onSignedIn: changed, getWorld: () => world }),
      );
      const status = startStatus(given, {
        ...(every === undefined ? {} : { every }),
        ...(deps.wait === undefined ? {} : { wait: deps.wait }),
      });
      refresh = status.refresh;
      given.onSettings?.(changed);
      mail.start();
      given.log("activated");
      return () => {
        status.stop();
        mail.stop();
        if (world === mail) world = null;
        refresh = () => Promise.resolve();
        api = null;
      };
    },
  };
}
