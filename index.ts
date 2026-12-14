/**
 * The Outlook extension: what prifly imports. `activate` is given the api,
 * registers the MCP tools, keeps the status line and reads the mail for the
 * board; the other exports answer the launcher and a mail's menu. Types come from
 * `@prifly/extension-api` with `import type`, so nothing of it is loaded at
 * run time.
 */

import { makeExtension } from "./extension";

export const { activate, choices, open, launch, launched, action } = makeExtension();
