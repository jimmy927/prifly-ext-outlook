import { expect, test } from "bun:test";
import { readdir, readFile } from "node:fs/promises";
import { join } from "node:path";
import * as extension from "../index";

const root = join(import.meta.dir, "..");

async function sources(): Promise<{ file: string; source: string }[]> {
  const files = (await readdir(root)).filter((name) => name.endsWith(".ts"));
  return Promise.all(
    files.map(async (file) => ({ file, source: await readFile(join(root, file), "utf8") })),
  );
}

test("the manifest has the mail launcher, and one Microsoft connection with the write scopes", async () => {
  const manifest = JSON.parse(await readFile(join(root, "prifly-extension.json"), "utf8"));
  expect(manifest.launch).toEqual([
    expect.objectContaining({ id: "mail", icon: "outlook", label: "From an Outlook mail…" }),
  ]);
  expect(manifest.menu).toBeUndefined();
  expect(manifest.panels).toBeUndefined();
  expect(manifest.connections).toEqual([
    expect.objectContaining({
      provider: "microsoft",
      scopes: ["Mail.ReadWrite", "Mail.Send", "Calendars.ReadWrite"],
    }),
  ]);
  expect(manifest.description).not.toMatch(/never sends/i);
  expect(
    manifest.settings.map((field: { id: string; default: unknown }) => [field.id, field.default]),
  ).toEqual([
    ["account", ""],
    ["cwd", ""],
    ["refreshSeconds", 120],
  ]);
});

test("the module exports what the launcher and a mail's menu call, and nothing else", () => {
  expect(Object.keys(extension).sort()).toEqual([
    "action",
    "activate",
    "choices",
    "launch",
    "launched",
    "open",
  ]);
});

test("every file that calls a Graph write also asks the reader first", async () => {
  const writers = ["compose.ts", "replace-draft.ts", "changes.ts", "api-tool.ts", "tools.ts"];
  for (const { file, source } of await sources()) {
    const writes =
      /\b(sendMail|saveMail|createDraft|sendDraft|addAttachment|moveMessage|patchMessage|updateDraft|addPicture|removeAttachment|writeDraft|writeAnswer)\(|method(,|:\s*["'](POST|PATCH|PUT|DELETE))/.test(
        source,
      );
    // A mail's menu: the reader picked the item, so it is the one writer without a card.
    if (file === "graph.ts" || file === "graph-drafts.ts" || file === "mail-actions.ts" || !writes)
      continue;
    expect(writers, file).toContain(file);
    // A plain confirm card, or for a mail the card where the reader picks draft or send.
    expect(source, file).toMatch(/await (ask|askMail)\(\s*api,/);
  }
});

test("a mail's menu only flags, reads and archives, and no tool reaches it", async () => {
  for (const { file, source } of await sources()) {
    if (file === "mail-actions.ts") {
      expect(source).not.toMatch(
        /\b(sendMail|saveMail|createDraft|sendDraft|addAttachment|updateDraft|sendJson|send)\(/,
      );
    } else if (/\brunAction\b/.test(source)) {
      expect(file).toBe("extension.ts");
    }
  }
});
