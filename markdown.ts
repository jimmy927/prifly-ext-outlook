/**
 * A mail is plain text or HTML: no mail client draws Markdown. The mail tools
 * refuse a model's `body` that holds it, so the recipient never sees stray
 * asterisks and brackets, and point to `html` for formatting. Only the model's own `body` is checked, never what the reader
 * edits on the card.
 */

const MARKDOWN: RegExp[] = [
  // **bold** and __bold__
  /\*\*[^\s*](?:[^\n]*?[^\s*])?\*\*/,
  /(?<![\w_])__[^\s_](?:[^\n]*?[^\s_])?__(?![\w_])/,
  // *italic*: the opening star touches the word, so `5 * 3` and `* item` pass
  /(?<![*\w])\*[^\s*](?:[^*\n]*[^\s*])?\*(?![*\w])/,
  // # Heading
  /^#{1,6}\s.*/m,
  // [text](http...)
  /\[[^\]\n]+\]\(https?:[^)\s]*\)/i,
  // |---|---| table delimiter row
  /^[ \t]*\|?[ \t]*:?-{3,}:?[ \t]*(?:\|[ \t]*:?-{3,}:?[ \t]*)+\|?[ \t]*$/m,
];

/** The first piece of Markdown in `body` (trimmed, at most 60 characters), or null when it is plain text. */
export function markdownInBody(body: string): string | null {
  for (const pattern of MARKDOWN) {
    const found = pattern.exec(body)?.[0].trim();
    if (found !== undefined) return found.length > 60 ? `${found.slice(0, 59)}…` : found;
  }
  return null;
}

/** The tool's answer when `body` holds Markdown; null when it does not. */
export function refuseMarkdown(body: string): string | null {
  const snippet = markdownInBody(body);
  if (snippet === null) return null;
  return (
    `Not done: \`body\` holds Markdown (\`${snippet}\`), which no mail client draws: the recipient would see the asterisks and brackets. ` +
    "Pass the formatting as HTML in `html` instead (<b>, <h3>, <a href>, <ul>, <table>), or write `body` as the words alone (emphasis from the sentence, a heading as a line of its own, a link as the bare URL)."
  );
}

/** The `description` of every `body` property that holds a mail's text. */
export const BODY_DESCRIPTION =
  "Plain text exactly as the recipient reads it, for a mail with no formatting; Markdown (`**`, `*…*`, `#` headings, `[text](url)`) is refused. For a table, list, bold, heading, picture or link on words, pass `html` instead.";
