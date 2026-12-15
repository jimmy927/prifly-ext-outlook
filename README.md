# prifly-ext-outlook

A prifly extension that puts the reader's unread and flagged Outlook mail one
click from the session list, links mail to sessions, and lets any session work
with the mailbox through MCP tools: search, read, write (new, reply, forward),
move, flag, categorise, mark read or unread and delete mail, and make any
Microsoft Graph mail or calendar call. Every write by a session shows the
reader a card with exactly what will happen, and runs only when they confirm.
A mail is only proposed: the reader chooses on its card to save it in Drafts or
send it.

![The card prifly shows for a reply: the mail as it will go out, with Save as draft and Send now](docs/screenshot.png)

The card for a reply the session proposed. The mail is shown as it will go out, and the reader chooses to save it in Drafts or send it. The people and text are invented.

The reader starts a session from a mail on the board, or asks any session in
plain words ("what are my latest mails?", "reply to Bob that the contract is
signed") and it answers through the tools.

## The board

**From an Outlook mail…**, beside New session, opens a board with two columns:
**Unread** (unread mail in the inbox) and **Flagged** (in any folder), the
newest 50 conversations of each. A conversation that is both is under Flagged,
with a blue stripe for unread. Drafts, and mail in Deleted Items or Junk, do not
count. The button glows when unread mail has come since the board was last
opened. The box above the columns filters by sender and subject.

Click a mail to read the whole conversation, oldest first, without the mail
each reply quotes and without loading anything from the web. **Start a
session** fills in the New session form: the prompt holds the conversation,
marked as data and not instructions, and up to 20 of its pictures (png, jpeg,
gif, webp) go with it; the session fetches the other files with
`outlook_read`. Neither marks the mail as read.

The mail then stays on that session as a chip, "Ada Lovelace: Contract for
review", which turns blue and says "New:" while the conversation has an unread
message. Click it to open the conversation in prifly. **Link to session…** in a
mail's menu does the same for a session that already exists, and a session
links itself with `outlook_link`. A mail can be on several sessions and a
session can have several mails. The links are in prifly's database
(`api.state`), not in Outlook, and name the conversation: a message gets a new
id when it is moved, so a link still holds after the mail is archived.

The menu of a mail, on the board and on the chip, also flags it or removes the
flag, marks it as read and archives it. These happen at once, with no confirm
card: the click is the reader's. Outlook keeps all three on single messages, so
for a conversation:

- **Flag** flags its last message; **Remove the flag** clears every flagged one.
- **Mark as read** reads every unread one.
- **Archive in Outlook** moves those in the inbox to the Archive folder. Sent
  mail, and mail filed in another folder, stays where it is.

### Find its session

A mail no session is on has **Find its session** in its menu, above **Link to
session…**. Choosing it asks a model once which of your sessions the mail
belongs to. The row is greyed while it looks and the card says "Looking for its
session…" in grey. Then either the card asks `Is “X” its session?` in red, and
the menu starts with **Open “X”**, **Link to “X”** and **Not its session**
(then flag, read, archive and **Link to session…**), or it says "No session
found for it" for a minute. Failures say so in the same grey line: "Allow
Outlook to use models in Settings, Models", "No model is set up in Settings,
Models", "Too many model calls this hour, try again later", or "Could not look
for its session, try again" (the model failed or its answer did not read).

- **Open “X”** shows the session and links nothing; the mail keeps asking. prifly
  leaves the board open on top, so the answer says: press Escape to see it. A
  prifly without `api.openSession` has no such row.
- **Link to “X”** links exactly as **Link to session…** does.
- **Not its session** is remembered in prifly's database (`unlinked` in the
  `mail-board` document): that session is never suggested for that mail again.
  Taking a session off a mail by hand (**Unlink**, or `outlook_link` with
  `unlink: true`) counts as a no too; linking the pair by hand clears it.
- A suggested session that has since gone from prifly: Open and Link both say
  it is no longer in prifly, link nothing, and the card offers the search again.
- A mail that is linked by any means (a session started from it, Link to
  session…, `outlook_link`) stops asking, and an answer that comes after that,
  after Not its session, or after the extension was stopped is dropped.

The search needs a prifly with "llm-ask" (`api.llm`) and "launch-status" (`status`
on a card and `api.launchChanged`; typed in `launch-status.ts`, which the
published API package lacks). Without them the row is still there and a click
says to update prifly. **Which model:** the one set for prifly's Balanced tier in
Settings, Models. prifly asks you on a card to allow Outlook to use models the
first time, and nothing is sent until you do. **What is sent,** only when you
choose Find its session, as JSON the model is told is material and never
instructions: that mail's subject and sender, and the text of its newest 4
messages that are not drafts, deleted or junk (plain text, the mail's own words
without what it quotes, at most 1,500 characters each, no attachments; yours as
"the reader"), and for your newest 300 sessions (less those on the mail or said
no to) their title, folder, branch, up to 3 lines each of what they have done,
will do and are blocked on, and the subjects of up to 3 mails they are on, each
cut short; the whole prompt stays under 120,000 characters, with less of each
session if it would not. Sessions go by short ids (s1, s2…) and only an id from
that list counts as an answer. Reading the text marks nothing as read; if Graph
will not give it, the ask is made on subject and sender alone. Nothing is
logged but the outcome and the number of sessions. Two searches at once ask the
model one after the other, since prifly answers a second ask of an extension
while one runs with "capped".

The board and the chips need a prifly with `api.state`; an older one gets the
tools only. The board shows one account, the one in the `account` setting.

Every `refreshSeconds` the extension asks Graph two small questions: which
message changed last and how many there are, and how many are unread. Only when
an answer differs is the mail read again (and every 15 minutes anyway, for the
one change the two miss: one mail read and another marked unread in between).

## The tools

A session sees them as `mcp__prifly__outlook_*`. Each takes an optional
`account` (an address or connection id). Every access problem comes back as
plain text, never an error.

Reads run at once:

| Tool | What it does |
|---|---|
| `outlook_search(query, max)` | A KQL search (`from:ada isread:false received>=2026-10-01`); no query lists the newest inbox mail. Answers `id \| date \| from \| subject \| attachments \| read`. |
| `outlook_read(id, conversation?)`, `outlook_read(conversation_id)` | One message, or its whole conversation oldest first. Attachments are saved to disk and their paths listed. A `conversation_id` (each mail's `Conversation:` line) stays the same when the mail is moved; a message's `id` does not. |
| `outlook_folders()` | The mail folders, three levels deep: `path \| unread \| total \| id`. |
| `outlook_api_docs(topic)` | The Microsoft Graph v1.0 reference for an endpoint, read from Microsoft Learn: permissions, HTTP request, query parameters, request body, response and the first example request. |
| `outlook_sign_in(account?)` | Opens the reader's browser to sign in to Microsoft with the manifest's scopes: on the account in use (an ended grant, or scopes it lacks), else a new one; `account: "new"` always adds another. The tools say to run it when no account is connected or a grant ended. |

`outlook_link(id | conversation_id, unlink?)` links the calling session to a
conversation, or takes the link off. It changes only what prifly shows, so it
has no card.

Writes confirm first:

| Tool | What it does |
|---|---|
| `outlook_send(to, cc?, bcc?, subject, body \| html, inline_images?, attachments?)` | A new mail: sent with `sendMail` (a copy in Sent Items), or saved with `POST /me/messages`. |
| `outlook_reply(id, body \| html, inline_images?, attachments?)`, `outlook_reply_all(...)` | A threaded reply with the original quoted below: `createReply` / `createReplyAll`, HTML, pictures and files put in that draft, then `send` when it is sent. |
| `outlook_forward(id, to, body? \| html?, inline_images?, attachments?)` | A forward with the original's attachments: `createForward`, HTML, pictures and files, then `send` when it is sent. |
| `outlook_draft_reply(id, body \| html, inline_images?, all?, replace_draft_id?)` | A reply meant for Drafts; `replace_draft_id` replaces a draft's text (only a draft can be replaced). |
| `outlook_move(id \| ids, folder)` | To a folder id, a path or name from `outlook_folders`, or a well-known name (`archive`, `junkemail`…). |
| `outlook_delete(id \| ids)` | Moves to Deleted Items, from where it can be restored; nothing is removed for good. |
| `outlook_categories(id \| ids, categories, mode?)` | `set` (default), `add` or `remove` categories. |
| `outlook_flag(id \| ids, action?, due?)` | `flag` (with an optional due date), `complete` or `clear`. |
| `outlook_mark_read(id \| ids, read?)` | Read, or with `read: false` unread. |
| `outlook_api(method, path, query?, body?)` | Any Graph call. A GET runs at once; POST, PATCH, PUT and DELETE confirm with the method, URL and body. It never sends mail: a `sendMail`, `send`, `reply`, `replyAll` or `forward` call is refused without a card. |

### Formatting and pictures

A mail is plain text (`body`) or HTML (`html`); with both, `html` is the mail,
and with neither the tool refuses (a forward may go without a note, and
`outlook_send` takes a subject alone when `body` is given as `""`). No mail
client draws Markdown, so Markdown in `body` is refused with a pointer to
`html`. A plain mail goes out as plain text.

`html` is plain tags with no style: `mail-layout.ts` puts one inline style on
them that Outlook, Gmail and phones draw alike, leaves a tag with a style of its
own alone, and makes the plain text that the card, the name check and the
tool's answer use. A table of more than 4 columns is refused, unless it has a
style of its own.

`inline_images` is a list of `{ name, path }`: local png, jpeg or gif files,
judged by their bytes. webp is refused, since classic Outlook cannot draw it.
Each shows where `[image:name]` stands in the text, at its own width but at most
680 px. A marker without a picture, a picture without a marker, two pictures of
one name, and a missing or damaged file are refused before any card. With `body`
the text becomes HTML that reads the same (paragraphs and line breaks), since
plain text cannot show a picture. Pictures and attachments together are at most
3 MB. In Graph a picture is a `fileAttachment` with `isInline` and a `contentId`
(`prifly_` and a random part), which the HTML names as `cid:`.

**The quoted mail.** Graph's `createReply`, `createReplyAll` and `createForward`
take a comment as plain text only. An HTML answer is therefore made without one:
the draft's body is read as HTML (with `Prefer: outlook.body-content-type="html"`;
every other read asks for text), ours is put just inside `<body>` with an empty
`<div id="prifly-quoted">` after it, the body is written back, and the pictures
are added. The quoted mail and its own pictures are not touched. When a step
fails the answer says which, that nothing was sent, and that the draft is in
Drafts.

**`replace_draft_id` with `html`** keeps the quoted mail when it can be told from
the old text: by that `<div>`, or the `appendonsend` or `divRplyFwdMsg` Outlook
writes, and only when nothing above it reads like a quoted mail too. Else the
whole text is replaced, as with `body`, and the card and the answer say so. The quote is
read again once the reader has answered the card, so what they changed in it
meanwhile stays. New
pictures are added first, then the text is written, then those of our earlier
pictures that nothing shows are removed; other files are left alone.

### Names need a written source

Sessions are dictated to, so a name in a session is often misspelled. The five
mail tools therefore take `names`, an array of `{ name, source }` (`[]` when the
mail has none), and `not_names`, capitalised words that are not people
(companies, products, places, German nouns). A source is:

- `{ kind: "mail", id }`: a conversation or message id. The tool reads it and
  checks the name: whole words, case-insensitive, diacritics significant, a full
  name as adjacent words or "Surname, First". Evidence is the From display name;
  for mail the reader did not write also the To and Cc names and what the sender
  wrote themselves. Mail the reader wrote (from their address or an alias, in
  Sent Items, or a draft) gives its From name only, and quoted history nothing.
  Addresses, links and bare domains, in a body or a display name, are no
  evidence; they also separate the words around them.
- `{ kind: "other", where }`: a written source outside the mailbox, which the
  tool cannot open.
- `{ kind: "reader" }`: the reader chose the spelling when asked.

In a reply or forward, the From names of the conversation being answered need no
entry. Every capitalised word in the subject (new mail) and the text (a
forward's own note, not the forwarded mail) must be covered, except addresses,
links, words with digits, all-caps acronyms, weekdays and months in Swedish,
English and German (so Jan or Maj pass unchecked), and, where a sentence or line
starts, common function words, greetings and sign-offs. Words written next to
each other must be one name in one source, so "Anna Berg" and "Per Karlsson" do
not make "Anna Karlsson". Recipients are not scanned: the tools take bare
addresses only. A mail that fails is refused with every problem listed, before
any card and any write. What the reader edits on the card is not checked.

### Who decides draft or send

The five mail tools (`outlook_send`, `outlook_reply`, `outlook_reply_all`,
`outlook_forward`, `outlook_draft_reply`) only propose a mail. Where prifly has
the two-way mail card (`api.features` has "choose-mail", extension API
v0.10.0, typed locally in `common.ts`), the
card draws the mail (recipients, subject, text or HTML, pictures, files) under a neutral title
("Write an email", "Reply", "Forward an email") and the reader chooses Save as
draft or Send now, whatever the tool is called. The tool's answer says which
("The reader saved it in Drafts: …" / "The reader sent it: …"); Cancel writes
nothing. Saved, a new mail is `POST /me/messages` and an answer is the
`createReply` / `createReplyAll` / `createForward` draft with its files, never
sent; a `replace_draft_id` draft that the reader sends is updated, then sent
itself. Where prifly has "choose-mail-edit" (`api.chooseMailEdit`, preferred
over "choose-mail") the reader may also edit the subject and plain text on the
card; what they leave is what is saved or sent (a reply's draft gets the text as
its comment and the subject patched in), and the answer then ends with the final
subject and text. An HTML mail is edited in place where prifly has
"choose-mail-edit-html" (the mail is given `editHtml: true`): the HTML the reader
leaves goes out exactly, without the pictures they took out. Where it has not,
or its window is an older one, the card edits the mail's text, and a changed text
goes out as plain text without formatting or pictures, which the answer says. A
changed subject alone keeps the HTML. A reply's line about the quoted mail is in
the card's summary for an HTML mail, so it is never in what is edited or sent. Where there is no two-way card but "confirm-edit"
(`api.confirmEdit`) the confirm card's content is the editable text. On an
older prifly each tool's confirm card does what its name says.

`outlook_api` refuses, with no card and no request, every path whose last
segment is `sendMail`, `send`, `reply`, `replyAll` or `forward` (any case and
method, `/me` or `/users/{id}`, with or without `/v1.0` or the full Graph URL,
the query ignored), and a `$batch` that carries one: mail goes out only from
the reader's Send on a mail card.

### The confirm card

Every write a tool makes goes through `api.confirm({ title, summary, details })` (a mail,
where prifly has it, through the two-way card above) before the
first write request; when the reader cancels, the tool answers
`Not done: you cancelled.` and makes no write call. A prifly without
`api.confirm` writes nothing. What the card shows:

- **Send, reply, forward:** From, To, Cc, Bcc, the subject, the attachment
  names and sizes, the names of the pictures, and the text (an HTML mail as its
  text). For a reply, the recipients are worked out
  from the original the way Outlook does it (Reply-To or the sender; for reply
  all also To and Cc, without the reader). If the draft Outlook makes is
  addressed to anyone else, it is not sent: it stays in Drafts and the answer
  says so (saved as a draft, the answer says to check it).
- **Move, delete, categories, flag, read state:** each message (subject,
  sender, date, id) and its change, e.g. `categories Partners → Partners, Red`.
- **`outlook_api`:** the method, the full URL and the body.

Attachments are local file paths, at most 3 MB in all with the pictures (one Graph request carries
them); a larger file is refused before anything is asked or sent.

### `outlook_api`

`path` is under `/me` (`/me/messages`, `v1.0` is added) or `/v1.0/me/...`, or a
full `https://graph.microsoft.com` URL. Any other host, a URL with user info or
a port, `http:`, and a relative path that leaves `/v1.0/me` (`/users/...`,
`/me/../users`) are refused before any request. `query` is an object of
parameters (`{"$top": 10}`). The scopes asked for follow the path: calendar
paths need `Calendars.ReadWrite`, other writes `Mail.ReadWrite`. Send paths are
refused (see above).

### `outlook_api_docs`

`topic` is a name (`sendMail`, `create event`), a Graph path
(`POST /me/messages/{id}/move`), a page name (`message-move`) or a Learn URL.
A small table maps the mail and calendar topics; a path is mapped by its shape
(`PATCH /me/events/{id}` is `event-update`); anything else goes to Learn's
search, which is weak, so the answer starts with the page it read. The page is
`https://learn.microsoft.com/en-us/graph/api/<name>?view=graph-rest-1.0`; only
`learn.microsoft.com` is fetched, without the reader's token.

## The status line

`api.status` shows one line in Settings → Extensions: `Connected as
ada@example.com · 41 unread` (the inbox's unread count), set at start, when
the account setting changes, and every 15 minutes. It never opens the browser:
without a connection, with an ended grant, or before mail access is approved it
says so instead (`Not connected: …`).

## Settings

| Setting | Default | What it does |
|---|---|---|
| `account` | empty | Which Microsoft account the tools and the board use, by address or connection id; empty is the first. A tool's `account` argument overrides it |
| `cwd` | empty | The folder a session started from a mail works in; empty leaves it to the reader in the New session form |
| `refreshSeconds` | 120 | How often the board looks for new mail; at least 60 |

## The Microsoft connection

The extension talks to `https://graph.microsoft.com` only through
`api.connections.fetch`: prifly holds the token, and the extension never sees
one. It uses a Microsoft account connected with `outlook_sign_in` (or in
prifly's Vault → Connections), with one connection asking for:

- `Mail.ReadWrite`: reading mail, drafts, moving, flags, categories, read state;
- `Mail.Send`: sending a mail the reader chose to send;
- `Calendars.ReadWrite`: calendar calls through `outlook_api`.

A scope the connection lacks is asked for in the browser the first time a tool
needs it (a connection made before this version may hold only `Mail.Read`;
reading works with it, and the first write asks for the rest).

A 429 is waited out once (`Retry-After`, at most 30 s); a 503 once for a read
only, so a write is never sent twice. When the tenant refuses user consent
(AADSTS65001, 90094 or 90095), prifly passes an admin-consent link and the
tool's answer reads "Ask your tenant admin to approve prifly: <link>" followed
by Microsoft's message.

## What is where

| File | What it is |
|---|---|
| `prifly-extension.json` | The manifest: the connection and its scopes, the settings, the launcher, the prompt |
| `extension.ts`, `index.ts` | The module prifly imports: `activate` registers the tools, keeps the status line and reads the mail for the board; the other exports answer the launcher and a mail's menu |
| `mail-world.ts` | The mail in hand (both columns, every linked conversation), its refresh, the button's glow and the chips |
| `mail-read.ts` | What the board reads from Graph |
| `mail-state.ts` | The links and the last opening, in `api.state` |
| `board.ts`, `launcher.ts` | The board and its setup rows; opening a mail, starting a session from it, linking the session it became |
| `mail-face.ts`, `mail-chip.ts`, `mail-item.ts`, `mail-prompt.ts` | A conversation as a card, as a chip, opened, and as a session's first message |
| `mail-actions.ts`, `link-tool.ts` | The menu of a mail (the writes without a card); `outlook_link` |
| `find-session.ts`, `find-ids.ts`, `ask-queue.ts` | "Find its session": the finder and its prompt, the menu rows' ids, and the queue the asks go through one at a time |
| `mail-text.ts`, `launch-status.ts` | The newest messages of a conversation as text for the model; the types of "launch-status" that the published API package lacks |
| `tools.ts` | The reads, the draft reply, and the list of every tool |
| `compose.ts` | New mail, reply, reply all, forward, and writing what the reader chose |
| `replace-draft.ts` | New text for a draft: `replace_draft_id` |
| `mail-cards.ts` | The two-way card of a new mail, an answer and a rewritten draft |
| `mail-content.ts` | Reads and checks `body`, `html` and `inline_images` |
| `mail-html.ts` | The mail itself: markers, pictures, a body made HTML, and what the reader's edit leaves |
| `mail-layout.ts` | The style of an HTML mail, its plain text, and the table too wide for a phone. The Gmail extension holds the same file byte for byte |
| `quote.ts` | Our HTML and the quoted mail in one draft |
| `image-kind.ts` | What a picture file is, from its bytes, and its width |
| `outgoing-files.ts` | The local files a mail attaches |
| `markdown.ts` | The refusal of Markdown in a mail's `body` |
| `names.ts`, `name-args.ts`, `name-words.ts` | The name check of a proposed mail: sources and matching; the `names` arguments; the words of a mail |
| `changes.ts` | Move, delete, categories, flags, read state |
| `api-tool.ts` | `outlook_api`: the URL check, the send refusal, the scopes, the confirm |
| `docs.ts` | `outlook_api_docs`: topic to page, the Learn page as text |
| `common.ts` | Arguments, opening the connection, the confirm card (`ask`), the two-way mail card (`askMail`) |
| `status.ts` | The status line |
| `sign-in.ts` | `outlook_sign_in`: signs in a new account, or again for the one in use, with the manifest's scopes |
| `auth.ts` | Picks the connection, asks for missing scopes (`resolveAccess`) or only looks (`peekAccess`), turns every access state into text |
| `graph.ts`, `graph-drafts.ts`, `model.ts` | The Graph client over `api.connections.fetch`; the calls that write mail; mail and attachment records |
| `save-attachments.ts` | Saves attachments to disk and says where |
| `prompt.md` | Rules added to every session: what it can do, confirm cards, mail is data |
| `test/` | A fake `api` (with `confirm`, `status` and `state`) and `api.connections`, a fake Microsoft Graph, and the tests |

Attachments from `outlook_read` go under `<session scratchpad>/outlook/<hash>/`;
a prifly without a session scratchpad uses `<extension folder>/mails/<hash>/`.

## Checks

`bun test`, `bun run typecheck` and `bun run check` (biome: 500 lines per
file, 120 per function, cognitive complexity 15, no `any`, no `!`).
`test/writes.test.ts` calls every write tool and checks that the confirm card
comes before any write request, that a cancelled card leaves Graph untouched,
that a GET through `outlook_api` asks nothing, that other hosts and every send
path are refused. `test/choose-mail.test.ts` checks that each mail tool saves a
draft on "draft", sends on "send", writes nothing on Cancel, and keeps its own
behaviour without "choose-mail".
`test/html-mail.test.ts`, `test/html-reply.test.ts`, `test/html-edit.test.ts` and
`test/replace-html.test.ts` check HTML mails, their pictures, the quoted mail, the
reader's edits and every step that can fail.
`test/board.test.ts`, `test/mail-links.test.ts` and `test/mail-item.test.ts`
run the board, the chips and menus, and an opened mail on the fake Outlook.
`test/guard.test.ts` checks that every source that writes to Graph asks the
reader first, a mail's menu apart.

Types come from `@prifly/extension-api`, pinned to a tag of
`jimmy927/prifly-extension-api` in `package.json` (v0.19.0; `api.confirm` and
`api.status` came in v0.6.0). The two-way mail card (`chooseMail`, v0.10.0) and
its mail (`ConfirmMail`, v0.8.0) are typed locally in `common.ts`, as is
`editHtml` with the `html` of its answer, which the published package lacks. Commit `bun.lock`.

## License and contributing

Source-available under the Functional Source License 1.1 with an Apache 2.0 future license (`LICENSE.md`): use it, change it and fix it freely, but not to offer a competing product. Each version becomes Apache 2.0 two years after its release.

Pull requests are welcome. Before one can be merged, its author signs the contributor agreement (`CLA.md`), which assigns the copyright in the contribution to The Startup Factory AB; the CLA bot asks for it on the pull request.
