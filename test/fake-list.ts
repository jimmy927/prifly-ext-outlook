/**
 * How the fake Graph answers a list of messages: `$filter`, `$orderby`,
 * `$search`, `$count`, `$select`, `$expand=attachments` and paging, with the
 * rules the real one enforces or documents. A filter it does not know is a
 * 400, so a query nobody checked cannot pass a test by matching everything.
 */

export type Entry = Record<string, unknown>;

export type StoredAttachment = { meta: Entry; bytes: Uint8Array };

export const error = (
  status: number,
  code: string,
  message: string,
  headers?: Record<string, string>,
) => Response.json({ error: { code, message } }, { status, ...(headers ? { headers } : {}) });

/** The combinations Graph refuses; null when the query is fine. */
function checkQuery(url: URL): Response | null {
  const filter = url.searchParams.get("$filter");
  const order = url.searchParams.get("$orderby");
  if (url.searchParams.has("$search") && (filter !== null || order !== null)) {
    return error(400, "BadRequest", "$search cannot be combined with $filter or $orderby");
  }
  // Also refuses `conversationId` with any order, as the real one does.
  if (filter !== null && order !== null && !filter.startsWith(order.split(" ")[0] ?? "")) {
    return error(400, "InefficientFilter", "The restriction or sort order is too complex");
  }
  const ids = [...(filter ?? "").matchAll(/conversationId eq '([^']*)'/g)].map((each) => each[1]);
  if (ids.some((id) => !/^conv[\w=-]*$/.test(id ?? ""))) {
    return error(400, "ErrorInvalidIdMalformed", "Id is malformed.");
  }
  return null;
}

type Test = (message: Entry) => boolean;

/** One part of a filter between "and"s; null when the fake does not know it. */
function clause(part: string): Test | null {
  const since = /^receivedDateTime ge (\S+)$/.exec(part)?.[1];
  if (since !== undefined) return (m) => String(m["receivedDateTime"]) >= since;
  const read = /^isRead eq (true|false)$/.exec(part)?.[1];
  if (read !== undefined) return (m) => String(m["isRead"]) === read;
  const flag = /^flag\/flagStatus eq '(\w+)'$/.exec(part)?.[1];
  if (flag !== undefined) return (m) => (m["flag"] as Entry)["flagStatus"] === flag;
  const ids = part.split(" or ").map((each) => /^conversationId eq '([^']*)'$/.exec(each)?.[1]);
  return ids.includes(undefined) ? null : (m) => ids.includes(String(m["conversationId"]));
}

function searched(messages: Entry[], search: string): Entry[] {
  const needle = search
    .replace(/^"|"$/g, "")
    .replace(/\\"/g, '"')
    .toLowerCase()
    .replace(/^[a-z]+:/, "");
  return messages.filter((m) =>
    JSON.stringify([m["subject"], m["body"], m["from"]]).toLowerCase().includes(needle),
  );
}

const pick = (from: Entry, names: string[]): Entry =>
  Object.fromEntries(names.filter((name) => name in from).map((name) => [name, from[name]]));

/**
 * A message as a request sees it: the fields it selected, with the id and the
 * etag that always come, and its files when it expanded them. The message's
 * own words come only when they are asked for.
 */
export function rowOf(message: Entry, url: URL, files: StoredAttachment[]): Entry {
  const { uniqueBody, ...rest } = message;
  const selected = url.searchParams.get("$select")?.split(",");
  const row =
    selected === undefined
      ? rest
      : pick({ uniqueBody: uniqueBody ?? message["body"], ...rest }, [
          "id",
          "@odata.etag",
          ...selected,
        ]);
  const expand = url.searchParams.get("$expand");
  if (expand === null) return row;
  const fields = /^attachments\(\$select=([\w,]+)\)$/.exec(expand)?.[1]?.split(",") ?? [];
  return { ...row, attachments: files.map((file) => pick(file.meta, ["@odata.type", ...fields])) };
}

/** `GET …/messages` over `messages`: ten a page when the request does not say, as Graph does. */
export function listMessages(
  messages: Entry[],
  url: URL,
  filesOf: (id: string) => StoredAttachment[],
): Response {
  const refused = checkQuery(url);
  if (refused !== null) return refused;
  const search = url.searchParams.get("$search");
  let found = search === null ? messages : searched(messages, search);
  const filter = url.searchParams.get("$filter");
  for (const part of filter === null ? [] : filter.split(" and ")) {
    const test = clause(part);
    if (test === null) return error(400, "BadRequest", `Invalid filter clause: ${part}`);
    found = found.filter(test);
  }
  const order = /^(receivedDateTime|lastModifiedDateTime) desc$/.exec(
    url.searchParams.get("$orderby") ?? "",
  )?.[1];
  if (order !== undefined) {
    found = [...found].sort((a, b) => String(b[order]).localeCompare(String(a[order])));
  }
  const skip = Number(url.searchParams.get("$skip") ?? "0");
  const end = skip + Number(url.searchParams.get("$top") ?? "10");
  const next = new URL(url);
  next.searchParams.set("$skip", String(end));
  return Response.json({
    ...(url.searchParams.get("$count") === "true" ? { "@odata.count": found.length } : {}),
    value: found.slice(skip, end).map((m) => rowOf(m, url, filesOf(String(m["id"])))),
    ...(end < found.length ? { "@odata.nextLink": next.href } : {}),
  });
}
