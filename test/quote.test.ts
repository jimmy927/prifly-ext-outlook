import { expect, test } from "bun:test";
import { aboveQuote, fragment, quotedIn, rewritten } from "../quote";

const MARK = '<div id="prifly-quoted"></div>';
const QUOTE =
  '<hr tabindex="-1"><div id="divRplyFwdMsg"><b>From:</b> Bob<br><b>Sent:</b> Friday</div><p>Costs $& and $1</p>';
const OURS = "<p>New $& $1 $$</p>";

const DRAFTS: [string, string, string][] = [
  ["a plain body tag", "<html><body>", "</body></html>"],
  [
    "a body with attributes, one holding a >",
    `<html><BODY dir="ltr" data-x="a>b">`,
    "</BODY></html>",
  ],
  [
    "<body> in a comment and a style first",
    "<html><head><!-- <body> --><style>/* <body> */</style></head><body>",
    "</body></html>",
  ],
  [
    "an Outlook conditional comment",
    "<!--[if mso]><body><![endif]--><html><body>",
    "</body></html>",
  ],
  ["no body tag but a head", "<html><head><title><body></title></head>", "</html>"],
  ["no html tag at all", "", ""],
  ["a doctype alone", "<!DOCTYPE html>", ""],
];

for (const [name, before, after] of DRAFTS) {
  test(`our HTML goes just above the quote: ${name}`, () => {
    const filled = aboveQuote(`${before}${QUOTE}${after}`, OURS);
    expect(filled).toBe(`${before}${OURS}${MARK}${QUOTE}${after}`);
  });

  test(`a rewrite changes the text alone: ${name}`, () => {
    const found = quotedIn(`${before}<p>Old</p>${MARK}${QUOTE}${after}`);
    if (found === null) throw new Error("no quote found");
    expect(rewritten(found, OURS)).toBe(`${before}${OURS}${MARK}${QUOTE}${after}`);
  });
}

test("the quote is found by Outlook's own marks, and its line goes with it", () => {
  const found = quotedIn(`<body>Old text<br>${QUOTE}</body>`);
  expect(found).toEqual({ before: "<body>", quote: `${QUOTE}</body>` });
  const sent = quotedIn(`<body>Old<div id=appendonsend></div>${QUOTE}</body>`);
  expect(sent?.quote).toBe(`<div id=appendonsend></div>${QUOTE}</body>`);
});

test("a draft without a mark, or with one only deeper in what it quotes, has no quote that can be told", () => {
  expect(quotedIn("<body><p>Just text</p></body>")).toBeNull();
  // Classic Outlook's quote has no id; the mark is in the mail that mail quoted.
  const nested = `<body>Old<div style="border-top:solid"><p><b>From:</b> Dana<br><b>Sent:</b> Monday<br><b>To:</b> Ada</p></div><p>Hello</p>${MARK}${QUOTE}</body>`;
  expect(quotedIn(nested)).toBeNull();
  expect(
    quotedIn(`<body><!-- ${MARK} --><p data-id="divRplyFwdMsg" id="x_divRplyFwdMsg">a</p></body>`),
  ).toBeNull();
});

test("a whole page is put in as a part: its styles, its body's look and its inside", () => {
  expect(fragment("<p>a</p>")).toBe("<p>a</p>");
  expect(
    fragment(
      '<!doctype html><html><head><title>t</title><style>.a{}</style></head><body style="color:red"><p>a</p></body></html>',
    ),
  ).toBe('<style>.a{}</style><div style="color:red"><p>a</p></div>');
});
