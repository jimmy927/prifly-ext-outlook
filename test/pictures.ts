/** Small invented pictures, as whole as the tools check for, and a folder of them on disk. */

import { mkdtemp, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const joined = (...parts: (string | number[])[]): Uint8Array =>
  new Uint8Array(
    Buffer.concat(
      parts.map((each) =>
        typeof each === "string" ? Buffer.from(each, "latin1") : Buffer.from(each),
      ),
    ),
  );

const be = (n: number): number[] => [n >> 8, n & 255];
const le = (n: number): number[] => [n & 255, n >> 8];

export const png = (width: number, height = 10): Uint8Array =>
  joined(
    [0x89],
    "PNG\r\n\x1a\n",
    [0, 0, 0, 13],
    "IHDR",
    [0, 0],
    be(width),
    [0, 0],
    be(height),
    [8, 6, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    "IEND",
    [0xae, 0x42, 0x60, 0x82],
  );

export const gif = (width: number, height = 10): Uint8Array =>
  joined(
    "GIF89a",
    [...le(width), ...le(height), 0x80, 0, 0, 1, 2, 3, 4, 5, 6],
    [0x21, 0xf9, 4, 0x3b, 0, 0, 0, 0],
    [0x2c, 0, 0, 0, 0, ...le(width), ...le(height), 0, 2, 2, 0x3b, 1, 0],
    [0x3b],
  );

/** A jpeg; `turn` is the EXIF Orientation it carries. */
export const jpeg = (width: number, height: number, turn?: number): Uint8Array =>
  joined(
    [0xff, 0xd8],
    ...(turn === undefined
      ? []
      : [
          [0xff, 0xe1, ...be(34)],
          "Exif\0\0MM",
          [0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, turn, 0, 0, 0, 0, 0, 0],
        ]),
    [0xff, 0xc0, ...be(11), 8, ...be(height), ...be(width), 1, 1, 0x11, 0],
    [0xff, 0xda, 0, 2, 1, 2, 3, 0xff, 0xd9],
  );

export const webp = (): Uint8Array => joined("RIFF", [20, 0, 0, 0], "WEBPVP8X", [0, 0, 0, 0]);

/** Writes the files to a new temporary folder: the path of each by its name. */
export async function onDisk(
  files: Record<string, Uint8Array | string>,
): Promise<Record<string, string>> {
  const folder = await mkdtemp(join(tmpdir(), "outlook-pictures-"));
  const paths: Record<string, string> = {};
  for (const [name, bytes] of Object.entries(files)) {
    paths[name] = join(folder, name);
    await writeFile(join(folder, name), bytes);
  }
  return paths;
}
