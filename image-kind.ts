/**
 * What a picture file is, read from its bytes and not its name: png, jpeg or
 * gif with the width it is drawn at (a jpeg's EXIF turn counted), or webp,
 * which a mail cannot carry since classic Outlook does not draw it. Pure and
 * bounds-checked: damaged or cut-off bytes give null, never a throw.
 */

/** A picture a mail can show, and its width in pixels. */
export type Picture = { mimeType: string; width: number };

const ascii = (bytes: Uint8Array, at: number, text: string): boolean =>
  bytes.length >= at + text.length &&
  [...text].every((ch, i) => bytes[at + i] === ch.charCodeAt(0));

const u16 = (bytes: Uint8Array, at: number, little: boolean): number =>
  little
    ? (bytes[at] ?? 0) | ((bytes[at + 1] ?? 0) << 8)
    : ((bytes[at] ?? 0) << 8) | (bytes[at + 1] ?? 0);

const u32be = (bytes: Uint8Array, at: number): number =>
  u16(bytes, at, false) * 0x10000 + u16(bytes, at + 2, false);

/** A png's width; null when it is cut off before its end chunk. */
function pngWidth(bytes: Uint8Array): number | null {
  const whole =
    bytes[0] === 0x89 &&
    ascii(bytes, 1, "PNG\r\n\x1a\n") &&
    ascii(bytes, 12, "IHDR") &&
    Buffer.from(bytes).includes("IEND");
  const width = u32be(bytes, 16);
  return whole && width > 0 && width <= 0x7fffffff && u32be(bytes, 20) > 0 ? width : null;
}

/** Where a gif's colour table ends, from the byte that says how large it is. */
const afterColours = (flags: number, at: number): number =>
  (flags & 0x80) === 0 ? at : at + 3 * 2 ** ((flags & 7) + 1);

/** Where a run of a gif's data blocks ends: each says its length, a 0 ends the run. */
function afterBlocks(bytes: Uint8Array, from: number): number {
  let at = from;
  while ((bytes[at] ?? 0) !== 0) at += (bytes[at] ?? 0) + 1;
  return at + 1;
}

/** Whether a gif reaches its trailer, whatever bytes a program left after it. */
function reachesTrailer(bytes: Uint8Array): boolean {
  let at = afterColours(bytes[10] ?? 0, 13);
  while (at < bytes.length) {
    if (bytes[at] === 0x3b) return true;
    if (bytes[at] === 0x21) at = afterBlocks(bytes, at + 2);
    else if (bytes[at] === 0x2c) {
      at = afterBlocks(bytes, afterColours(bytes[at + 9] ?? 0, at + 10) + 1);
    } else return false;
  }
  return false;
}

/** A gif's width; null when it is cut off before its trailer. */
function gifWidth(bytes: Uint8Array): number | null {
  if (!ascii(bytes, 0, "GIF87a") && !ascii(bytes, 0, "GIF89a")) return null;
  const width = u16(bytes, 6, true);
  return reachesTrailer(bytes) && width > 0 && u16(bytes, 8, true) > 0 ? width : null;
}

/** The EXIF Orientation (1 to 8) in a TIFF block, or 1 when it has none. */
function exifOrientation(tiff: Uint8Array): number {
  const little = ascii(tiff, 0, "II");
  if (!little && !ascii(tiff, 0, "MM")) return 1;
  const [low, high] = little ? [4, 6] : [6, 4];
  const first = u16(tiff, low, little) + u16(tiff, high, little) * 0x10000;
  const count = u16(tiff, first, little);
  for (let i = 0, at = first + 2; i < count && at + 12 <= tiff.length; i++, at += 12) {
    if (u16(tiff, at, little) === 0x0112) return u16(tiff, at + 8, little);
  }
  return 1;
}

/** A start-of-frame marker: C0 to CF except the tables DHT (C4), JPG (C8) and DAC (CC). */
const isFrame = (marker: number): boolean =>
  marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;

/** The width in the frame at `at`, its height when the picture is turned; null when the file ends before its end marker. */
function frameWidth(bytes: Uint8Array, at: number, turned: boolean): number | null {
  const whole = Buffer.from(bytes).lastIndexOf(Buffer.from([0xff, 0xd9])) > at;
  const height = u16(bytes, at + 5, false);
  const width = u16(bytes, at + 7, false);
  if (!whole || width === 0 || height === 0) return null;
  return turned ? height : width;
}

/** A jpeg's width as it is drawn; null when it is cut off before its frame or its end. */
function jpegWidth(bytes: Uint8Array): number | null {
  if (bytes[0] !== 0xff || bytes[1] !== 0xd8) return null;
  let turned = false;
  for (let at = 2; at + 9 <= bytes.length && bytes[at] === 0xff; ) {
    const marker = bytes[at + 1] ?? 0;
    if (isFrame(marker)) return frameWidth(bytes, at, turned);
    const isFill = marker === 0xff;
    const length = isFill ? 0 : u16(bytes, at + 2, false) + 2;
    // The end, or the picture's data before any frame.
    if (marker === 0xd9 || marker === 0xda) return null;
    if (marker === 0xe1 && ascii(bytes, at + 4, "Exif\0\0")) {
      turned = exifOrientation(bytes.subarray(at + 10, at + length)) >= 5;
    }
    at += Math.max(1, length);
  }
  return null;
}

/** What the bytes are: a picture a mail can show, "webp", or null for anything else. */
export function pictureOf(bytes: Uint8Array): Picture | "webp" | null {
  if (ascii(bytes, 0, "RIFF") && ascii(bytes, 8, "WEBP")) return "webp";
  const kinds: [string, (bytes: Uint8Array) => number | null][] = [
    ["image/png", pngWidth],
    ["image/gif", gifWidth],
    ["image/jpeg", jpegWidth],
  ];
  for (const [mimeType, widthOf] of kinds) {
    const width = widthOf(bytes);
    if (width !== null) return { mimeType, width };
  }
  return null;
}
