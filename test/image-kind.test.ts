import { expect, test } from "bun:test";
import { pictureOf } from "../image-kind";
import { gif, jpeg, png, webp } from "./pictures";

test("a png, gif and jpeg give their type and the width they are drawn at", () => {
  expect(pictureOf(png(1200))).toEqual({ mimeType: "image/png", width: 1200 });
  expect(pictureOf(gif(300))).toEqual({ mimeType: "image/gif", width: 300 });
  expect(pictureOf(jpeg(400, 300))).toEqual({ mimeType: "image/jpeg", width: 400 });
  expect(pictureOf(jpeg(400, 300, 1))).toEqual({ mimeType: "image/jpeg", width: 400 });
  expect(pictureOf(jpeg(400, 300, 6))).toEqual({ mimeType: "image/jpeg", width: 300 });
});

test("webp is told apart, and a cut-off or other file is no picture", () => {
  expect(pictureOf(webp())).toBe("webp");
  for (const whole of [png(10), gif(10), jpeg(10, 10)]) {
    for (let length = 0; length < whole.length; length++) {
      if (length >= whole.length - 4 && whole[1] === 0x50) continue; // The png's last checksum.
      expect(pictureOf(whole.subarray(0, length)), `${length} of ${whole.length}`).toBeNull();
    }
  }
  expect(pictureOf(new TextEncoder().encode("%PDF-1.4"))).toBeNull();
  expect(pictureOf(png(0))).toBeNull();
});

test("a gif with bytes after its end is whole", () => {
  expect(pictureOf(new Uint8Array([...gif(300), 1, 2, 3]))).toEqual({
    mimeType: "image/gif",
    width: 300,
  });
});
