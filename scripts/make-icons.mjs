// Draws a simple padlock icon at the sizes Outlook needs (no image tools required).
import { writeFileSync, mkdirSync } from "node:fs";
import { deflateSync } from "node:zlib";

const SIZES = [16, 32, 64, 80, 128];
const BLUE = [15, 108, 189];

function crc32(buf) {
  let c, crc = 0xffffffff;
  for (let n = 0; n < buf.length; n++) {
    c = (crc ^ buf[n]) & 0xff;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crc = (crc >>> 8) ^ c;
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
}

function png(size, pixel) {
  const raw = Buffer.alloc((size * 4 + 1) * size);
  for (let y = 0; y < size; y++) {
    raw[y * (size * 4 + 1)] = 0;
    for (let x = 0; x < size; x++) {
      const [r, g, b, a] = pixel(x, y);
      const o = y * (size * 4 + 1) + 1 + x * 4;
      raw[o] = r; raw[o + 1] = g; raw[o + 2] = b; raw[o + 3] = a;
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0); ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; ihdr[9] = 6; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", Buffer.alloc(0)),
  ]);
}

// Coverage of the lock shape at a point in unit coordinates (0..1), 4x4 supersampled.
function lockAt(u, v) {
  const body = u >= 0.2 && u <= 0.8 && v >= 0.45 && v <= 0.9;
  const keyhole = Math.hypot(u - 0.5, v - 0.62) < 0.065 || (Math.abs(u - 0.5) < 0.03 && v > 0.62 && v < 0.77);
  const r = Math.hypot(u - 0.5, v - 0.42);
  const shackle = v <= 0.45 && v >= 0.1 && r >= 0.15 && r <= 0.25 && (v <= 0.42 || true);
  return (body && !keyhole) || shackle;
}

mkdirSync("src/assets", { recursive: true });
for (const size of SIZES) {
  const buf = png(size, (x, y) => {
    let hits = 0;
    for (let sy = 0; sy < 4; sy++)
      for (let sx = 0; sx < 4; sx++)
        if (lockAt((x + (sx + 0.5) / 4) / size, (y + (sy + 0.5) / 4) / size)) hits++;
    return [...BLUE, Math.round((hits / 16) * 255)];
  });
  writeFileSync(`src/assets/icon-${size}.png`, buf);
}
console.log("Icons written:", SIZES.join(", "));
