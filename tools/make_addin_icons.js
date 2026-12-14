// Draws the add-in icons (blue square, white page) as PNG files in public/addin/.
// Run once: node tools/make_addin_icons.js. The PNG files are committed. No image library needed.
import { deflateSync } from "node:zlib";
import { writeFileSync, mkdirSync } from "node:fs";
import { fileURLToPath } from "node:url";

const OUT = fileURLToPath(new URL("../public/addin/", import.meta.url));
const SIZES = [16, 32, 64, 80, 128];

// ---- shape test in unit coordinates (0..1). Returns [r,g,b] or null (transparent) ----
const BLUE = [31, 111, 235], WHITE = [255, 255, 255];
function colorAt(x, y) {
  // rounded square background
  const r = 0.2, cx = Math.min(Math.max(x, r), 1 - r), cy = Math.min(Math.max(y, r), 1 - r);
  if ((x - cx) ** 2 + (y - cy) ** 2 > r * r) return null;
  // page: x 0.27..0.73, y 0.17..0.83, with the top-right corner cut off (triangle (0.57,0.17) (0.73,0.17) (0.73,0.33))
  const inRect = x >= 0.27 && x <= 0.73 && y >= 0.17 && y <= 0.83;
  const cutCorner = x > 0.57 && y < 0.33 && x - 0.57 > y - 0.17;
  if (inRect && !cutCorner) {
    // three text lines on the page
    for (const ly of [0.46, 0.6, 0.74]) if (y >= ly - 0.025 && y <= ly + 0.025 && x >= 0.35 && x <= 0.65) return BLUE;
    return WHITE;
  }
  return BLUE;
}

function pixels(size) {
  const SS = 4; // 4x4 samples per pixel for smooth edges
  const raw = Buffer.alloc(size * (1 + size * 4));
  for (let py = 0; py < size; py++) {
    raw[py * (1 + size * 4)] = 0; // filter: none
    for (let px = 0; px < size; px++) {
      let r = 0, g = 0, b = 0, a = 0;
      for (let sy = 0; sy < SS; sy++) for (let sx = 0; sx < SS; sx++) {
        const c = colorAt((px + (sx + 0.5) / SS) / size, (py + (sy + 0.5) / SS) / size);
        if (c) { r += c[0]; g += c[1]; b += c[2]; a++; }
      }
      const o = py * (1 + size * 4) + 1 + px * 4;
      if (a) { raw[o] = Math.round(r / a); raw[o + 1] = Math.round(g / a); raw[o + 2] = Math.round(b / a); }
      raw[o + 3] = Math.round((a / (SS * SS)) * 255);
    }
  }
  return raw;
}

// ---- minimal PNG writer ----
const crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
const crc32 = (buf) => { let c = 0xffffffff; for (const b of buf) c = crcTable[(c ^ b) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
const chunk = (type, data) => {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
};
function png(size) {
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0); ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; ihdr[9] = 6; // 8 bit, RGBA
  return Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(pixels(size))), chunk("IEND", Buffer.alloc(0))]);
}

mkdirSync(OUT, { recursive: true });
for (const s of SIZES) {
  writeFileSync(`${OUT}icon-${s}.png`, png(s));
  console.log(`wrote public/addin/icon-${s}.png`);
}
