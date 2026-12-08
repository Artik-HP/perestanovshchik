// Рисует значок программы без сторонних пакетов: build/icon.png (512) и build/icon.ico (16–256).
// Рисунок — лист таблицы с выделенным столбцом и двусторонней стрелкой «переставить».
// Каждый размер рисуется заново из фигур с 4×4 сглаживанием, а не уменьшается из большого.
import { mkdirSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';

const out = join(resolve(import.meta.dirname, '..'), 'build');
mkdirSync(out, { recursive: true });

const hex = (h, a = 1) => [parseInt(h.slice(1, 3), 16), parseInt(h.slice(3, 5), 16), parseInt(h.slice(5, 7), 16), a];

// Фигуры в координатах 256×256.
const roundRect = (x0, y0, x1, y1, r) => (x, y) => {
  const dx = Math.max(x0 + r - x, 0, x - (x1 - r));
  const dy = Math.max(y0 + r - y, 0, y - (y1 - r));
  return x >= x0 && x <= x1 && y >= y0 && y <= y1 && dx * dx + dy * dy <= r * r;
};
const rect = (x0, y0, x1, y1) => (x, y) => x >= x0 && x <= x1 && y >= y0 && y <= y1;
const and = (a, b) => (x, y) => a(x, y) && b(x, y);
const tri = (ax, ay, bx, by, cx, cy) => (x, y) => {
  const s = (px, py, qx, qy) => (x - qx) * (py - qy) - (px - qx) * (y - qy);
  const d1 = s(ax, ay, bx, by), d2 = s(bx, by, cx, cy), d3 = s(cx, cy, ax, ay);
  return !((d1 < 0 || d2 < 0 || d3 < 0) && (d1 > 0 || d2 > 0 || d3 > 0));
};

const sheet = roundRect(36, 36, 220, 192, 14);
const colW = (220 - 36) / 3;
const layers = [
  [roundRect(4, 4, 252, 252, 52), hex('#1d4ed8')],
  [sheet, hex('#ffffff')],
  [and(sheet, rect(36, 36, 220, 76)), hex('#dbe5fb')],
  [and(sheet, rect(36 + colW, 76, 36 + 2 * colW, 192)), hex('#fbbf24')],
  [and(sheet, rect(36 + colW, 36, 36 + 2 * colW, 76)), hex('#f59e0b')],
  ...[1, 2].map((i) => [and(sheet, rect(36 + i * colW - 2.5, 36, 36 + i * colW + 2.5, 192)), hex('#94a9d1')]),
  ...[76, 114.7, 153.3].map((y) => [and(sheet, rect(36, y - 2.5, 220, y + 2.5)), hex('#94a9d1')]),
  // Двусторонняя стрелка под листом.
  [rect(78, 214, 178, 228), hex('#ffffff')],
  [tri(50, 221, 84, 199, 84, 243), hex('#ffffff')],
  [tri(206, 221, 172, 199, 172, 243), hex('#ffffff')],
];

function render(size) {
  const px = Buffer.alloc(size * size * 4);
  const ss = 4;
  for (let py = 0; py < size; py++)
    for (let pxi = 0; pxi < size; pxi++) {
      let r = 0, g = 0, b = 0, a = 0;
      for (let sy = 0; sy < ss; sy++)
        for (let sx = 0; sx < ss; sx++) {
          const x = ((pxi + (sx + 0.5) / ss) / size) * 256;
          const y = ((py + (sy + 0.5) / ss) / size) * 256;
          let c = [0, 0, 0, 0];
          for (const [hit, col] of layers) if (hit(x, y)) c = col;
          r += c[0] * c[3]; g += c[1] * c[3]; b += c[2] * c[3]; a += c[3];
        }
      const o = (py * size + pxi) * 4;
      px[o] = a ? Math.round(r / a) : 0;
      px[o + 1] = a ? Math.round(g / a) : 0;
      px[o + 2] = a ? Math.round(b / a) : 0;
      px[o + 3] = Math.round((a / (ss * ss)) * 255);
    }
  return px;
}

const CRC = new Int32Array(256).map((_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c;
});
const crc32 = (buf) => {
  let c = -1;
  for (const byte of buf) c = CRC[(c ^ byte) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
};
const chunk = (type, data) => {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(td));
  return Buffer.concat([len, td, crc]);
};

function png(size) {
  const px = render(size);
  const raw = Buffer.alloc(size * (size * 4 + 1));
  for (let y = 0; y < size; y++) px.copy(raw, y * (size * 4 + 1) + 1, y * size * 4, (y + 1) * size * 4);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr.set([8, 6, 0, 0, 0], 8); // 8 бит, RGBA
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw, { level: 9 })),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

// ICO с PNG внутри (поддерживается начиная с Windows Vista).
const sizes = [16, 24, 32, 48, 64, 128, 256];
const images = sizes.map(png);
const head = Buffer.alloc(6 + 16 * sizes.length);
head.writeUInt16LE(0, 0);
head.writeUInt16LE(1, 2);
head.writeUInt16LE(sizes.length, 4);
let offset = head.length;
sizes.forEach((s, i) => {
  const e = 6 + i * 16;
  head[e] = s === 256 ? 0 : s;
  head[e + 1] = s === 256 ? 0 : s;
  head.writeUInt16LE(1, e + 4);
  head.writeUInt16LE(32, e + 6);
  head.writeUInt32LE(images[i].length, e + 8);
  head.writeUInt32LE(offset, e + 12);
  offset += images[i].length;
});
writeFileSync(join(out, 'icon.ico'), Buffer.concat([head, ...images]));
writeFileSync(join(out, 'icon.png'), png(512));
console.log('Значок: build/icon.ico, build/icon.png');
