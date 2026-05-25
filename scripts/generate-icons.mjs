import { mkdir, writeFile } from "node:fs/promises";
import { deflateSync } from "node:zlib";

const outputDir = new URL("../assets/", import.meta.url);

function crc32(buffer) {
  let crc = 0xffffffff;
  for (const byte of buffer) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function chunk(type, data) {
  const typeBuffer = Buffer.from(type);
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length, 0);
  const checksum = Buffer.alloc(4);
  checksum.writeUInt32BE(crc32(Buffer.concat([typeBuffer, data])), 0);
  return Buffer.concat([length, typeBuffer, data, checksum]);
}

function createIcon(size) {
  const bytesPerPixel = 4;
  const stride = size * bytesPerPixel;
  const raw = Buffer.alloc((stride + 1) * size);

  for (let y = 0; y < size; y += 1) {
    const rowStart = y * (stride + 1);
    raw[rowStart] = 0;

    for (let x = 0; x < size; x += 1) {
      const nx = x / (size - 1);
      const ny = y / (size - 1);
      const leftStroke = Math.abs(nx - (0.25 + 0.24 * ny)) < 0.055 && ny > 0.16 && ny < 0.86;
      const rightStroke = Math.abs(nx - (0.75 - 0.24 * ny)) < 0.055 && ny > 0.16 && ny < 0.86;
      const crossbar = nx > 0.38 && nx < 0.62 && ny > 0.55 && ny < 0.65;
      const mark = leftStroke || rightStroke || crossbar;
      const offset = rowStart + 1 + x * bytesPerPixel;

      raw[offset] = mark ? 255 : 23;
      raw[offset + 1] = mark ? 255 : 105;
      raw[offset + 2] = mark ? 255 : 210;
      raw[offset + 3] = 255;
    }
  }

  const header = Buffer.alloc(13);
  header.writeUInt32BE(size, 0);
  header.writeUInt32BE(size, 4);
  header[8] = 8;
  header[9] = 6;
  header[10] = 0;
  header[11] = 0;
  header[12] = 0;

  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    chunk("IDAT", deflateSync(raw)),
    chunk("IEND", Buffer.alloc(0))
  ]);
}

await mkdir(outputDir, { recursive: true });
await writeFile(new URL("icon-32.png", outputDir), createIcon(32));
await writeFile(new URL("icon-64.png", outputDir), createIcon(64));

console.log("Generated Office add-in icons.");
