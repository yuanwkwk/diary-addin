#!/usr/bin/env node
/**
 * generate-icons.js — Generates PNG icon assets for the Office Add-in manifest.
 *
 * Pure Node.js implementation — no native dependencies (no canvas).
 * Uses Buffer + zlib to write valid RGBA PNG files.
 *
 * Outputs:
 *   assets/icon-16.png        (navy #2E4057)
 *   assets/icon-32.png
 *   assets/icon-80.png
 *   assets/new-entry-16.png   (blue #0078D4)
 *   assets/new-entry-32.png
 *   assets/new-entry-80.png
 *
 * Run:  node scripts/generate-icons.js
 */

"use strict";

const fs   = require("fs");
const path = require("path");
const zlib = require("zlib");

const ASSETS_DIR = path.resolve(__dirname, "../assets");
fs.mkdirSync(ASSETS_DIR, { recursive: true });

// ── CRC32 ─────────────────────────────────────────────────────────────────────

function crc32(buf) {
  let c = 0xffffffff;
  for (const b of buf) {
    c ^= b;
    for (let j = 0; j < 8; j++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
  }
  return (c ^ 0xffffffff) >>> 0;
}

// ── PNG chunk builder ─────────────────────────────────────────────────────────

function chunk(type, data) {
  const typeBytes = Buffer.from(type, "ascii");
  const len       = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const crcInput  = Buffer.concat([typeBytes, data]);
  const crcVal    = Buffer.alloc(4);
  crcVal.writeUInt32BE(crc32(crcInput));
  return Buffer.concat([len, typeBytes, data, crcVal]);
}

// ── Solid-colour PNG generator ────────────────────────────────────────────────

function solidPng(size, r, g, b, a = 255) {
  // IHDR: width, height, bit-depth=8, color-type=6 (RGBA), compression=0, filter=0, interlace=0
  const ihdrData = Buffer.alloc(13);
  ihdrData.writeUInt32BE(size, 0);
  ihdrData.writeUInt32BE(size, 4);
  ihdrData[8]  = 8;  // bit depth
  ihdrData[9]  = 6;  // RGBA
  ihdrData[10] = 0;
  ihdrData[11] = 0;
  ihdrData[12] = 0;

  // Raw image data: for each row, filter byte (0) + RGBA pixels
  const raw = Buffer.alloc(size * (1 + size * 4));
  for (let y = 0; y < size; y++) {
    const base = y * (1 + size * 4);
    raw[base] = 0; // filter type None
    for (let x = 0; x < size; x++) {
      const p = base + 1 + x * 4;
      raw[p]     = r;
      raw[p + 1] = g;
      raw[p + 2] = b;
      raw[p + 3] = a;
    }
  }

  const idat = zlib.deflateSync(raw, { level: 9 });
  const sig  = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]); // PNG signature

  return Buffer.concat([
    sig,
    chunk("IHDR", ihdrData),
    chunk("IDAT", idat),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

// ── Icon specs ────────────────────────────────────────────────────────────────

const NAVY = [0x2E, 0x40, 0x57]; // #2E4057 — generic diary icon
const BLUE = [0x00, 0x78, 0xD4]; // #0078D4 — new-entry icon

const specs = [
  { name: "icon-16.png",      size: 16, color: NAVY },
  { name: "icon-32.png",      size: 32, color: NAVY },
  { name: "icon-80.png",      size: 80, color: NAVY },
  { name: "new-entry-16.png", size: 16, color: BLUE },
  { name: "new-entry-32.png", size: 32, color: BLUE },
  { name: "new-entry-80.png", size: 80, color: BLUE },
];

// ── Main ──────────────────────────────────────────────────────────────────────

for (const { name, size, color: [r, g, b] } of specs) {
  const dest = path.join(ASSETS_DIR, name);
  fs.writeFileSync(dest, solidPng(size, r, g, b));
  console.log(`[generate-icons] wrote ${name} (${size}x${size})`);
}

console.log("[generate-icons] Done. Replace with custom art before release.");
