'use strict';
/*
 * Proves the QR encoder produces codes a real scanner can read: renders symbols
 * to PNG and hands them to the system barcode decoder (scripts/qrdecode.swift),
 * then checks the payload came back byte-for-byte.
 *
 *   swiftc -O -o /tmp/qrdecode scripts/qrdecode.swift
 *   node scripts/verify-qr.js /tmp/qrdecode
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const zlib = require('zlib');
const { execFileSync } = require('child_process');
const QR = require('../lib/qr');
const { crc32 } = require('../lib/zip');

const DECODER = process.argv[2];
const OUT = fs.mkdtempSync(path.join(os.tmpdir(), 'qrverify-'));

/** Minimal greyscale PNG writer — enough to hand a bitmap to the decoder. */
function png(matrix, size, scale, quiet) {
  const dim = (size + quiet * 2) * scale;
  const raw = Buffer.alloc((dim + 1) * dim, 0xff);
  for (let y = 0; y < dim; y++) {
    raw[y * (dim + 1)] = 0;                       // filter byte: none
    for (let x = 0; x < dim; x++) {
      const mx = Math.floor(x / scale) - quiet;
      const my = Math.floor(y / scale) - quiet;
      const dark = mx >= 0 && my >= 0 && mx < size && my < size && matrix[my][mx];
      raw[y * (dim + 1) + 1 + x] = dark ? 0x00 : 0xff;
    }
  }
  const chunk = (type, body) => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(body.length);
    const td = Buffer.concat([Buffer.from(type, 'ascii'), body]);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(crc32(td));
    return Buffer.concat([len, td, crc]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(dim, 0);
  ihdr.writeUInt32BE(dim, 4);
  ihdr[8] = 8;    // bit depth
  ihdr[9] = 0;    // greyscale
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', zlib.deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

const cases = [];
const add = (label, text, ecl) => cases.push({ label, text, ecl });

// The payloads this app actually produces.
add('upi minimal', 'upi://pay?pa=shine@okhdfcbank&pn=Shine&cu=INR', 'M');
add('upi with amount', 'upi://pay?pa=shine.thomas@okaxis&pn=Shine%20Thomas&am=406230.00&cu=INR&tn=CE%201639%2F%202026', 'M');
add('plain phone', '9444167776', 'M');
add('long note', 'upi://pay?pa=creativeeventorganizers@okicici&pn=Creative%20Event%20Organizers&am=1250000.00&cu=INR&tn=' + encodeURIComponent('AMM School Annual Day 2026-2027 balance payment ref CE 1639/2026'), 'M');
add('unicode', 'upi://pay?pa=a@b&pn=' + encodeURIComponent('Shine – Chennai ₹'), 'M');
// Every error level, and a spread of versions by payload length.
for (const ecl of ['L', 'M', 'Q', 'H']) {
  for (const n of [1, 10, 40, 100, 180, 300, 600]) {
    const text = 'X'.repeat(n);
    let fits = false;
    for (let v = 1; v <= QR.MAX_VERSION; v++) if (n <= QR.capacity(v, ecl)) { fits = true; break; }
    if (fits) add('ecl ' + ecl + ' / ' + n + ' bytes', text, ecl);
  }
}

const files = [];
for (let i = 0; i < cases.length; i++) {
  const c = cases[i];
  const sym = QR.encode(c.text, { ecl: c.ecl });
  const file = path.join(OUT, String(i).padStart(3, '0') + '.png');
  fs.writeFileSync(file, png(sym.modules, sym.size, 6, 4));
  files.push(file);
  c.version = sym.version;
  c.file = file;
}

const out = execFileSync(DECODER, files, { encoding: 'utf8', maxBuffer: 64 * 1024 * 1024 });
const decoded = new Map();
for (const line of out.trim().split('\n')) {
  const tab = line.indexOf('\t');
  decoded.set(line.slice(0, tab), line.slice(tab + 1));
}

let pass = 0;
let fail = 0;
for (const c of cases) {
  const got = decoded.get(c.file);
  const ok = got === c.text;
  if (ok) pass++; else fail++;
  console.log((ok ? '  ok  ' : '  FAIL') + '  ' + c.label.padEnd(24) +
    ' v' + String(c.version).padStart(2) + '-' + c.ecl +
    (ok ? '' : '\n        expected: ' + JSON.stringify(c.text.slice(0, 70)) +
      '\n        decoded : ' + JSON.stringify(String(got).slice(0, 70))));
}
console.log('\n  ' + pass + ' scanned correctly, ' + fail + ' failed');
fs.rmSync(OUT, { recursive: true, force: true });
process.exit(fail ? 1 : 0);
