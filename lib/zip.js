'use strict';
// Minimal ZIP reader/writer built on Node's zlib. A .docx is just a ZIP of XML,
// so this is all we need — no third-party packages.

const zlib = require('zlib');

const SIG_LOCAL = 0x04034b50;
const SIG_CENTRAL = 0x02014b50;
const SIG_EOCD = 0x06054b50;

// --- CRC32 -----------------------------------------------------------------

const CRC_TABLE = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  return t;
})();

function crc32(buf) {
  let c = -1;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

// --- Read ------------------------------------------------------------------

/**
 * Read a ZIP buffer into an ordered list of { name, data } entries.
 * Entry order is preserved so a re-zipped .docx keeps [Content_Types].xml first.
 */
function unzip(buf) {
  const eocd = findEOCD(buf);
  if (eocd < 0) throw new Error('Not a valid ZIP/DOCX file (no end-of-central-directory record).');

  const count = buf.readUInt16LE(eocd + 10);
  let ptr = buf.readUInt32LE(eocd + 16);
  const entries = [];

  for (let i = 0; i < count; i++) {
    if (buf.readUInt32LE(ptr) !== SIG_CENTRAL) throw new Error('Corrupt ZIP central directory.');
    const method = buf.readUInt16LE(ptr + 10);
    const compSize = buf.readUInt32LE(ptr + 20);
    const nameLen = buf.readUInt16LE(ptr + 28);
    const extraLen = buf.readUInt16LE(ptr + 30);
    const commentLen = buf.readUInt16LE(ptr + 32);
    const localOff = buf.readUInt32LE(ptr + 42);
    const name = buf.toString('utf8', ptr + 46, ptr + 46 + nameLen);

    // The local header's extra field can differ in length from the central one,
    // so the data offset must be computed from the local header itself.
    const lNameLen = buf.readUInt16LE(localOff + 26);
    const lExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + lNameLen + lExtraLen;
    const raw = buf.subarray(dataStart, dataStart + compSize);

    if (!name.endsWith('/')) {
      entries.push({ name, data: method === 0 ? Buffer.from(raw) : zlib.inflateRawSync(raw) });
    }
    ptr += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function findEOCD(buf) {
  // The EOCD is at the end, but a trailing comment can push it back up to 64KB.
  const min = Math.max(0, buf.length - 0xffff - 22);
  for (let i = buf.length - 22; i >= min; i--) {
    if (buf.readUInt32LE(i) === SIG_EOCD) return i;
  }
  return -1;
}

// --- Write -----------------------------------------------------------------

/**
 * Compress one entry ready for writing. Split out from zip() so callers can
 * cache the result: in a .docx only word/document.xml changes between saves,
 * and re-deflating the ~370KB of unchanged images every time dominated export.
 */
function prepare(entry) {
  const data = Buffer.isBuffer(entry.data) ? entry.data : Buffer.from(entry.data, 'utf8');
  const deflated = zlib.deflateRawSync(data, { level: 9 });
  // Only keep the compressed form if it actually helps; otherwise store.
  const useDeflate = deflated.length < data.length;
  return {
    name: entry.name,
    method: useDeflate ? 8 : 0,
    payload: useDeflate ? deflated : data,
    crc: crc32(data),
    size: data.length,
  };
}

/** Build a ZIP buffer from an ordered list of { name, data } entries. */
function zip(entries) {
  return zipPrepared(entries.map(prepare));
}

/** Build a ZIP buffer from entries already through prepare(). */
function zipPrepared(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const entry of entries) {
    const name = Buffer.from(entry.name, 'utf8');
    const { payload, method, crc, size } = entry;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(SIG_LOCAL, 0);
    local.writeUInt16LE(20, 4); // version needed
    local.writeUInt16LE(0, 6); // flags
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10); // mod time — fixed for reproducible output
    local.writeUInt16LE(0x21, 12); // mod date = 1980-01-01
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(payload.length, 18);
    local.writeUInt32LE(size, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    locals.push(local, name, payload);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(SIG_CENTRAL, 0);
    central.writeUInt16LE(20, 4); // version made by
    central.writeUInt16LE(20, 6); // version needed
    central.writeUInt16LE(0, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x21, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(payload.length, 20);
    central.writeUInt32LE(size, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(0, 38); // external attrs
    central.writeUInt32LE(offset, 42);
    centrals.push(central, name);

    offset += local.length + name.length + payload.length;
  }

  const centralBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(SIG_EOCD, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...locals, centralBuf, eocd]);
}

module.exports = { zip, zipPrepared, prepare, unzip, crc32 };
