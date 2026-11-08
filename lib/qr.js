'use strict';
/*
 * A small QR Code encoder — byte mode, versions 1–20, all four error-correction
 * levels. Written out longhand because the app has no dependencies; the tables
 * below are the ones published in ISO/IEC 18004.
 *
 *   QR.encode('upi://pay?pa=…')  ->  { size, modules }   modules[y][x] = true/false
 *
 * Verified by generating codes across every version and error level and reading
 * them back with the system barcode decoder — see scripts/verify-qr.js.
 */

(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.QR = factory();
})(typeof self !== 'undefined' ? self : this, function () {

  // Error-correction codewords per block, indexed [level][version].
  const ECC_PER_BLOCK = {
    L: [0, 7, 10, 15, 20, 26, 18, 20, 24, 30, 18, 20, 24, 26, 30, 22, 24, 28, 30, 28, 28],
    M: [0, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26, 30, 22, 22, 24, 24, 28, 28, 26, 26, 26],
    Q: [0, 13, 22, 18, 26, 18, 24, 18, 22, 20, 24, 28, 26, 24, 20, 30, 24, 28, 28, 26, 30],
    H: [0, 17, 28, 22, 16, 22, 28, 26, 26, 24, 28, 24, 28, 22, 24, 24, 30, 28, 28, 26, 28],
  };

  // Number of error-correction blocks, indexed [level][version].
  const NUM_BLOCKS = {
    L: [0, 1, 1, 1, 1, 1, 2, 2, 2, 2, 4, 4, 4, 4, 4, 6, 6, 6, 6, 7, 8],
    M: [0, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5, 5, 8, 9, 9, 10, 10, 11, 13, 14, 16],
    Q: [0, 1, 1, 2, 2, 4, 4, 6, 6, 8, 8, 8, 10, 12, 16, 12, 17, 16, 18, 21, 20],
    H: [0, 1, 1, 2, 4, 4, 4, 5, 6, 8, 8, 11, 11, 16, 16, 18, 16, 19, 21, 25, 25],
  };

  const MAX_VERSION = 20;
  const ECL_BITS = { L: 1, M: 0, Q: 3, H: 2 };   // as written into the format info

  // --- Galois field arithmetic (GF(256), x^8 + x^4 + x^3 + x^2 + 1) --------

  const EXP = new Uint8Array(512);
  const LOG = new Uint8Array(256);
  (function initGF() {
    let x = 1;
    for (let i = 0; i < 255; i++) {
      EXP[i] = x;
      LOG[x] = i;
      x <<= 1;
      if (x & 0x100) x ^= 0x11d;
    }
    for (let i = 255; i < 512; i++) EXP[i] = EXP[i - 255];
  })();

  function gfMul(a, b) {
    return a === 0 || b === 0 ? 0 : EXP[LOG[a] + LOG[b]];
  }

  /** Reed–Solomon generator polynomial of the given degree. */
  function rsGenerator(degree) {
    let poly = [1];
    for (let i = 0; i < degree; i++) {
      const next = new Array(poly.length + 1).fill(0);
      for (let j = 0; j < poly.length; j++) {
        next[j] ^= poly[j];
        next[j + 1] ^= gfMul(poly[j], EXP[i]);
      }
      poly = next;
    }
    return poly;                     // leading coefficient is 1
  }

  /** The `degree` error-correction codewords for one block of data. */
  function rsRemainder(data, degree) {
    const gen = rsGenerator(degree);
    const rem = new Uint8Array(degree);
    for (const byte of data) {
      const factor = byte ^ rem[0];
      rem.copyWithin(0, 1);
      rem[degree - 1] = 0;
      for (let i = 0; i < degree; i++) rem[i] ^= gfMul(gen[i + 1], factor);
    }
    return rem;
  }

  // --- capacity ------------------------------------------------------------

  /** Modules available for data and error correction, before codeword split. */
  function rawDataModules(version) {
    const size = version * 4 + 17;
    let n = size * size;
    n -= 8 * 8 * 3;                  // three finder patterns with separators
    n -= 15 * 2 + 1;                 // format information and the dark module
    n -= (size - 16) * 2;            // timing patterns
    if (version >= 2) {
      const align = Math.floor(version / 7) + 2;
      n -= (align - 1) * (align - 1) * 25;      // alignment patterns
      n -= (align - 2) * 2 * 20;                // …where they meet the timing rows
      if (version >= 7) n -= 6 * 3 * 2;         // version information
    }
    return n;
  }

  function dataCodewords(version, ecl) {
    return Math.floor(rawDataModules(version) / 8)
      - ECC_PER_BLOCK[ecl][version] * NUM_BLOCKS[ecl][version];
  }

  /** Bytes of payload that fit, allowing for the mode and length headers. */
  function capacity(version, ecl) {
    const lengthBits = version < 10 ? 8 : 16;
    return dataCodewords(version, ecl) - 1 - Math.ceil(lengthBits / 8);
  }

  // --- bit stream ----------------------------------------------------------

  function buildCodewords(bytes, version, ecl) {
    const bits = [];
    const push = (value, count) => {
      for (let i = count - 1; i >= 0; i--) bits.push((value >>> i) & 1);
    };

    push(0b0100, 4);                                   // byte mode
    push(bytes.length, version < 10 ? 8 : 16);
    for (const b of bytes) push(b, 8);

    const total = dataCodewords(version, ecl) * 8;
    push(0, Math.min(4, total - bits.length));         // terminator
    while (bits.length % 8 !== 0) bits.push(0);
    for (let pad = 0xec; bits.length < total; pad ^= 0xec ^ 0x11) push(pad, 8);

    const words = new Uint8Array(bits.length / 8);
    for (let i = 0; i < bits.length; i++) {
      if (bits[i]) words[i >>> 3] |= 0x80 >>> (i & 7);
    }
    return words;
  }

  /** Split into blocks, add error correction, then interleave as the spec says. */
  function interleave(words, version, ecl) {
    const blocks = NUM_BLOCKS[ecl][version];
    const eccLen = ECC_PER_BLOCK[ecl][version];
    const totalWords = Math.floor(rawDataModules(version) / 8);
    const shortBlocks = blocks - (totalWords % blocks);
    const shortLen = Math.floor(totalWords / blocks) - eccLen;

    const dataBlocks = [];
    const eccBlocks = [];
    for (let i = 0, offset = 0; i < blocks; i++) {
      const len = shortLen + (i < shortBlocks ? 0 : 1);
      const block = words.slice(offset, offset + len);
      offset += len;
      dataBlocks.push(block);
      eccBlocks.push(rsRemainder(block, eccLen));
    }

    const out = [];
    for (let i = 0; i < shortLen + 1; i++) {
      for (let b = 0; b < blocks; b++) {
        if (i < dataBlocks[b].length) out.push(dataBlocks[b][i]);
      }
    }
    for (let i = 0; i < eccLen; i++) {
      for (let b = 0; b < blocks; b++) out.push(eccBlocks[b][i]);
    }
    return out;
  }

  // --- matrix --------------------------------------------------------------

  function alignmentPositions(version) {
    if (version === 1) return [];
    const count = Math.floor(version / 7) + 2;
    const size = version * 4 + 17;
    const step = version === 32 ? 26
      : Math.ceil((size - 13) / (count * 2 - 2)) * 2;
    const pos = [6];
    for (let p = size - 7; pos.length < count; p -= step) pos.splice(1, 0, p);
    return pos;
  }

  function newMatrix(size) {
    const m = [];
    for (let y = 0; y < size; y++) m.push(new Array(size).fill(null));
    return m;
  }

  function drawFunctionPatterns(m, size, version) {
    const set = (x, y, v) => {
      if (x >= 0 && x < size && y >= 0 && y < size) m[y][x] = v;
    };

    // Finder patterns, with their separators.
    for (const [cx, cy] of [[0, 0], [size - 7, 0], [0, size - 7]]) {
      for (let dy = -1; dy <= 7; dy++) {
        for (let dx = -1; dx <= 7; dx++) {
          const inner = Math.max(Math.abs(dx - 3), Math.abs(dy - 3));
          set(cx + dx, cy + dy, inner !== 2 && inner <= 3);
        }
      }
    }

    // Timing patterns.
    for (let i = 8; i < size - 8; i++) {
      m[6][i] = i % 2 === 0;
      m[i][6] = i % 2 === 0;
    }

    // Alignment patterns, skipping the three finder corners.
    const pos = alignmentPositions(version);
    for (let i = 0; i < pos.length; i++) {
      for (let j = 0; j < pos.length; j++) {
        const corner = (i === 0 && j === 0) || (i === 0 && j === pos.length - 1) ||
          (i === pos.length - 1 && j === 0);
        if (corner) continue;
        for (let dy = -2; dy <= 2; dy++) {
          for (let dx = -2; dx <= 2; dx++) {
            set(pos[j] + dx, pos[i] + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1);
          }
        }
      }
    }

    // Reserve the format information areas, and the always-dark module.
    for (let i = 0; i < 9; i++) {
      if (m[8][i] === null) m[8][i] = false;
      if (m[i][8] === null) m[i][8] = false;
    }
    for (let i = 0; i < 8; i++) {
      if (m[8][size - 1 - i] === null) m[8][size - 1 - i] = false;
      if (m[size - 1 - i][8] === null) m[size - 1 - i][8] = false;
    }
    m[size - 8][8] = true;

    // Version information, for version 7 and up.
    if (version >= 7) {
      let rem = version;
      for (let i = 0; i < 12; i++) rem = (rem << 1) ^ ((rem >>> 11) * 0x1f25);
      const bits = (version << 12) | rem;
      for (let i = 0; i < 18; i++) {
        const bit = ((bits >>> i) & 1) === 1;
        m[Math.floor(i / 3)][size - 11 + (i % 3)] = bit;
        m[size - 11 + (i % 3)][Math.floor(i / 3)] = bit;
      }
    }
  }

  /** Walk the two-module-wide columns, right to left, filling free modules. */
  function placeData(m, size, codewords) {
    let bit = 0;
    for (let right = size - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;                 // the vertical timing column
      for (let vert = 0; vert < size; vert++) {
        for (let j = 0; j < 2; j++) {
          const x = right - j;
          const upward = ((right + 1) & 2) === 0;
          const y = upward ? size - 1 - vert : vert;
          if (m[y][x] !== null) continue;
          const value = bit < codewords.length * 8 &&
            ((codewords[bit >>> 3] >>> (7 - (bit & 7))) & 1) === 1;
          m[y][x] = value;
          bit++;
        }
      }
    }
  }

  function maskBit(mask, x, y) {
    switch (mask) {
      case 0: return (x + y) % 2 === 0;
      case 1: return y % 2 === 0;
      case 2: return x % 3 === 0;
      case 3: return (x + y) % 3 === 0;
      case 4: return (Math.floor(y / 2) + Math.floor(x / 3)) % 2 === 0;
      case 5: return ((x * y) % 2) + ((x * y) % 3) === 0;
      case 6: return (((x * y) % 2) + ((x * y) % 3)) % 2 === 0;
      default: return (((x + y) % 2) + ((x * y) % 3)) % 2 === 0;
    }
  }

  function drawFormatInfo(m, size, ecl, mask) {
    const data = (ECL_BITS[ecl] << 3) | mask;
    let rem = data;
    for (let i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >>> 9) * 0x537);
    const bits = ((data << 10) | rem) ^ 0x5412;
    const at = (i) => ((bits >>> i) & 1) === 1;

    for (let i = 0; i <= 5; i++) m[i][8] = at(i);
    m[7][8] = at(6);
    m[8][8] = at(7);
    m[8][7] = at(8);
    for (let i = 9; i < 15; i++) m[8][14 - i] = at(i);

    for (let i = 0; i < 8; i++) m[8][size - 1 - i] = at(i);
    for (let i = 8; i < 15; i++) m[size - 15 + i][8] = at(i);
    m[size - 8][8] = true;
  }

  /** The spec's four penalty rules — lower is a more readable symbol. */
  function penalty(m, size) {
    let score = 0;

    const runScore = (line) => {
      let s = 0;
      let run = 1;
      for (let i = 1; i < size; i++) {
        if (line[i] === line[i - 1]) {
          run++;
          if (run === 5) s += 3;
          else if (run > 5) s += 1;
        } else run = 1;
      }
      return s;
    };
    for (let y = 0; y < size; y++) score += runScore(m[y]);
    for (let x = 0; x < size; x++) score += runScore(m.map((row) => row[x]));

    for (let y = 0; y < size - 1; y++) {
      for (let x = 0; x < size - 1; x++) {
        const v = m[y][x];
        if (v === m[y][x + 1] && v === m[y + 1][x] && v === m[y + 1][x + 1]) score += 3;
      }
    }

    // The 1:1:3:1:1 finder-like pattern, with four light modules on one side.
    const FINDER = [true, false, true, true, true, false, true];
    const looksLikeFinder = (line, i) => {
      for (let k = 0; k < 7; k++) if (line[i + k] !== FINDER[k]) return false;
      const before = line.slice(Math.max(0, i - 4), i);
      const after = line.slice(i + 7, i + 11);
      const clear = (arr) => arr.length === 4 && arr.every((v) => v === false);
      return clear(before) || clear(after);
    };
    for (let y = 0; y < size; y++) {
      const row = m[y];
      const col = m.map((r) => r[y]);
      for (let i = 0; i + 7 <= size; i++) {
        if (looksLikeFinder(row, i)) score += 40;
        if (looksLikeFinder(col, i)) score += 40;
      }
    }

    let dark = 0;
    for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) if (m[y][x]) dark++;
    const percent = (dark * 100) / (size * size);
    score += Math.floor(Math.abs(percent - 50) / 5) * 10;

    return score;
  }

  // --- public --------------------------------------------------------------

  function toBytes(text) {
    const s = String(text == null ? '' : text);
    if (typeof TextEncoder !== 'undefined') return Array.from(new TextEncoder().encode(s));
    return Array.from(Buffer.from(s, 'utf8'));
  }

  /**
   * Encode text as a QR symbol.
   * `opts.ecl` — 'L' | 'M' | 'Q' | 'H' (default 'M').
   * `opts.minVersion` — force a larger symbol than strictly needed.
   */
  function encode(text, opts) {
    const o = opts || {};
    const ecl = ECC_PER_BLOCK[o.ecl] ? o.ecl : 'M';
    const bytes = toBytes(text);

    let version = Math.max(1, Math.min(MAX_VERSION, o.minVersion || 1));
    while (version <= MAX_VERSION && bytes.length > capacity(version, ecl)) version++;
    if (version > MAX_VERSION) {
      throw new Error('That is too much data for a QR code (' + bytes.length + ' bytes).');
    }

    const size = version * 4 + 17;
    const codewords = interleave(buildCodewords(bytes, version, ecl), version, ecl);

    const base = newMatrix(size);
    drawFunctionPatterns(base, size, version);
    const reserved = base.map((row) => row.map((v) => v !== null));
    placeData(base, size, codewords);

    let best = null;
    for (let mask = 0; mask < 8; mask++) {
      const m = base.map((row) => row.slice());
      for (let y = 0; y < size; y++) {
        for (let x = 0; x < size; x++) {
          if (!reserved[y][x] && maskBit(mask, x, y)) m[y][x] = !m[y][x];
        }
      }
      drawFormatInfo(m, size, ecl, mask);
      const score = penalty(m, size);
      if (!best || score < best.score) best = { score, modules: m, mask };
    }

    return { size, version, ecl, mask: best.mask, modules: best.modules };
  }

  /** Render to an SVG string. `quiet` is the light border, in modules. */
  function toSVG(text, opts) {
    const o = opts || {};
    const { size, modules } = encode(text, o);
    const quiet = o.quiet == null ? 4 : o.quiet;
    const total = size + quiet * 2;
    const dark = o.dark || '#000000';
    const light = o.light || '#ffffff';

    let path = '';
    for (let y = 0; y < size; y++) {
      for (let x = 0; x < size; x++) {
        if (modules[y][x]) path += 'M' + (x + quiet) + ' ' + (y + quiet) + 'h1v1h-1z';
      }
    }
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ' + total + ' ' + total +
      '" shape-rendering="crispEdges" role="img" aria-label="QR code">' +
      '<rect width="' + total + '" height="' + total + '" fill="' + light + '"/>' +
      '<path d="' + path + '" fill="' + dark + '"/></svg>';
  }

  return { encode, toSVG, capacity, MAX_VERSION };
});
