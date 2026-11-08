'use strict';
/*
 * Just enough of Node for lib/zip.js, lib/docx.js and lib/api.js to run
 * unchanged in the browser:
 *
 *   Buffer   a Uint8Array with Node's from / alloc / concat / toString and the
 *            little-endian read/write helpers zip.js uses;
 *   zlib     inflateRawSync (a small pure-JS inflater, for opening .docx files)
 *            and deflateRawSync (returns the data as-is, so new .docx files are
 *            written uncompressed — Word reads them the same);
 *   fs/path  reads of the two files docx.js needs (the template and the seal),
 *            which are fetched once at start-up.
 *
 * Then a tiny require(), so the CommonJS modules load as they are.
 */
(function (global) {
  const enc = new TextEncoder();
  const dec = new TextDecoder();

  class Buffer extends Uint8Array {
    static from(x, encoding) {
      if (typeof x === 'string') {
        if (encoding === 'base64') {
          const bin = atob(x);
          const b = new Buffer(bin.length);
          for (let i = 0; i < bin.length; i++) b[i] = bin.charCodeAt(i);
          return b;
        }
        const u = enc.encode(x);
        return new Buffer(u.buffer, u.byteOffset, u.length);
      }
      if (x instanceof ArrayBuffer || Object.prototype.toString.call(x) === '[object ArrayBuffer]') return new Buffer(x);
      const b = new Buffer(x.length);
      b.set(x);
      return b;
    }
    static alloc(n) { return new Buffer(n); }
    static isBuffer(x) { return x instanceof Buffer; }
    static concat(list) {
      let n = 0;
      for (const b of list) n += b.length;
      const out = new Buffer(n);
      let at = 0;
      for (const b of list) { out.set(b, at); at += b.length; }
      return out;
    }
    toString(_encoding, start, end) {
      return dec.decode(this.subarray(start || 0, end == null ? this.length : end));
    }
    readUInt16LE(o) { return this[o] | (this[o + 1] << 8); }
    readUInt32LE(o) { return (this[o] | (this[o + 1] << 8) | (this[o + 2] << 16)) + this[o + 3] * 0x1000000; }
    readUInt32BE(o) { return this[o] * 0x1000000 + ((this[o + 1] << 16) | (this[o + 2] << 8) | this[o + 3]); }
    writeUInt16LE(v, o) { this[o] = v & 255; this[o + 1] = (v >>> 8) & 255; return o + 2; }
    writeUInt32LE(v, o) {
      this[o] = v & 255; this[o + 1] = (v >>> 8) & 255;
      this[o + 2] = (v >>> 16) & 255; this[o + 3] = (v >>> 24) & 255;
      return o + 4;
    }
  }

  // ── inflate (RFC 1951), after Mark Adler's puff.c ─────────────────────────

  const LBASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  const LEXT = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  const DBASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073,
    4097, 6145, 8193, 12289, 16385, 24577];
  const DEXT = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
  const ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];

  function huffman(lengths, n) {
    const count = new Uint16Array(16);
    const symbol = new Uint16Array(n);
    for (let s = 0; s < n; s++) count[lengths[s]]++;
    const offs = new Uint16Array(16);
    for (let len = 1; len < 15; len++) offs[len + 1] = offs[len] + count[len];
    for (let s = 0; s < n; s++) if (lengths[s]) symbol[offs[lengths[s]]++] = s;
    return { count, symbol };
  }

  let FIXED = null;
  function fixedTables() {
    if (FIXED) return FIXED;
    const l = new Uint8Array(288);
    for (let i = 0; i < 144; i++) l[i] = 8;
    for (let i = 144; i < 256; i++) l[i] = 9;
    for (let i = 256; i < 280; i++) l[i] = 7;
    for (let i = 280; i < 288; i++) l[i] = 8;
    const d = new Uint8Array(30).fill(5);
    FIXED = { lencode: huffman(l, 288), distcode: huffman(d, 30) };
    return FIXED;
  }

  function inflateRaw(src) {
    let out = new Uint8Array(Math.max(1024, src.length * 4));
    let n = 0;
    let pos = 0;
    let bitbuf = 0;
    let bitcnt = 0;

    const room = (k) => {
      if (n + k <= out.length) return;
      let size = out.length * 2;
      while (size < n + k) size *= 2;
      const bigger = new Uint8Array(size);
      bigger.set(out.subarray(0, n));
      out = bigger;
    };
    const bits = (need) => {
      while (bitcnt < need) {
        if (pos >= src.length) throw new Error('This .docx file is damaged (compressed data ends early).');
        bitbuf |= src[pos++] << bitcnt;
        bitcnt += 8;
      }
      const v = bitbuf & ((1 << need) - 1);
      bitbuf >>>= need;
      bitcnt -= need;
      return v;
    };
    const decode = (h) => {
      let code = 0;
      let first = 0;
      let index = 0;
      for (let len = 1; len <= 15; len++) {
        code |= bits(1);
        const count = h.count[len];
        if (code - count < first) return h.symbol[index + (code - first)];
        index += count;
        first += count;
        first <<= 1;
        code <<= 1;
      }
      throw new Error('This .docx file is damaged (bad compressed data).');
    };
    const codes = (lencode, distcode) => {
      for (;;) {
        let sym = decode(lencode);
        if (sym < 256) { room(1); out[n++] = sym; continue; }
        if (sym === 256) return;
        sym -= 257;
        if (sym >= 29) throw new Error('This .docx file is damaged (bad length).');
        const len = LBASE[sym] + bits(LEXT[sym]);
        const ds = decode(distcode);
        const dist = DBASE[ds] + bits(DEXT[ds]);
        if (dist > n) throw new Error('This .docx file is damaged (bad distance).');
        room(len);
        for (let i = 0; i < len; i++) { out[n] = out[n - dist]; n++; }
      }
    };

    let last;
    do {
      last = bits(1);
      const type = bits(2);
      if (type === 0) {
        bitbuf = 0;
        bitcnt = 0;
        const len = src[pos] | (src[pos + 1] << 8);
        pos += 4;
        if (pos + len > src.length) throw new Error('This .docx file is damaged (stored block).');
        room(len);
        out.set(src.subarray(pos, pos + len), n);
        n += len;
        pos += len;
      } else if (type === 1) {
        const f = fixedTables();
        codes(f.lencode, f.distcode);
      } else if (type === 2) {
        const nlen = bits(5) + 257;
        const ndist = bits(5) + 1;
        const ncode = bits(4) + 4;
        const lengths = new Uint8Array(320);
        for (let i = 0; i < ncode; i++) lengths[ORDER[i]] = bits(3);
        const lencode0 = huffman(lengths, 19);
        lengths.fill(0);
        let i = 0;
        while (i < nlen + ndist) {
          const sym = decode(lencode0);
          if (sym < 16) { lengths[i++] = sym; continue; }
          let val = 0;
          let rep;
          if (sym === 16) {
            if (i === 0) throw new Error('This .docx file is damaged (repeat with no length).');
            val = lengths[i - 1];
            rep = 3 + bits(2);
          } else if (sym === 17) rep = 3 + bits(3);
          else rep = 11 + bits(7);
          while (rep--) lengths[i++] = val;
        }
        const lencode = huffman(lengths.subarray(0, nlen), nlen);
        const distcode = huffman(lengths.subarray(nlen, nlen + ndist), ndist);
        codes(lencode, distcode);
      } else {
        throw new Error('This .docx file is damaged (bad block type).');
      }
    } while (!last);

    return Buffer.from(out.subarray(0, n));
  }

  const zlib = {
    inflateRawSync: (raw) => inflateRaw(raw),
    // Writing uncompressed keeps generation instant and synchronous.
    deflateRawSync: (data) => data,
  };

  // ── fs / path: the files docx.js reads, fetched once ──────────────────────

  const files = {};
  const norm = (p) => {
    const parts = [];
    for (const seg of String(p).split('/')) {
      if (!seg || seg === '.') continue;
      if (seg === '..') parts.pop();
      else parts.push(seg);
    }
    return '/' + parts.join('/');
  };
  const path = {
    join: (...a) => norm(a.join('/')),
    resolve: (...a) => norm(a.join('/')),
    basename: (p) => String(p).split('/').pop(),
    dirname: (p) => norm(String(p).split('/').slice(0, -1).join('/')),
  };
  const fs = {
    readFileSync(p) {
      const f = files[norm(p)];
      if (!f) throw new Error('File not loaded: ' + p);
      return f;
    },
    existsSync: (p) => !!files[norm(p)],
    statSync(p) {
      const f = fs.readFileSync(p);
      return { mtimeMs: 1, size: f.length };
    },
  };

  // ── require ───────────────────────────────────────────────────────────────

  const defs = {};
  const cache = {};
  const builtins = { fs, path, zlib };
  function req(name) {
    const key = String(name).replace(/^\.\//, '').replace(/\.js$/, '');
    if (builtins[key]) return builtins[key];
    if (cache[key]) return cache[key].exports;
    if (!defs[key]) throw new Error('Module not bundled: ' + name);
    const module = { exports: {} };
    cache[key] = module;
    defs[key].call(global, module, module.exports, req, '/lib');
    return module.exports;
  }

  global.Buffer = Buffer;
  global.NodeShim = {
    define(name, fn) { defs[name] = fn; },
    require: req,
    /** Fetch a file the libraries read from disk, e.g. '/template/base.docx'. */
    async preload(url, asPath) {
      const res = await fetch(url, { cache: 'no-cache' });
      if (!res.ok) throw new Error('Could not load ' + url);
      files[norm(asPath || url)] = Buffer.from(await res.arrayBuffer());
    },
    inflateRaw,
  };
})(typeof self !== 'undefined' ? self : this);
