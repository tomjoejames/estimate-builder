'use strict';
// Estimate Builder — a small local web app for Creative Event Organizers.
// No dependencies: Node's own http/fs/zlib do everything.
//
//   node server.js          → http://localhost:4000

const http = require('http');
const fs = require('fs');
const path = require('path');
const { createApi } = require('./lib/api');

const PORT = Number(process.env.PORT) || 4000;
const ROOT = __dirname;
// Packaged builds point this at the user's Application Support folder, so data
// survives replacing the app itself. Plain `node server.js` uses ./data.
const DATA = process.env.ESTIMATE_DATA_DIR
  ? path.resolve(process.env.ESTIMATE_DATA_DIR)
  : path.join(ROOT, 'data');
const PUBLIC = path.join(ROOT, 'public');
const MAX_BODY = 25 * 1024 * 1024; // generous enough for a .docx upload

// --- tiny JSON store -------------------------------------------------------


function storePath(name) {
  return path.join(DATA, name + '.json');
}

/**
 * Read a store. A file that exists but won't parse is set aside rather than
 * quietly treated as empty — otherwise the next save would overwrite it and the
 * data would be gone for good.
 */
function load(name, fallback) {
  const file = storePath(name);
  let raw;
  try {
    raw = fs.readFileSync(file, 'utf8');
  } catch (_) {
    return fallback;          // simply not created yet
  }
  try {
    const value = JSON.parse(raw);
    return Array.isArray(fallback) && !Array.isArray(value) ? fallback : value;
  } catch (err) {
    const backup = file + '.corrupt-' + Date.now();
    try {
      fs.renameSync(file, backup);
      console.error('\n  !  ' + path.basename(file) + ' could not be read (' + err.message + ').');
      console.error('     The unreadable file has been kept as ' + path.basename(backup));
      console.error('     and this list has started empty. Nothing was overwritten.\n');
    } catch (_) { /* if we can't even move it, still don't overwrite below */ }
    return fallback;
  }
}

function save(name, value) {
  fs.mkdirSync(DATA, { recursive: true });
  // Write-then-rename so a crash mid-write can't truncate the file.
  const tmp = storePath(name) + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(value, null, 2));
  fs.renameSync(tmp, storePath(name));
}

/** First run in a fresh data folder: lay down the starter inventory. */
function seedIfEmpty() {
  fs.mkdirSync(DATA, { recursive: true });
  if (fs.existsSync(storePath('inventory'))) return;
  const shipped = path.join(ROOT, 'data', 'inventory.json');
  try {
    if (shipped !== storePath('inventory') && fs.existsSync(shipped)) {
      fs.copyFileSync(shipped, storePath('inventory'));
    }
  } catch (_) { /* a missing seed is not worth failing startup over */ }
}

// --- helpers ---------------------------------------------------------------

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
};

function sendJSON(res, code, obj) {
  const body = Buffer.from(JSON.stringify(obj), 'utf8');
  res.writeHead(code, { 'Content-Type': MIME['.json'], 'Content-Length': body.length });
  res.end(body);
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > MAX_BODY) {
        reject(new Error('Request body too large.'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => {
      const raw = Buffer.concat(chunks).toString('utf8');
      if (!raw) return resolve({});
      try {
        resolve(JSON.parse(raw));
      } catch (e) {
        reject(new Error('Malformed JSON in request body.'));
      }
    });
    req.on('error', reject);
  });
}

/** Serve a static file, refusing any path that escapes its base directory. */
function serveStatic(res, baseDir, relPath) {
  const full = path.resolve(baseDir, '.' + path.posix.normalize('/' + relPath));
  if (full !== baseDir && !full.startsWith(baseDir + path.sep)) {
    return sendJSON(res, 403, { error: 'Forbidden' });
  }
  fs.readFile(full, (err, buf) => {
    if (err) return sendJSON(res, 404, { error: 'Not found' });
    res.writeHead(200, {
      'Content-Type': MIME[path.extname(full).toLowerCase()] || 'application/octet-stream',
      'Content-Length': buf.length,
      'Cache-Control': 'no-cache',
    });
    res.end(buf);
  });
}

// --- API -------------------------------------------------------------------

const api = createApi({
  load,
  save,
  dataDir: DATA,
  keepSafety(snapshot) {
    const name = 'before-restore-' + Date.now() + '.json';
    fs.writeFileSync(path.join(DATA, name), JSON.stringify(snapshot, null, 2));
    return name;
  },
});

async function handleApi(req, res, url) {
  const route = url.pathname.replace(/^\/api\//, '');
  const body = req.method === 'GET' ? {} : await readBody(req);
  const r = api.handle(req.method, route, body);
  if (r.file) {
    const buf = Buffer.isBuffer(r.file.data) ? r.file.data : Buffer.from(r.file.data, 'utf8');
    res.writeHead(r.status, {
      'Content-Type': r.file.type,
      'Content-Length': buf.length,
      // The name is quoted; docFilename() has already stripped quotes and slashes.
      'Content-Disposition': 'attachment; filename="' + r.file.name + '"',
    });
    return res.end(buf);
  }
  return sendJSON(res, r.status, r.json);
}

// --- server ----------------------------------------------------------------

const server = http.createServer((req, res) => {
  let url;
  try {
    url = new URL(req.url, 'http://localhost');
  } catch (_) {
    return sendJSON(res, 400, { error: 'Bad request URL.' });
  }

  if (url.pathname === '/api/ping') {
    return sendJSON(res, 200, { app: 'estimate-builder', pid: process.pid });
  }

  if (url.pathname.startsWith('/api/')) {
    handleApi(req, res, url).catch((err) => {
      console.error('  api error on ' + url.pathname + ':', err && err.stack ? err.stack : err);
      if (!res.headersSent) sendJSON(res, 400, { error: err.message || String(err) });
      else res.end();
    });
    return;
  }

  // calc.js is shared with the server so figures always agree; qr.js is shared
  // so a code can be drawn without a round trip.
  if (url.pathname === '/lib/calc.js' || url.pathname === '/lib/qr.js' || url.pathname === '/lib/jobs.js') {
    return serveStatic(res, path.join(ROOT, 'lib'), path.basename(url.pathname));
  }

  const rel = url.pathname === '/' ? 'index.html' : url.pathname.slice(1);
  serveStatic(res, PUBLIC, rel);
});

// A bad request shouldn't take the whole app down with it.
server.on('clientError', (err, socket) => {
  if (socket.writable) socket.end('HTTP/1.1 400 Bad Request\r\n\r\n');
});
process.on('uncaughtException', (err) => {
  console.error('\n  !  Unexpected error (the app is still running):');
  console.error('     ' + (err && err.stack ? err.stack : err) + '\n');
});
process.on('unhandledRejection', (err) => {
  console.error('  !  Unhandled promise rejection:', err && err.stack ? err.stack : err);
});

/** Is something already listening on this port, and is it us? */
function probe(port) {
  return new Promise((resolve) => {
    const req = http.get(
      { host: '127.0.0.1', port, path: '/api/ping', timeout: 900 },
      (res) => {
        let body = '';
        res.on('data', (c) => { body += c; });
        res.on('end', () => {
          try { resolve(JSON.parse(body).app === 'estimate-builder'); }
          catch (_) { resolve(false); }
        });
      }
    );
    req.on('error', () => resolve(false));
    req.on('timeout', () => { req.destroy(); resolve(false); });
  });
}

function openBrowser(url) {
  if (process.env.ESTIMATE_NO_OPEN) return;
  const { spawn } = require('child_process');
  try {
    if (process.platform === 'win32') {
      // `start` reads a quoted first argument as the window title, so it needs
      // an empty one before the address.
      spawn('cmd', ['/c', 'start', '', url], { stdio: 'ignore', detached: true }).unref();
    } else {
      const cmd = process.platform === 'darwin' ? 'open' : 'xdg-open';
      spawn(cmd, [url], { stdio: 'ignore', detached: true }).unref();
    }
  } catch (_) { /* the address is printed above either way */ }
}

// The listening and error handlers are registered once. Passing a callback to
// each listen() attempt would leave the failed attempt's callback queued, and it
// would then fire — announcing, and opening a browser at, the wrong port.
let attempt = 0;

server.on('listening', () => {
  seedIfEmpty();
  const url = 'http://localhost:' + server.address().port;
  console.log('\n  Estimate Builder is running.');
  console.log('  →  ' + url);
  console.log('  Data: ' + DATA);
  console.log('\n  Leave this window open. Close it to quit.\n');
  openBrowser(url);
});

server.on('error', (err) => {
  if (err.code === 'EADDRINUSE' && attempt < 12) {
    attempt += 1;
    server.listen(PORT + attempt, '127.0.0.1');   // something else has it; step along
    return;
  }
  console.error('\n  Could not start: ' + err.message + '\n');
  process.exit(1);
});

(async () => {
  // Already running? Bring its window up rather than starting a second copy.
  if (await probe(PORT)) {
    const url = 'http://localhost:' + PORT;
    console.log('\n  Estimate Builder is already running.');
    console.log('  →  ' + url + '\n');
    openBrowser(url);
    return;
  }
  server.listen(PORT, '127.0.0.1');
})();
