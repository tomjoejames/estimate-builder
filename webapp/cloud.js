/*
 * The web (Firebase) edition: sign-in, and the app's data in Cloud Firestore.
 *
 * The app talks to "/api/..." exactly as it does to the local server. Here,
 * those requests never leave the browser: they're answered by lib/api.js — the
 * same code the local server runs — over a store kept in Firestore:
 *
 *   jobs/{id}        one document per job (estimate, quotation, invoice, …)
 *   lists/{name}     customers, vendors, inventory, accounts
 *   backups/{name}   what was there before a restore
 *
 * Each document holds its record as JSON text, so nothing about the shape of
 * the data has to change to fit Firestore's rules about nested lists.
 */
import { initializeApp } from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-app.js';
import {
  initializeAuth, onAuthStateChanged, signInWithEmailAndPassword, signOut, sendPasswordResetEmail,
  indexedDBLocalPersistence, browserLocalPersistence, browserSessionPersistence, inMemoryPersistence,
} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js';
import {
  getFirestore, collection, doc, getDocs, setDoc, deleteDoc, writeBatch, onSnapshot,
} from 'https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js';

const $ = (s) => document.querySelector(s);
const LISTS = ['customers', 'vendors', 'inventory', 'accounts'];

// ── sign-in screen ────────────────────────────────────────────────────────

function showLogin(message, isError) {
  document.body.classList.add('signed-out');
  $('#login').hidden = false;
  const m = $('#loginMsg');
  m.textContent = message || '';
  m.classList.toggle('error', !!isError);
  setTimeout(() => ($('#loginEmail').value ? $('#loginPass') : $('#loginEmail')).focus(), 0);
}

function friendly(err) {
  const code = (err && err.code) || '';
  if (/invalid-credential|wrong-password|user-not-found|invalid-email/.test(code)) return 'That email or password is not right.';
  if (/too-many-requests/.test(code)) return 'Too many tries. Wait a minute and try again.';
  if (/network/.test(code)) return 'No internet connection.';
  if (/permission-denied/.test(code)) return 'This account is not allowed to use Estimate Builder.';
  return (err && err.message) || String(err);
}

// ── start ─────────────────────────────────────────────────────────────────

const config = await fetch('/__/firebase/init.json').then((r) => r.json());
const fb = initializeApp(config);
// Some phone browsers refuse this page any storage — private tabs, links opened
// inside WhatsApp / Instagram / Gmail, or cookies turned off. Firebase would
// then fail at sign-in ("Failed to read the 'localStorage' property…"). So check
// first: where storage works, stay signed in; where it doesn't, keep the login
// in memory for this tab only.
function storageWorks() {
  try {
    const k = '__eb_probe';
    window.localStorage.setItem(k, '1');
    window.localStorage.removeItem(k);
    return true;
  } catch (_) {
    return false;
  }
}
const canStore = storageWorks();
const auth = initializeAuth(fb, {
  persistence: canStore
    ? [indexedDBLocalPersistence, browserLocalPersistence, browserSessionPersistence, inMemoryPersistence]
    : [inMemoryPersistence],
});
if (!canStore) {
  const note = document.createElement('p');
  note.className = 'login-note';
  note.textContent = 'This browser is blocking storage (a private tab, or a link opened inside another app), ' +
    'so you’ll need to sign in each time. To stay signed in, open this page in Chrome or Safari.';
  $('#loginForm').appendChild(note);
}
const db = getFirestore(fb);

$('#loginForm').addEventListener('submit', async (ev) => {
  ev.preventDefault();
  const btn = $('#loginBtn');
  btn.disabled = true;
  $('#loginMsg').textContent = 'Signing in…';
  $('#loginMsg').classList.remove('error');
  try {
    await signInWithEmailAndPassword(auth, $('#loginEmail').value.trim(), $('#loginPass').value);
  } catch (err) {
    showLogin(friendly(err), true);
  } finally {
    btn.disabled = false;
  }
});

$('#loginForgot').addEventListener('click', async () => {
  const email = $('#loginEmail').value.trim();
  if (!email) { showLogin('Type your email above first, then press “Forgot password?”.', true); return; }
  try {
    await sendPasswordResetEmail(auth, email);
    showLogin('A link to set a new password has been sent to ' + email + '.');
  } catch (err) { showLogin(friendly(err), true); }
});

let started = false;
onAuthStateChanged(auth, async (user) => {
  if (!user) {
    if (started) { location.reload(); return; }   // signed out elsewhere
    showLogin('');
    return;
  }
  if (started) return;
  try {
    $('#loginMsg').textContent = 'Loading your jobs…';
    await startApp(user);
    started = true;
    document.body.classList.remove('signed-out');
    $('#login').hidden = true;
  } catch (err) {
    await signOut(auth).catch(() => {});
    showLogin(friendly(err), true);
  }
});

// ── the store ─────────────────────────────────────────────────────────────

const cache = { estimates: [], customers: null, vendors: null, inventory: null, accounts: null };
const written = { jobs: new Map(), lists: new Map() };   // what Firestore holds, as JSON text
const dirty = new Set();

const clone = (v) => (v == null ? v : JSON.parse(JSON.stringify(v)));

async function loadAll() {
  const [jobs, lists] = await Promise.all([getDocs(collection(db, 'jobs')), getDocs(collection(db, 'lists'))]);
  cache.estimates = [];
  jobs.forEach((d) => {
    const json = d.data().json;
    written.jobs.set(d.id, json);
    cache.estimates.push(JSON.parse(json));
  });
  sortJobs();
  lists.forEach((d) => {
    if (!LISTS.includes(d.id)) return;
    const json = d.data().json;
    written.lists.set(d.id, json);
    cache[d.id] = JSON.parse(json);
  });
}

// Newest first, as the local app keeps them.
function sortJobs() {
  cache.estimates.sort((a, b) => String(b.createdAt || b.savedAt || '').localeCompare(String(a.createdAt || a.savedAt || '')));
}

/** Write whatever changed to Firestore. */
async function flush() {
  if (!dirty.size) return;
  const names = Array.from(dirty);
  dirty.clear();
  const ops = [];
  const at = new Date().toISOString();
  for (const name of names) {
    if (name === 'estimates') {
      const seen = new Set();
      for (const job of cache.estimates) {
        if (!job || !job.id) continue;
        seen.add(job.id);
        const json = JSON.stringify(job);
        if (written.jobs.get(job.id) !== json) ops.push(['set', 'jobs', job.id, json]);
      }
      for (const id of written.jobs.keys()) if (!seen.has(id)) ops.push(['del', 'jobs', id]);
    } else if (LISTS.includes(name)) {
      const json = JSON.stringify(cache[name] || []);
      if (written.lists.get(name) !== json) ops.push(['set', 'lists', name, json]);
    }
  }
  // Firestore takes up to 500 writes in one go.
  for (let i = 0; i < ops.length; i += 450) {
    const batch = writeBatch(db);
    for (const [kind, col, id, json] of ops.slice(i, i + 450)) {
      if (kind === 'set') batch.set(doc(db, col, id), { json, at });
      else batch.delete(doc(db, col, id));
    }
    await batch.commit();
    for (const [kind, col, id, json] of ops.slice(i, i + 450)) {
      if (kind === 'set') written[col].set(id, json);
      else written[col].delete(id);
    }
  }
}

// Saves run one after another; this resolves once every save asked for so far
// (including one already under way) has reached the database.
let inflight = Promise.resolve();
function flushQueued() {
  inflight = inflight.then(flush, flush);
  return inflight;
}
window.cloudFlush = () => flushQueued();

/** Keep up with changes made by someone else signed in elsewhere. */
function listen() {
  onSnapshot(collection(db, 'jobs'), (snap) => {
    snap.docChanges().forEach((ch) => {
      if (ch.doc.metadata.hasPendingWrites) return;
      const id = ch.doc.id;
      const i = cache.estimates.findIndex((e) => e.id === id);
      if (ch.type === 'removed') {
        written.jobs.delete(id);
        if (i >= 0) cache.estimates.splice(i, 1);
        return;
      }
      const json = ch.doc.data().json;
      if (written.jobs.get(id) === json) return;
      written.jobs.set(id, json);
      const job = JSON.parse(json);
      if (i >= 0) cache.estimates[i] = job;
      else { cache.estimates.push(job); sortJobs(); }
    });
  });
  onSnapshot(collection(db, 'lists'), (snap) => {
    snap.docChanges().forEach((ch) => {
      if (ch.doc.metadata.hasPendingWrites || !LISTS.includes(ch.doc.id)) return;
      const json = ch.doc.data().json;
      if (written.lists.get(ch.doc.id) === json) return;
      written.lists.set(ch.doc.id, json);
      cache[ch.doc.id] = JSON.parse(json);
    });
  });
}

async function startApp(user) {
  await Promise.all([
    loadAll(),
    // The two files the Word-file code reads from disk on the local app.
    NodeShim.preload('/template/base.docx', '/template/base.docx'),
    NodeShim.preload('/assets/seal.png', '/public/assets/seal.png'),
  ]);

  const { createApi } = NodeShim.require('api');
  const api = createApi({
    load(name, fallback) {
      const v = cache[name];
      return v == null ? fallback : clone(v);
    },
    save(name, value) {
      cache[name] = clone(value);
      dirty.add(name);
    },
    keepSafety(snapshot) {
      const name = 'before-restore-' + new Date().toISOString().replace(/[:.]/g, '-');
      // A database record holds at most 1 MB, so a big copy is kept in parts
      // (name, name-part-2, …); join their "json" in order to read it back.
      const json = JSON.stringify(snapshot);
      const at = new Date().toISOString();
      const SIZE = 700000;
      const parts = Math.max(1, Math.ceil(json.length / SIZE));
      for (let i = 0; i < parts; i++) {
        setDoc(doc(db, 'backups', i ? name + '-part-' + (i + 1) : name),
          { json: json.slice(i * SIZE, (i + 1) * SIZE), part: i + 1, of: parts, at })
          .catch((err) => console.error('Safety copy not saved:', err));
      }
      return name + (parts > 1 ? ' (in ' + parts + ' parts)' : '') + ' (kept in the database)';
    },
    dataDir: 'Online — Firebase Cloud Firestore (Mumbai), project ' + config.projectId +
      '. Signed in as ' + user.email + '.',
  });

  // The app's requests to /api/… are answered here, then saved to Firestore.
  const realFetch = window.fetch.bind(window);
  window.fetch = async (input, init) => {
    const url = new URL(typeof input === 'string' ? input : input.url, location.href);
    if (url.origin !== location.origin || !url.pathname.startsWith('/api/')) return realFetch(input, init);
    const route = url.pathname.slice(5);
    const method = ((init && init.method) || 'GET').toUpperCase();
    let r;
    try {
      const body = init && init.body ? JSON.parse(init.body) : {};
      r = api.handle(method, route, body);
      // Wait for the database to confirm — unless the connection is down, in
      // which case Firestore keeps the change and sends it when it's back.
      await Promise.race([flushQueued(), new Promise((res) => setTimeout(res, 8000))]);
    } catch (err) {
      r = { status: /permission/i.test(err && err.code) ? 403 : 400, json: { error: friendly(err) } };
    }
    if (r.file) {
      return new Response(r.file.data, {
        status: 200,
        headers: { 'Content-Type': r.file.type, 'Content-Disposition': 'attachment; filename="' + r.file.name + '"' },
      });
    }
    return new Response(JSON.stringify(r.json), { status: r.status, headers: { 'Content-Type': 'application/json' } });
  };

  listen();

  // Send-a-document links. The Word file is recompressed (the browser writes it
  // uncompressed), stored under a long random key in `shared`, and the link —
  // /d/#<key> — downloads it. Anyone with the link can open that one document;
  // nobody can list the others.
  async function deflate(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function smallDocx(blob) {
    const Z = NodeShim.require('zip');
    const entries = Z.unzip(Buffer.from(await blob.arrayBuffer()));
    const prepared = [];
    for (const e of entries) {
      const data = Buffer.from(e.data);
      const d = await deflate(data);
      const use = d.length < data.length;
      prepared.push({ name: e.name, method: use ? 8 : 0, payload: use ? Buffer.from(d) : data, crc: Z.crc32(data), size: data.length });
    }
    return Z.zipPrepared(prepared);
  }
  function toBase64(bytes) {
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }
  window.CloudShare = {
    async link(blob, name) {
      const zipped = await smallDocx(blob);
      const b64 = toBase64(zipped);
      if (b64.length > 1000000) throw new Error('Document too large to share as a link.');
      const key = Array.from(crypto.getRandomValues(new Uint8Array(15)), (b) => b.toString(16).padStart(2, '0')).join('');
      await Promise.race([
        setDoc(doc(db, 'shared', key), { name, b64, at: new Date().toISOString(), by: user.email }),
        new Promise((_, rej) => setTimeout(() => rej(new Error('No connection')), 15000)),
      ]);
      return location.origin + '/d/#' + key;
    },
  };

  // Who's signed in, and the way out.
  const who = document.createElement('div');
  who.className = 'signed-in';
  who.innerHTML = '<span></span><button type="button" class="btn btn-sm">Sign out</button>';
  who.querySelector('span').textContent = user.email;
  who.querySelector('button').addEventListener('click', () => {
    if (confirm('Sign out of Estimate Builder on this computer?')) signOut(auth);
  });
  $('.topbar').appendChild(who);

  window.__cloudResolve();   // let the app start
}
