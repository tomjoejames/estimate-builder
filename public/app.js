'use strict';
/* Estimate Builder — UI logic.
   Calc (from /lib/calc.js) is shared with the server, so what you see on screen
   is exactly what gets written into the .docx. */

const DRAFT_KEY = 'estimate-builder-draft';

const state = {
  estimate: null,
  inventory: [],
  customers: [],
  vendors: [],
  accounts: [],
  vendorSearch: '',
  vendorCategory: '',
  saved: [],
  blank: null,
  methods: ['Cash', 'NEFT', 'UPI'],
  receivers: ['Shine', 'Nimitha', 'Tom', 'Sojan'],
  payFilter: 'all',
  undoItems: null, // snapshot taken before a proportional re-target: { items, discount }
  breaks: [],       // where the preview starts each new page (sent with a download)
  // Which document the editor holds: a job's estimate, quotation or invoice.
  ctx: { jobId: null, kind: 'estimate' },
  fmt: null,        // what the format bar acts on: { kind: 'item', index } | { kind: 'notes' }
  job: null,        // the job open in the Jobs tab, in full
  jobSearch: '',
  jobStage: '',
  calMonth: null,   // first day of the month shown in the calendar
};

const CTX_KEY = 'estimate-builder-context';

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]
  ));
}

/* The estimates in circulation don't share one table layout, so the preview is
   driven by the layout the document itself carries. Used only if the server is
   unreachable and an old draft has none. */
const FALLBACK_LAYOUT = {
  width: 11330,
  grid: [850, 2075, 4446, 1578, 2381],
  info: [{ w: 2925, span: 2 }, { w: 4446 }, { w: 1578 }, { w: 2381 }],
  infoRoles: { client: 0, mid: 1, label: 2, value: 3 },
  item: [{ w: 850 }, { w: 6521, span: 2 }, { w: 1578 }, { w: 2381 }],
  itemRoles: { serial: 0, desc: 1, unit: 2, cost: 3 },
  totals: [{ w: 8949, span: 4 }, { w: 2381 }],
  totalsRoles: { label: 0, value: 1 },
  notes: [{ w: 11330, span: 5 }],
  notesRoles: { body: 0 },
  columns: { serial: 'Serial', desc: 'Detailed Description of each Service', unit: 'Rate / unit', cost: 'Cost' },
  labels: {
    eventName: 'Event Name : ', eventDate: 'Event Date   : ', eventTime: 'Event Time  : ',
    ref: 'Ref. No    : ', date: 'Date :', contact: 'Contact :', payment: 'Payment :',
  },
  totalLabel: 'Total', grandLabel: 'Grand Total',
  sizes: { title: 32, info: 22, head: 24, item: 24, totalLabel: 24,
    totalValue: 28, grandLabel: 36, grandValue: 32, notes: 20 },
};

function layoutOf(e) {
  const L = e && e.layout;
  if (L && Array.isArray(L.item) && Array.isArray(L.grid) && L.itemRoles) return L;
  return (state.blank && state.blank.layout) || FALLBACK_LAYOUT;
}

let toastTimer;
function toast(msg, isError) {
  const el = $('#toast');
  el.textContent = msg;
  el.classList.toggle('error', !!isError);
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.hidden = true; }, isError ? 6000 : 2600);
}

async function api(path, opts) {
  const res = await fetch('/api/' + path, opts);
  const type = res.headers.get('content-type') || '';
  if (!type.includes('application/json')) {
    if (!res.ok) throw new Error('Request failed (' + res.status + ').');
    return res;
  }
  const data = await res.json();
  if (!res.ok) throw new Error(data.error || 'Request failed.');
  return data;
}

// ── field binding ──────────────────────────────────────────────────────────

const FIELDS = ['title', 'refNo', 'date', 'customerName', 'phone', 'clientLines',
  'eventName', 'eventDate', 'eventTime', 'contact', 'payment', 'signature'];

function fillForm() {
  const e = state.estimate;
  for (const f of FIELDS) $('#f-' + f).value = e[f] == null ? '' : e[f];
  const pro = e.professional || { enabled: true, percent: 10 };
  $('#f-proEnabled').checked = pro.enabled !== false;
  $('#f-proPercent').value = pro.percent == null ? 10 : pro.percent;
  $('#f-proPercent').disabled = pro.enabled === false;
  $('#pickCustomer').value = e.customerId || '';
  $('#f-showSeal').checked = e.showSeal !== false;
  $('#f-discount').value = Calc.group(e.discount);
  const headline = $('#f-headline');
  headline.innerHTML = editorHtml(e.headline, e.headlineRuns);
  applyEditorStyle(headline, e.headlineStyle);
  // Documents don't print a Payment line, so there's no box for it — unless
  // this document's layout uses that slot for something else ("Venue :").
  const payLabel = $('#f-payment').closest('label');
  payLabel.hidden = hidesPayment(layoutOf(e));
  const notes = $('#f-notes');
  notes.innerHTML = editorHtml(e.notes, e.notesRuns);
  applyEditorStyle(notes, e.notesStyle);
  applyEditorStyle($('#f-signature'), e.notesStyle);
  state.undoItems = null;
  state.fmt = null;
  if (!hist.restoring) histReset();
  renderContext();
  renderFmtBar();
  $('#btnTargetUndo').hidden = true;
  renderItems();
  refresh();
}

function bindForm() {
  for (const f of FIELDS) {
    $('#f-' + f).addEventListener('input', (ev) => {
      state.estimate[f] = ev.target.value;
      refresh();
    });
  }
  $('#f-proEnabled').addEventListener('change', (ev) => {
    state.estimate.professional.enabled = ev.target.checked;
    $('#f-proPercent').disabled = !ev.target.checked;
    refresh();
  });
  $('#f-proPercent').addEventListener('input', (ev) => {
    state.estimate.professional.percent = Calc.num(ev.target.value);
    refresh();
  });
  $('#f-showSeal').addEventListener('change', (ev) => {
    state.estimate.showSeal = ev.target.checked;
    refresh();
  });
  $('#f-discount').addEventListener('input', (ev) => {
    state.estimate.discount = Math.max(0, Calc.round2(Calc.num(ev.target.value)));
    refresh();
  });
  $('#f-notes').addEventListener('input', (ev) => syncRich(ev.target));
  // Put the standard terms (the ones new documents start with) into this document.
  $('#btnStdNotes').addEventListener('click', () => {
    const std = state.blank && state.blank.notes;
    if (!std) return;
    if (String(state.estimate.notes || '').trim() === std.trim()) { toast('These notes are already the standard text'); return; }
    if (!confirm('Replace the notes on this document with the standard text?\n\n' + std)) return;
    state.estimate.notes = std;
    delete state.estimate.notesRuns;
    $('#f-notes').innerHTML = editorHtml(std, null);
    refresh();
    toast('Standard text in — Save to keep it');
  });
  $('#f-headline').addEventListener('input', (ev) => syncRich(ev.target));

  // Editing the name or phone by hand detaches the document from the picked
  // customer record, so saving creates or matches a record rather than
  // silently renaming the one that was selected.
  for (const f of ['customerName', 'phone']) {
    $('#f-' + f).addEventListener('input', () => {
      const picked = state.customers.find((c) => c.id === state.estimate.customerId);
      if (picked && (picked.name !== state.estimate.customerName ||
        picked.phone !== state.estimate.phone)) {
        state.estimate.customerId = '';
        $('#pickCustomer').value = '';
      }
    });
  }

  $('#pickCustomer').addEventListener('change', (ev) => {
    const c = state.customers.find((x) => x.id === ev.target.value);
    const e = state.estimate;
    if (!c) {
      e.customerId = '';
      return;
    }
    e.customerId = c.id;
    e.customerName = c.name || '';
    e.phone = c.phone || '';
    e.clientLines = c.address || '';
    if (c.contact) e.contact = c.contact;
    for (const f of ['customerName', 'phone', 'clientLines', 'contact']) {
      $('#f-' + f).value = e[f] == null ? '' : e[f];
    }
    refresh();
  });
}

// ── proportional total ─────────────────────────────────────────────────────

function bindTarget() {
  // Which way to reach the figure — remembered on this computer.
  const MODE_KEY = 'estimate-builder-target-mode';
  let saved = 'rates';
  try { saved = localStorage.getItem(MODE_KEY) || 'rates'; } catch (_) {}
  $$('input[name="targetMode"]').forEach((r) => {
    r.checked = r.value === saved;
    r.addEventListener('change', () => { try { localStorage.setItem(MODE_KEY, r.value); } catch (_) {} });
  });
  const mode = () => (($('input[name="targetMode"]:checked') || {}).value || 'rates');

  $('#btnTarget').addEventListener('click', () => {
    const target = Calc.num($('#f-target').value);
    const snapshot = {
      items: JSON.parse(JSON.stringify(state.estimate.items)),
      discount: state.estimate.discount || 0,
    };
    try {
      if (mode() === 'discount') {
        const d = Calc.discountToTarget(state.estimate, target);
        state.undoItems = snapshot;
        $('#btnTargetUndo').hidden = false;
        $('#f-discount').value = Calc.group(d.discount);
        refresh();
        toast('Grand Total is now ' + Calc.inr(target) + ' — a discount of ' + Calc.inr(d.discount) +
          '. Rates are unchanged.');
        return;
      }
      const r = Calc.scaleToTarget(state.estimate, target);
      state.undoItems = snapshot;
      $('#btnTargetUndo').hidden = false;
      $('#f-discount').value = Calc.group(r.discount);
      renderItems();
      refresh();
      if (r.hit) {
        toast('Grand Total is now ' + Calc.inr(target) + '. Rates rounded up' +
          (r.discount > 0 ? ', discount of ' + Calc.inr(r.discount) + ' added' : '') + '.');
      } else {
        toast('Grand Total came to ' + Calc.inr(r.after.grand) + ' — could not reach ' + Calc.inr(target) + ' exactly.', true);
      }
    } catch (err) {
      toast(err.message, true);
    }
  });

  $('#btnTargetUndo').addEventListener('click', () => {
    if (!state.undoItems) return;
    state.estimate.items = state.undoItems.items;
    state.estimate.discount = state.undoItems.discount;
    $('#f-discount').value = Calc.group(state.estimate.discount);
    state.undoItems = null;
    $('#btnTargetUndo').hidden = true;
    renderItems();
    refresh();
    toast('Rates and discount put back');
  });

  $('#f-target').addEventListener('keydown', (ev) => {
    if (ev.key === 'Enter') { ev.preventDefault(); $('#btnTarget').click(); }
  });
}

// ── line items ─────────────────────────────────────────────────────────────

function blankItem(numbered) {
  return {
    desc: '', qty: 0, unit: '', rate: 0, unitLabel: '',
    amount: 0, manualAmount: false, numbered: numbered !== false,
  };
}

function renderItems() {
  const host = $('#items');
  host.innerHTML = '';
  let serial = 0;

  state.estimate.items.forEach((item, i) => {
    if (!sizeSeen.has(item)) sizeSeen.set(item, sizeKey(item.desc));
    const n = item.numbered !== false ? String(++serial) : '—';
    if (item.pageBreak && i > 0) {
      const tag = document.createElement('div');
      tag.className = 'break-tag';
      tag.dataset.index = i;
      tag.innerHTML = '<span>✂ New page starts here</span>' +
        '<button type="button" class="linkish unbreak" title="Remove this page break">Remove</button>';
      host.appendChild(tag);
    }
    const row = document.createElement('div');
    row.className = 'item-row' + (item.numbered === false ? ' is-note' : '');
    row.dataset.index = i;
    row.innerHTML =
      '<span class="serial" draggable="true" title="Drag to reorder · click to toggle numbering">' + n + '</span>' +
      // A small rich-text box: descriptions run to several lines, and words in
      // them can be bold, coloured or sized on their own.
      '<div class="desc rich" contenteditable="true" spellcheck="true" ' +
        'data-placeholder="Description of the service">' + editorHtml(item.desc, item.runs) + '</div>' +
      '<input class="num qty' + (item.qtyAuto ? ' is-auto' : '') + '" type="number" step="any" placeholder="0" value="' + (item.qty || '') + '"' +
        (item.qtyAuto ? ' title="Worked out from the size in the description — type here to change it"' : '') + '>' +
      '<input class="unit" placeholder="nos" value="' + esc(item.unit) + '">' +
      '<input class="num rate money" type="text" inputmode="decimal" autocomplete="off" placeholder="0" value="' + Calc.group(item.rate) + '">' +
      '<input class="num amount money' + (item.manualAmount ? ' is-manual' : '') + '" type="text" inputmode="decimal" autocomplete="off" ' +
        'title="' + (item.manualAmount ? 'Fixed manually — clear to go back to Qty × Rate' : 'Qty × Rate') + '" ' +
        'value="' + Calc.group(Calc.lineAmount(item)) + '">' +
      '<span class="row-tools">' +
        '<button type="button" class="btn-icon cut' + (item.pageBreak && i > 0 ? ' is-on' : '') + '" ' +
          'title="' + (item.pageBreak && i > 0 ? 'Remove the page break before this line' : 'Start a new page from this line') + '">✂</button>' +
        '<button type="button" class="btn-icon danger del" title="Remove line">✕</button>' +
      '</span>';
    applyEditorStyle(row.querySelector('.desc'), item.style);
    if (state.fmt && state.fmt.kind === 'item' && state.fmt.index === i) row.classList.add('is-fmt');
    host.appendChild(row);
  });

  if (!state.estimate.items.length) {
    host.innerHTML = '<p class="empty">No lines yet — add one below, or pick from inventory.</p>';
  }
}

// ── rich text ──────────────────────────────────────────────────────────────
//
// Descriptions and notes are small rich-text boxes. Their content is kept as
// lines of runs — [[{ t, b, i, u, color, size }]] — the same shape the .docx
// reader produces, so formatting goes into Word and comes back out unchanged.

const HEX = /^#[0-9a-fA-F]{6}$/;

// Font scale while laying out a document ("Fit on one page"); 1 otherwise.
let fontK = 1;

function runCss(r) {
  let css = '';
  if (r.b) css += 'font-weight:700;';
  if (r.i) css += 'font-style:italic;';
  if (r.u) css += 'text-decoration:underline;';
  if (HEX.test(r.color || '')) css += 'color:' + r.color + ';';
  if (Number(r.size) >= 6 && Number(r.size) <= 72) css += 'font-size:' + (Number(r.size) * fontK).toFixed(2) + 'pt;';
  return css;
}

function plainOfRuns(runs) {
  return runs.map((line) => (line || []).map((r) => r.t || '').join('')).join('\n');
}

/** The rich lines, if there are any and they still say what the text says. */
function runsFor(text, runs) {
  if (!Array.isArray(runs) || !runs.length) return null;
  return plainOfRuns(runs).trim() === String(text || '').trim() ? runs : null;
}

/** Each line of a text as HTML, formatted where it has rich runs. */
function linesHtml(text, runs) {
  const rr = runsFor(text, runs);
  if (!rr) return String(text == null ? '' : text).split('\n').map(esc);
  return rr.map((line) => (line || []).map((r) => {
    const css = runCss(r);
    return css ? '<span style="' + css + '">' + esc(r.t) + '</span>' : esc(r.t);
  }).join(''));
}

function editorHtml(text, runs) {
  if (!String(text || '').length) return '';
  return linesHtml(text, runs).map((h) => '<div>' + (h || '<br>') + '</div>').join('');
}

const colorCtx = document.createElement('canvas').getContext('2d');
function toHex(c) {
  colorCtx.fillStyle = '#000000';
  colorCtx.fillStyle = String(c);
  const v = colorCtx.fillStyle;
  return HEX.test(v) ? v.toUpperCase() : '';
}

/** Formatting an element adds to what it sits inside. */
function styleOf(el, st) {
  const o = Object.assign({}, st);
  const tag = el.tagName;
  const s = el.style;
  if (tag === 'B' || tag === 'STRONG') o.b = true;
  if (tag === 'I' || tag === 'EM') o.i = true;
  if (tag === 'U') o.u = true;
  if (s.fontWeight) o.b = s.fontWeight === 'bold' || s.fontWeight === 'bolder' || Number(s.fontWeight) >= 600;
  if (s.fontStyle) o.i = s.fontStyle === 'italic' || s.fontStyle === 'oblique';
  const td = s.textDecorationLine || s.textDecoration || '';
  if (td.indexOf('underline') >= 0) o.u = true;
  else if (/^none/.test(td)) o.u = false;
  const c = s.color || (tag === 'FONT' ? el.getAttribute('color') : '');
  if (c) {
    const h = toHex(c);
    if (h) o.color = h === '#000000' ? '' : h;
  }
  const m = String(s.fontSize || '').match(/^([\d.]+)(pt|px)$/);
  if (m) o.size = Math.round((m[2] === 'px' ? Number(m[1]) * 0.75 : Number(m[1])) * 2) / 2;
  return o;
}

const BLOCK_TAG = /^(DIV|P|LI|UL|OL|H[1-6]|BLOCKQUOTE|PRE)$/;

/**
 * Read a rich box back into { text, runs }. Browsers write a new line as a
 * <div>, sometimes as a <br>, and an empty line as <div><br></div>; this walks
 * the box the way the browser lays it out, so every line comes back as it was
 * seen. `runs` is null when nothing in the box is formatted.
 */
function readRich(root) {
  const lines = [[]];
  let used = false;
  let needBreak = false;
  const nl = () => { lines.push([]); used = false; };
  const flush = () => { if (needBreak) { nl(); needBreak = false; } };
  const same = (a, b) => !!a.b === !!b.b && !!a.i === !!b.i && !!a.u === !!b.u &&
    (a.color || '') === (b.color || '') && (a.size || '') === (b.size || '');
  const add = (t, st) => {
    flush();
    const line = lines[lines.length - 1];
    const r = { t };
    if (st.b) r.b = true;
    if (st.i) r.i = true;
    if (st.u) r.u = true;
    if (st.color) r.color = st.color;
    if (st.size) r.size = st.size;
    const prev = line[line.length - 1];
    if (prev && same(prev, r)) prev.t += t;
    else line.push(r);
    used = true;
  };
  // A <br> at the very end of a line only holds the line open; it isn't a break.
  const trailing = (node) => {
    for (let n = node; n && n !== root; n = n.parentNode) {
      let sib = n.nextSibling;
      while (sib && sib.nodeType === 3 && !sib.nodeValue) sib = sib.nextSibling;
      if (sib) return false;
      if (n.parentNode === root || BLOCK_TAG.test(n.parentNode.tagName)) return true;
    }
    return true;
  };
  const walk = (node, st) => {
    for (const ch of Array.from(node.childNodes)) {
      if (ch.nodeType === 3) {
        String(ch.nodeValue).replace(/ /g, ' ').split('\n').forEach((part, k) => {
          if (k > 0) { flush(); nl(); }
          if (part) add(part, st);
        });
      } else if (ch.nodeType === 1) {
        if (ch.tagName === 'BR') {
          flush();
          if (trailing(ch)) used = true;
          else nl();
        } else if (BLOCK_TAG.test(ch.tagName)) {
          if (used || needBreak) { nl(); needBreak = false; }
          walk(ch, styleOf(ch, st));
          if (used) needBreak = true;
        } else {
          walk(ch, styleOf(ch, st));
        }
      }
    }
  };
  walk(root, {});
  const text = lines.map((l) => l.map((r) => r.t).join('')).join('\n');
  const rich = lines.some((l) => l.some((r) => r.b || r.i || r.u || r.color || r.size));
  return { text, runs: rich ? lines : null };
}

/** A rich box was edited: copy what it now says into the document. */
function syncRich(el) {
  const { text, runs } = readRich(el);
  if (el.id === 'f-notes') {
    state.estimate.notes = text;
    if (runs) state.estimate.notesRuns = runs;
    else delete state.estimate.notesRuns;
  } else if (el.id === 'f-headline') {
    state.estimate.headline = text;
    if (runs) state.estimate.headlineRuns = runs;
    else delete state.estimate.headlineRuns;
  } else {
    const item = itemAt(el);
    if (!item) return;
    item.desc = text;
    if (runs) item.runs = runs;
    else delete item.runs;
    autofillFromInventory(item, el);
  }
  refresh();
}

/** Show a line's whole-line formatting in its editor box (size excepted — it'd crowd the row). */
function applyEditorStyle(el, st) {
  if (!el) return;
  const s = st || {};
  el.style.fontWeight = s.b ? '700' : '';
  el.style.fontStyle = s.i ? 'italic' : '';
  el.style.textDecoration = s.u ? 'underline' : '';
  el.style.color = HEX.test(s.color || '') ? s.color : '';
}

// ── text formatting ────────────────────────────────────────────────────────
//
// Select some words and the buttons format just those words. With nothing
// selected (just the cursor in a line), they format the whole line.

let richSel = null;   // { el, range } — the last selection inside a rich box

function selectedText() {
  return !!(richSel && !richSel.range.collapsed && document.contains(richSel.el) &&
    richSel.range.toString().trim());
}

/** The whole-line style object the format bar is editing, created on first use. */
function fmtStyle(create) {
  const e = state.estimate;
  const f = state.fmt;
  if (!f) return null;
  if (f.kind === 'notes') {
    if (!e.notesStyle && create) e.notesStyle = {};
    return e.notesStyle || null;
  }
  if (f.kind === 'headline') {
    if (!e.headlineStyle && create) e.headlineStyle = {};
    return e.headlineStyle || null;
  }
  const item = e.items[f.index];
  if (!item) return null;
  if (!item.style && create) item.style = {};
  return item.style || null;
}

/**
 * The formatting popup floats just above the selected words, and only while
 * words are selected in a description or the notes. (With nothing selected,
 * ⌘B / ⌘I / ⌘U still format the whole line.)
 */
function renderFmtBar() {
  const bar = $('#fmtBar');
  const inBar = bar.contains(document.activeElement);
  const sel = selectedText();
  if (!sel && !inBar) { bar.hidden = true; return; }
  if (!sel) return;   // the size list or colour picker is open: stay put
  $$('#fmtBar [data-fmt]').forEach((b) => {
    const k = b.dataset.fmt;
    if (k === 'clear') return;
    let active = false;
    try { active = document.queryCommandState({ b: 'bold', i: 'italic', u: 'underline' }[k]); } catch (_) {}
    b.classList.toggle('is-on', active);
  });
  $('#fmtSize').value = '';
  bar.hidden = false;
  placeFmtBar();
}

function placeFmtBar() {
  const bar = $('#fmtBar');
  if (bar.hidden || !richSel) return;
  const rects = richSel.range.getClientRects();
  const r = rects.length ? rects[0] : richSel.range.getBoundingClientRect();
  const box = richSel.el.getBoundingClientRect();
  // Scrolled out of its box: hide rather than float over something else.
  if (r.bottom < box.top || r.top > box.bottom || (!r.width && !r.height)) { bar.style.visibility = 'hidden'; return; }
  bar.style.visibility = '';
  const w = bar.offsetWidth;
  const h = bar.offsetHeight;
  let top = r.top - h - 10;
  if (top < 8) top = r.bottom + 10;   // no room above: go below
  let left = r.left + r.width / 2 - w / 2;
  left = Math.max(8, Math.min(left, window.innerWidth - w - 8));
  bar.style.top = Math.round(top) + 'px';
  bar.style.left = Math.round(left) + 'px';
}

/** Whole-line formatting (the cursor is in a line, nothing selected). */
function applyFmt(change) {
  if (!state.fmt) return;
  const st = fmtStyle(true);
  if (!st) return;
  change(st);
  for (const k of Object.keys(st)) if (st[k] === false || st[k] === '' || st[k] == null) delete st[k];
  // An emptied style is removed altogether, so a cleared line round-trips clean.
  if (!Object.keys(st).length) {
    if (state.fmt.kind === 'notes') delete state.estimate.notesStyle;
    else if (state.fmt.kind === 'headline') delete state.estimate.headlineStyle;
    else delete state.estimate.items[state.fmt.index].style;
  }
  if (state.fmt.kind === 'headline') {
    applyEditorStyle($('#f-headline'), state.estimate.headlineStyle);
  } else if (state.fmt.kind === 'item') {
    const row = $('#items .item-row[data-index="' + state.fmt.index + '"]');
    if (row) applyEditorStyle(row.querySelector('.desc'), fmtStyle(false));
  } else {
    applyEditorStyle($('#f-notes'), state.estimate.notesStyle);
    applyEditorStyle($('#f-signature'), state.estimate.notesStyle);
  }
  renderFmtBar();
  refresh();
}

/** Formatting for just the selected words. */
function applyToSelection(cmd, value) {
  const { el, range } = richSel;
  el.focus();
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
  try { document.execCommand('styleWithCSS', false, true); } catch (_) {}
  if (cmd === 'size') {
    // execCommand only knows sizes 1–7; mark with 7, then set the real size.
    document.execCommand('fontSize', false, '7');
    el.querySelectorAll('font[size="7"]').forEach((f) => {
      const span = document.createElement('span');
      span.style.fontSize = value + 'pt';
      while (f.firstChild) span.appendChild(f.firstChild);
      f.replaceWith(span);
    });
    el.querySelectorAll('[style*="xxx-large"]').forEach((x) => { x.style.fontSize = value + 'pt'; });
  } else if (cmd === 'clear') {
    document.execCommand('removeFormat', false, null);
  } else {
    document.execCommand(cmd, false, value);
  }
  syncRich(el);
  const now = window.getSelection();
  if (now.rangeCount) richSel = { el, range: now.getRangeAt(0).cloneRange() };
  renderFmtBar();
}

const FMT_CMD = { b: 'bold', i: 'italic', u: 'underline' };

function setColor(hex) {
  if (selectedText()) applyToSelection('foreColor', hex);
  else applyFmt((st) => { st.color = hex === '#000000' ? '' : hex; });
}

function bindFmt() {
  // Remember the last line or notes box the cursor was in.
  $('#items').addEventListener('focusin', (ev) => {
    const row = ev.target.closest('.item-row');
    if (!row) return;
    state.fmt = { kind: 'item', index: Number(row.dataset.index) };
    renderFmtBar();
  });
  for (const id of ['#f-notes', '#f-signature']) {
    $(id).addEventListener('focusin', () => { state.fmt = { kind: 'notes' }; renderFmtBar(); });
  }
  $('#f-headline').addEventListener('focusin', () => { state.fmt = { kind: 'headline' }; renderFmtBar(); });
  // Keep hold of a selection made in a rich box: picking a size or colour
  // moves the focus away, and the selection would otherwise be lost.
  document.addEventListener('selectionchange', () => {
    const sel = window.getSelection();
    if (!sel.rangeCount) return;
    const r = sel.getRangeAt(0);
    const node = r.commonAncestorContainer;
    const el = (node.nodeType === 1 ? node : node.parentElement);
    const box = el && el.closest && el.closest('.rich');
    if (!box) return;
    richSel = { el: box, range: r.cloneRange() };
    renderFmtBar();
  });
  // Pasting brings plain text only — never another program's fonts and colours.
  document.addEventListener('paste', (ev) => {
    const box = ev.target.closest && ev.target.closest('.rich');
    if (!box) return;
    ev.preventDefault();
    const text = (ev.clipboardData || window.clipboardData).getData('text/plain');
    document.execCommand('insertText', false, text);
  });
  // Clicking a button must not steal focus from the text being formatted.
  $('#fmtBar').addEventListener('mousedown', (ev) => {
    if (ev.target.closest('button')) ev.preventDefault();
  });
  // Keep the popup on the words while the page scrolls; hide it on a click elsewhere.
  document.addEventListener('scroll', placeFmtBar, true);
  window.addEventListener('resize', placeFmtBar);
  document.addEventListener('mousedown', (ev) => {
    if (ev.target.closest('#fmtBar') || ev.target.closest('.rich')) return;
    $('#fmtBar').hidden = true;
  });
  document.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') $('#fmtBar').hidden = true;
  });
  $('#fmtBar').addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-fmt]');
    if (b) {
      const k = b.dataset.fmt;
      if (selectedText()) {
        applyToSelection(k === 'clear' ? 'clear' : FMT_CMD[k]);
      } else if (k === 'clear') {
        applyFmt((st) => { for (const key of Object.keys(st)) delete st[key]; });
      } else {
        applyFmt((st) => { st[k] = !st[k]; });
      }
      return;
    }
    const sw = ev.target.closest('[data-color]');
    if (sw) setColor(sw.dataset.color);
  });
  $('#fmtSize').addEventListener('change', (ev) => {
    const v = ev.target.value;
    if (selectedText()) { if (v) applyToSelection('size', Number(v)); }
    else applyFmt((st) => { st.size = v ? Number(v) : ''; });
  });
  $('#fmtColor').addEventListener('change', (ev) => setColor(ev.target.value.toUpperCase()));
  // ⌘B / ⌘I / ⌘U: the selected words, or the whole line when nothing is selected.
  window.addEventListener('keydown', (ev) => {
    if (!(ev.metaKey || ev.ctrlKey) || ev.altKey || ev.shiftKey || !state.fmt) return;
    const inEditor = ev.target.closest && (ev.target.closest('#items') ||
      ev.target.id === 'f-notes' || ev.target.id === 'f-signature' || ev.target.id === 'f-headline');
    if (!inEditor) return;
    const k = ev.key.toLowerCase();
    if (k === 'b' || k === 'i' || k === 'u') {
      ev.preventDefault();
      if (selectedText() && ev.target.closest('.rich')) applyToSelection(FMT_CMD[k]);
      else applyFmt((st) => { st[k] = !st[k]; });
    }
  });
}

// ── which document is being edited ─────────────────────────────────────────

const KIND_LABEL = { estimate: 'estimate', quotation: 'quotation', invoice: 'invoice', extras: 'extras bill', quick: 'quick invoice' };

function renderContext() {
  wtAdoptDoc();
  const c = state.ctx || { kind: 'estimate' };
  const box = $('#docContext');
  if (!c.jobId && c.kind === 'estimate') { box.hidden = true; return; }
  const who = state.estimate.customerName || state.estimate.refNo || 'this job';
  $('#docContextText').innerHTML = 'Editing the <b>' + esc(KIND_LABEL[c.kind] || c.kind) +
    '</b> for ' + esc(who) + (c.kind === 'estimate' ? '' : c.kind === 'quick'
      ? ' — Save makes the job and its invoice in one go'
      : ' — Save writes it back to the job');
  box.className = 'doc-context kind-' + c.kind;
  box.hidden = false;
  $('#btnBackToJob').hidden = !c.jobId;
}

function saveCtx() {
  try { localStorage.setItem(CTX_KEY, JSON.stringify(state.ctx)); } catch (_) {}
}

/** Load a job's document into the editor. */
async function editDoc(jobId, kind) {
  // Already open with unsaved changes? Go to that tab rather than reload over it.
  const open = wt.tabs.find((x) => x.key === docKey({ jobId, kind }));
  if (open && open.key !== docKey(state.ctx) && wtDirty(open) && open.est) { await wtSwitch(open); return; }
  if (open && open.key === docKey(state.ctx) && wtDirty(open)) { showView('editor'); return; }
  const job = await api('estimates/' + jobId);
  if (docKey(state.ctx) !== docKey({ jobId, kind })) wtStash();
  const doc = kind === 'estimate' ? job : job[kind];
  if (!doc) throw new Error('This job has no ' + kind + ' yet.');
  state.estimate = kind === 'estimate' ? job : Object.assign(Jobs.docOf(doc), {});
  if (!state.estimate.professional) state.estimate.professional = { enabled: true, percent: 10 };
  if (!Array.isArray(state.estimate.items)) state.estimate.items = [];
  state.ctx = { jobId, kind };
  saveCtx();
  fillForm();
  showView('editor');
}

/**
 * Shrink the A4 page to fit the preview pane. The page keeps its true 794px
 * width so the layout stays honest; only the display shrinks. `zoom` is used
 * rather than a transform because it also shrinks the layout box, so the
 * scroll area stays the right height.
 */
const A4_WIDTH_PX = 210 * (96 / 25.4);   // the page is a fixed 210mm ≈ 794px

function fitPreview() {
  const pane = $('.preview-scroll');
  const pages = $('#page');
  if (!pane || !pages || !pane.clientWidth) return;
  // Derived from the pane alone: the sheets are a fixed 210mm.
  const scale = Math.min(1, (pane.clientWidth - 36) / A4_WIDTH_PX);
  const next = scale >= 1 ? '' : scale.toFixed(4);
  if (pages.style.zoom !== next) pages.style.zoom = next;
}

/**
 * These documents are typeset in Calibri. If neither it nor a metric-compatible
 * substitute is installed, the preview uses a wider face and wraps sooner than
 * Word will — worth saying plainly rather than leaving it to look like a bug.
 * The generated .docx is unaffected: it names the font, so Word renders it right.
 */
function checkFont() {
  const c = document.createElement('canvas').getContext('2d');
  const NONE = '"NoSuchFont__zz"';
  const has = (f) => {
    c.font = '12pt ' + NONE;
    const base = c.measureText('Detailed Description 12345').width;
    c.font = '12pt "' + f + '", ' + NONE;
    return c.measureText('Detailed Description 12345').width !== base;
  };
  const note = $('#fontNote');
  if (note) note.hidden = has('Calibri') || has('Carlito');
}

function itemAt(el) {
  const row = el.closest('.item-row');
  return row ? state.estimate.items[Number(row.dataset.index)] : null;
}

function bindItems() {
  const host = $('#items');

  host.addEventListener('input', (ev) => {
    const item = itemAt(ev.target);
    if (!item) return;
    const t = ev.target;
    if (t.classList.contains('desc')) {
      syncRich(t);
      sizeToQty(t.closest('.item-row'), item);
      syncRowAmount(t.closest('.item-row'), item);
      refresh();
      return;
    } else if (t.classList.contains('qty')) {
      item.qty = Calc.num(t.value);
      delete item.qtyAuto;   // typed by hand: the size in the description no longer sets it
      t.classList.remove('is-auto');
      t.removeAttribute('title');
      // An amount typed before the quantity, with no rate yet: work the rate out.
      if (item.manualAmount && !Calc.num(item.rate) && item.qty > 0) rateFromAmount(t.closest('.item-row'), item);
    } else if (t.classList.contains('unit')) {
      item.unit = t.value;
      delete item.unitAuto;
    } else if (t.classList.contains('rate')) {
      item.rate = Calc.num(t.value);
      delete item.baseRate; // typing a rate makes it the real one again
    } else if (t.classList.contains('amount')) {
      // Typing an amount pins it; emptying the box hands control back to Qty × Rate.
      if (t.value.trim() === '') {
        item.manualAmount = false;
      } else {
        item.manualAmount = true;
        item.amount = Calc.num(t.value);
        // With a quantity, the amount sets the rate: 4 × ? = 2,000 -> 500.
        if (Calc.num(item.qty) > 0) rateFromAmount(t.closest('.item-row'), item);
      }
      t.classList.toggle('is-manual', item.manualAmount);
    }
    // Re-render only the amounts that the edit could have changed.
    if (!t.classList.contains('amount')) syncRowAmount(t.closest('.item-row'), item);
    refresh();
  });

  host.addEventListener('click', (ev) => {
    const cut = ev.target.closest('.cut, .unbreak');
    if (cut) {
      const el = cut.closest('[data-index]');
      togglePageBreak(Number(el.dataset.index));
      return;
    }
    if (ev.target.classList.contains('del')) {
      const row = ev.target.closest('.item-row');
      state.estimate.items.splice(Number(row.dataset.index), 1);
      renderItems();
      refresh();
    } else if (ev.target.classList.contains('serial')) {
      const item = itemAt(ev.target);
      if (item) {
        item.numbered = item.numbered === false;
        renderItems();
        refresh();
      }
    }
  });

  // Drag the serial cell to reorder.
  let dragFrom = null;
  host.addEventListener('dragstart', (ev) => {
    if (!ev.target.classList.contains('serial')) return;
    dragFrom = Number(ev.target.closest('.item-row').dataset.index);
    ev.dataTransfer.effectAllowed = 'move';
    ev.dataTransfer.setData('text/plain', String(dragFrom));
  });
  host.addEventListener('dragover', (ev) => {
    if (dragFrom !== null) { ev.preventDefault(); ev.dataTransfer.dropEffect = 'move'; }
  });
  host.addEventListener('drop', (ev) => {
    if (dragFrom === null) return;
    const row = ev.target.closest('.item-row');
    if (!row) return;
    ev.preventDefault();
    const to = Number(row.dataset.index);
    const [moved] = state.estimate.items.splice(dragFrom, 1);
    state.estimate.items.splice(to, 0, moved);
    dragFrom = null;
    renderItems();
    refresh();
  });
  host.addEventListener('dragend', () => { dragFrom = null; });

  $('#btnAddItem').addEventListener('click', () => addItem(blankItem(true)));
  $('#btnAddNote').addEventListener('click', () => addItem(blankItem(false)));

  $('#pickInventory').addEventListener('change', (ev) => {
    const inv = state.inventory.find((x) => x.id === ev.target.value);
    ev.target.value = '';
    if (!inv) return;
    const item = blankItem(true);
    item.desc = inv.name;
    item.unit = inv.unit;
    item.rate = Calc.num(inv.rate);
    item.qty = 1;
    addItem(item);
  });
}

function addItem(item) {
  state.estimate.items.push(item);
  renderItems();
  refresh();
  const rows = $$('#items .item-row');
  const last = rows[rows.length - 1];
  if (last) last.querySelector('.desc').focus();
}

/**
 * Amount ÷ Qty = Rate. If that rate gives back the amount exactly, the line goes
 * back to plain Qty × Rate; if it doesn't divide evenly (1,000 ÷ 3), the amount
 * stays fixed as typed and the rate shown is the nearest paisa.
 */
function rateFromAmount(row, item) {
  const qty = Calc.num(item.qty);
  if (!(qty > 0)) return;
  item.rate = Calc.round2(Calc.num(item.amount) / qty);
  delete item.baseRate;
  item.manualAmount = Calc.round2(qty * item.rate) !== Calc.round2(Calc.num(item.amount));
  const r = row && row.querySelector('.rate');
  if (r) r.value = Calc.group(item.rate);
  const a = row && row.querySelector('.amount');
  if (a) a.classList.toggle('is-manual', item.manualAmount);
}

// The size each line showed last, so a line is only updated when its size
// actually changes — editing other words in "LED WALL 32 X 12" leaves a
// quantity set on purpose alone. Kept beside the items, not in them, so it
// never ends up in a saved document.
const sizeSeen = new WeakMap();

function sizeKey(desc) {
  const s = Calc.sizeQty(desc);
  return s ? s.text.replace(/\s+/g, '').toLowerCase() : '';
}

/**
 * A size in a description sets the line: "28 x 10" -> Qty 280, Unit ft, and
 * the amount follows. Typing or changing the size updates the line even if it
 * already had figures in; a unit that is already in feet (sqft, ft) is kept.
 * Take the size out and a quantity it filled in is cleared again.
 */
function sizeToQty(row, item) {
  if (!row || !item) return;
  const size = Calc.sizeQty(item.desc);
  const key = sizeKey(item.desc);
  const was = sizeSeen.has(item) ? sizeSeen.get(item) : '';
  if (key === was) return;            // the size didn't change: nothing to do
  sizeSeen.set(item, key);
  const qtyBox = row.querySelector('.qty');
  const unitBox = row.querySelector('.unit');
  const amountBox = row.querySelector('.amount');
  if (size) {
    item.qty = size.qty;
    item.qtyAuto = true;
    if (qtyBox) {
      qtyBox.value = size.qty;
      qtyBox.classList.add('is-auto');
      qtyBox.title = size.text + ' = ' + size.qty + ' — worked out from the description. Type here to change it.';
    }
    // ft, feet, sqft, sq ft, rft: already in feet, so keep it.
    if (!/\b(ft|feet|foot|sqft|sq\.?\s*ft|rft)\b/i.test(String(item.unit || ''))) {
      item.unit = 'ft';
      item.unitAuto = true;
      if (unitBox) unitBox.value = 'ft';
    }
    // The amount follows the new quantity: from the rate if there is one;
    // a lump sum typed with no rate stays, and the rate is worked out from it.
    if (item.manualAmount) {
      if (Calc.num(item.rate) > 0) {
        item.manualAmount = false;
        if (amountBox) amountBox.classList.remove('is-manual');
      } else {
        rateFromAmount(row, item);
      }
    }
  } else {
    if (item.qtyAuto) {
      item.qty = 0;
      delete item.qtyAuto;
      if (qtyBox) { qtyBox.value = ''; qtyBox.classList.remove('is-auto'); qtyBox.removeAttribute('title'); }
    }
    if (item.unitAuto) {
      item.unit = '';
      delete item.unitAuto;
      if (unitBox) unitBox.value = '';
    }
  }
}

/** Keep a row's amount box in step with Qty × Rate while it is on auto. */
function syncRowAmount(row, item) {
  if (!row || item.manualAmount) return;
  const box = row.querySelector('.amount');
  if (box && document.activeElement !== box) box.value = Calc.group(Calc.lineAmount(item));
}

/** Typing a description that exactly matches an inventory item fills unit+rate. */
function autofillFromInventory(item, input) {
  const match = state.inventory.find(
    (x) => x.name.toLowerCase() === item.desc.trim().toLowerCase()
  );
  if (!match) return;
  const row = input.closest('.item-row');
  if (!item.unit) { item.unit = match.unit; row.querySelector('.unit').value = match.unit; }
  if (!item.rate) { item.rate = Calc.num(match.rate); row.querySelector('.rate').value = Calc.group(match.rate); }
  if (!item.qty) { item.qty = 1; row.querySelector('.qty').value = 1; }
  syncRowAmount(row, item);
}

// ── seal and "fit on one page" switches (above the preview) ────────────────

function renderPageTools(r) {
  const e = state.estimate;
  const seal = $('#tSeal');
  if (!seal) return;
  seal.checked = e.showSeal !== false;
  $('#tFit').checked = !!e.fitOnePage;
  const note = $('#fitNote');
  if (e.fitOnePage && r) {
    const pct = Math.round((r.scale || 1) * 100);
    note.textContent = r.tooBig ? 'Too much for one page even at 50% — still ' + r.count + ' pages'
      : pct < 100 ? 'Text at ' + pct + '%' : 'Already fits';
    note.classList.toggle('warn', !!r.tooBig);
    note.hidden = false;
  } else {
    note.hidden = true;
  }
}

function bindPageTools() {
  $('#tSeal').addEventListener('change', (ev) => {
    state.estimate.showSeal = ev.target.checked;
    $('#f-showSeal').checked = ev.target.checked;
    refresh();
  });
  $('#tFit').addEventListener('change', (ev) => {
    if (ev.target.checked) state.estimate.fitOnePage = true;
    else delete state.estimate.fitOnePage;
    refresh();
    toast(ev.target.checked ? 'Fitting everything on one page — text shrinks to fit' : 'Back to normal text size');
  });
}

// ── choosing where pages break ─────────────────────────────────────────────
//
// ✂ on a line (in the form or beside it on the page) makes that line start a
// new page; ✂ again removes the break. Pages still break by themselves when
// one fills up. The Word file and printouts break in the same places.

function togglePageBreak(i) {
  const item = state.estimate.items[i];
  if (!item) return;
  if (i === 0) { toast('The first line already starts page 1.'); return; }
  item.pageBreak = !item.pageBreak;
  if (!item.pageBreak) delete item.pageBreak;
  renderItems();
  refresh();
  const label = String(item.desc || '').split('\n')[0].trim().slice(0, 40);
  toast(item.pageBreak ? 'New page now starts at “' + (label || 'line ' + (i + 1)) + '”' : 'Page break removed');
}

// ── deleting a whole page ──────────────────────────────────────────────────
//
// Each page of a multi-page document has a "Delete page" button. It removes
// everything on that page: its lines, and the event-details line, terms or
// signature and seal if they're there. The totals belong to the whole
// document, so they stay (and move up). Undo brings it all back.

function deletePage(n) {
  const what = (state.pageContents || [])[n];
  if (!what) return;
  const e = state.estimate;
  const items = what.filter((m) => m.kind === 'item').map((m) => m.index);
  const has = (k) => what.some((m) => m.kind === k);
  const lose = [];
  if (items.length) {
    const first = String((e.items[items[0]] || {}).desc || '').split('\n')[0].trim();
    lose.push(items.length + ' line' + (items.length > 1 ? 's' : '') + (first ? ' (from “' + first.slice(0, 40) + '”)' : ''));
  }
  if (has('headline')) lose.push('the event-details line');
  if (has('notes')) lose.push('the terms / notes');
  if (has('signature')) lose.push('the signature and seal');
  if (!lose.length) {
    toast('Only the totals are on this page, and they belong to the whole document.', true);
    return;
  }
  if (!confirm('Delete page ' + (n + 1) + '?\n\nThis removes ' + lose.join(', ') +
    '.' + (has('totals') ? ' The totals stay.' : '') + '\n\nYou can bring it back with Undo.')) return;

  const gone = new Set(items);
  e.items = e.items.filter((_, i) => !gone.has(i));
  if (has('headline')) { e.headline = ''; delete e.headlineRuns; delete e.headlineStyle; $('#f-headline').innerHTML = ''; }
  if (has('notes')) { e.notes = ''; delete e.notesRuns; $('#f-notes').innerHTML = ''; }
  if (has('signature')) {
    e.signature = '';
    e.showSeal = false;
    $('#f-signature').value = '';
    $('#f-showSeal').checked = false;
  }
  renderItems();
  refresh();
  toast('Page ' + (n + 1) + ' deleted — Undo brings it back');
}

// ── editing history: undo / redo ───────────────────────────────────────────
//
// After each change (a burst of typing counts as one), the whole document is
// recorded. Undo and Redo step back and forth through those records. Each
// document keeps its last 60 steps in this browser, so they survive a reload.

const HIST_MAX = 60;
const hist = { key: null, stack: [], at: -1, timer: 0, restoring: false };

function histKey() {
  const c = state.ctx || {};
  return 'estimate-builder-history:' + (c.jobId || c.draftKey || 'draft') + ':' + (c.kind || 'estimate');
}

function histPersist() {
  if (!hist.key) return;
  let stack = hist.stack;
  let at = hist.at;
  // Browser storage is limited; if it's full, keep the most recent steps.
  for (let tries = 0; tries < 4; tries++) {
    try {
      localStorage.setItem(hist.key, JSON.stringify({ stack, at }));
      return;
    } catch (_) {
      if (stack.length <= 2) return;
      const drop = Math.ceil(stack.length / 2);
      stack = stack.slice(drop);
      at = Math.max(0, at - drop);
    }
  }
}

/** A document was opened: carry on its saved history, or start a fresh one. */
function histReset() {
  clearTimeout(hist.timer);
  hist.key = histKey();
  const cur = JSON.stringify(state.estimate);
  let saved = null;
  try { saved = JSON.parse(localStorage.getItem(hist.key) || 'null'); } catch (_) {}
  if (saved && Array.isArray(saved.stack) && saved.stack.length) {
    const at = Math.min(Math.max(0, saved.at | 0), saved.stack.length - 1);
    if (saved.stack[at] === cur) {
      // Just as it was left: undo and redo both carry on.
      hist.stack = saved.stack;
      hist.at = at;
    } else {
      // Changed since (saved elsewhere, or opened afresh): that's a new step.
      hist.stack = saved.stack.slice(0, at + 1).concat([cur]).slice(-HIST_MAX);
      hist.at = hist.stack.length - 1;
    }
  } else {
    hist.stack = [cur];
    hist.at = 0;
  }
  histPersist();
  renderHist();
}

/** A new estimate was saved for the first time: keep its history under the job. */
function histRekey() {
  const old = hist.key;
  hist.key = histKey();
  if (old && old !== hist.key) { try { localStorage.removeItem(old); } catch (_) {} }
  histPersist();
}

function histSnap() {
  clearTimeout(hist.timer);
  hist.timer = 0;
  if (!state.estimate || !hist.key) return;
  const cur = JSON.stringify(state.estimate);
  if (hist.stack[hist.at] === cur) return;
  hist.stack = hist.stack.slice(0, hist.at + 1);   // a new change drops the redo steps
  hist.stack.push(cur);
  if (hist.stack.length > HIST_MAX) hist.stack.shift();
  hist.at = hist.stack.length - 1;
  histPersist();
  renderHist();
}

function histSchedule() {
  if (hist.restoring) return;
  clearTimeout(hist.timer);
  hist.timer = setTimeout(histSnap, 450);
}

function histGo(step) {
  if (hist.timer) histSnap();   // record what was just typed before stepping away from it
  const to = hist.at + step;
  if (to < 0 || to >= hist.stack.length) {
    toast(step < 0 ? 'Nothing more to undo' : 'Nothing to redo');
    return;
  }
  hist.at = to;
  hist.restoring = true;
  try {
    const keep = { id: state.estimate.id, customerId: state.estimate.customerId };
    state.estimate = JSON.parse(hist.stack[to]);
    if (keep.id && !state.estimate.id) state.estimate.id = keep.id;
    fillForm();
    $('#f-discount').value = Calc.group(state.estimate.discount);
  } finally {
    hist.restoring = false;
  }
  clearTimeout(hist.timer);
  hist.timer = 0;
  histPersist();
  renderHist();
  toast(step < 0 ? 'Undone' : 'Redone');
}

function renderHist() {
  const undo = $('#btnUndo');
  if (!undo) return;
  undo.disabled = hist.at <= 0;
  $('#btnRedo').disabled = hist.at >= hist.stack.length - 1;
  const n = hist.stack.length - 1;
  $('#histInfo').textContent = n <= 0 ? 'No changes yet'
    : hist.at === n ? n + ' change' + (n === 1 ? '' : 's') + ' can be undone'
      : 'Step ' + hist.at + ' of ' + n;
}

function bindHistory() {
  $('#btnUndo').addEventListener('click', () => histGo(-1));
  $('#btnRedo').addEventListener('click', () => histGo(1));
  window.addEventListener('keydown', (ev) => {
    if (document.body.dataset.view !== 'editor' || !(ev.metaKey || ev.ctrlKey) || ev.altKey) return;
    if (!$('#venModal').hidden || !$('#waModal').hidden || !$('#qrModal').hidden) return;
    const k = ev.key.toLowerCase();
    if (k === 'z' && !ev.shiftKey) { ev.preventDefault(); histGo(-1); }
    else if ((k === 'z' && ev.shiftKey) || (k === 'y' && !ev.shiftKey)) { ev.preventDefault(); histGo(1); }
  });
}

// ── totals, preview, draft ─────────────────────────────────────────────────

/**
 * Totals update synchronously — they're what you watch while typing, and they
 * cost nothing. Rebuilding the preview costs ~13ms for a full page, so it is
 * coalesced onto the next animation frame: a burst of keystrokes redraws the
 * document once, not once per character.
 */
let previewFrame = 0;

/** The browser tab — and so a printed or saved PDF — is named after the open document. */
function updateTitle() {
  const name = document.body.dataset.view === 'editor' && state.estimate ? Jobs.docName(state.estimate) : '';
  document.title = name || 'Estimate Builder';
}

function refresh() {
  updateTitle();
  histSchedule();
  const t = Calc.totals(state.estimate);
  $('#t-subtotal').textContent = Calc.inr(t.subtotal);
  $('#t-professional').textContent = Calc.inr(t.professional);
  $('#t-proLabel').textContent = 'Professional Charges @ ' + t.percent + '%';
  $('#t-grand').textContent = Calc.inr(t.grand);
  $('#t-discount').textContent = Calc.inr(t.discount);
  $('#t-gross').textContent = Calc.inr(t.gross);
  const disc = t.discount > 0;
  $('#t-discountLabel').hidden = $('#t-discount').hidden = !disc;
  $('#t-grossLabel').hidden = $('#t-gross').hidden = !disc;
  $('#t-grandLabel').textContent = disc ? 'Total Amount Payable' : 'Grand Total';

  const proRow = state.estimate.professional && state.estimate.professional.enabled !== false;
  $('#t-proLabel').style.opacity = proRow ? '' : '0.4';
  $('#t-professional').style.opacity = proRow ? '' : '0.4';

  if (!previewFrame) {
    previewFrame = requestAnimationFrame(() => {
      previewFrame = 0;
      renderPreview();
    });
  }
  saveDraft();
}

let draftTimer;
function saveDraft() {
  clearTimeout(draftTimer);
  draftTimer = setTimeout(() => {
    try { localStorage.setItem(DRAFT_KEY, JSON.stringify(state.estimate)); } catch (_) {}
  }, 400);
}

/** Inline CSS for a line's (or the notes') formatting. */
function styleCss(st) {
  if (!st) return '';
  let css = '';
  if (st.b) css += 'font-weight:700;';
  if (st.i) css += 'font-style:italic;';
  if (st.u) css += 'text-decoration:underline;';
  if (/^#[0-9a-fA-F]{6}$/.test(st.color || '')) css += 'color:' + st.color + ';';
  if (Number(st.size) >= 6 && Number(st.size) <= 72) css += 'font-size:' + (Number(st.size) * fontK).toFixed(2) + 'pt;';
  return css;
}

// The body of an A4 page — 25.4mm to 271.6mm — in CSS pixels.
const BODY_HEIGHT_PX = 246.2 * (96 / 25.4);

/**
 * Draw the document as real A4 pages, the way Word lays the generated file
 * out: letterhead and address band on every sheet, the four info rows and the
 * column headings repeated at the top of each, and lines never split across a
 * page. Rows are measured in an off-screen copy, then dealt onto pages.
 */
function renderPreview() {
  const r = paginate(state.estimate);
  state.breaks = r.breaks;
  state.fills = r.fills;
  state.fontScale = r.scale || 1;
  renderPageTools(r);
  state.pageContents = r.contents;
  $('#page').innerHTML = r.html;
  const label = $('#pageCount');
  if (label) label.textContent = r.count === 1 ? '· A4, 1 page' : '· A4, ' + r.count + ' pages';
  renderPageTabs(r.count);
  fitPreview();
}

/**
 * Lay a document out on A4 sheets. Returns the sheets' HTML, how many there
 * are, and `breaks` — which rows start a new page (lines are 0..n-1, then the
 * totals block, then the notes) — so the .docx breaks in the same places.
 */
/**
 * Lay a document out on pages. With "Fit on one page" on, the text is shrunk —
 * every size by the same factor — to the largest size at which everything fits
 * on one page (found by halving the gap), leaving a little slack for Word.
 */
function paginate(e) {
  if (!e.fitOnePage) return layoutAt(e, 1);
  const full = layoutAt(e, 1, { ignoreBreaks: true, slack: 0.97 });
  if (full.count === 1) return full;
  let lo = 0.5;
  let hi = 1;
  let best = null;
  for (let n = 0; n < 7; n++) {
    const mid = (lo + hi) / 2;
    const r = layoutAt(e, mid, { ignoreBreaks: true, slack: 0.97 });
    if (r.count === 1) { best = r; lo = mid; } else hi = mid;
  }
  if (best) return best;
  const smallest = layoutAt(e, 0.5, { ignoreBreaks: true, slack: 0.97 });
  smallest.tooBig = true;   // still more than a page at half size
  return smallest;
}

function layoutAt(e, k, opts) {
  const o = opts || {};
  fontK = k;
  try {
    return Object.assign(layoutPages(e, o), { scale: k });
  } finally {
    fontK = 1;
  }
}

function layoutPages(e, o) {
  const t = Calc.totals(e);
  const L = layoutOf(e);

  const clientLines = [];
  if (String(e.customerName || '').trim()) clientLines.push(e.customerName);
  for (const l of String(e.clientLines || '').split('\n')) clientLines.push(l);

  const ml = (s) => esc(s).replace(/\n/g, '<br>');

  // Word stores sizes in half-points; the documents disagree on them, so the
  // preview uses whatever the open document actually specifies.
  const SZ = L.sizes || FALLBACK_LAYOUT.sizes;
  const pt = (half) => 'font-size:' + (half / 2 * fontK).toFixed(2) + 'pt;';

  /** Render one row from a cell-spec run; unnamed positions become spacers. */
  const rowOf = (specs, bodies, band, cls) => {
    let h = '<tr class="' + (cls || '') + (band ? ' band' : '') + '">';
    specs.forEach((spec, i) => {
      const b = bodies[i] || {};
      const span = spec.span > 1 ? ' colspan="' + spec.span + '"' : '';
      const rs = b.rowspan ? ' rowspan="' + b.rowspan + '"' : '';
      const st = b.style ? ' style="' + b.style + '"' : '';
      h += '<td class="' + (i === 0 ? 'first ' : '') + (b.cls || '') + '"' + span + rs + st + '>' +
        (b.html == null ? '' : b.html) + '</td>';
    });
    return h + '</tr>';
  };

  // Width and column proportions come straight from the document's own tblW and
  // tblGrid, converted from twips to millimetres so the page is true A4.
  const total = L.grid.reduce((a, b) => a + b, 0) || 1;
  const widthMm = ((L.width || total) / 1440) * 25.4;
  const tableOpen = '<table class="doc-table" style="width:' + widthMm.toFixed(2) + 'mm"><colgroup>' +
    L.grid.map((w) => '<col style="width:' + ((w / total) * 100).toFixed(3) + '%">').join('') +
    '</colgroup>';

  // --- the rows repeated on every page -----------------------------------
  // `pageLabel` ("Page 2 of 3") sits under the title, as in the .docx.
  const NR = L.infoRoles;
  const IR = L.itemRoles;
  const headFor = (pageLabel) => {
  let head = '';
  const left = [null, [L.labels.eventName, e.eventName],
    [L.labels.eventDate, e.eventDate], [L.labels.eventTime, e.eventTime]];
  const right = [[L.labels.ref, e.refNo], [L.labels.date, e.date],
    [L.labels.contact, e.contact], hidesPayment(L) ? ['', ''] : [L.labels.payment, e.payment]];

  for (let i = 0; i < 4; i++) {
    const bodies = {};
    if (i === 0) {
      bodies[NR.client] = { html: 'To,<br>' + clientLines.map(esc).join('<br>'), rowspan: 4 };
      bodies[NR.mid] = { html: esc(e.title || 'ESTIMATE') +
        (pageLabel ? '<span class="page-of">' + esc(pageLabel) + '</span>' : ''), cls: 'doc-title', style: pt(SZ.title) };
      bodies[NR.label] = { html: esc(right[0][0]), cls: 'r', style: pt(SZ.info) };
      bodies[NR.value] = { html: esc(right[0][1]), style: pt(SZ.info) };
    } else {
      bodies[NR.mid] = { html: esc(left[i][0]) + esc(left[i][1]), cls: 'b', style: pt(SZ.info) };
      bodies[NR.label] = { html: esc(right[i][0]), cls: 'r b', style: pt(SZ.info) };
      bodies[NR.value] = { html: esc(right[i][1]), cls: 'b', style: pt(SZ.info) };
    }
    // The client cell is merged down four rows, so later rows omit it.
    const specs = i === 0 ? L.info : L.info.filter((_, k) => k !== NR.client);
    const shifted = {};
    if (i === 0) Object.assign(shifted, bodies);
    else L.info.forEach((_, k) => {
      if (k === NR.client) return;
      shifted[k > NR.client ? k - 1 : k] = bodies[k];
    });
    head += rowOf(specs, shifted, i % 2 === 1, 'spaced');
  }

  const headBodies = {};
  const headSt = pt(SZ.head);
  if (IR.serial != null) headBodies[IR.serial] = { html: esc(L.columns.serial), cls: 'c red', style: headSt };
  headBodies[IR.desc] = { html: esc(L.columns.desc), cls: 'c b red', style: headSt };
  if (IR.unit != null) headBodies[IR.unit] = { html: esc(L.columns.unit), cls: 'c b red', style: headSt };
  headBodies[IR.cost] = { html: esc(L.columns.cost), cls: 'c b red', style: headSt };
  // The event-details line: centred, above the column headings, on every page.
  if (String(e.headline || '').trim()) {
    const hb = {};
    hb[L.notesRoles.body] = { html: linesHtml(e.headline, e.headlineRuns).join('<br>'), cls: 'c doc-headline',
      style: pt(SZ.item) + styleCss(e.headlineStyle) };
    head += rowOf(L.notes, hb, false, 'doc-row-headline');
  }
  head += rowOf(L.item, headBodies, true, 'doc-row-head spaced');
  return head;
  };

  // --- everything else, one entry per row --------------------------------
  const rows = [];
  const groups = [];   // rows that must stay on one page share a group
  const meta = [];     // what each row is (see deletePage)
  let serial = 0;
  let rowIdx = 5;
  e.items.forEach((item, itemIndex) => {
    const amount = Calc.lineAmount(item);
    const bodies = {};
    const itemSt = pt(SZ.item) + styleCss(item.style);
    if (IR.serial != null) {
      bodies[IR.serial] = { html: item.numbered !== false ? String(++serial) : '', cls: 'c', style: pt(SZ.item) };
    }
    bodies[IR.desc] = { html: linesHtml(item.desc, item.runs).join('<br>'), style: itemSt };
    if (IR.unit != null) bodies[IR.unit] = { html: ml(Calc.unitText(item)), cls: 'c', style: itemSt };
    // A zero line prints an empty Cost cell, as the source documents do.
    bodies[IR.cost] = { html: amount !== 0 ? Calc.inr(amount) : '', cls: 'doc-money', style: itemSt };
    // ✂ in the margin, in the row's first cell whatever the layout.
    const on = item.pageBreak && itemIndex > 0;
    bodies[0] = Object.assign({ html: '' }, bodies[0] || {});
    bodies[0].html = '<button type="button" class="split-btn' + (on ? ' is-on' : '') + '" data-item="' + itemIndex + '" title="' +
      (on ? 'Remove the page break here' : 'Start a new page from this line') + '">✂</button>' + (bodies[0].html || '');
    rows.push(rowOf(L.item, bodies, rowIdx % 2 === 1, 'doc-row-item'));
    groups.push(rows.length);
    meta.push({ kind: 'item', index: itemIndex });
    rowIdx++;
  });

  const TR = L.totalsRoles;
  const totalRow = (label, value, cls) => {
    const grand = /row-grand/.test(cls || '');
    const bodies = {};
    bodies[TR.label] = { html: esc(label), cls: 'label', style: pt(grand ? SZ.grandLabel : SZ.totalLabel) };
    bodies[TR.value] = { html: value, cls: grand ? 'value' : 'doc-money',
      style: pt(grand ? SZ.grandValue : SZ.totalValue) };
    const h = rowOf(L.totals, bodies, rowIdx % 2 === 1, 'row-total spaced ' + (cls || ''));
    rowIdx++;
    return h;
  };
  rows.push(totalRow(L.totalLabel, Calc.inr(t.subtotal)));
  if (e.professional && e.professional.enabled !== false) {
    rows.push(totalRow('Professional Charges @ ' + t.percent + '%', Calc.inr(t.professional)));
  }
  if (t.discount > 0) {
    rows.push(totalRow(L.grandLabel, Calc.inr(t.gross), 'row-grand row-payable'));
    rows.push(totalRow('Total Amount Payable (after discount)', Calc.inr(t.grand), 'row-grand row-payable'));
  } else {
    rows.push(totalRow(L.grandLabel, Calc.inr(t.grand), 'row-grand'));
  }
  while (groups.length < rows.length) { groups.push('totals'); meta.push({ kind: 'totals' }); }

  // Signature: first line, then the seal, then the rest — as in the .docx.
  const sig = String(e.signature || '').split('\n');
  let sigHtml = '';
  sig.forEach((line, i) => {
    sigHtml += '<span class="seal-line">' + (esc(line) || '&nbsp;') + '</span>';
    if (i === 0 && e.showSeal !== false) {
      sigHtml += '<img class="seal" src="assets/seal.png" alt=""' + (fontK < 1 ? ' style="width:' + (45 * fontK).toFixed(1) + 'mm"' : '') + '>';
    }
  });
  // Terms and signature are separate units — each moves to the next page on
  // its own, as in the .docx.
  if (String(e.notes || '').trim()) {
    const nb = {};
    nb[L.notesRoles.body] = {
      style: pt(SZ.notes) + styleCss(e.notesStyle),
      html: '<div class="notes-block">' + linesHtml(e.notes, e.notesRuns).join('\n') + '</div>',
    };
    rows.push(rowOf(L.notes, nb, false, 'row-notes'));
    groups.push('notes');
    meta.push({ kind: 'notes' });
  }
  if (sigHtml) {
    const sb = {};
    sb[L.notesRoles.body] = { style: pt(SZ.notes) + styleCss(e.notesStyle), html: '<div class="sign-block">' + sigHtml + '</div>' };
    rows.push(rowOf(L.notes, sb, false, 'row-notes row-sign'));
    groups.push('signature');
    meta.push({ kind: 'signature' });
  }

  // --- measure, then deal the rows onto pages -----------------------------
  // (meta[i] says what row i is: a line, the totals, the terms…)
  let measure = document.getElementById('measure');
  if (!measure) {
    measure = document.createElement('div');
    measure.id = 'measure';
    measure.className = 'measure page';
    document.body.appendChild(measure);
  }
  measure.innerHTML = tableOpen + '<thead>' + headFor('') + '</thead><tbody>' + rows.join('') + '</tbody></table>';
  const headH = measure.querySelector('thead').getBoundingClientRect().height;
  const heights = Array.from(measure.querySelectorAll('tbody > tr')).map((tr) => tr.getBoundingClientRect().height);

  // Merge rows that belong together (the totals) into one unit.
  const units = [];
  rows.forEach((html, i) => {
    const last = units[units.length - 1];
    if (last && groups[i] === 'totals' && last.group === 'totals') {
      last.html += html;
      last.h += heights[i] || 0;
    } else {
      units.push({ html, h: heights[i] || 0, group: groups[i], meta: meta[i] });
    }
  });

  const deal = (room) => {
    const pages = [];
    const contents = [];
    const breaks = [];
    const spare = [];   // per page: room left when the user ended it early (✂), else 0
    let current = [];
    let what = [];
    let used = 0;
    units.forEach((u, i) => {
      // A unit that doesn't fit starts a new page — unless the page is empty, in
      // which case it has to go here regardless (taller than a whole page).
      const chosen = !o.ignoreBreaks && u.meta && u.meta.kind === 'item' && e.items[u.meta.index] && e.items[u.meta.index].pageBreak;
      if (current.length && (used + u.h > room || chosen)) {
        spare.push(used + u.h > room ? 0 : Math.max(0, room - used));
        pages.push(current);
        contents.push(what);
        breaks.push(i);
        current = [];
        what = [];
        used = 0;
      }
      current.push(u.html);
      what.push(u.meta);
      used += u.h;
    });
    if (current.length) { pages.push(current); contents.push(what); spare.push(0); }
    return { pages, contents, breaks, spare };
  };

  const slack = o.slack || 1;
  let laid = deal((BODY_HEIGHT_PX - headH - 2) * slack);
  if (laid.pages.length > 1) {
    // More than one page: every page carries "Page n of m", which takes a line.
    measure.innerHTML = tableOpen + '<thead>' + headFor('Page 9 of 9') + '</thead></table>';
    const labelled = measure.querySelector('thead').getBoundingClientRect().height;
    laid = deal((BODY_HEIGHT_PX - labelled - 2) * slack);
  }
  const pages = laid.pages;
  const of = pages.length;
  // A page ended early runs its table to the bottom with a blank block, as the
  // .docx does (see fillerRow in lib/docx.js).
  const fills = [];
  laid.spare.forEach((px, n) => {
    const h = Math.floor(px - 4);
    if (n >= of - 1 || h < 14) return;
    pages[n] = pages[n].concat([rowOf(L.item, {}, false, 'doc-row-filler').replace('<tr ', '<tr style="height:' + h + 'px" ')]);
    fills.push({ page: n, twips: Math.floor(h * 15 * 0.97) });
  });
  const html = pages.map((rowsOnPage, n) =>
    '<div class="page" data-page="' + n + '">' +
      (of > 1 ? '<button type="button" class="page-del" data-page="' + n + '" title="Remove everything on this page">' +
        '🗑 Delete page ' + (n + 1) + '</button>' : '') +
      '<img class="letterhead" src="assets/letterhead.jpg" alt="">' +
      '<div class="sheet-body">' + tableOpen + '<thead>' +
        headFor(of > 1 ? 'Page ' + (n + 1) + ' of ' + of : '') + '</thead><tbody>' +
        rowsOnPage.join('') + '</tbody></table></div>' +
      '<img class="footer-band" src="assets/footer.jpg" alt="">' +
    '</div>').join('');
  return { html, count: of, breaks: laid.breaks, contents: laid.contents, fills };
}

// ── inventory ──────────────────────────────────────────────────────────────

function renderInventory() {
  const host = $('#inventory');
  host.innerHTML = '';
  updateBulk($('#view-inventory'));
  state.inventory.forEach((inv, i) => {
    const row = document.createElement('div');
    row.className = 'inv-row';
    row.dataset.index = i;
    row.innerHTML =
      '<input type="checkbox" class="bulk-tick" title="Tick to set a vendor for several items at once">' +
      '<input class="name" placeholder="e.g. LED Wall 12 X 8" value="' + esc(inv.name) + '">' +
      '<input class="unit" placeholder="sqft" value="' + esc(inv.unit) + '">' +
      '<input class="num rate money" type="text" inputmode="decimal" autocomplete="off" placeholder="0" value="' + Calc.group(inv.rate) + '">' +
      '<input class="category" placeholder="Optional" value="' + esc(inv.category || '') + '">' +
      vendorPicker('vendor', inv.vendorId) +
      '<input class="num cost money" type="text" inputmode="decimal" autocomplete="off" placeholder="0" value="' + Calc.group(inv.cost) + '"' +
        ' title="What the vendor charges you per unit">' +
      '<button type="button" class="btn-icon danger del" title="Remove item">✕</button>';
    host.appendChild(row);
  });
  if (!state.inventory.length) {
    host.innerHTML = '<p class="empty">Inventory is empty — add the services you quote regularly.</p>';
  }
  renderInventoryPicker();
}

/** <option>s for a vendor picker, grouped by category, with `selected` chosen. */
function vendorOptions(selected) {
  const groups = {};
  for (const v of state.vendors) {
    if (!v.name) continue;
    (groups[(v.category || '').trim() || 'Other'] ||= []).push(v);
  }
  let html = '<option value="">— No vendor —</option>' +
    '<option value="__new">＋ New vendor…</option>';
  for (const cat of Object.keys(groups).sort()) {
    html += '<optgroup label="' + esc(cat) + '">' + groups[cat].map((v) =>
      '<option value="' + esc(v.id) + '"' + (v.id === selected ? ' selected' : '') + '>' +
      esc(v.name) + (v.service ? ' — ' + esc(v.service.slice(0, 30)) : '') + '</option>').join('') +
      '</optgroup>';
  }
  // Keep a link to a vendor that has since been removed visible, not silently lost.
  if (selected && !state.vendors.some((v) => v.id === selected)) {
    html += '<option value="' + esc(selected) + '" selected>(removed vendor)</option>';
  }
  return html;
}

function renderInventoryPicker() {
  const sel = $('#pickInventory');
  const groups = {};
  for (const inv of state.inventory) (groups[inv.category || 'Other'] ||= []).push(inv);

  let html = '<option value="">Choose an item…</option>';
  for (const cat of Object.keys(groups).sort()) {
    html += '<optgroup label="' + esc(cat) + '">';
    for (const inv of groups[cat]) {
      const rate = inv.rate ? ' — ₹' + Calc.inr(inv.rate) : '';
      html += '<option value="' + esc(inv.id) + '">' + esc(inv.name) + esc(rate) + '</option>';
    }
    html += '</optgroup>';
  }
  sel.innerHTML = html;

  // Datalist so typing a description autocompletes against inventory.
  let dl = document.getElementById('inv-names');
  if (!dl) {
    dl = document.createElement('datalist');
    dl.id = 'inv-names';
    document.body.appendChild(dl);
  }
  dl.innerHTML = state.inventory.map((x) => '<option value="' + esc(x.name) + '">').join('');
}

function bindInventory() {
  const host = $('#inventory');
  host.addEventListener('input', (ev) => {
    const row = ev.target.closest('.inv-row');
    if (!row) return;
    const inv = state.inventory[Number(row.dataset.index)];
    const t = ev.target;
    if (t.classList.contains('name')) inv.name = t.value;
    else if (t.classList.contains('unit')) inv.unit = t.value;
    else if (t.classList.contains('rate')) inv.rate = Calc.num(t.value);
    else if (t.classList.contains('category')) inv.category = t.value;
    else if (t.classList.contains('vendor')) inv.vendorId = t.value;
    else if (t.classList.contains('cost')) inv.cost = Calc.num(t.value);
  });
  host.addEventListener('change', (ev) => {
    if (!ev.target.classList.contains('vendor')) return;
    const row = ev.target.closest('.inv-row');
    if (row) state.inventory[Number(row.dataset.index)].vendorId = ev.target.value;
  });
  host.addEventListener('click', (ev) => {
    if (!ev.target.classList.contains('del')) return;
    state.inventory.splice(Number(ev.target.closest('.inv-row').dataset.index), 1);
    renderInventory();
  });
  $('#btnAddInv').addEventListener('click', () => {
    state.inventory.push({ id: 'inv_' + Date.now().toString(36), name: '', unit: '', rate: 0, category: '' });
    renderInventory();
    const rows = $$('#inventory .inv-row');
    if (rows.length) rows[rows.length - 1].querySelector('.name').focus();
  });
  $('#btnSaveInv').addEventListener('click', async () => {
    try {
      state.inventory = await api('inventory', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ inventory: state.inventory }),
      });
      renderInventory();
      toast('Inventory saved');
    } catch (err) { toast(err.message, true); }
  });
}

// ── customers ──────────────────────────────────────────────────────────────

function renderCustomers() {
  const host = $('#customers');
  host.innerHTML = '';
  state.customers.forEach((c, i) => {
    const row = document.createElement('div');
    row.className = 'cus-row';
    row.dataset.index = i;
    const wa = Calc.waValid(c.phone);
    row.innerHTML =
      '<input class="name" placeholder="School or company name" value="' + esc(c.name) + '">' +
      '<input class="phone" placeholder="9444167776" inputmode="tel" value="' + esc(c.phone || '') + '">' +
      '<input class="contact" placeholder="Mr. John - Admin" value="' + esc(c.contact || '') + '">' +
      // A textarea, not an input — addresses are multi-line and an input would
      // silently flatten them into one run-on line on the next edit.
      '<textarea class="address" rows="2" placeholder="Street, city – PIN">' +
        esc(c.address || '') + '</textarea>' +
      '<button type="button" class="btn btn-sm wa"' + (wa ? '' : ' disabled') +
        ' title="' + (wa ? 'Message on WhatsApp' : 'Needs a valid phone number') + '">WA</button>' +
      '<button type="button" class="btn-icon danger del" title="Remove customer">✕</button>';
    host.appendChild(row);
  });
  if (!state.customers.length) {
    host.innerHTML = '<p class="empty">No customers yet — they are added automatically when you save a document.</p>';
  }
  renderCustomerPicker();
}

function renderCustomerPicker() {
  const sel = $('#pickCustomer');
  const current = state.estimate ? state.estimate.customerId || '' : '';
  sel.innerHTML = '<option value="">New customer…</option>' +
    state.customers.map((c) => '<option value="' + esc(c.id) + '">' +
      esc(c.name) + (c.phone ? esc(' — ' + c.phone) : '') + '</option>').join('');
  sel.value = current;
}

function bindCustomers() {
  const host = $('#customers');
  host.addEventListener('input', (ev) => {
    const row = ev.target.closest('.cus-row');
    if (!row) return;
    const c = state.customers[Number(row.dataset.index)];
    const t = ev.target;
    if (t.classList.contains('name')) c.name = t.value;
    else if (t.classList.contains('phone')) c.phone = t.value;
    else if (t.classList.contains('contact')) c.contact = t.value;
    else if (t.classList.contains('address')) c.address = t.value;
  });
  host.addEventListener('click', (ev) => {
    const row = ev.target.closest('.cus-row');
    if (!row) return;
    const c = state.customers[Number(row.dataset.index)];
    if (ev.target.classList.contains('del')) {
      state.customers.splice(Number(row.dataset.index), 1);
      renderCustomers();
    } else if (ev.target.classList.contains('wa')) {
      openWhatsApp(c.phone, 'Hello ' + (c.name || '') + ',');
    }
  });
  $('#btnAddCus').addEventListener('click', () => {
    state.customers.unshift({ id: 'cus_' + Date.now().toString(36), name: '', phone: '', contact: '', address: '' });
    renderCustomers();
    const first = $('#customers .cus-row');
    if (first) first.querySelector('.name').focus();
  });
  $('#btnSaveCus').addEventListener('click', async () => {
    try {
      state.customers = await api('customers', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ customers: state.customers }),
      });
      renderCustomers();
      toast('Customers saved');
    } catch (err) { toast(err.message, true); }
  });
}

// ── vendors ────────────────────────────────────────────────────────────────

function vendorMatches(v) {
  const cat = state.vendorCategory || '';
  if (cat && (v.category || '').trim() !== cat) return false;
  const q = (state.vendorSearch || '').trim().toLowerCase();
  if (!q) return true;
  return [v.name, v.service, v.category, v.phone, v.gpay, v.note]
    .some((x) => String(x == null ? '' : x).toLowerCase().includes(q));
}

function renderVendors() {
  const host = $('#vendors');
  const shown = state.vendors.filter(vendorMatches);

  if (!state.vendors.length) {
    host.innerHTML = '<p class="empty">No vendors yet — add the people and firms you hire in.</p>';
    renderVendorTools();
    return;
  }
  if (!shown.length) {
    host.innerHTML = '<p class="empty">No vendor matches that search.</p>';
    renderVendorTools();
    return;
  }

  // Group by category so a long list stays scannable.
  const groups = new Map();
  for (const v of shown) {
    const key = (v.category || '').trim() || 'Uncategorised';
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(v);
  }
  // Uncategorised first — it's where a newly added vendor lands, and where the
  // ones still needing a category should be visible rather than buried.
  const names = Array.from(groups.keys()).sort((a, b) => (
    a === 'Uncategorised' ? -1 : b === 'Uncategorised' ? 1 : a.localeCompare(b)
  ));

  const head = '<div class="ven-head"><span>Name</span><span>Service offered</span>' +
    '<span>Category</span><span>Phone</span><span>GPay number</span><span></span><span></span></div>';

  const rowFor = (v) => {
    const wa = Calc.waValid(v.phone);
    return '<div class="ven-row" data-id="' + esc(v.id) + '">' +
      '<input class="name" placeholder="Vendor name" value="' + esc(v.name) + '">' +
      '<input class="service" list="vendor-services" placeholder="What they supply" value="' + esc(v.service || '') + '">' +
      '<input class="category" list="vendor-cats" placeholder="Category" value="' + esc(v.category || '') + '">' +
      '<input class="phone" placeholder="9444167776" inputmode="tel" value="' + esc(v.phone || '') + '">' +
      '<span class="gpay-wrap">' +
        '<input class="gpay" placeholder="Number or UPI id" value="' + esc(v.gpay || '') + '">' +
        '<button type="button" class="copy" title="Show a QR code for this number">QR</button>' +
      '</span>' +
      '<button type="button" class="btn btn-sm wa"' + (wa ? '' : ' disabled') +
        ' title="' + (wa ? 'Message on WhatsApp' : 'Needs a valid phone number') + '">WA</button>' +
      '<button type="button" class="btn-icon danger del" title="Remove vendor">✕</button>' +
      '</div>' + contactsFor(v);
  };
  const contactsFor = (v) => '<div class="ven-contacts" data-id="' + esc(v.id) + '">' +
    '<span class="vc-label">Contact people</span>' +
    (v.contacts || []).map((c, i) => {
      const ok = Calc.waValid(c.phone);
      return '<span class="vc" data-ci="' + i + '">' +
        '<input class="vc-name" placeholder="Name" value="' + esc(c.name || '') + '">' +
        '<input class="vc-role" placeholder="Role (e.g. Manager)" value="' + esc(c.role || '') + '">' +
        '<input class="vc-phone" placeholder="Phone" inputmode="tel" value="' + esc(c.phone || '') + '">' +
        '<button type="button" class="btn btn-sm vc-wa"' + (ok ? '' : ' disabled') + ' title="WhatsApp">WA</button>' +
        '<button type="button" class="btn-icon danger vc-del" title="Remove this person">✕</button></span>';
    }).join('') +
    '<button type="button" class="linkish vc-add">+ Add a contact person</button></div>';

  host.innerHTML = '<div class="ven-table">' + head + names.map((n) =>
    '<div class="vendor-group"><h3>' + esc(n) + ' · ' + groups.get(n).length + '</h3>' +
    groups.get(n).map(rowFor).join('') + '</div>').join('') + '</div>';

  renderVendorTools();
}

/** Category filter, suggestion lists and the count line. */
function renderVendorTools() {
  const cats = Array.from(new Set(
    state.vendors.map((v) => (v.category || '').trim()).filter(Boolean)
  )).sort();

  const sel = $('#vendorCategory');
  const current = state.vendorCategory || '';
  sel.innerHTML = '<option value="">All categories</option>' +
    cats.map((c) => '<option value="' + esc(c) + '">' + esc(c) + '</option>').join('');
  sel.value = cats.includes(current) ? current : '';
  state.vendorCategory = sel.value;

  const shown = state.vendors.filter(vendorMatches).length;
  $('#vendorCount').textContent = state.vendors.length === shown
    ? state.vendors.length + ' vendor' + (state.vendors.length === 1 ? '' : 's') +
      (cats.length ? ' · ' + cats.length + ' categories' : '')
    : shown + ' of ' + state.vendors.length + ' shown';

  // Suggest categories already in use, from both vendors and inventory, so the
  // two stay on the same vocabulary.
  const invCats = state.inventory.map((i) => (i.category || '').trim()).filter(Boolean);
  setList('vendor-cats', Array.from(new Set(cats.concat(invCats))).sort());
  setList('vendor-services', Array.from(new Set(
    state.vendors.map((v) => (v.service || '').trim())
      .concat(state.inventory.map((i) => i.name)).filter(Boolean)
  )).sort());
}

/** Create or refresh a <datalist> of suggestions. */
function setList(id, values) {
  let dl = document.getElementById(id);
  if (!dl) {
    dl = document.createElement('datalist');
    dl.id = id;
    document.body.appendChild(dl);
  }
  dl.innerHTML = values.map((v) => '<option value="' + esc(v) + '">').join('');
}

function bindVendors() {
  const host = $('#vendors');

  // Contact people: edits, WhatsApp, add and remove.
  const contactOf = (el) => {
    const box = el.closest('.ven-contacts');
    if (!box) return null;
    const v = state.vendors.find((x) => x.id === box.dataset.id);
    const span = el.closest('.vc');
    return { v, i: span ? Number(span.dataset.ci) : -1, span };
  };
  host.addEventListener('input', (ev) => {
    const c = contactOf(ev.target);
    if (!c || !c.v || c.i < 0) return;
    const p = c.v.contacts[c.i];
    for (const f of ['name', 'role', 'phone']) if (ev.target.classList.contains('vc-' + f)) p[f] = ev.target.value;
    if (ev.target.classList.contains('vc-phone')) c.span.querySelector('.vc-wa').disabled = !Calc.waValid(p.phone);
  });
  host.addEventListener('click', (ev) => {
    const c = contactOf(ev.target);
    if (!c || !c.v) return;
    if (ev.target.classList.contains('vc-add')) {
      c.v.contacts = (c.v.contacts || []).concat([{ name: '', role: '', phone: '' }]);
      renderVendors();
      const boxes = $$('#vendors .ven-contacts[data-id="' + c.v.id + '"] .vc-name');
      if (boxes.length) boxes[boxes.length - 1].focus();
    } else if (ev.target.classList.contains('vc-del')) {
      c.v.contacts.splice(c.i, 1);
      renderVendors();
    } else if (ev.target.classList.contains('vc-wa')) {
      const p = c.v.contacts[c.i];
      openWhatsApp(p.phone, 'Hello ' + (p.name || '') + ',');
    }
  });

  host.addEventListener('input', (ev) => {
    const row = ev.target.closest('.ven-row');
    if (!row) return;
    const v = state.vendors.find((x) => x.id === row.dataset.id);
    if (!v) return;
    const t = ev.target;
    for (const f of ['name', 'service', 'category', 'phone', 'gpay']) {
      if (t.classList.contains(f)) v[f] = t.value;
    }
    // Enable or grey out the WhatsApp button as the number becomes valid.
    if (t.classList.contains('phone')) {
      const wa = row.querySelector('.wa');
      wa.disabled = !Calc.waValid(v.phone);
      wa.title = wa.disabled ? 'Needs a valid phone number' : 'Message on WhatsApp';
    }
    // Category edits change the grouping, so only refresh the tools here —
    // re-rendering mid-keystroke would steal focus. Grouping settles on save.
    if (t.classList.contains('category')) renderVendorTools();
  });

  host.addEventListener('click', (ev) => {
    const row = ev.target.closest('.ven-row');
    if (!row) return;
    const v = state.vendors.find((x) => x.id === row.dataset.id);
    if (!v) return;

    if (ev.target.classList.contains('del')) {
      if (!confirm('Remove ' + (v.name || 'this vendor') + '?')) return;
      state.vendors = state.vendors.filter((x) => x.id !== v.id);
      renderVendors();
    } else if (ev.target.classList.contains('wa')) {
      openWhatsApp(v.phone, 'Hello ' + (v.name || '') + ',');
    } else if (ev.target.classList.contains('copy')) {
      showVendorQR(v);
    }
  });

  $('#vendorSearch').addEventListener('input', (ev) => {
    state.vendorSearch = ev.target.value;
    renderVendors();
  });
  $('#vendorCategory').addEventListener('change', (ev) => {
    state.vendorCategory = ev.target.value;
    renderVendors();
  });

  $('#btnAddVendor').addEventListener('click', async () => {
    const v = await newVendorDialog();
    if (!v) return;
    // Clear any filter, so the new vendor is in view.
    state.vendorSearch = '';
    state.vendorCategory = '';
    $('#vendorSearch').value = '';
    renderVendors();
    const row = $('#vendors .ven-row[data-id="' + v.id + '"]');
    if (row) row.scrollIntoView({ block: 'nearest' });
  });

  $('#btnSaveVendors').addEventListener('click', async () => {
    try {
      state.vendors = await api('vendors', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ vendors: state.vendors }),
      });
      renderVendors();
      renderInventory();
      if (state.job) renderJob();
      toast('Vendors saved');
    } catch (err) { toast(err.message, true); }
  });
}

// ── adding a vendor from anywhere ──────────────────────────────────────────
//
// Every vendor dropdown has "+ New vendor…". It opens a short form, saves the
// vendor straight away, and picks them — no trip to the Vendors tab.

let venResolve = null;
let venEditing = null;   // the vendor being edited, or null when adding one

function newVendorDialog(name, existing) {
  return new Promise((resolve) => {
    if (venResolve) venResolve(null);
    venResolve = resolve;
    venEditing = existing || null;
    $('#venForm').reset();
    $('#nv-name').value = existing ? existing.name : (name || '');
    if (existing) {
      const c = (existing.contacts || [])[0] || {};
      $('#nv-service').value = existing.service || '';
      $('#nv-category').value = existing.category || '';
      $('#nv-phone').value = existing.phone || '';
      $('#nv-gpay').value = existing.gpay || '';
      $('#nv-cname').value = c.name || '';
      $('#nv-cphone').value = c.phone || '';
    }
    $('#venTitle').textContent = existing ? 'Edit vendor' : 'New vendor';
    $('#venSubmit').textContent = existing ? 'Save vendor' : 'Add vendor';
    renderVendorTools();   // fills the category / service suggestions
    $('#venModal').hidden = false;
    setTimeout(() => $('#nv-name').focus(), 0);
  });
}

function closeVendorDialog(vendor) {
  $('#venModal').hidden = true;
  const r = venResolve;
  venResolve = null;
  if (r) r(vendor || null);
}

// ── the vendor picker ──────────────────────────────────────────────────────
//
// A button showing the chosen vendor. Click it, type a few letters, pick one.
// If they aren't there yet, "Add … as a new vendor" opens the quick form with
// the name already filled in, and picks them once saved.

function vendorLabel(id) {
  if (!id) return 'Choose vendor…';
  const v = vendorById(id);
  return v ? v.name : '(removed vendor)';
}

function vendorPicker(cls, selected) {
  return '<span class="vpick"><input type="hidden" class="' + cls + '" value="' + esc(selected || '') + '">' +
    '<button type="button" class="vpick-btn' + (selected ? '' : ' is-empty') +
    (selected === Jobs.SELF ? ' is-self' : '') + '">' +
    esc(vendorLabel(selected)) + '</button></span>';
}

const vp = { input: null, btn: null, items: [], active: 0 };

/**
 * Put a drop-down under the box it belongs to (or above, if there's no room
 * below). Uses the visible area, so a phone keyboard taking half the screen
 * is allowed for. Returns false when the box has scrolled out of sight.
 */
function placePop(pop, anchor, minW, maxW) {
  const r = anchor.getBoundingClientRect();
  const vv = window.visualViewport;
  const viewH = vv ? vv.height + vv.offsetTop : window.innerHeight;
  if (r.bottom < 0 || r.top > viewH) return false;
  // Also gone if it has scrolled out of its own panel (e.g. up under the top bar).
  for (let p = anchor.parentElement; p && p !== document.body; p = p.parentElement) {
    const oy = getComputedStyle(p).overflowY;
    if (oy !== 'auto' && oy !== 'scroll') continue;
    const pr = p.getBoundingClientRect();
    if (r.bottom < pr.top + 4 || r.top > pr.bottom - 4) return false;
  }
  const w = Math.max(minW, Math.min(maxW || 9999, r.width));
  pop.style.width = w + 'px';
  pop.style.left = Math.max(8, Math.min(r.left, window.innerWidth - w - 8)) + 'px';
  const h = pop.offsetHeight;
  const below = viewH - r.bottom > h + 8 || r.top < h + 8;
  pop.style.top = (below ? r.bottom + 4 : Math.max(8, r.top - h - 4)) + 'px';
  return true;
}

function vpickPop() {
  let pop = $('#vpickPop');
  if (!pop) {
    pop = document.createElement('div');
    pop.id = 'vpickPop';
    pop.className = 'vpick-pop';
    pop.hidden = true;
    pop.innerHTML = '<input class="vpick-q" placeholder="Type a vendor name…" autocomplete="off">' +
      '<div class="vpick-list" role="listbox"></div>';
    document.body.appendChild(pop);
  }
  return pop;
}

function renderVpickList() {
  const pop = vpickPop();
  const q = pop.querySelector('.vpick-q').value.trim();
  const ql = q.toLowerCase();
  const matches = state.vendors.filter((v) => v.name && (!ql ||
    [v.name, v.service, v.category, v.phone].concat((v.contacts || []).map((c) => c.name))
      .some((x) => String(x || '').toLowerCase().includes(ql))))
    .sort((a, b) => a.name.localeCompare(b.name));
  const exact = matches.some((v) => v.name.toLowerCase() === ql);
  vp.items = [];
  if (!q) vp.items.push({ value: '', html: '<span class="vp-none">— No vendor —</span>' });
  // Our own supply, always on offer.
  if (!q || 'self supplied ourselves own'.includes(ql)) {
    vp.items.push({ value: Jobs.SELF, html: '<b class="vp-self">Self Supplied</b><small>We provide it ourselves — no vendor cost</small>' });
  }
  for (const v of matches) {
    vp.items.push({ value: v.id, html: '<button type="button" class="vp-edit" data-edit="' + esc(v.id) +
      '" title="Edit this vendor">✎ Edit</button><b>' + esc(v.name) + '</b>' +
      (v.service || v.category ? '<small>' + esc([v.category, v.service].filter(Boolean).join(' · ')) + '</small>' : '') });
  }
  if (!exact) {
    vp.items.push({ value: '__new', q, html: '<span class="vp-add">＋ ' +
      (q ? 'Add “' + esc(q) + '” as a new vendor' : 'New vendor…') + '</span>' });
  }
  if (vp.active >= vp.items.length) vp.active = 0;
  // Typing a name nobody has: the "Add" line is the natural choice.
  if (q && !matches.length) vp.active = vp.items.length - 1;
  pop.querySelector('.vpick-list').innerHTML = vp.items.map((it, i) =>
    '<div class="vp-item' + (i === vp.active ? ' is-active' : '') + (it.value === vp.input.value && it.value ? ' is-chosen' : '') +
    '" data-i="' + i + '" role="option">' + it.html + '</div>').join('');
}

function openVpick(btn) {
  const pop = vpickPop();
  vp.btn = btn;
  vp.input = btn.parentElement.querySelector('input[type="hidden"]');
  vp.active = 0;
  pop.querySelector('.vpick-q').value = '';
  pop.hidden = false;
  renderVpickList();
  placePop(pop, btn, 280);
  // preventScroll: focusing the search box mustn't jump the page about.
  pop.querySelector('.vpick-q').focus({ preventScroll: true });
}

function closeVpick() {
  const pop = $('#vpickPop');
  if (pop) pop.hidden = true;
}

function setVendor(input, btn, id) {
  input.value = id;
  btn.textContent = vendorLabel(id);
  btn.classList.toggle('is-empty', !id);
  btn.classList.toggle('is-self', id === Jobs.SELF);
  // On a booking list, our own supply costs ₹0 by default and needs no booking.
  const row = input.closest('.chk-row');
  if (row && id === Jobs.SELF) {
    row.querySelector('.c-cost').value = 0;
    row.querySelector('.c-status').value = 'Confirmed';
  }
  input.dispatchEvent(new Event('input', { bubbles: true }));
  input.dispatchEvent(new Event('change', { bubbles: true }));
}

async function chooseVpick(i) {
  const it = vp.items[i];
  if (!it) return;
  const { input, btn } = vp;
  closeVpick();
  if (it.value !== '__new') { setVendor(input, btn, it.value); btn.focus(); return; }
  const v = await newVendorDialog(it.q || '');
  if (v && document.contains(input)) setVendor(input, btn, v.id);
  if (document.contains(btn)) btn.focus();
}

function bindVendorPicker() {
  const pop = vpickPop();
  document.addEventListener('click', (ev) => {
    const btn = ev.target.closest('.vpick-btn');
    if (btn) { openVpick(btn); return; }
    if (!ev.target.closest('#vpickPop')) closeVpick();
  });
  pop.querySelector('.vpick-q').addEventListener('input', () => { vp.active = 0; renderVpickList(); });
  pop.querySelector('.vpick-q').addEventListener('keydown', (ev) => {
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault();
      vp.active = (vp.active + (ev.key === 'ArrowDown' ? 1 : -1) + vp.items.length) % vp.items.length;
      renderVpickList();
      const a = pop.querySelector('.vp-item.is-active');
      if (a) a.scrollIntoView({ block: 'nearest' });
    } else if (ev.key === 'Enter') {
      ev.preventDefault();
      chooseVpick(vp.active);
    } else if (ev.key === 'Escape') {
      closeVpick();
      if (vp.btn) vp.btn.focus();
    }
  });
  pop.querySelector('.vpick-list').addEventListener('mousedown', async (ev) => {
    const ed = ev.target.closest('.vp-edit');
    if (ed) {
      ev.preventDefault();
      const v = vendorById(ed.dataset.edit);
      const { input, btn } = vp;
      closeVpick();
      if (!v) return;
      await newVendorDialog('', v);
      if (input && document.contains(input)) setVendor(input, btn, input.value);
      return;
    }
    const it = ev.target.closest('.vp-item');
    if (!it) return;
    ev.preventDefault();
    chooseVpick(Number(it.dataset.i));
  });
  // When the page scrolls (or a phone keyboard opens), the list moves with
  // its button; it only closes once the button has gone off screen.
  const follow = (ev) => {
    if (pop.hidden || !vp.btn || (ev && ev.target && pop.contains(ev.target))) return;
    if (!document.contains(vp.btn) || !placePop(pop, vp.btn, 280)) closeVpick();
  };
  document.addEventListener('scroll', follow, true);
  window.addEventListener('resize', () => follow());
  if (window.visualViewport) window.visualViewport.addEventListener('resize', () => follow());
}

/** Rebuild every vendor dropdown on screen, keeping what each has chosen. */
function refreshVendorSelects() {
  $$('.vpick').forEach((p) => {
    const i = p.querySelector('input');
    const b = p.querySelector('.vpick-btn');
    b.textContent = vendorLabel(i.value);
    b.classList.toggle('is-empty', !i.value);
  });
  $$('select.vendor, select.c-vendor').forEach((sel) => {
    const v = sel.value === '__new' ? (sel.dataset.prev || '') : sel.value;
    sel.innerHTML = vendorOptions(v);
  });
}

function bindVendorDialog() {
  $('#venForm').addEventListener('submit', async (ev) => {
    ev.preventDefault();
    const vendor = {
      name: $('#nv-name').value, service: $('#nv-service').value, category: $('#nv-category').value,
      phone: $('#nv-phone').value, gpay: $('#nv-gpay').value,
      contacts: $('#nv-cname').value.trim() || $('#nv-cphone').value.trim()
        ? [{ name: $('#nv-cname').value.trim(), role: '', phone: $('#nv-cphone').value.trim() }] : [],
    };
    if (!vendor.name.trim()) { $('#nv-name').focus(); return; }
    if (venEditing) {
      // Editing: change this vendor in place and save the vendor list.
      const v = state.vendors.find((x) => x.id === venEditing.id);
      if (!v) { closeVendorDialog(null); return; }
      const old = JSON.parse(JSON.stringify(v));
      Object.assign(v, {
        name: vendor.name.trim(), service: vendor.service, category: vendor.category,
        phone: vendor.phone, gpay: vendor.gpay,
      });
      const first = { name: $('#nv-cname').value.trim(), phone: $('#nv-cphone').value.trim() };
      const rest = (v.contacts || []).slice(1);
      v.contacts = first.name || first.phone
        ? [Object.assign({ role: '' }, (old.contacts || [])[0] || {}, first)].concat(rest) : rest;
      try {
        state.vendors = await api('vendors', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ vendors: state.vendors }),
        });
        refreshVendorSelects();
        renderVendors();
        renderInventory();
        if (state.job && !state.jobDirty) renderJob();
        toast(v.name + ' saved');
        closeVendorDialog(state.vendors.find((x) => x.id === v.id) || v);
      } catch (err) { Object.assign(v, old); toast(err.message, true); }
      return;
    }
    try {
      const r = await api('vendors/new', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ vendor }),
      });
      state.vendors.push(r.vendor);
      refreshVendorSelects();
      renderVendors();
      toast(r.vendor.name + ' added to Vendors');
      closeVendorDialog(r.vendor);
    } catch (err) { toast(err.message, true); }
  });
  for (const id of ['#venCancel', '#venClose']) $(id).addEventListener('click', () => closeVendorDialog(null));
  $('#venModal').addEventListener('mousedown', (ev) => { if (ev.target.id === 'venModal') closeVendorDialog(null); });
  $('#venModal').addEventListener('keydown', (ev) => { if (ev.key === 'Escape') closeVendorDialog(null); });

  // Picking "+ New vendor…" in any vendor dropdown.
  const isPicker = (el) => el && el.matches && el.matches('select.vendor, select.c-vendor');
  document.addEventListener('focusin', (ev) => {
    if (isPicker(ev.target)) ev.target.dataset.prev = ev.target.value;
  }, true);
  const onPick = async (ev) => {
    const sel = ev.target;
    if (!isPicker(sel) || sel.value !== '__new') return;
    ev.stopImmediatePropagation();   // nothing else should record "__new"
    if (ev.type !== 'change') return;
    sel.value = sel.dataset.prev || '';
    const v = await newVendorDialog();
    if (!v || !document.contains(sel)) return;
    sel.value = v.id;
    sel.dataset.prev = v.id;
    sel.dispatchEvent(new Event('input', { bubbles: true }));
    sel.dispatchEvent(new Event('change', { bubbles: true }));
    sel.focus();
  };
  document.addEventListener('input', onPick, true);
  document.addEventListener('change', onPick, true);
}

// ── QR codes ───────────────────────────────────────────────────────────────

let qrState = null;   // { payload, svg, filename, waText }

/**
 * Show a QR code. `opts.payload` is what gets encoded, `opts.note` explains what
 * it will do when scanned — that distinction matters here, because a UPI link
 * opens a payment and a bare phone number does not.
 */
function showQR(opts) {
  const o = opts || {};
  let svg;
  try {
    // Error level M with a generous quiet zone: reliable off a phone screen.
    svg = QR.toSVG(o.payload, { ecl: 'M', quiet: 3 });
  } catch (err) {
    return toast(err.message, true);
  }

  qrState = {
    payload: o.payload,
    svg,
    filename: (o.filename || 'qr-code').replace(/[^A-Za-z0-9 _-]+/g, ' ').trim() + '.png',
    waText: o.waText || o.payload,
    waPhone: o.waPhone || '',
  };

  $('#qrTitle').textContent = o.title || 'QR code';
  $('#qrSub').textContent = o.subtitle || '';
  $('#qrSub').hidden = !o.subtitle;
  $('#qrHolder').innerHTML = svg;
  const note = $('#qrNote');
  note.textContent = o.note || '';
  note.hidden = !o.note;
  note.classList.toggle('warn', !!o.warn);
  $('#qrPayload').textContent = o.payload;
  $('#qrWa').hidden = !o.waPhone;

  $('#qrModal').hidden = false;
  $('#qrClose').focus();
}

function hideQR() {
  $('#qrModal').hidden = true;
  qrState = null;
}

/** Rasterise the SVG to a PNG blob so it can be saved or shared. */
function qrPng(scale) {
  return new Promise((resolve, reject) => {
    if (!qrState) return reject(new Error('No QR code is open.'));
    const px = scale || 720;
    const img = new Image();
    const url = 'data:image/svg+xml;base64,' + btoa(unescape(encodeURIComponent(qrState.svg)));
    img.onload = () => {
      const canvas = document.createElement('canvas');
      canvas.width = px;
      canvas.height = px;
      const ctx = canvas.getContext('2d');
      ctx.imageSmoothingEnabled = false;      // keep the modules hard-edged
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, px, px);
      ctx.drawImage(img, 0, 0, px, px);
      canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('Could not render the image.'))), 'image/png');
    };
    img.onerror = () => reject(new Error('Could not render the QR code.'));
    img.src = url;
  });
}

function bindQR() {
  $('#qrClose').addEventListener('click', hideQR);
  $('#qrModal').addEventListener('click', (ev) => { if (ev.target.id === 'qrModal') hideQR(); });
  window.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape' && !$('#qrModal').hidden) hideQR();
  });

  $('#qrSave').addEventListener('click', async () => {
    try {
      const blob = await qrPng();
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = qrState.filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      toast('Saved ' + qrState.filename);
    } catch (err) { toast(err.message, true); }
  });

  $('#qrCopy').addEventListener('click', async () => {
    if (!qrState) return;
    // Prefer the image — that's what's useful to paste into a chat. Fall back to
    // the link where the browser won't allow an image on the clipboard.
    try {
      const blob = await qrPng();
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
      toast('QR image copied — paste it into a chat');
      return;
    } catch (_) { /* fall through */ }
    try {
      await navigator.clipboard.writeText(qrState.payload);
      toast('Copied ' + qrState.payload.slice(0, 48));
    } catch (_) {
      toast('Could not copy. Select the text below the code instead.', true);
    }
  });

  $('#qrWa').addEventListener('click', () => {
    if (!qrState) return;
    // wa.me carries text only; the image is saved so it can be attached.
    openWhatsApp(qrState.waPhone, qrState.waText);
  });

  $('#qrPrintBtn').addEventListener('click', () => {
    document.body.classList.add('printing-qr');
    const done = () => {
      document.body.classList.remove('printing-qr');
      window.removeEventListener('afterprint', done);
    };
    window.addEventListener('afterprint', done);
    window.print();
    setTimeout(done, 1500);        // some browsers never fire afterprint
  });
}

/** The QR for paying a vendor, or — failing a UPI id — for their number. */
function showVendorQR(v) {
  const gpay = String(v.gpay || '').trim();
  if (!gpay) return toast('No GPay number or UPI id for this vendor yet.', true);

  const link = Calc.upiLink({ upi: gpay, name: v.name });
  if (link) {
    showQR({
      title: v.name || 'Vendor',
      subtitle: 'Pay ' + gpay,
      payload: link,
      note: 'Scan with GPay, PhonePe or any UPI app to pay this vendor. ' +
        'No amount is set — enter it in the app.',
      filename: 'GPay ' + (v.name || 'vendor'),
      waPhone: v.phone,
      waText: 'Payment details for ' + (v.name || 'vendor') + ': ' + gpay,
    });
    return;
  }

  // A phone number can't be a payment link — say so rather than make a code
  // that fails at the till.
  showQR({
    title: v.name || 'Vendor',
    subtitle: gpay,
    payload: gpay,
    warn: true,
    note: 'This is a plain number, so the code just carries the number — ' +
      'scanning it will not open a payment. For a scan-to-pay code, put the ' +
      "vendor's UPI id (like name@okhdfcbank) in the GPay field.",
    filename: 'GPay ' + (v.name || 'vendor'),
    waPhone: v.phone,
    waText: 'GPay number for ' + (v.name || 'vendor') + ': ' + gpay,
  });
}

// ── accounts (who money is received by) ────────────────────────────────────

function renderAccounts() {
  const host = $('#accounts');
  host.innerHTML = state.accounts.map((a) => {
    const bad = a.upi && !Calc.isUpiId(a.upi);
    return '<div class="acc-row" data-id="' + esc(a.id) + '">' +
      '<input class="name" placeholder="Name" value="' + esc(a.name) + '">' +
      '<input class="upi' + (bad ? ' bad' : '') + '" placeholder="name@okhdfcbank" value="' + esc(a.upi || '') + '"' +
        (bad ? ' title="That does not look like a UPI id"' : '') + '>' +
      '<input class="phone" placeholder="Optional" value="' + esc(a.phone || '') + '">' +
      '<button type="button" class="btn btn-sm qr"' + (Calc.isUpiId(a.upi) ? '' : ' disabled') +
        ' title="' + (Calc.isUpiId(a.upi) ? 'Show a QR for this account' : 'Needs a UPI id first') + '">QR</button>' +
      '<button type="button" class="btn-icon danger del" title="Remove">✕</button></div>';
  }).join('') || '<p class="empty">No accounts yet.</p>';
  renderReceiveAccounts();
}

function renderReceiveAccounts() {
  const sel = $('#rcvAccount');
  const current = sel.value;
  const usable = state.accounts.filter((a) => Calc.isUpiId(a.upi));
  sel.innerHTML = usable.length
    ? usable.map((a) => '<option value="' + esc(a.id) + '">' + esc(a.name) + ' — ' + esc(a.upi) + '</option>').join('')
    : '<option value="">No account has a UPI id yet</option>';
  if (usable.some((a) => a.id === current)) sel.value = current;
  sel.disabled = !usable.length;
  $('#btnReceive').disabled = !usable.length;

  const hint = $('#rcvHint');
  if (usable.length) {
    hint.textContent = 'The customer scans the code with any UPI app and the amount is already filled in.';
    hint.classList.remove('warn');
  } else {
    hint.textContent = 'Add a UPI id against at least one account below to generate a payment QR. ' +
      'A phone number on its own cannot make a scannable payment code.';
    hint.classList.add('warn');
    $('#accountsBox').open = true;
  }
}

function bindAccounts() {
  const host = $('#accounts');

  host.addEventListener('input', (ev) => {
    const row = ev.target.closest('.acc-row');
    if (!row) return;
    const a = state.accounts.find((x) => x.id === row.dataset.id);
    if (!a) return;
    const t = ev.target;
    for (const f of ['name', 'upi', 'phone']) if (t.classList.contains(f)) a[f] = t.value;
    if (t.classList.contains('upi')) {
      const good = Calc.isUpiId(a.upi);
      t.classList.toggle('bad', !!a.upi && !good);
      row.querySelector('.qr').disabled = !good;
      renderReceiveAccounts();
    } else if (t.classList.contains('name')) {
      renderReceiveAccounts();
    }
  });

  host.addEventListener('click', (ev) => {
    const row = ev.target.closest('.acc-row');
    if (!row) return;
    const a = state.accounts.find((x) => x.id === row.dataset.id);
    if (!a) return;
    if (ev.target.classList.contains('del')) {
      if (!confirm('Remove ' + (a.name || 'this account') + '?')) return;
      state.accounts = state.accounts.filter((x) => x.id !== a.id);
      renderAccounts();
    } else if (ev.target.classList.contains('qr')) {
      showQR({
        title: a.name,
        subtitle: a.upi,
        payload: Calc.upiLink({ upi: a.upi, name: a.name }),
        note: 'Scan to pay ' + a.name + '. No amount is set — the payer enters it.',
        filename: 'UPI ' + a.name,
        waPhone: a.phone,
        waText: 'UPI id for ' + a.name + ': ' + a.upi,
      });
    }
  });

  $('#btnAddAccount').addEventListener('click', () => {
    state.accounts.push({ id: 'acc_' + Date.now().toString(36), name: '', upi: '', phone: '' });
    renderAccounts();
    const rows = $$('#accounts .acc-row');
    if (rows.length) rows[rows.length - 1].querySelector('.name').focus();
  });

  $('#btnSaveAccounts').addEventListener('click', async () => {
    try {
      state.accounts = await api('accounts', {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ accounts: state.accounts }),
      });
      renderAccounts();
      toast('Accounts saved');
    } catch (err) { toast(err.message, true); }
  });

  $('#btnReceive').addEventListener('click', () => receiveQR());
  $('#rcvAmount').addEventListener('keydown', (ev) => {
    if (ev.key === 'Enter') { ev.preventDefault(); receiveQR(); }
  });
}

/** Build the scan-to-pay code from the receive panel. */
function receiveQR(preset) {
  const p = preset || {};
  if (p.accountId) $('#rcvAccount').value = p.accountId;
  if (p.amount != null) $('#rcvAmount').value = Calc.group(p.amount);
  if (p.note != null) $('#rcvNote').value = p.note;

  const acc = state.accounts.find((a) => a.id === $('#rcvAccount').value);
  if (!acc || !Calc.isUpiId(acc.upi)) {
    $('#accountsBox').open = true;
    return toast('Choose an account with a UPI id first.', true);
  }
  const amount = Calc.num($('#rcvAmount').value);
  if (!(amount > 0)) {
    $('#rcvAmount').focus();
    return toast('Enter an amount greater than zero.', true);
  }
  const note = $('#rcvNote').value.trim();

  showQR({
    title: 'Receive ₹' + Calc.inr(amount),
    subtitle: 'to ' + acc.name + ' · ' + acc.upi,
    payload: Calc.upiLink({ upi: acc.upi, name: acc.name, amount, note }),
    note: 'The customer scans this with GPay, PhonePe, Paytm or their bank app. ' +
      'The amount is already filled in — they just confirm.',
    filename: 'Receive ' + Calc.inr(amount) + ' ' + acc.name,
    waText: 'Payment request: ₹' + Calc.inr(amount) +
      (note ? ' (' + note + ')' : '') + '\nUPI: ' + acc.upi + ' — ' + acc.name +
      '\n\nScan the QR image attached, or pay to the UPI id above.',
  });
}

// ── WhatsApp ───────────────────────────────────────────────────────────────

/** The message body sent alongside a document. */
function whatsappText(est, job) {
  const t = Calc.totals(est);
  // For a job with an extras bill, what's owed covers both bills.
  const p = job && job.extras ? Jobs.paymentSummary(job) : Calc.payment(est);
  const lines = ['*Creative Event Organizers*', ''];
  lines.push((est.title || 'ESTIMATE') + (est.refNo ? ' — ' + est.refNo : ''));
  if (est.customerName) lines.push(est.customerName);
  if (est.eventName) lines.push('Event: ' + est.eventName + (est.eventDate ? ' (' + est.eventDate + ')' : ''));
  lines.push('');
  lines.push('Total: ₹' + Calc.inr(t.subtotal));
  if (est.professional && est.professional.enabled !== false) {
    lines.push('Professional Charges @ ' + t.percent + '%: ₹' + Calc.inr(t.professional));
  }
  if (t.discount > 0) {
    lines.push('*Grand Total: ₹' + Calc.inr(t.gross) + '*');
    lines.push('*Total Amount Payable (after discount): ₹' + Calc.inr(t.grand) + '*');
  } else {
    lines.push('*Grand Total: ₹' + Calc.inr(t.grand) + '*');
  }
  if (job && job.extras) {
    lines.push('Extras: ₹' + Calc.inr(p.extras));
    lines.push('*Total with extras: ₹' + Calc.inr(p.grand) + '*');
  }
  if (p.paid > 0) {
    lines.push('');
    lines.push('Paid: ₹' + Calc.inr(p.paid));
    lines.push('Balance: ₹' + Calc.inr(p.balance));
  }
  lines.push('');
  lines.push('Thanks & Regards,');
  lines.push('Shine Thomas — +91 94441 67776');
  return lines.join('\n');
}

function openWhatsApp(phone, text) {
  if (!Calc.waValid(phone)) {
    toast('Add a valid phone number first (10 digits, or with country code).', true);
    return;
  }
  const url = 'https://wa.me/' + Calc.waNumber(phone) +
    (text ? '?text=' + encodeURIComponent(text) : '');
  window.open(url, '_blank', 'noopener');
}

// ── payments ───────────────────────────────────────────────────────────────

const PILL = { Unpaid: 'unpaid', 'Part paid': 'part', Paid: 'paid' };

function renderPayments() {
  const host = $('#payments');
  // Only confirmed work is owed. Estimates and quotations stay on the Jobs board.
  const all = state.saved.filter((s) => s.confirmed);

  const tot = all.reduce((a, s) => ({
    grand: a.grand + s.grand, paid: a.paid + s.paid, balance: a.balance + s.balance,
  }), { grand: 0, paid: 0, balance: 0 });

  $('#paySummary').innerHTML =
    '<div><span>Confirmed jobs</span><b>' + all.length + '</b></div>' +
    '<div><span>Billed</span><b>' + Calc.inr(tot.grand) + '</b></div>' +
    '<div><span>Received</span><b class="ok">' + Calc.inr(tot.paid) + '</b></div>' +
    '<div><span>Outstanding</span><b class="' + (tot.balance > 0 ? 'due' : 'ok') + '">' +
      Calc.inr(tot.balance) + '</b></div>' +
    (tot.grand > 0 ? '<div class="pay-split">' + segBar([
      { label: 'Received', value: Math.max(0, tot.paid), color: VIZ.paid },
      { label: 'Still to collect', value: Math.max(0, tot.balance), color: VIZ.due },
    ], { tall: true, fmt: shortInr }) + '</div>' : '');

  const list = all.filter((s) => (
    state.payFilter === 'due' ? s.balance > 0
      : state.payFilter === 'paid' ? s.balance <= 0
        : true));

  if (!list.length) {
    host.innerHTML = '<p class="empty">' + (all.length ? 'Nothing in this list.'
      : 'No confirmed work yet. When a customer says yes to a quotation, confirm it on the Jobs board and it appears here.') + '</p>';
    return;
  }

  const today = new Date().toISOString().slice(0, 10);
  host.innerHTML = list.map((s) => {
    const rows = (s.payments || []).map((p) =>
      '<div class="pay-row" data-pay="' + esc(p.id) + '">' +
      '<span>' + esc(p.date) + '</span>' +
      '<span>' + esc(p.receivedBy) + '</span>' +
      '<span>' + esc(p.method) + '</span>' +
      '<span class="amt">' + Calc.inr(p.amount) + '</span>' +
      '<span class="note">' + esc(p.note || '') + '</span>' +
      '<button type="button" class="btn-icon danger delpay" title="Remove payment">✕</button></div>'
    ).join('') || '<p class="empty">No payments recorded yet.</p>';

    const opts = (arr, sel) => arr.map((x) =>
      '<option' + (x === sel ? ' selected' : '') + '>' + esc(x) + '</option>').join('');

    return '<div class="pay-doc" data-id="' + esc(s.id) + '">' +
      '<div class="pay-doc-head">' +
        '<div class="pay-doc-main"><b>' + esc(s.client || s.title || 'Untitled') + '</b>' +
        '<small>' + esc([s.refNo, s.eventName, s.eventDate].filter(Boolean).join(' · ')) + '</small></div>' +
        '<span class="pill ' + PILL[s.status] + '">' + esc(s.status) + '</span>' +
        '<div class="pay-figs">' +
          '<div><span>Grand total</span><b>' + Calc.inr(s.grand) + '</b></div>' +
          '<div><span>Paid</span><b>' + Calc.inr(s.paid) + '</b></div>' +
          '<div><span>Balance</span><b class="' + (s.balance > 0 ? 'due' : '') + '">' +
            Calc.inr(s.balance) + '</b></div>' +
        '</div>' +
        '<button type="button" class="btn btn-sm request"' + (s.balance > 0 ? '' : ' disabled') +
          ' title="' + (s.balance > 0 ? 'Scan-to-pay QR for the outstanding balance' : 'Nothing outstanding') + '">Request</button>' +
        '<button type="button" class="btn btn-sm wa"' + (Calc.waValid(s.phone) ? '' : ' disabled') + '>WhatsApp</button>' +
      '</div>' +
      '<div class="pay-meter">' + meter(s.paid, s.grand, { thin: true, label: 'Received' }) +
        '<small>' + Math.round(s.grand > 0 ? Math.min(100, (s.paid / s.grand) * 100) : 0) + '% received</small></div>' +
      '<div class="pay-body" hidden>' +
        '<div class="pay-rows">' + rows + '</div>' +
        '<div class="pay-add">' +
          '<label>Date<input type="date" class="p-date" value="' + today + '"></label>' +
          '<label>Amount<input type="text" inputmode="decimal" autocomplete="off" class="p-amount money" placeholder="' +
            (s.balance > 0 ? Calc.group(s.balance) : '0') + '"></label>' +
          '<label>Method<select class="p-method">' + opts(state.methods) + '</select></label>' +
          '<label>Received by<select class="p-by">' + opts(state.receivers) + '</select></label>' +
          '<label>Note<input class="p-note" placeholder="Optional"></label>' +
          '<button type="button" class="btn btn-primary addpay">Record</button>' +
        '</div>' +
      '</div></div>';
  }).join('');
}

function bindPayments() {
  $$('.pay-filter input').forEach((r) => r.addEventListener('change', (ev) => {
    state.payFilter = ev.target.value;
    renderPayments();
  }));

  $('#payments').addEventListener('click', async (ev) => {
    const doc = ev.target.closest('.pay-doc');
    if (!doc) return;
    const id = doc.dataset.id;
    const rec = state.saved.find((s) => s.id === id);

    if (ev.target.classList.contains('wa')) {
      ev.stopPropagation();
      try {
        const full = await api('estimates/' + id);
        openWhatsApp(full.phone, whatsappText(full));
      } catch (err) { toast(err.message, true); }
      return;
    }

    if (ev.target.classList.contains('request')) {
      ev.stopPropagation();
      if (!rec) return;
      document.querySelector('.tab[data-view="payments"]').scrollIntoView({ block: 'nearest' });
      receiveQR({ amount: rec.balance, note: (rec.refNo || '').trim() || rec.client || '' });
      return;
    }

    if (ev.target.closest('.pay-doc-head')) {
      const body = doc.querySelector('.pay-body');
      body.hidden = !body.hidden;
      return;
    }

    if (ev.target.classList.contains('addpay')) {
      const body = doc.querySelector('.pay-body');
      const amount = Calc.num(body.querySelector('.p-amount').value);
      if (!(amount > 0)) return toast('Enter a payment amount.', true);
      if (rec && amount > rec.balance + 0.005 && rec.balance > 0 &&
        !confirm('That is more than the ' + Calc.inr(rec.balance) + ' outstanding. Record it anyway?')) return;
      try {
        await api('estimates/' + id + '/payments', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            date: body.querySelector('.p-date').value,
            amount,
            method: body.querySelector('.p-method').value,
            receivedBy: body.querySelector('.p-by').value,
            note: body.querySelector('.p-note').value,
          }),
        });
        state.saved = await api('estimates');
        renderPayments();
        renderSaved();
        const reopened = $('#payments .pay-doc[data-id="' + id + '"]');
        if (reopened) reopened.querySelector('.pay-body').hidden = false;
        toast('Payment recorded');
      } catch (err) { toast(err.message, true); }
      return;
    }

    if (ev.target.classList.contains('delpay')) {
      const pid = ev.target.closest('.pay-row').dataset.pay;
      if (!confirm('Remove this payment?')) return;
      try {
        await api('estimates/' + id + '/payments/' + pid, { method: 'DELETE' });
        state.saved = await api('estimates');
        renderPayments();
        renderSaved();
        const again = $('#payments .pay-doc[data-id="' + id + '"]');
        if (again) again.querySelector('.pay-body').hidden = false;
        toast('Payment removed');
      } catch (err) { toast(err.message, true); }
    }
  });
}

// ── jobs: the workflow ─────────────────────────────────────────────────────
//
//   Estimate → Quotation → Work confirmed → Invoice → Payment → Vendors paid
//
// The Jobs tab is a board with one column per stage. Every job card carries
// one button: the next thing to do. Opening a job shows the same steps in
// order, with the step that's due highlighted.

const STEP_HINT = {
  quotation: 'Make the quotation',
  confirmed: 'Waiting for the customer to confirm',
  invoice: 'Raise the invoice',
  received: 'Collect the payment',
  vendors: 'Pay the vendors',
  done: 'Completed',
};

const vendorById = (id) => (id === Jobs.SELF ? Jobs.SELF_VENDOR : state.vendors.find((v) => v.id === id) || null);

/** A number to reach a vendor on: theirs, or else their first contact person's. */
function vendorPhone(v) {
  if (!v) return '';
  if (Calc.waValid(v.phone)) return v.phone;
  const c = (v.contacts || []).find((x) => Calc.waValid(x.phone));
  return c ? c.phone : '';
}

/** Documents don't print a "Payment" line; a slot relabelled (e.g. "Venue") still prints. */
function hidesPayment(L) {
  return /^\s*payment/i.test(String((L && L.labels && L.labels.payment) || ''));
}

/** The one button on a job card: the next thing to do. */
function nextAction(s) {
  switch (s.stage) {
    case 'quotation': return { label: 'Make quotation →', act: 'make-quotation' };
    case 'confirmed': return { label: 'Customer said yes ✓', act: 'open', step: 'confirmed' };
    case 'invoice': return { label: 'Make invoice →', act: 'make-invoice' };
    case 'received': return { label: 'Record payment', act: 'open', step: 'received' };
    case 'vendors': return { label: 'Pay vendors', act: 'open', step: 'vendors' };
    default: return { label: 'Open', act: 'open' };
  }
}

const COL_ORDER = ['estimate', 'quotation', 'confirmed', 'invoiced', 'done'];
const COL_LABEL = { estimate: 'Estimate', quotation: 'Quotation', confirmed: 'Work confirmed', invoiced: 'Invoiced', done: 'Completed' };

/**
 * Move a job to another stage, forwards or back. Forwards does the steps in
 * between (confirming needs a date, so that opens the job at that step).
 * Backwards takes documents off the job — kept in its history, not deleted.
 */
async function moveJob(id, from, to) {
  if (from === to) return;
  const s = state.saved.find((x) => x.id === id) || {};
  const post = (path, body) => api('estimates/' + id + path, {
    method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}),
  });
  if (to === 'done') {
    toast('A job moves to Completed by itself once it is paid in full and the vendors are settled.', true);
    return;
  }
  const a = COL_ORDER.indexOf(from === 'done' ? 'invoiced' : from);
  const b = COL_ORDER.indexOf(to);
  try {
    if (b < a) {
      const lose = [];
      if (a >= 3 && b < 3) lose.push('the invoice is taken off');
      if (a >= 2 && b < 2) lose.push('the work is no longer confirmed (dates and booking list are kept)');
      if (a >= 1 && b < 1) lose.push('the quotation is taken off');
      if (!confirm('Send ' + (s.client || 'this job') + ' back to “' + COL_LABEL[to] + '”?\n\n• ' +
        lose.join('\n• ') + '\n\nAnything taken off is kept in the job’s history.')) return;
      await post('/back', { to });
      toast('Moved back to ' + COL_LABEL[to]);
    } else {
      if (a < 1) await post('/quotation');
      if (b >= 2 && a < 2) {
        // Confirming needs the date from the customer: take them to it.
        await reloadJobs();
        showView('jobs');
        await openJob(id, 'confirmed');
        toast('Enter the event date, then press “Customer has confirmed”.');
        return;
      }
      if (b >= 3 && a < 3) await post('/invoice');
      toast('Moved to ' + COL_LABEL[to]);
    }
    await reloadJobs();
    if (state.job && state.job.id === id) await openJob(id);
  } catch (err) { toast(err.message, true); await reloadJobs(); }
}

/** The board (kept as renderSaved, which the rest of the app calls). */
function renderSaved() {
  const host = $('#jobsList');
  if (!host) return;
  if (cele.seen) noteMilestones(state.saved);
  const q = state.jobSearch.trim().toLowerCase();
  const only = state.jobFilter && KPI_FILTERS[state.jobFilter];
  const list = state.saved.filter((s) => (!q ||
    [s.client, s.eventName, s.refNo, s.eventDate].some((x) => String(x || '').toLowerCase().includes(q))) &&
    (!only || only(s)));
  renderKpis();
  const thisMonth = todayIso().slice(0, 7);
  const olderDone = state.saved.filter((s) => s.column === 'done' && finishedMonth(s) < thisMonth).length;
  host.innerHTML = Jobs.COLUMNS.map((col) => {
    // Completed: only this month's, unless searching — the rest are in History.
    const cards = list.filter((s) => (s.column || 'estimate') === col.key &&
      (col.key !== 'done' || q || finishedMonth(s) >= thisMonth));
    return '<div class="board-col col-' + col.key + '" data-col="' + col.key + '">' +
      '<div class="board-col-head"><b>' + esc(col.label) + '</b><span class="count">' + cards.length + '</span>' +
      '<small>' + esc(col.key === 'done' && !q ? 'Finished this month' : col.hint) + '</small>' +
      (col.key === 'done' && olderDone && !q
        ? '<button type="button" class="linkish hist-link" data-view-go="history">History — ' + olderDone + ' older job' +
          (olderDone > 1 ? 's' : '') + ' →</button>' : '') + '</div>' +
      (cards.length ? cards.map((s) => {
        const when = s.schedule && s.schedule.date ? fmtDate(s.schedule.date) : (s.eventDate || '');
        const n = nextAction(s);
        const sig = Jobs.signal(s, todayIso());
        return '<div class="job-card sig-' + sig.level + (state.job && state.job.id === s.id ? ' is-open' : '') +
          '" draggable="true" data-col="' + esc(s.column || 'estimate') +
          '" data-id="' + esc(s.id) + '" title="Drag to another column to move it">' +
          '<span class="chip chip-' + sig.level + '"><i class="dot ' + sig.level + '"></i>' + esc(sig.text) + '</span>' +
          '<span class="job-card-top"><b>' + esc(s.client || 'Untitled') + '</b>' + stepDots(s) + '</span>' +
          '<small>' + esc([s.eventName, when].filter(Boolean).join(' · ')) + '</small>' +
          '<span class="job-amt">₹ ' + Calc.inr(s.grand) + '</span>' +
          cardMoney(s) +
          '<button type="button" class="btn ' + (s.stage === 'done' ? '' : 'btn-primary ') + 'job-go" data-act="' + n.act + '"' +
            (n.step ? ' data-step="' + n.step + '"' : '') + '>' + esc(n.label) + '</button>' +
          '</div>';
      }).join('') : '<p class="board-empty">' + (q || only ? 'No match' : 'None') + '</p>') +
      '</div>';
  }).join('');
  renderHistory();
  if (!state.saved.length) {
    host.insertAdjacentHTML('afterbegin', '<p class="board-intro">No jobs yet. Press <b>+ New estimate</b>, ' +
      'write it, and press <b>Save</b> — it appears here as a job.</p>');
  }
}

/**
 * The month a completed job finished in (YYYY-MM): the later of its event date
 * and its last payment — so work wrapped up this month stays on the board.
 */
function finishedMonth(s) {
  const dates = [(s.schedule && s.schedule.date) || '']
    .concat((s.payments || []).map((p) => String(p.date || '')))
    .filter((d) => /^\d{4}-\d{2}/.test(d));
  if (!dates.length) return String(s.savedAt || '').slice(0, 7);
  return dates.sort().pop().slice(0, 7);
}

// ── history: completed jobs from before this month ─────────────────────────

function renderHistory() {
  const host = $('#histList');
  if (!host) return;
  const thisMonth = todayIso().slice(0, 7);
  const all = state.saved.filter((s) => s.column === 'done' && finishedMonth(s) < thisMonth);
  // Years to pick from.
  const years = [...new Set(all.map((s) => finishedMonth(s).slice(0, 4)))].sort().reverse();
  const ysel = $('#histYear');
  const want = state.histYear && years.includes(state.histYear) ? state.histYear : '';
  ysel.innerHTML = '<option value="">All years</option>' + years.map((y) => '<option' + (y === want ? ' selected' : '') + '>' + y + '</option>').join('');
  const q = String(state.histSearch || '').trim().toLowerCase();
  const list = all.filter((s) => (!want || finishedMonth(s).startsWith(want)) &&
    (!q || [s.client, s.eventName, s.refNo, s.eventDate].some((x) => String(x || '').toLowerCase().includes(q))));
  const total = list.reduce((a, s) => a + (Number(s.grand) || 0), 0);
  $('#histSum').innerHTML = '<div><span>Jobs</span><b>' + list.length + '</b></div>' +
    '<div><span>Billed &amp; paid</span><b>' + Calc.inr(total) + '</b></div>' +
    (list.length ? '<div><span>Customers</span><b>' + new Set(list.map((s) => s.client)).size + '</b></div>' : '');
  if (!list.length) {
    host.innerHTML = '<p class="empty">' + (all.length ? 'Nothing matches.' : 'Nothing here yet — completed jobs move here when their month is over.') + '</p>';
    return;
  }
  const byMonth = {};
  for (const s of list) (byMonth[finishedMonth(s)] = byMonth[finishedMonth(s)] || []).push(s);
  host.innerHTML = Object.keys(byMonth).sort().reverse().map((m) => {
    const rows = byMonth[m].sort((a, b) => finishedMonth(b).localeCompare(finishedMonth(a)) ||
      String((b.schedule && b.schedule.date) || '').localeCompare(String((a.schedule && a.schedule.date) || '')));
    const sum = rows.reduce((a, s) => a + (Number(s.grand) || 0), 0);
    const label = new Date(m + '-01T00:00:00').toLocaleDateString('en-IN', { month: 'long', year: 'numeric' });
    return '<section class="hist-month"><h3><span>' + esc(label) + '</span><small>' + rows.length + ' job' +
      (rows.length > 1 ? 's' : '') + ' · ' + Calc.inr(sum) + '</small></h3>' +
      rows.map((s) => '<button type="button" class="hist-row" data-id="' + esc(s.id) + '">' +
        '<span class="h-date">' + esc(s.schedule && s.schedule.date ? fmtDate(s.schedule.date) : (s.eventDate || '')) + '</span>' +
        '<span class="h-who"><b>' + esc(s.client || 'Untitled') + '</b><small>' + esc([s.eventName, s.refNo].filter(Boolean).join(' · ')) + '</small></span>' +
        '<span class="h-amt">₹ ' + Calc.inr(s.grand) + '</span></button>').join('') + '</section>';
  }).join('');
}

function bindHistory() {
  $('#histSearch').addEventListener('input', (ev) => { state.histSearch = ev.target.value; renderHistory(); });
  $('#histYear').addEventListener('change', (ev) => { state.histYear = ev.target.value; renderHistory(); });
  $('#histList').addEventListener('click', (ev) => {
    const r = ev.target.closest('.hist-row');
    if (!r) return;
    showView('jobs');
    openJob(r.dataset.id);
  });
  document.addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-view-go]');
    if (b) showView(b.dataset.viewGo);
  });
}

/** Today as YYYY-MM-DD, in local time. */
function todayIso() {
  const d = new Date();
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}

function fmtDate(isoDate) {
  if (!isoDate) return '';
  const d = new Date(isoDate + 'T00:00:00');
  if (isNaN(d)) return isoDate;
  return d.toLocaleDateString('en-IN', { day: 'numeric', month: 'short', year: 'numeric' });
}

function showBoard() {
  state.jobDirty = false;
  hideSaveBar();
  state.job = null;
  $('#jobDetail').hidden = true;
  $('#jobsBoard').hidden = false;
  renderSaved();
  wtRender();
}

async function openJob(id, scrollTo) {
  // The same job refreshing itself mustn't wipe what's being edited.
  if (state.jobDirty && state.job && state.job.id === id && !scrollTo) return;
  if (state.jobDirty && !(await settleJobEdits())) return;
  try {
    state.job = await api('estimates/' + id);
    $('#jobsBoard').hidden = true;
    $('#jobDetail').hidden = false;
    renderJob();
    renderSaved();   // marks the open job in the list beside it
    wtAdoptJob(state.job);
    $('#jobDetail').scrollTop = 0;
    const sec = scrollTo && $('#jobDetail [data-step="' + scrollTo + '"]');
    if (sec && sec.tagName === 'DETAILS') sec.open = true;
    if (sec) sec.scrollIntoView({ block: 'start' });
    else $('#view-jobs').scrollTop = 0;
  } catch (err) { toast(err.message, true); }
}

async function reloadJobs() {
  state.saved = await api('estimates');
  renderSaved();
  renderPayments();
  renderCalendar();
}

/** One section of the job page. */
function stepSection(key, n, title, done, current, body, locked) {
  // A finished step folds to one line; click it to see what's inside.
  if (done && !current) {
    return '<details class="job-step is-done" data-step="' + key + '"><summary><h4><span class="step-n">✓</span>' +
      esc(title) + '<span class="step-open">Show</span></h4></summary>' + body + '</details>';
  }
  if (locked) {
    return '<section class="job-step is-locked" data-step="' + key + '"><h4><span class="step-n">' + n + '</span>' +
      esc(title) + '</h4>' + body + '</section>';
  }
  return '<section class="job-step' + (current ? ' is-current' : '') + '" data-step="' + key + '">' +
    '<h4><span class="step-n">' + n + '</span>' + esc(title) +
    (current ? '<span class="step-due">Do this next</span>' : '') + '</h4>' + body + '</section>';
}

function lockedNote(text) {
  return '<p class="step-locked">🔒 ' + esc(text) + '</p>';
}

/** "Tick lines, pick one vendor": shown once something is ticked. */
function bulkBar() {
  return '<div class="bulk-bar" hidden><b class="bulk-n"></b><span>Give them all one vendor:</span>' +
    vendorPicker('bulk-vendor', '') +
    '<button type="button" class="btn btn-sm bulk-cancel" title="Mark the ticked lines as cancelled">Cancel ticked</button>' +
    '<button type="button" class="btn btn-sm bulk-restore" title="Put cancelled lines back to Pending">Restore</button>' +
    '<button type="button" class="linkish bulk-clear">Untick all</button></div>';
}

/** Show the bar with the count, or hide it, for the list a tick sits in. */
function updateBulk(scope) {
  if (!scope) return;
  const ticks = Array.from(scope.querySelectorAll('.bulk-tick'));
  const n = ticks.filter((t) => t.checked).length;
  const bar = scope.querySelector('.bulk-bar');
  if (bar) {
    bar.hidden = !n;
    bar.querySelector('.bulk-n').textContent = n + ' ticked';
  }
  const all = scope.querySelector('.bulk-all');
  if (all) { all.checked = n > 0 && n === ticks.length; all.indeterminate = n > 0 && n < ticks.length; }
}

function bindBulk() {
  const scopeOf = (el) => el.closest('.job-step, #view-inventory');
  document.addEventListener('change', (ev) => {
    const t = ev.target;
    if (t.classList.contains('bulk-all')) {
      const scope = scopeOf(t);
      scope.querySelectorAll('.bulk-tick').forEach((x) => { x.checked = t.checked; });
      updateBulk(scope);
    } else if (t.classList.contains('bulk-tick')) {
      updateBulk(scopeOf(t));
    } else if (t.classList.contains('bulk-vendor')) {
      const id = t.value;
      const scope = scopeOf(t);
      const rows = Array.from(scope.querySelectorAll('.bulk-tick:checked'))
        .map((x) => x.closest('.chk-row, .inv-row')).filter(Boolean);
      // Set each line's own picker; the list then saves as it would for one.
      rows.forEach((row) => {
        const p = row.querySelector('.vpick');
        if (p) setVendor(p.querySelector('input'), p.querySelector('.vpick-btn'), id);
      });
      const inInv = !!t.closest('#view-inventory');
      toast(vendorLabel(id) + ' set on ' + rows.length + ' line' + (rows.length > 1 ? 's' : '') +
        (inInv ? ' — press Save inventory to keep it' : ''));
      if (inInv) {
        scope.querySelectorAll('.bulk-tick').forEach((x) => { x.checked = false; });
        const b = scope.querySelector('.bulk-bar .vpick');
        setVendorQuiet(b, '');
        updateBulk(scope);
      }
    }
  });
  document.addEventListener('click', (ev) => {
    const st = ev.target.closest('.bulk-cancel, .bulk-restore');
    if (st) {
      const cancel = st.classList.contains('bulk-cancel');
      const rows = Array.from(scopeOf(st).querySelectorAll('.bulk-tick:checked'))
        .map((x) => x.closest('.chk-row')).filter(Boolean);
      let n = 0;
      rows.forEach((row) => {
        const sel = row.querySelector('.c-status');
        const to = cancel ? 'Cancelled' : (sel.value === 'Cancelled' ? 'Pending' : sel.value);
        if (sel.value !== to) { sel.value = to; n++; }
      });
      // One change event saves the whole list (and redraws it).
      if (n) rows[0].querySelector('.c-status').dispatchEvent(new Event('change', { bubbles: true }));
      toast(n ? n + ' line' + (n > 1 ? 's' : '') + (cancel ? ' cancelled' : ' restored') : 'Nothing to change');
      return;
    }
    const c = ev.target.closest('.bulk-clear');
    if (!c) return;
    const scope = scopeOf(c);
    scope.querySelectorAll('.bulk-tick, .bulk-all').forEach((x) => { x.checked = false; });
    updateBulk(scope);
  });
}

/** Reset a picker without telling anyone (no change event). */
function setVendorQuiet(pick, id) {
  if (!pick) return;
  pick.querySelector('input').value = id;
  const b = pick.querySelector('.vpick-btn');
  b.textContent = vendorLabel(id);
  b.classList.toggle('is-empty', !id);
}

// ── a card with just one button: the whole card is the button ─────────────

const ONE_BTN_CARDS = '.next-banner, .job-step:not(details), .extras-box, .vb-row, .cal-up, .board-intro, .pay-doc-head';
const CONTROLS = 'button, a[href], input:not([type="hidden"]), select, textarea, [contenteditable="true"], summary';

function markOneButtonCards() {
  $$(ONE_BTN_CARDS).forEach((card) => {
    const ctrls = Array.from(card.querySelectorAll(CONTROLS)).filter((el) => el.offsetParent !== null);
    const one = ctrls.length === 1 && ctrls[0].tagName === 'BUTTON' && !ctrls[0].disabled;
    card.classList.toggle('one-btn', one);
  });
}

function bindOneButtonCards() {
  document.addEventListener('click', (ev) => {
    const card = ev.target.closest('.one-btn');
    if (!card || ev.target.closest(CONTROLS)) return;
    const b = Array.from(card.querySelectorAll('button')).find((x) => x.offsetParent !== null);
    if (b) b.click();
  });
  let t = 0;
  new MutationObserver(() => { clearTimeout(t); t = setTimeout(markOneButtonCards, 60); })
    .observe($('main'), { childList: true, subtree: true });
}

// ── spell check and autocorrect ────────────────────────────────────────────
//
// Spell check is the browser's own: red underlines, right-click for
// suggestions. Autocorrect fixes known typing mistakes (lib/spell.js) the
// moment a word is finished — "recieve " becomes "receive ". Backspace straight
// after puts the word back and stops correcting it on this computer.

const AC_KEY = 'estimate-builder-autocorrect';
const AC_IGNORE_KEY = 'estimate-builder-autocorrect-ignore';
// Boxes where words aren't prose: amounts, phones, dates, names of people.
const NO_SPELL = 'input.money, input[type="number"], input[type="date"], input[type="time"], input[type="search"], ' +
  'input[type="email"], input[type="checkbox"], input[type="radio"], .vpick-q, #f-refNo, #f-date, #f-phone, #f-customerName, ' +
  '#f-contact, #nv-name, #nv-phone, #nv-cname, #nv-cphone, #nv-gpay, input.phone, input.vc-phone, input.vc-name, input.gpay, ' +
  '.cus-row .name, .ven-row .name, #fileInput, #restoreInput';

const spell = { last: null, ignore: null };

function autocorrectOn() {
  try { return localStorage.getItem(AC_KEY) !== 'off'; } catch (_) { return true; }
}

function spellIgnore() {
  if (!spell.ignore) {
    let list = [];
    try { list = JSON.parse(localStorage.getItem(AC_IGNORE_KEY) || '[]'); } catch (_) {}
    spell.ignore = new Set(Array.isArray(list) ? list : []);
  }
  return spell.ignore;
}

function isProseBox(el) {
  if (!el || !el.matches) return false;
  if (el.matches(NO_SPELL)) return false;
  return el.isContentEditable || el.tagName === 'TEXTAREA' ||
    (el.tagName === 'INPUT' && (!el.type || el.type === 'text'));
}

/** The word that ends just before position `end` in `text`. */
function wordBefore(text, end) {
  const m = text.slice(0, end).match(/[A-Za-z]+$/);
  return m ? { word: m[0], start: end - m[0].length } : null;
}

function noteCorrection(el, info) {
  spell.last = Object.assign({ el }, info);
  toast('Corrected “' + info.from + '” → “' + info.to + '” · press Backspace to undo');
}

/** Called as each character goes in: on a space or punctuation, fix the word before it. */
function autocorrectAfterInput(ev) {
  const el = ev.target;
  // One key at a time, or a phone keyboard dropping in a whole word and a space:
  // either way it's the word just before the final space or punctuation.
  if (!autocorrectOn() || ev.inputType !== 'insertText' || !ev.data || !/[\s.,;:!?)\]]$/.test(ev.data)) return;
  if (!isProseBox(el)) return;
  if (el.isContentEditable) {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !sel.isCollapsed) return;
    const node = sel.anchorNode;
    if (!node || node.nodeType !== 3 || !el.contains(node)) return;
    const caret = sel.anchorOffset;
    const w = wordBefore(node.data, caret - 1);
    const fix = w && Spell.correct(w.word, spellIgnore());
    if (!fix) return;
    const before = node.data;
    node.data = before.slice(0, w.start) + fix + before.slice(caret - 1);
    const at = caret + (fix.length - w.word.length);
    sel.collapse(node, at);
    noteCorrection(el, { node, before, after: node.data, caretBefore: caret, from: w.word, to: fix });
  } else {
    const caret = el.selectionStart;
    if (caret == null) return;
    const w = wordBefore(el.value, caret - 1);
    const fix = w && Spell.correct(w.word, spellIgnore());
    if (!fix) return;
    const before = el.value;
    el.value = before.slice(0, w.start) + fix + before.slice(caret - 1);
    const at = caret + (fix.length - w.word.length);
    el.setSelectionRange(at, at);
    noteCorrection(el, { before, after: el.value, caretBefore: caret, from: w.word, to: fix });
  }
}

/** Backspace straight after a correction: put the word back as typed. */
function undoAutocorrect(ev) {
  const l = spell.last;
  if (!l) return;
  if (ev.key !== 'Backspace' || ev.target !== l.el) { if (ev.key !== 'Shift') spell.last = null; return; }
  spell.last = null;
  if (l.node) {
    if (l.node.data !== l.after) return;
    ev.preventDefault();
    l.node.data = l.before;
    const sel = window.getSelection();
    sel.collapse(l.node, Math.min(l.caretBefore, l.before.length));
  } else {
    if (l.el.value !== l.after) return;
    ev.preventDefault();
    l.el.value = l.before;
    l.el.setSelectionRange(l.caretBefore, l.caretBefore);
  }
  spellIgnore().add(l.from.toLowerCase());
  try { localStorage.setItem(AC_IGNORE_KEY, JSON.stringify([...spellIgnore()])); } catch (_) {}
  l.el.dispatchEvent(new Event('input', { bubbles: true }));
  toast('Kept “' + l.from + '” — it won’t be corrected again');
}

function bindSpelling() {
  // Spell check on in prose boxes, off where red lines would only be noise.
  document.addEventListener('focusin', (ev) => {
    const el = ev.target;
    if (!el.matches || !(el.isContentEditable || el.matches('input, textarea'))) return;
    const prose = isProseBox(el);
    if (el.spellcheck !== prose) el.spellcheck = prose;
    if (prose && el.tagName !== 'INPUT') el.setAttribute('lang', 'en-IN');
  });
  // Capture phase: the fix is in place before the box's own listeners read it.
  document.addEventListener('input', autocorrectAfterInput, true);
  document.addEventListener('keydown', undoAutocorrect, true);
  document.addEventListener('mousedown', () => { spell.last = null; }, true);
  const tog = $('#acToggle');
  if (tog) {
    tog.checked = autocorrectOn();
    tog.addEventListener('change', () => {
      try { localStorage.setItem(AC_KEY, tog.checked ? 'on' : 'off'); } catch (_) {}
      toast(tog.checked ? 'Autocorrect on' : 'Autocorrect off');
    });
  }
}

// ── autocomplete for names ─────────────────────────────────────────────────
//
// Typing in a name box offers what has been typed before: customers, events,
// contact people, venues, and inventory items in a line's description. Pick
// with the mouse, or ↑ ↓ and Enter. Esc closes. (Tab just moves on, so a new
// name is never swapped for an old one by accident.)

const AUTO = [
  {
    // Customer: picking one fills phone, address and contact too.
    sel: '#f-customerName',
    items: () => state.customers.filter((c) => c.name).map((c) => ({
      label: c.name, sub: [c.phone, String(c.address || '').split('\n')[0]].filter(Boolean).join(' · '), id: c.id,
    })),
    pick: (el, it) => {
      const sel = $('#pickCustomer');
      sel.value = it.id;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    },
  },
  {
    sel: '#f-eventName',
    items: () => uniq(state.saved.map((s) => s.eventName)).map((label) => ({ label })),
  },
  {
    sel: '#f-contact',
    items: () => uniq(state.customers.map((c) => c.contact)).map((label) => ({ label })),
  },
  {
    sel: '.s-venue',
    items: () => uniq(state.saved.map((s) => s.schedule && s.schedule.venue)).map((label) => ({ label })),
  },
  {
    // A line's description: inventory items, with their unit and rate.
    sel: '#items .desc',
    rich: true,
    items: () => state.inventory.filter((x) => x.name).map((x) => ({
      label: x.name, sub: [x.unit, x.rate ? '₹ ' + Calc.group(x.rate) : ''].filter(Boolean).join(' · '),
    })),
  },
];

function uniq(list) {
  const seen = new Set();
  const out = [];
  for (const raw of list) {
    const v = String(raw || '').trim();
    if (!v || seen.has(v.toLowerCase())) continue;
    seen.add(v.toLowerCase());
    out.push(v);
  }
  return out;
}

const ac = { el: null, cfg: null, list: [], active: 0 };

function acPop() {
  let pop = $('#acPop');
  if (!pop) {
    pop = document.createElement('div');
    pop.id = 'acPop';
    pop.className = 'ac-pop';
    pop.hidden = true;
    pop.setAttribute('role', 'listbox');
    document.body.appendChild(pop);
  }
  return pop;
}

function acText(el) {
  return el.isContentEditable ? el.innerText.replace(/\n$/, '') : el.value;
}

/** Best matches: names starting with the text first, then any word starting with it, then containing it. */
function acMatches(cfg, typed) {
  const q = typed.trim().toLowerCase();
  if (q.length < 2) return [];
  const scored = [];
  for (const it of cfg.items()) {
    const l = it.label.toLowerCase();
    if (l === q) return [];   // already exactly one of them
    let s = -1;
    if (l.startsWith(q)) s = 0;
    else if ((' ' + l).includes(' ' + q)) s = 1;
    else if (l.includes(q)) s = 2;
    if (s >= 0) scored.push([s, it]);
  }
  return scored.sort((a, b) => a[0] - b[0] || a[1].label.localeCompare(b[1].label)).slice(0, 8).map((x) => x[1]);
}

function acShow(el, cfg) {
  const text = acText(el);
  if (cfg.rich && text.includes('\n')) { acClose(); return; }   // only the first line of a description
  const list = acMatches(cfg, text);
  if (!list.length) { acClose(); return; }
  ac.el = el; ac.cfg = cfg; ac.list = list;
  if (ac.active >= list.length) ac.active = 0;
  const pop = acPop();
  const q = text.trim().toLowerCase();
  const mark = (s) => {
    const i = s.toLowerCase().indexOf(q);
    return i < 0 ? esc(s) : esc(s.slice(0, i)) + '<b>' + esc(s.slice(i, i + q.length)) + '</b>' + esc(s.slice(i + q.length));
  };
  pop.innerHTML = '<div class="ac-head">Suggestions — ↑ ↓ and Enter, or click</div>' + list.map((it, i) =>
    '<div class="ac-item' + (i === ac.active ? ' is-active' : '') + '" data-i="' + i + '" role="option">' +
    '<span>' + mark(it.label) + '</span>' + (it.sub ? '<small>' + esc(it.sub) + '</small>' : '') + '</div>').join('');
  pop.hidden = false;
  if (!placePop(pop, el, 260, 480)) acClose();
}

function acClose() {
  const pop = $('#acPop');
  if (pop) pop.hidden = true;
  ac.el = null; ac.list = []; ac.active = 0;
}

function acChoose(i) {
  const it = ac.list[i];
  const el = ac.el;
  const cfg = ac.cfg;
  acClose();
  if (!it || !el) return;
  if (cfg.pick) { cfg.pick(el, it); return; }
  if (el.isContentEditable) {
    el.textContent = it.label;
    const sel = window.getSelection();
    sel.selectAllChildren(el);
    sel.collapseToEnd();
  } else {
    el.value = it.label;
  }
  el.dispatchEvent(new Event('input', { bubbles: true }));
  el.dispatchEvent(new Event('change', { bubbles: true }));
  el.focus();
}

function bindAutocomplete() {
  const cfgFor = (el) => el && el.matches && AUTO.find((c) => el.matches(c.sel));
  document.addEventListener('input', (ev) => {
    const cfg = cfgFor(ev.target);
    if (!cfg) return;
    if (ev.inputType && !/^insert|^delete/.test(ev.inputType)) return;
    ac.active = 0;
    acShow(ev.target, cfg);
  });
  document.addEventListener('keydown', (ev) => {
    if (!ac.el || ev.target !== ac.el || acPop().hidden) return;
    if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
      ev.preventDefault();
      ac.active = (ac.active + (ev.key === 'ArrowDown' ? 1 : -1) + ac.list.length) % ac.list.length;
      acShow(ac.el, ac.cfg);
    } else if (ev.key === 'Enter') {
      ev.preventDefault();
      ev.stopPropagation();
      acChoose(ac.active);
    } else if (ev.key === 'Escape') {
      acClose();
    }
  }, true);
  acPop().addEventListener('mousedown', (ev) => {
    const it = ev.target.closest('.ac-item');
    if (!it) return;
    ev.preventDefault();
    acChoose(Number(it.dataset.i));
  });
  document.addEventListener('focusout', (ev) => { if (ev.target === ac.el) setTimeout(acClose, 120); });
  // Scrolling (or a phone keyboard opening) moves the list with its box
  // rather than closing it; it closes only once the box is off screen.
  const follow = (ev) => {
    const pop = acPop();
    if (!ac.el || pop.hidden || (ev && ev.target && pop.contains(ev.target))) return;
    if (!document.contains(ac.el) || !placePop(pop, ac.el, 260, 480)) acClose();
  };
  document.addEventListener('scroll', follow, true);
  window.addEventListener('resize', () => follow());
  if (window.visualViewport) window.visualViewport.addEventListener('resize', () => follow());
  // The browser's own remembered-values list would sit on top of ours.
  document.addEventListener('focusin', (ev) => { if (cfgFor(ev.target) && ev.target.tagName === 'INPUT') ev.target.autocomplete = 'off'; });
}

// ── phone numbers: no +91, no spaces ───────────────────────────────────────
//
// Every phone box tidies itself as you type or paste: "+91 94441 67776"
// becomes "9444167776". WhatsApp links add the 91 back on their own.

const PHONE_BOXES = '#f-phone, #nv-phone, #nv-cphone, #nv-gpay, input.phone, input.vc-phone, input.gpay';

function tidyPhoneBox(box) {
  const before = box.value;
  const after = Calc.cleanPhone(before);
  if (after === before) return false;
  // Keep the cursor after the same digit it was after.
  const at = box.selectionStart == null ? before.length : box.selectionStart;
  const digitsBefore = Calc.cleanPhone(before.slice(0, at)).length;
  box.value = after;
  try { box.setSelectionRange(digitsBefore, digitsBefore); } catch (_) {}
  return true;
}

function bindPhoneBoxes() {
  document.addEventListener('input', (ev) => {
    const t = ev.target;
    if (!t.matches || !t.matches(PHONE_BOXES)) return;
    // Capture phase: this runs before the box's own listeners, so they only
    // ever see the tidied number.
    tidyPhoneBox(t);
  }, true);
  document.addEventListener('focusout', (ev) => {
    const t = ev.target;
    if (t.matches && t.matches(PHONE_BOXES) && tidyPhoneBox(t)) {
      t.dispatchEvent(new Event('input', { bubbles: true }));
      t.dispatchEvent(new Event('change', { bubbles: true }));
    }
  });
}

// ── amounts with Indian commas ─────────────────────────────────────────────
//
// Money boxes are text boxes, so they can show 1,25,000. Whatever is typed is
// read with Calc.num (commas ignored); leaving the box tidies it into commas.

function bindMoneyBoxes() {
  document.addEventListener('focusout', (ev) => {
    const t = ev.target;
    if (!t.classList || !t.classList.contains('money')) return;
    const raw = t.value.trim();
    if (!raw) return;
    const n = Calc.num(raw);
    const tidy = n ? Calc.group(n) : '0';
    if (tidy !== raw) t.value = tidy;
  });
  // Only digits, commas, a point and a minus get into a money box.
  document.addEventListener('beforeinput', (ev) => {
    const t = ev.target;
    if (!t.classList || !t.classList.contains('money') || !ev.data) return;
    if (/[^\d.,\-₹\s]/.test(ev.data)) ev.preventDefault();
  });
}

// ── two columns ────────────────────────────────────────────────────────────
//
// On a wide screen the Jobs page shows the list beside the open job, and
// Payments shows the list beside "Receive a payment". The writing page keeps
// its own form-and-page layout. Remembered on this computer.

const LAYOUT_KEY = 'estimate-builder-layout';

function setLayout(two) {
  document.body.classList.toggle('two-col', two);
  $('#btnLayout .lay-txt').textContent = two ? '1 column' : '2 columns';
  $('#btnLayout').title = two ? 'Show one column' : 'Show two columns side by side';
  $('#btnLayout').classList.toggle('is-two', two);
  try { localStorage.setItem(LAYOUT_KEY, two ? 'two' : 'one'); } catch (_) {}
}

function bindLayout() {
  let saved = 'two';
  try { saved = localStorage.getItem(LAYOUT_KEY) || 'two'; } catch (_) {}
  setLayout(saved === 'two');
  $('#btnLayout').addEventListener('click', () => setLayout(!document.body.classList.contains('two-col')));
  document.addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-click]');
    if (b) $(b.dataset.click).click();
  });
}

// ── adjustable columns ─────────────────────────────────────────────────────
//
// Each divider sets one width (a CSS variable on its view) — the column to its
// left or to its right. Dragged widths are remembered on this computer;
// double-clicking a divider puts it back.

const SIZE_KEY = 'estimate-builder-sizes';

function loadSizes() {
  try { return JSON.parse(localStorage.getItem(SIZE_KEY) || '{}') || {}; } catch (_) { return {}; }
}

function storeSize(key, px) {
  const all = loadSizes();
  if (px == null) delete all[key];
  else all[key] = Math.round(px);
  try { localStorage.setItem(SIZE_KEY, JSON.stringify(all)); } catch (_) {}
}

function applySize(rz, px) {
  const host = rz.closest('.view');
  const name = '--w-' + rz.dataset.key;
  if (px == null) host.style.removeProperty(name);
  else host.style.setProperty(name, Math.round(px) + 'px');
  if (rz.dataset.key === 'editor') fitPreview();
}

function bindResizers() {
  const sizes = loadSizes();
  $$('.resizer').forEach((rz) => {
    if (sizes[rz.dataset.key]) applySize(rz, sizes[rz.dataset.key]);
    rz.addEventListener('pointerdown', (ev) => {
      if (ev.button !== 0) return;
      ev.preventDefault();
      rz.setPointerCapture(ev.pointerId);
      const box = rz.parentElement.getBoundingClientRect();
      const min = Number(rz.dataset.min) || 200;
      // Never squeeze the other side below 360px.
      const max = Math.min(Number(rz.dataset.max) || 2000, box.width - 360);
      document.body.classList.add('is-resizing');
      rz.classList.add('is-dragging');
      let last = null;
      const move = (e) => {
        const raw = rz.dataset.side === 'right' ? box.right - e.clientX : e.clientX - box.left;
        last = Math.max(min, Math.min(max, raw));
        applySize(rz, last);
      };
      const up = () => {
        rz.removeEventListener('pointermove', move);
        rz.removeEventListener('pointerup', up);
        rz.removeEventListener('pointercancel', up);
        document.body.classList.remove('is-resizing');
        rz.classList.remove('is-dragging');
        if (last != null) storeSize(rz.dataset.key, last);
      };
      rz.addEventListener('pointermove', move);
      rz.addEventListener('pointerup', up);
      rz.addEventListener('pointercancel', up);
    });
    rz.addEventListener('dblclick', () => {
      applySize(rz, null);
      storeSize(rz.dataset.key, null);
    });
  });
}

// ── WhatsApp Web, in a small window beside this one ───────────────────────
//
// WhatsApp Web refuses to be shown inside another page, so it opens as its own
// small window down the right-hand side of the screen. Files can be dragged
// into a chat there — from Downloads, Finder, or the browser's downloads list.

let waWin = null;

function openWhatsAppWeb() {
  if (waWin && !waWin.closed) { waWin.focus(); return; }
  const sw = screen.availWidth || 1440;
  const sh = screen.availHeight || 900;
  const w = Math.min(560, Math.round(sw * 0.4));
  const left = (screen.availLeft || 0) + sw - w;
  const top = screen.availTop || 0;
  waWin = window.open('https://web.whatsapp.com/', 'ceo-whatsapp',
    'popup=yes,width=' + w + ',height=' + sh + ',left=' + left + ',top=' + top);
  if (!waWin) {
    toast('The browser blocked the WhatsApp window — allow pop-ups for this site, then try again.', true);
    return;
  }
  toast('WhatsApp Web is open on the right — drag the Word file into a chat');
}

// ── tabs for what's open ───────────────────────────────────────────────────
//
// Like browser tabs: every document opened for writing, and every job opened,
// gets a tab under the top bar. Each document tab keeps its own unsaved work,
// so flipping between them loses nothing. A dot marks unsaved changes.

const WT_KEY = 'estimate-builder-tabs';
const WT_MAX = 10;
const wt = { tabs: [], editorKey: null };

const DOC_KIND = { estimate: 'Estimate', quotation: 'Quotation', invoice: 'Invoice', extras: 'Extras', quick: 'Quick invoice' };

function newDraftCtx(kind) {
  return { jobId: null, kind: kind || 'estimate', draftKey: 'd' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6) };
}

function isBlankDraft() {
  const e = state.estimate || {};
  return !(state.ctx && state.ctx.jobId) && !whoOf(e) && !(e.items || []).some((it) => String(it.desc || '').trim());
}

function docKey(ctx) {
  const c = ctx || {};
  return c.jobId ? 'doc:' + c.jobId + ':' + (c.kind || 'estimate') : 'draft:' + (c.draftKey || 'x');
}

function whoOf(e) {
  const s = String((e && (e.customerName || String(e.clientLines || '').split('\n')[0])) || '').split(',')[0].trim();
  return s.length > 22 ? s.slice(0, 21) + '…' : s;
}

function wtSave() {
  const data = { tabs: wt.tabs, editorKey: wt.editorKey };
  try { localStorage.setItem(WT_KEY, JSON.stringify(data)); return; } catch (_) {}
  // Storage full: keep the tabs, drop saved copies of documents that are on the server anyway.
  try {
    localStorage.setItem(WT_KEY, JSON.stringify({
      editorKey: wt.editorKey,
      tabs: wt.tabs.map((t) => (t.ctx && t.ctx.jobId && !wtDirty(t) ? Object.assign({}, t, { est: null }) : t)),
    }));
  } catch (_) {}
}

function wtLoad() {
  try {
    const d = JSON.parse(localStorage.getItem(WT_KEY) || 'null');
    if (d && Array.isArray(d.tabs)) { wt.tabs = d.tabs; wt.editorKey = d.editorKey || null; }
  } catch (_) {}
  // Tabs for jobs that have since been deleted go.
  const ids = new Set(state.saved.map((s) => s.id));
  wt.tabs = wt.tabs.filter((t) => (t.type === 'job' ? ids.has(t.jobId) : !(t.ctx && t.ctx.jobId) || ids.has(t.ctx.jobId)));
}

/** The document now in the editor, as text — to tell whether it has changed. */
function wtCurrent(t) {
  return t.key === docKey(state.ctx) ? JSON.stringify(state.estimate) : JSON.stringify(t.est);
}

function wtDirty(t) {
  return t.type === 'doc' && t.base != null && wtCurrent(t) !== t.base;
}

/** Put the editor's document away in its tab before something else is loaded. */
function wtStash() {
  const t = wt.tabs.find((x) => x.key === docKey(state.ctx));
  if (t) { t.est = JSON.parse(JSON.stringify(state.estimate)); t.ctx = JSON.parse(JSON.stringify(state.ctx)); }
  wt.editorKey = null;   // what comes next is a different document, not this one saved
}

function wtTrim() {
  while (wt.tabs.length > WT_MAX) {
    const shown = wtShownKey();
    const old = wt.tabs.filter((t) => t.key !== shown && t.key !== docKey(state.ctx) && !wtDirty(t))
      .sort((a, b) => (a.used || 0) - (b.used || 0))[0];
    if (!old) break;
    wt.tabs.splice(wt.tabs.indexOf(old), 1);
  }
}

/** Called whenever the editor shows a document (renderContext): give it a tab. */
function wtAdoptDoc() {
  if (!state.estimate || !state.ctx) return;
  if (!state.ctx.jobId && !state.ctx.draftKey) { state.ctx.draftKey = newDraftCtx().draftKey; saveCtx(); }
  const key = docKey(state.ctx);
  let t = wt.tabs.find((x) => x.key === key);
  // A draft just saved (or a quick invoice turned into its job): same tab, new name.
  if (!t && wt.editorKey && wt.editorKey.startsWith('draft:') && state.ctx.jobId) {
    t = wt.tabs.find((x) => x.key === wt.editorKey);
    if (t) t.key = key;
  }
  if (!t && isBlankDraft() && document.body.dataset.view !== 'editor') { wtRender(); return; }
  if (!t) {
    t = { type: 'doc', key, base: JSON.stringify(state.estimate) };
    wt.tabs.push(t);
  }
  t.ctx = JSON.parse(JSON.stringify(state.ctx));
  t.est = null;   // the editor holds it now
  t.label = whoOf(state.estimate) || (state.ctx.jobId ? 'Untitled' : 'New');
  t.sub = DOC_KIND[state.ctx.kind] || 'Document';
  t.used = Date.now();
  wt.editorKey = key;
  wtTrim();
  wtRender();
}

function wtMarkSaved() {
  const t = wt.tabs.find((x) => x.key === docKey(state.ctx));
  if (t) t.base = JSON.stringify(state.estimate);
  wtRender();
}

function wtAdoptJob(job) {
  const key = 'job:' + job.id;
  let t = wt.tabs.find((x) => x.key === key);
  if (!t) { t = { type: 'job', key, jobId: job.id }; wt.tabs.push(t); }
  t.label = whoOf(job) || 'Untitled';
  t.sub = 'Job';
  t.used = Date.now();
  wtTrim();
  wtRender();
}

/** Which tab is on screen right now, if any. */
function wtShownKey() {
  const v = document.body.dataset.view;
  if (v === 'editor') return docKey(state.ctx);
  if (v === 'jobs' && state.job && !$('#jobDetail').hidden) return 'job:' + state.job.id;
  return null;
}

let wtRenderTimer = 0;
function wtRender() {
  clearTimeout(wtRenderTimer);
  wtRenderTimer = setTimeout(wtDraw, 30);
}

function wtDraw() {
  const bar = $('#wtabs');
  if (!bar) return;
  bar.hidden = !wt.tabs.length;
  const shown = wtShownKey();
  bar.innerHTML = '<div class="wtabs-scroll">' + wt.tabs.map((t) =>
    '<div class="wtab wtab-' + t.type + (t.key === shown ? ' is-on' : '') + '" data-key="' + esc(t.key) + '" role="tab" ' +
      'aria-selected="' + (t.key === shown) + '" tabindex="0" title="' + esc(t.label + ' · ' + t.sub) + '">' +
      '<span class="wtab-ico" aria-hidden="true">' + (t.type === 'job' ? '▦' : '✎') + '</span>' +
      '<span class="wtab-txt"><b>' + esc(t.label) + '</b><small>' + esc(t.sub) + '</small></span>' +
      (wtDirty(t) ? '<i class="wtab-dirty" title="Not saved yet">●</i>' : '') +
      '<button type="button" class="wtab-x" title="Close this tab" aria-label="Close">✕</button></div>').join('') +
    '</div>' + (wt.tabs.length > 1 ? '<button type="button" class="wtab-closeall" title="Close every tab that has nothing unsaved">Close all</button>' : '');
  const on = bar.querySelector('.wtab.is-on');
  if (on) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  wtSave();
}

async function wtSwitch(t) {
  t.used = Date.now();
  if (t.type === 'job') {
    showView('jobs');
    await openJob(t.jobId);
    return;
  }
  if (t.key !== docKey(state.ctx)) {
    wtStash();
    if (t.est) {
      state.estimate = JSON.parse(JSON.stringify(t.est));
      state.ctx = JSON.parse(JSON.stringify(t.ctx));
      saveCtx();
      fillForm();
    } else if (t.ctx && t.ctx.jobId) {
      await editDoc(t.ctx.jobId, t.ctx.kind);
      return;
    }
  }
  showView('editor');
}

function wtClose(t) {
  if (wtDirty(t) && !confirm('“' + t.label + ' · ' + t.sub + '” has changes that are not saved. Close it anyway?')) return;
  const i = wt.tabs.indexOf(t);
  const shown = wtShownKey() === t.key;
  const inEditor = t.key === docKey(state.ctx);
  wt.tabs.splice(i, 1);
  if (inEditor) {
    // The editor moves on to the next document tab, or a fresh estimate.
    const next = wt.tabs.filter((x) => x.type === 'doc').sort((a, b) => (b.used || 0) - (a.used || 0))[0];
    wt.editorKey = null;
    if (next && next.est) {
      state.estimate = JSON.parse(JSON.stringify(next.est));
      state.ctx = JSON.parse(JSON.stringify(next.ctx));
    } else {
      state.estimate = Object.assign(JSON.parse(JSON.stringify(state.blank)), { items: [blankItem(true)] });
      state.ctx = newDraftCtx('estimate');
      if (next && next.ctx && next.ctx.jobId) { saveCtx(); editDoc(next.ctx.jobId, next.ctx.kind).catch(() => {}); return; }
      // A fresh blank needs no tab until it's used.
    }
    saveCtx();
    fillForm();
    if (!next && !(state.estimate.items || []).some((it) => it.desc)) {
      const blank = wt.tabs.find((x) => x.key === docKey(state.ctx));
      if (blank) wt.tabs.splice(wt.tabs.indexOf(blank), 1);
      if (shown) showView('jobs');
    }
  } else if (shown && t.type === 'job') {
    showBoard();
  }
  wtRender();
}

function bindTabs() {
  const bar = $('#wtabs');
  bar.addEventListener('click', (ev) => {
    if (ev.target.closest('.wtab-closeall')) {
      wt.tabs.filter((t) => !wtDirty(t)).forEach((t) => wtClose(t));
      return;
    }
    const el = ev.target.closest('.wtab');
    if (!el) return;
    const t = wt.tabs.find((x) => x.key === el.dataset.key);
    if (!t) return;
    if (ev.target.closest('.wtab-x')) { wtClose(t); return; }
    wtSwitch(t).catch((err) => toast(err.message, true));
  });
  // Middle-click closes, as in a browser.
  bar.addEventListener('auxclick', (ev) => {
    const el = ev.button === 1 && ev.target.closest('.wtab');
    const t = el && wt.tabs.find((x) => x.key === el.dataset.key);
    if (t) { ev.preventDefault(); wtClose(t); }
  });
  bar.addEventListener('keydown', (ev) => {
    if (ev.key !== 'Enter' && ev.key !== ' ') return;
    const el = ev.target.closest('.wtab');
    if (el) { ev.preventDefault(); el.click(); }
  });
  // Typing in the editor: keep the "unsaved" dot honest, without redrawing on every key.
  let t = 0;
  $('#view-editor').addEventListener('input', () => { clearTimeout(t); t = setTimeout(wtAdoptDoc, 500); });
  window.addEventListener('beforeunload', () => { wtStash(); wt.editorKey = docKey(state.ctx); wtSave(); });
}

// ── page tabs in the preview ───────────────────────────────────────────────
//
// With more than one page, small tabs above the preview show one page at a
// time ("All" shows them all). Printing always prints every page.

function renderPageTabs(count) {
  const box = $('#pageTabs');
  if (!box) return;
  if (state.previewPage != null && state.previewPage >= count) state.previewPage = null;
  if (count < 2) { box.innerHTML = ''; box.hidden = true; state.previewPage = null; }
  else {
    box.hidden = false;
    const p = state.previewPage;
    box.innerHTML = '<button type="button" data-p="all" class="' + (p == null ? 'is-on' : '') + '">All</button>' +
      Array.from({ length: count }, (_, n) =>
        '<button type="button" data-p="' + n + '" class="' + (p === n ? 'is-on' : '') + '" title="Show page ' + (n + 1) + ' only">' +
        'Page ' + (n + 1) + '</button>').join('');
  }
  $$('#page .page').forEach((el) => {
    el.classList.toggle('is-off', state.previewPage != null && Number(el.dataset.page) !== state.previewPage);
  });
}

function bindPageTabs() {
  $('#pageTabs').addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-p]');
    if (!b) return;
    state.previewPage = b.dataset.p === 'all' ? null : Number(b.dataset.p);
    renderPageTabs($$('#page .page').length);
    $('.preview-scroll').scrollTop = 0;
    fitPreview();
  });
}

// ── pictures of the numbers ────────────────────────────────────────────────
//
// Small, plain visuals so a glance answers the usual questions: what needs
// doing, how much is paid, what's booked. Every bar has its figures written
// beside it — colour is never the only way to read it.

const VIZ = {
  paid: '#2e9a5a', due: '#c77d00', cost: '#8592a0',
  toBook: '#c77d00', booked: '#3b6fd0', delivered: '#2e9a5a', cancelled: '#b8c1cb',
};

/** "₹ 1.2L" — short Indian money for tiles and labels. */
function shortInr(n) {
  const v = Math.round(Number(n) || 0);
  const a = Math.abs(v);
  if (a >= 1e7) return '₹ ' + (v / 1e7).toFixed(a >= 1e8 ? 0 : 1).replace(/\.0$/, '') + ' Cr';
  if (a >= 1e5) return '₹ ' + (v / 1e5).toFixed(a >= 1e6 ? 0 : 1).replace(/\.0$/, '') + ' L';
  return '₹ ' + Calc.inr(v).replace(/\.00$/, '');
}

/** A meter: how much of a whole is done. */
function meter(part, whole, opts) {
  const o = opts || {};
  const pct = whole > 0 ? Math.max(0, Math.min(100, (part / whole) * 100)) : 0;
  const full = whole > 0 && part >= whole - 0.005;
  return '<div class="meter' + (full ? ' is-full' : '') + (o.thin ? ' thin' : '') + '" role="img" aria-label="' +
    esc((o.label || 'Done') + ': ' + Calc.inr(part) + ' of ' + Calc.inr(whole) + ' (' + Math.round(pct) + '%)') + '">' +
    '<i style="width:' + pct.toFixed(1) + '%"></i></div>';
}

/** One whole split into parts: [{ label, value, color }] — blocks, with a legend of names and figures. */
function segBar(parts, opts) {
  const o = opts || {};
  const total = parts.reduce((s, p) => s + Math.max(0, p.value), 0);
  if (!(total > 0)) return '';
  const shown = parts.filter((p) => p.value > 0);
  return '<div class="seg' + (o.tall ? ' tall' : '') + '" role="img" aria-label="' +
      esc(shown.map((p) => p.label + ' ' + (o.fmt ? o.fmt(p.value) : p.value)).join(', ')) + '">' +
      shown.map((p) => {
        const pct = (p.value / total) * 100;
        return '<i style="flex:' + p.value + ';background:' + p.color + '" title="' +
          esc(p.label + ': ' + (o.fmt ? o.fmt(p.value) : p.value) + ' (' + Math.round(pct) + '%)') + '">' +
          (o.tall && pct >= 14 ? '<em>' + Math.round(pct) + '%</em>' : '') + '</i>';
      }).join('') + '</div>' +
    (o.legend === false ? '' : '<ul class="seg-legend">' + parts.map((p) =>
      '<li class="' + (p.value > 0 ? '' : 'is-zero') + '"><span class="sw" style="background:' + p.color + '"></span>' +
      esc(p.label) + ' <b>' + (o.fmt ? o.fmt(p.value) : p.value) + '</b></li>').join('') + '</ul>');
}

// ── the Jobs overview: five tiles that also filter the board ──────────────

const KPI_FILTERS = {
  attention: (s) => Jobs.signal(s, todayIso()).level === 'red',
  week: (s) => {
    const d = s.schedule && s.schedule.date;
    if (!d) return false;
    const n = Jobs.daysBetween(todayIso(), d);
    return n >= 0 && n <= 7;
  },
  waiting: (s) => s.column === 'quotation',
  collect: (s) => s.confirmed && s.balance > 0,
  vendors: (s) => s.vendorDue > 0,
};

function renderKpis() {
  const host = $('#jobKpis');
  if (!host) return;
  const all = state.saved;
  if (!all.length) { host.innerHTML = ''; return; }
  const of = (k) => all.filter(KPI_FILTERS[k]);
  const sum = (list, f) => list.reduce((a, s) => a + (Number(s[f]) || 0), 0);
  const att = of('attention');
  const week = of('week');
  const wait = of('waiting');
  const coll = of('collect');
  const ven = of('vendors');
  const tile = (key, tone, icon, value, label, hint) =>
    '<button type="button" class="kpi kpi-' + tone + (state.jobFilter === key ? ' is-on' : '') + '" data-kpi="' + key + '"' +
      ' aria-pressed="' + (state.jobFilter === key) + '" title="Show only these jobs">' +
      '<span class="kpi-ico" aria-hidden="true">' + icon + '</span>' +
      '<span class="kpi-val">' + value + '</span><span class="kpi-lbl">' + label + '</span>' +
      '<span class="kpi-hint">' + hint + '</span></button>';
  const jobs = (n) => n + ' job' + (n === 1 ? '' : 's');
  host.innerHTML =
    tile('attention', att.length ? 'red' : 'calm', '!', att.length, 'Need attention', att.length ? 'Look at these first' : 'Nothing urgent') +
    tile('week', 'blue', '◷', week.length, 'Events this week', 'Next 7 days') +
    tile('waiting', 'amber', '…', wait.length, 'Waiting for yes', 'Quotations sent') +
    tile('collect', coll.length ? 'amber' : 'calm', '₹', shortInr(sum(coll, 'balance')), 'To collect', jobs(coll.length)) +
    tile('vendors', ven.length ? 'slate' : 'calm', '↗', shortInr(sum(ven, 'vendorDue')), 'To pay vendors', jobs(ven.length)) +
    (state.jobFilter ? '<button type="button" class="kpi-clear" data-kpi="">✕ Show all jobs</button>' : '');
}

/** The six steps of a job, as dots: done, now, still to come. */
function stepDots(s) {
  const labels = Jobs.STEPS.map((x) => x.label);
  const done = s.steps || [];
  const nowAt = done.indexOf(false);
  return '<span class="dots" title="' + esc(labels.map((l, i) => (done[i] ? '✓ ' : (i === nowAt ? '→ ' : '· ')) + l).join('\n')) + '">' +
    labels.map((l, i) => '<i class="' + (done[i] ? 'd' : i === nowAt ? 'n' : '') + '"></i>').join('') + '</span>';
}

/** On a job card: how much of the bill is paid. */
function cardMoney(s) {
  if (!s.confirmed || !(s.grand > 0)) return '';
  return '<div class="card-pay">' + meter(s.paid, s.grand, { thin: true, label: 'Received' }) +
    '<small>' + (s.balance <= 0 ? '<b class="ok">Paid in full</b>'
      : shortInr(s.paid) + ' of ' + shortInr(s.grand) + ' received') + '</small></div>';
}

// ── one job, at a glance ───────────────────────────────────────────────────

function jobGlance(job, pay, ledger, m) {
  if (!Jobs.isConfirmed(job)) return '';
  const owed = ledger.reduce((a, l) => a + l.owed, 0);
  const vpaid = ledger.reduce((a, l) => a + Math.min(l.paid, l.owed), 0);
  const chk = job.checklist || [];
  const count = (f) => chk.filter(f).length;
  const toBook = count((r) => r.status === 'Pending');
  const booked = count((r) => r.status === 'Booked' || r.status === 'Confirmed');
  const delivered = count((r) => r.status === 'Delivered');
  const cancelled = count((r) => r.status === 'Cancelled');
  const box = (title, body, go) => '<div class="glance-box" data-goto="' + go + '"><h5>' + title + '</h5>' + body + '</div>';
  let html = '<div class="glance">';
  html += box('Customer payment',
    '<div class="glance-fig"><b>' + shortInr(pay.paid) + '</b> of ' + shortInr(pay.grand) + '</div>' +
    meter(pay.paid, pay.grand, { label: 'Received from the customer' }) +
    '<p>' + (pay.balance > 0 ? '<span class="due">' + shortInr(pay.balance) + ' still to come</span>' : '<span class="ok">✓ Paid in full</span>') + '</p>',
    'received');
  html += box('Vendors',
    owed > 0
      ? '<div class="glance-fig"><b>' + shortInr(vpaid) + '</b> of ' + shortInr(owed) + ' paid</div>' +
        meter(vpaid, owed, { label: 'Paid to vendors' }) +
        '<p>' + (owed - vpaid > 0 ? '<span class="due">' + shortInr(owed - vpaid) + ' to pay</span>' : '<span class="ok">✓ All settled</span>') + '</p>'
      : '<p class="glance-empty">No vendor costs entered yet</p>',
    'vendors');
  html += box('Bookings',
    chk.length
      ? segBar([
        { label: 'To book', value: toBook, color: VIZ.toBook },
        { label: 'Booked', value: booked, color: VIZ.booked },
        { label: 'Delivered', value: delivered, color: VIZ.delivered },
        { label: 'Cancelled', value: cancelled, color: VIZ.cancelled },
      ])
      : '<p class="glance-empty">Booking list not made yet</p>',
    'confirmed');
  if (m.sell > 0 && m.cost > 0) {
    html += box('What we keep',
      '<div class="glance-fig"><b class="' + (m.margin < 0 ? 'due' : 'ok') + '">' + shortInr(m.margin) + '</b> margin</div>' +
      (m.margin >= 0
        ? segBar([
          { label: 'Vendors', value: m.cost, color: VIZ.cost },
          { label: 'Ours', value: m.margin, color: VIZ.paid },
        ], { fmt: shortInr })
        : '<p class="due">Vendors cost more than we charge</p>'),
      'confirmed');
  }
  return html + '</div>';
}

/** Above the booking list: how far along the bookings are. */
function bookingBar(job) {
  const chk = job.checklist || [];
  if (!chk.length) return '';
  const count = (f) => chk.filter(f).length;
  return '<div class="booking-bar">' + segBar([
    { label: 'To book', value: count((r) => r.status === 'Pending'), color: VIZ.toBook },
    { label: 'Booked', value: count((r) => r.status === 'Booked' || r.status === 'Confirmed'), color: VIZ.booked },
    { label: 'Delivered', value: count((r) => r.status === 'Delivered'), color: VIZ.delivered },
    { label: 'Cancelled', value: count((r) => r.status === 'Cancelled'), color: VIZ.cancelled },
  ]) + '</div>';
}

// ── celebrations ───────────────────────────────────────────────────────────
//
// When a job reaches a milestone — a new estimate, a quotation, the customer's
// yes, the invoice, paid in full, the job complete — a short card and a burst
// of confetti. Spotted by comparing each job's steps with what was last seen,
// so it works whichever button (or page) moved it on. Can be switched off.

const CELE_KEY = 'estimate-builder-celebrate';
const cele = { seen: null, timer: 0 };

const MILESTONES = {
  estimate: { icon: '📝', title: 'Estimate saved!', text: 'A great start. Turn it into a quotation when the customer is ready.', burst: 60 },
  quotation: { icon: '📨', title: 'Quotation ready!', text: 'Send it across — fingers crossed for a yes.', burst: 90 },
  confirmed: { icon: '🤝', title: 'Work confirmed!', text: 'The customer said yes. The date is on the calendar — time to book vendors.', burst: 160 },
  invoice: { icon: '🧾', title: 'Invoice raised!', text: 'Nearly there. Now to collect the payment.', burst: 110 },
  received: { icon: '💰', title: 'Paid in full!', text: 'Every rupee is in. Well done!', burst: 180 },
  done: { icon: '🏆', title: 'Job complete!', text: 'Paid in full and every vendor settled. Brilliant work!', burst: 240 },
};
const MILESTONE_ORDER = ['estimate', 'quotation', 'confirmed', 'invoice', 'received', 'done'];

function celebrationsOn() {
  try { return localStorage.getItem(CELE_KEY) !== 'off'; } catch (_) { return true; }
}

/** What a job has reached, from its six step flags (+ whether it's all done). */
function reachedOf(steps, column) {
  const s = steps || [];
  return { estimate: true, quotation: !!s[1], confirmed: !!s[2], invoice: !!s[3], received: !!s[4], done: column === 'done' };
}

/**
 * Compare jobs with what was last seen; celebrate the biggest new milestone.
 * The very first look only takes note — nothing is celebrated on opening the app.
 */
function noteMilestones(list) {
  const first = !cele.seen;
  if (first) cele.seen = {};
  let best = null;
  let who = '';
  for (const j of list) {
    const now = reachedOf(j.steps, j.column);
    const was = cele.seen[j.id];
    cele.seen[j.id] = now;
    if (first) continue;
    const fresh = MILESTONE_ORDER.filter((k) => now[k] && !(was && was[k]));
    if (!fresh.length) continue;
    const top = fresh[fresh.length - 1];
    if (!best || MILESTONE_ORDER.indexOf(top) > MILESTONE_ORDER.indexOf(best)) { best = top; who = j.client || ''; }
  }
  if (best) celebrate(best, who);
}

/** The same check for the job open on screen, from its full record. */
function noteJobMilestone(job) {
  if (!job || !cele.seen) return;
  const st = Jobs.steps(job, state.vendors);
  noteMilestones([{ id: job.id, steps: st.list.map((x) => x.done), column: st.column, client: job.customerName }]);
}

function celebrate(key, who) {
  const m = MILESTONES[key];
  if (!m || !celebrationsOn()) return;
  const host = $('#celebrate');
  host.innerHTML = '<div class="cele-card" role="status" aria-live="polite">' +
    '<div class="cele-icon" aria-hidden="true">' + m.icon + '</div>' +
    '<h3>' + esc(m.title) + '</h3>' +
    (who ? '<p class="cele-who">' + esc(who) + '</p>' : '') +
    '<p>' + esc(m.text) + '</p>' +
    '<div class="cele-actions"><button type="button" class="btn btn-primary cele-ok">Thanks!</button>' +
    '<button type="button" class="linkish cele-off">Turn off celebrations</button></div></div>';
  host.hidden = false;
  host.classList.remove('is-out');
  clearTimeout(cele.timer);
  cele.timer = setTimeout(closeCelebration, key === 'done' || key === 'received' ? 6000 : 4500);
  const calm = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  if (!calm) confetti(m.burst);
}

function closeCelebration() {
  const host = $('#celebrate');
  if (!host || host.hidden) return;
  host.classList.add('is-out');
  setTimeout(() => { host.hidden = true; host.classList.remove('is-out'); }, 260);
}

/** A burst of confetti from both sides, falling under gravity. No libraries. */
function confetti(count) {
  const cv = document.createElement('canvas');
  cv.className = 'confetti';
  const dpr = Math.min(2, window.devicePixelRatio || 1);
  const W = window.innerWidth;
  const H = window.innerHeight;
  cv.width = W * dpr;
  cv.height = H * dpr;
  document.body.appendChild(cv);
  const ctx = cv.getContext('2d');
  ctx.scale(dpr, dpr);
  const colors = ['#0c6b8a', '#2e9a5a', '#c77d00', '#3b6fd0', '#c00000', '#e0a33a', '#7a5bd0'];
  const bits = [];
  for (let i = 0; i < count; i++) {
    const left = i % 2 === 0;
    bits.push({
      x: left ? -10 : W + 10,
      y: H * (0.35 + Math.random() * 0.35),
      vx: (left ? 1 : -1) * (5 + Math.random() * 9),
      vy: -(9 + Math.random() * 11),
      w: 6 + Math.random() * 6,
      h: 9 + Math.random() * 8,
      r: Math.random() * Math.PI,
      vr: (Math.random() - 0.5) * 0.35,
      c: colors[i % colors.length],
      round: Math.random() < 0.3,
    });
  }
  const start = performance.now();
  const life = 3200;
  const tick = (now) => {
    const t = now - start;
    ctx.clearRect(0, 0, W, H);
    ctx.globalAlpha = t > life - 700 ? Math.max(0, (life - t) / 700) : 1;
    for (const b of bits) {
      b.vy += 0.38;            // gravity
      b.vx *= 0.985;           // air
      b.vy = Math.min(b.vy, 7);
      b.x += b.vx;
      b.y += b.vy;
      b.r += b.vr;
      ctx.save();
      ctx.translate(b.x, b.y);
      ctx.rotate(b.r);
      ctx.fillStyle = b.c;
      if (b.round) { ctx.beginPath(); ctx.arc(0, 0, b.w / 2, 0, Math.PI * 2); ctx.fill(); }
      else ctx.fillRect(-b.w / 2, -b.h / 2, b.w, b.h * Math.abs(Math.cos(b.r * 2)) + 2);
      ctx.restore();
    }
    if (t < life) requestAnimationFrame(tick);
    else cv.remove();
  };
  requestAnimationFrame(tick);
}

function bindCelebrations() {
  const host = $('#celebrate');
  host.addEventListener('click', (ev) => {
    if (ev.target.closest('.cele-off')) {
      try { localStorage.setItem(CELE_KEY, 'off'); } catch (_) {}
      closeCelebration();
      toast('Celebrations turned off — switch them back on from the Backup page.');
      return;
    }
    if (ev.target.closest('.cele-ok') || ev.target === host) closeCelebration();
  });
  document.addEventListener('keydown', (ev) => { if (ev.key === 'Escape') closeCelebration(); });
  const tog = $('#celeToggle');
  if (tog) {
    tog.checked = celebrationsOn();
    tog.addEventListener('change', () => {
      try { localStorage.setItem(CELE_KEY, tog.checked ? 'on' : 'off'); } catch (_) {}
      if (tog.checked) celebrate('done', 'This is what it looks like');
    });
  }
}

// ── bill numbers ───────────────────────────────────────────────────────────
//
// A new document gets the next number (from 1706 up), worked out from every
// job saved so far and any new document still open in a tab — so two new
// documents never start with the same number. The box stays editable.

function nextRef() {
  const refs = state.saved.map((s) => s.refNo);
  for (const t of wt.tabs) if (t.type === 'doc' && t.est && !(t.ctx && t.ctx.jobId)) refs.push(t.est.refNo);
  if (state.estimate && !(state.ctx && state.ctx.jobId)) refs.push(state.estimate.refNo);
  return Jobs.billRef(Jobs.nextBillNumber(refs));
}

// ── quick invoice ──────────────────────────────────────────────────────────

function startQuickInvoice() {
  wtStash();
  const ref = nextRef();
  state.estimate = JSON.parse(JSON.stringify(state.blank));
  state.estimate.refNo = ref;
  state.estimate.title = 'INVOICE';
  state.estimate.items = [blankItem(true)];
  state.ctx = newDraftCtx('quick');
  saveCtx();
  fillForm();
  showView('editor');
  toast('Quick invoice — fill it in and press Save');
}

/** Under the invoice: the separate bill for extras asked for at the event. */
function extrasBlock(job) {
  if (!job.extras) {
    return '<div class="extras-box"><div class="step-actions">' +
      '<button type="button" class="btn btn-extra" data-act="make-extras">+ Add extras requested</button>' +
      '<span class="step-note inline">A second bill, same client and event, for anything added on the day.</span></div></div>';
  }
  const n = (job.extras.items || []).filter((it) => String(it.desc || '').trim()).length;
  return '<div class="extras-box has"><h5 class="sub-h">Extras bill <small>' +
      (n ? n + ' item' + (n > 1 ? 's' : '') : 'no items yet — open it to add them') + '</small></h5>' +
    docButtons('extras', job.extras) +
    '<p class="step-note"><button type="button" class="linkish danger-link" data-act="del-extras">Remove the extras bill</button></p></div>';
}

function docButtons(kind, doc) {
  return '<div class="step-actions">' +
    '<button type="button" class="btn" data-act="edit" data-kind="' + kind + '">Open &amp; edit</button>' +
    '<button type="button" class="btn" data-act="download" data-kind="' + kind + '">Download Word file</button>' +
    '<button type="button" class="btn btn-wa" data-act="wa-doc" data-kind="' + kind + '">WhatsApp</button>' +
    '<span class="step-figure">' + esc([doc.title, doc.date].filter(Boolean).join(' · ')) +
      ' · <b>₹ ' + Calc.inr(Calc.totals(doc).grand) + '</b></span></div>';
}

function payForm(prefix, amount, who, whoLabel) {
  const opts = (arr) => arr.map((x) => '<option>' + esc(x) + '</option>').join('');
  return '<div class="mini-form" data-form="' + prefix + '">' +
    '<label>Date<input type="date" class="f-date" value="' + new Date().toISOString().slice(0, 10) + '"></label>' +
    '<label>Amount ₹<input type="text" inputmode="decimal" autocomplete="off" class="f-amount money" value="' + Calc.group(amount > 0 ? amount : 0) + '"></label>' +
    '<label>Paid by<select class="f-method">' + opts(state.methods) + '</select></label>' +
    '<label>' + whoLabel + '<select class="f-who">' + opts(state.receivers) + '</select></label>' +
    '<label class="grow">Note<input class="f-note" placeholder="Optional"></label>' +
    '<button type="button" class="btn btn-primary" data-act="' + prefix + '"' +
      (who ? ' data-vendor="' + esc(who) + '"' : '') + '>Record</button></div>';
}

/** The "what to do now" banner at the top of a job. */
function nextBanner(job, st) {
  const N = {
    quotation: ['This is an estimate. When the customer is ready, turn it into a quotation.',
      '<button type="button" class="btn btn-primary btn-lg" data-act="make-quotation">Make quotation →</button>'],
    confirmed: ['The quotation is with the customer. When they say yes, confirm the work — that books the date and the vendors.',
      '<button type="button" class="btn btn-primary btn-lg" data-goto="confirmed">Confirm the work ↓</button>'],
    invoice: ['The work is confirmed. Raise the invoice when it is time to bill.',
      '<button type="button" class="btn btn-primary btn-lg" data-act="make-invoice">Make invoice →</button>'],
    received: ['Invoice raised. Record the customer’s payments as they come in.',
      '<button type="button" class="btn btn-primary btn-lg" data-goto="received">Record a payment ↓</button>'],
    vendors: ['The customer has paid. Settle what the vendors are owed.',
      '<button type="button" class="btn btn-primary btn-lg" data-goto="vendors">Pay vendors ↓</button>'],
    done: ['Everything is done for this job: paid in full and vendors settled.', ''],
  };
  const n = N[st.current] || N.done;
  return '<div class="next-banner' + (st.complete ? ' is-done' : '') + '"><div><small>' +
    (st.complete ? 'Completed' : 'What to do now') + '</small><p>' + esc(n[0]) + '</p></div>' + n[1] + '</div>';
}

function renderJob() {
  const host = $('#jobDetail');
  const job = state.job;
  if (!job) return;
  // Keep open whatever finished steps were open, across a refresh of the same job.
  const wasOpen = host.dataset.job === job.id
    ? new Set($$('#jobDetail details[open]').map((d) => d.dataset.step)) : new Set();
  host.dataset.job = job.id;
  state.jobDirty = false;
  hideSaveBar();
  noteJobMilestone(job);
  const st = Jobs.steps(job, state.vendors);
  const isDone = (k) => st.list.find((x) => x.key === k).done;
  const cur = st.current;
  const confirmed = Jobs.isConfirmed(job);
  const pay = Jobs.paymentSummary(job);
  const ledger = Jobs.vendorLedger(job, state.vendors);
  const m = Jobs.margin(job);

  const colNow = st.column;
  const stageOpts = COL_ORDER.filter((k) => k !== 'done' || colNow === 'done').map((k) =>
    '<option value="' + k + '"' + (k === colNow ? ' selected' : '') + '>' + esc(COL_LABEL[k]) + '</option>').join('');
  let html = '<div class="job-top"><button type="button" class="btn back-btn" data-act="back">← All jobs</button>' +
    '<label class="move-stage">Stage <select id="jobMove">' + stageOpts + '</select></label>' +
    '<button type="button" class="btn btn-sm danger-text" data-act="delete-job">Delete job</button></div>' +
    '<div class="job-head"><h3>' + esc(job.customerName || 'Untitled job') + '</h3>' +
    '<p>' + esc([job.eventName, job.eventDate, job.refNo].filter(Boolean).join(' · ')) + '</p></div>';

  html += '<ol class="stepper">' + st.list.map((s, i) =>
    '<li class="' + (s.done ? 'done' : '') + (s.key === cur ? ' now' : '') + '" data-goto="' + s.key + '">' +
    '<span>' + (s.done ? '✓' : i + 1) + '</span>' + esc(s.label) + '</li>').join('') + '</ol>';
  html += nextBanner(job, st);
  html += jobGlance(job, pay, ledger, m);

  // 1. Estimate
  html += stepSection('estimate', 1, 'Estimate', true, false,
    '<p class="step-note">The first price you worked out. Not yet a commitment.</p>' + docButtons('estimate', job));

  // 2. Quotation
  html += stepSection('quotation', 2, 'Quotation', isDone('quotation'), cur === 'quotation', job.quotation
    ? docButtons('quotation', job.quotation) +
      '<p class="step-note">Send this to the customer. Changing it doesn’t change the estimate. ' +
      '<button type="button" class="linkish" data-act="make-quotation" data-replace="1">Copy the estimate again</button></p>'
    : '<p class="step-note">Copies the estimate into a quotation you can adjust and send. The estimate stays as it was.</p>' +
      '<div class="step-actions"><button type="button" class="btn btn-primary" data-act="make-quotation">Make quotation →</button></div>');

  // 3. Work confirmed — the date, the venue, and the vendors to book
  const sc = job.schedule || {};
  const guess = sc.date || Jobs.guessDate(job.eventDate);
  // Some estimates use the "Payment" slot as "Venue:" — take it from there.
  const labels = (job.layout && job.layout.labels) || {};
  const venueGuess = sc.venue || (/venue/i.test(labels.payment || '') ? (job.payment || '') : '');
  const schedForm = '<div class="mini-form sched">' +
      '<label>Event date<input type="date" class="s-date" value="' + esc(guess) + '"></label>' +
      '<label>Until <span class="opt">if more than a day</span><input type="date" class="s-end" value="' + esc(sc.endDate || '') + '"></label>' +
      '<label>Setup time<input type="time" class="s-start" value="' + esc(sc.start || '') + '"></label>' +
      '<label>Removal time<input type="time" class="s-finish" value="' + esc(sc.end || '') + '"></label>' +
      '<label class="grow">Venue<input class="s-venue" value="' + esc(venueGuess) + '" placeholder="Where"></label>' +
    '</div>' +
    (!sc.date && guess && job.eventDate ? '<p class="step-note">Date read from “' + esc(job.eventDate) + '” — please check it.</p>' : '');
  let conf;
  if (!job.quotation) {
    conf = lockedNote('First make the quotation and send it. The customer confirms a quotation.');
  } else if (!confirmed) {
    conf = '<p class="step-note">When the customer agrees to the quotation, confirm it here. ' +
      'The date goes on the calendar and a list of what to book from vendors is made.</p>' + schedForm +
      '<div class="step-actions"><button type="button" class="btn btn-primary btn-lg" data-act="confirm">' +
      'Customer has confirmed ✓</button></div>';
  } else {
    const when = job.confirmed && job.confirmed.at ? new Date(job.confirmed.at).toLocaleDateString('en-IN',
      { day: 'numeric', month: 'short', year: 'numeric' }) : '';
    conf = '<p class="step-ok">Confirmed' + (when ? ' on ' + esc(when) : '') + '.' +
      (job.invoice ? '' : ' <button type="button" class="linkish" data-act="unconfirm">Undo</button>') + '</p>' +
      '<h5 class="sub-h">Date &amp; venue</h5>' + schedForm +
      '<div class="step-actions">' +
      (sc.date ? '<button type="button" class="btn" data-act="show-calendar">See it on the calendar</button>' : '') + '</div>';
    conf += '<h5 class="sub-h">What to book</h5>';
    if (!job.checklist || !job.checklist.length) {
      conf += '<p class="step-note">Lists every line of the quotation as something to book, with the vendor and cost ' +
        'filled in from Inventory where the item is linked to one.</p>' +
        '<div class="step-actions"><button type="button" class="btn btn-primary" data-act="make-checklist">Make the booking list</button></div>';
    } else {
      const statusOpts = (v) => Jobs.CHECK_STATUS.map((x) => '<option' + (x === v ? ' selected' : '') + '>' + x + '</option>').join('');
      conf += bookingBar(job) + bulkBar() + '<div class="chk-table"><div class="chk-head"><span><label class="tick-all">' +
        '<input type="checkbox" class="bulk-all" title="Tick every line"> Item</label></span><span>Qty</span><span>We charge</span>' +
        '<span>Vendor</span><span>Vendor cost</span><span>Status</span><span>Note</span></div>' +
        job.checklist.map((r, i) => '<div class="chk-row status-' + esc(String(r.status).toLowerCase()) + '" data-i="' + i + '">' +
          '<span class="chk-desc" title="' + esc(r.desc) + '"><input type="checkbox" class="bulk-tick" title="Tick to set a vendor for several lines at once"> ' + (r.extra ? '<i class="tag-extra">Extra</i> ' : '') +
            esc(r.desc.split('\n')[0]) + '</span>' +
          '<span class="num">' + esc(r.unit || (r.qty || '')) + '</span>' +
          '<span class="num">' + (r.sell ? Calc.inr(r.sell) : '') + '</span>' +
          vendorPicker('c-vendor', r.vendorId) +
          '<label class="chk-cell"><span class="m-only">Vendor cost</span>' +
            '<input class="c-cost num money" type="text" inputmode="decimal" autocomplete="off" value="' + Calc.group(r.cost) + '" placeholder="0"></label>' +
          '<label class="chk-cell"><span class="m-only">Status</span><select class="c-status">' + statusOpts(r.status) + '</select></label>' +
          '<label class="chk-cell chk-note"><span class="m-only">Note</span>' +
            '<input class="c-note" value="' + esc(r.note || '') + '" placeholder="—"></label>' +
          '</div>').join('') + '</div>' +
        '<div class="chk-foot"><span>We charge <b>' + Calc.inr(m.sell) + '</b></span>' +
        '<span>Vendors cost <b>' + Calc.inr(m.cost) + '</b></span>' +
        '<span>Margin <b class="' + (m.margin < 0 ? 'neg' : 'pos') + '">' + Calc.inr(m.margin) + '</b></span>' +
        (function () {
          const nc = job.checklist.filter(Jobs.isCancelled).length;
          return nc ? '<span class="chk-cancelled-n">' + nc + ' cancelled — not counted</span>' : '';
        })() + '</div>' +
        '<div class="step-actions"><span class="step-note inline">Press <b>Save changes</b> (below) to keep what you change here.</span>' +
        '<button type="button" class="btn" data-act="make-checklist">Refresh from quotation</button>' +
        '<button type="button" class="btn" data-act="print-checklist">Print</button></div>';
      if (ledger.length) {
        conf += '<div class="vendor-brief"><h5>Send each vendor their booking</h5>' + ledger.map((l) =>
          '<div class="vb-row"><b>' + esc(l.vendor ? l.vendor.name : '(removed vendor)') + '</b>' +
          '<span>' + l.lines.length + ' item' + (l.lines.length > 1 ? 's' : '') + ' · ' + Calc.inr(l.owed) + '</span>' +
          '<button type="button" class="btn btn-sm btn-wa" data-act="brief-vendor" data-vendor="' + esc(l.vendorId) + '"' +
            (l.vendor && vendorPhone(l.vendor) ? '' : ' disabled title="No phone number for this vendor"') +
            '>WhatsApp booking</button></div>').join('') + '</div>';
      }
    }
  }
  html += stepSection('confirmed', 3, 'Work confirmed', isDone('confirmed'), cur === 'confirmed', conf, !job.quotation);

  // 4. Invoice
  html += stepSection('invoice', 4, 'Invoice', isDone('invoice'), cur === 'invoice', !confirmed
    ? lockedNote('An invoice is raised only for confirmed work.')
    : job.invoice
      ? docButtons('invoice', job.invoice) +
        '<p class="step-note"><button type="button" class="linkish" data-act="make-invoice" data-replace="1">Copy the quotation again</button></p>' +
        extrasBlock(job)
      : '<p class="step-note">Copies the quotation into an invoice. Payments are then counted against the invoice total.</p>' +
        '<div class="step-actions"><button type="button" class="btn btn-primary" data-act="make-invoice">Make invoice →</button></div>',
    !confirmed);

  // 5. Payment from the customer
  let recv;
  if (!confirmed) {
    recv = lockedNote('Nothing is owed until the work is confirmed — an estimate or quotation is only a price.');
  } else {
    const payRows = (job.payments || []).map((p) => '<div class="pay-row" data-pay="' + esc(p.id) + '">' +
      '<span>' + esc(p.date) + '</span><span>' + esc(p.receivedBy) + '</span><span>' + esc(p.method) + '</span>' +
      '<span class="amt">' + Calc.inr(p.amount) + '</span><span class="note">' + esc(p.note || '') + '</span>' +
      '<button type="button" class="btn-icon danger" data-act="del-pay" data-id="' + esc(p.id) + '" title="Remove">✕</button></div>').join('');
    recv = '<div class="money-strip"><div><span>' + (job.extras ? 'Invoice + extras' : job.invoice ? 'Invoice total' : 'Quotation total') +
          '</span><b>' + Calc.inr(pay.grand) + '</b>' +
          (job.extras ? '<small>' + Calc.inr(pay.main) + ' + ' + Calc.inr(pay.extras) + '</small>' : '') + '</div>' +
        '<div><span>Received</span><b class="ok">' + Calc.inr(pay.paid) + '</b></div>' +
        '<div><span>Balance</span><b class="' + (pay.balance > 0 ? 'due' : 'ok') + '">' + Calc.inr(pay.balance) + '</b></div>' +
        '<span class="pill ' + PILL[pay.status] + '">' + esc(pay.status) + '</span></div>' +
      (payRows ? '<div class="pay-rows">' + payRows + '</div>' : '') +
      (pay.balance > 0 ? '<h5 class="sub-h">Record a payment' + (job.invoice ? '' : ' (advance)') + '</h5>' +
        payForm('add-pay', pay.balance, '', 'Received by') +
        '<div class="step-actions"><button type="button" class="btn" data-act="request-qr">Payment QR for ' +
        Calc.inr(pay.balance) + '</button><button type="button" class="btn btn-wa" data-act="wa-customer">WhatsApp the customer</button></div>' : '');
  }
  html += stepSection('received', 5, 'Payment received', isDone('received'), cur === 'received', recv, !confirmed);

  // 6. Pay vendors
  let ven = '';
  if (!confirmed) {
    ven = lockedNote('Vendors are booked and paid once the work is confirmed.');
  } else if (!ledger.length) {
    ven = '<p class="step-note">' + (job.checklist && job.checklist.length
      ? 'No vendor costs on the booking list — nothing to pay out.'
      : 'Vendors and what they’re owed come from the booking list under “Work confirmed”.') + '</p>';
  } else {
    ven = ledger.map((l) => {
      const v = l.vendor;
      const paidRows = (job.vendorPayments || []).filter((p) => p.vendorId === l.vendorId).map((p) =>
        '<div class="pay-row"><span>' + esc(p.date) + '</span><span>' + esc(p.paidBy) + '</span><span>' + esc(p.method) +
        '</span><span class="amt">' + Calc.inr(p.amount) + '</span><span class="note">' + esc(p.note || '') + '</span>' +
        '<button type="button" class="btn-icon danger" data-act="del-vpay" data-id="' + esc(p.id) + '" title="Remove">✕</button></div>').join('');
      return '<div class="vendor-pay' + (l.balance <= 0 ? ' settled' : '') + '">' +
        '<div class="vp-head"><b>' + esc(v ? v.name : '(removed vendor)') + '</b>' +
        '<small>' + esc(v ? [v.service, v.gpay].filter(Boolean).join(' · ') : '') + '</small>' +
        '<span class="vp-figs">Owed ' + Calc.inr(l.owed) + ' · Paid ' + Calc.inr(l.paid) +
        ' · <b class="' + (l.balance > 0 ? 'due' : 'ok') + '">Due ' + Calc.inr(Math.max(0, l.balance)) + '</b></span></div>' +
        (paidRows ? '<div class="pay-rows">' + paidRows + '</div>' : '') +
        (l.balance > 0 ? payForm('add-vpay', l.balance, l.vendorId, 'Paid by') +
          '<div class="step-actions"><button type="button" class="btn btn-sm" data-act="vendor-qr" data-vendor="' +
          esc(l.vendorId) + '"' + (v && v.gpay ? '' : ' disabled title="No GPay number for this vendor"') +
          '>GPay QR for ' + Calc.inr(l.balance) + '</button></div>' : '') +
        '</div>';
    }).join('');
  }
  html += stepSection('vendors', 6, 'Pay vendors', isDone('vendors'), cur === 'vendors', ven, !confirmed);

  host.innerHTML = html;
  $$('#jobDetail details').forEach((d) => { if (wasOpen.has(d.dataset.step)) d.open = true; });
}

/** Read the checklist rows back out of the job page. */
// ── saving the job page ────────────────────────────────────────────────────

function markJobDirty() {
  if (!state.job) return;
  state.jobDirty = true;
  const bar = $('#jobSaveBar');
  bar.hidden = false;
  requestAnimationFrame(() => bar.classList.add('is-up'));
  refreshJobFigures();
}

function hideSaveBar() {
  const bar = $('#jobSaveBar');
  bar.classList.remove('is-up');
  bar.hidden = true;
}

/** Margin and vendor figures under the booking list, from what's on the page. */
function refreshJobFigures() {
  const foot = $('#jobDetail .chk-foot');
  if (!foot || !state.job) return;
  const m = Jobs.margin(Object.assign({}, state.job, { checklist: checklistFromPage() }));
  const bs = foot.querySelectorAll('b');
  if (bs.length >= 3) {
    bs[1].textContent = Calc.inr(m.cost);
    bs[2].textContent = Calc.inr(m.margin);
    bs[2].className = m.margin < 0 ? 'neg' : 'pos';
  }
}

/** Save everything changed on the job page: date & venue, and the booking list. */
async function saveJobEdits() {
  if (!state.job || !state.jobDirty) return true;
  const id = state.job.id;
  const d = $('#jobDetail');
  const bar = $('#jobSaveBar');
  const btn = bar.querySelector('.js-save');
  btn.disabled = true;
  btn.textContent = 'Saving…';
  try {
    let job = state.job;
    const dateBox = d.querySelector('.s-date');
    if (dateBox && Jobs.isConfirmed(job)) {
      const date = dateBox.value;
      if (!date) { toast('Enter the event date before saving.', true); dateBox.focus(); return false; }
      const sched = {
        date, endDate: d.querySelector('.s-end').value,
        start: d.querySelector('.s-start').value, end: d.querySelector('.s-finish').value,
        venue: d.querySelector('.s-venue').value,
      };
      const was = job.schedule || {};
      if (['date', 'endDate', 'start', 'end', 'venue'].some((k) => String(was[k] || '') !== String(sched[k] || ''))) {
        job = await api('estimates/' + id + '/schedule', {
          method: 'PUT', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ schedule: Object.assign({}, was, sched) }),
        });
      }
    }
    if (d.querySelector('.chk-row')) {
      job = await api('estimates/' + id + '/checklist', {
        method: 'PUT', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ checklist: checklistFromPage() }),
      });
    }
    state.job = job;
    state.jobDirty = false;
    hideSaveBar();
    renderJob();
    reloadJobs().catch(() => {});
    toast('Changes saved');
    return true;
  } catch (err) {
    toast(err.message, true);
    return false;
  } finally {
    btn.disabled = false;
    btn.textContent = 'Save changes';
  }
}

function discardJobEdits() {
  state.jobDirty = false;
  hideSaveBar();
  renderJob();
  toast('Changes discarded');
}

/** Leaving the job with unsaved changes: save them, or let them go. */
async function settleJobEdits() {
  if (!state.jobDirty) return true;
  if (confirm('This job has changes that are not saved.\n\nOK — save them\nCancel — discard them')) return saveJobEdits();
  state.jobDirty = false;
  hideSaveBar();
  return true;
}

function checklistFromPage() {
  const rows = JSON.parse(JSON.stringify(state.job.checklist || []));
  $$('#jobDetail .chk-row').forEach((el) => {
    const r = rows[Number(el.dataset.i)];
    if (!r) return;
    r.vendorId = el.querySelector('.c-vendor').value;
    r.cost = Calc.num(el.querySelector('.c-cost').value);
    r.status = el.querySelector('.c-status').value;
    r.note = el.querySelector('.c-note').value;
  });
  return rows;
}

/** 18:00 -> "6 pm", 18:30 -> "6:30 pm". */
function niceTime(t) {
  const m = String(t || '').match(/^(\d{1,2}):(\d{2})/);
  if (!m) return String(t || '');
  const h = +m[1];
  const ap = h >= 12 ? 'pm' : 'am';
  const h12 = h % 12 || 12;
  return h12 + (m[2] === '00' ? '' : ':' + m[2]) + ' ' + ap;
}

/** 12000 -> "12k", 12500 -> "12.5k", 150000 -> "1.5 lakh". */
function shortAmount(n) {
  const v = Calc.num(n);
  const trim = (x) => String(Math.round(x * 10) / 10).replace(/\.0$/, '');
  if (v >= 100000) return trim(v / 100000) + ' lakh';
  if (v >= 1000) return trim(v / 1000) + 'k';
  return String(Math.round(v));
}

/**
 * The booking message to a vendor — short and polite:
 *
 *   Hello Sir,
 *
 *   Date: Sat, 20 Dec 2026
 *   Event: Annual Day — Main hall
 *   For: LED wall 12x8, Sound system
 *   Setup time: 6 pm
 *   Removal time: 11 pm
 *
 *   ₹12k ok?
 */
function bookingText(job, ledgerRow) {
  const sc = job.schedule || {};
  const day = (iso) => {
    const d = new Date(iso + 'T00:00:00');
    if (isNaN(d)) return iso;
    return d.toLocaleDateString('en-IN', { weekday: 'short' }) + ', ' + d.getDate() + ' ' +
      d.toLocaleDateString('en-IN', { month: 'short' }) + ' ' + d.getFullYear();
  };
  const lines = ['Hello Sir,', ''];
  if (sc.date) lines.push('Date: ' + day(sc.date) + (sc.endDate ? ' to ' + day(sc.endDate) : ''));
  else if (job.eventDate) lines.push('Date: ' + job.eventDate);
  const event = [job.eventName, sc.venue].filter(Boolean).join(' — ');
  if (event) lines.push('Event: ' + event);
  const items = ledgerRow.lines.map((r) => r.desc.split('\n')[0].trim() + (r.unit ? ' (' + r.unit + ')' : '')).filter(Boolean);
  if (items.length) lines.push('For: ' + items.join(', '));
  if (sc.start) lines.push('Setup time: ' + niceTime(sc.start));
  if (sc.end) lines.push('Removal time: ' + niceTime(sc.end));
  lines.push('', ledgerRow.owed > 0 ? '₹' + shortAmount(ledgerRow.owed) + ' ok?' : 'What is your rate?');
  return lines.join('\n');
}

const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** The Word file for a document, as { blob, name }. */
async function docFile(doc) {
  const lay = doc === state.estimate ? { breaks: state.breaks, fills: state.fills, scale: state.fontScale } : paginate(doc);
  const res = await fetch('/api/export', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ estimate: doc, breaks: lay.breaks, fills: lay.fills, fontScale: lay.scale || 1 }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error || 'Could not make the Word file.');
  }
  const m = (res.headers.get('content-disposition') || '').match(/filename="([^"]+)"/);
  return { blob: await res.blob(), name: m ? m[1] : 'Estimate.docx' };
}

/**
 * Send the document itself on WhatsApp. WhatsApp can't take a file through a
 * web link, so the file is prepared first and a small window offers:
 *
 *   Send the file          the device's share sheet with the Word file
 *                          attached (phones; Safari and newer Chrome on computers)
 *   Send with a download   (online edition) WhatsApp opens on the customer's chat
 *     link                 with the message and a private link that downloads
 *                          the document — works from any device
 *   Download the file      to attach by hand with 📎
 *
 * The buttons are pressed fresh in that window, so browsers never block the
 * share or the WhatsApp tab for coming too long after the first click.
 */
let waState = null;

async function shareDocWhatsApp(doc) {
  toast('Preparing the document…');
  let f;
  try { f = await docFile(doc); } catch (err) { toast(err.message, true); return; }
  const file = new File([f.blob], f.name, { type: DOCX_TYPE });
  let link = '';
  if (window.CloudShare) {
    try { link = await window.CloudShare.link(f.blob, f.name); }
    catch (err) { console.warn('Could not make a download link:', err); }
  }
  const kind = String(doc.title || 'Document').toLowerCase().replace(/^./, (c) => c.toUpperCase());
  const text = whatsappText(doc) + (link ? '\n\n📄 ' + kind + ' (Word file): ' + link : '');
  const canFile = !!(navigator.canShare && navigator.canShare({ files: [file] }));
  waState = { file, text, blob: f.blob, name: f.name };

  $('#waName').textContent = f.name;
  $('#waShareFile').hidden = !canFile;
  const wa = $('#waLink');
  wa.href = 'https://wa.me/' + (Calc.waValid(doc.phone) ? Calc.waNumber(doc.phone) : '') + '?text=' + encodeURIComponent(text);
  wa.textContent = link ? 'Send with a download link' : 'Open the WhatsApp chat';
  wa.classList.toggle('btn-primary', !canFile);
  $('#waHint').textContent = canFile
    ? 'Send the file: pick WhatsApp, then the contact.' + (link ? ' Or send the message with a link — the customer taps it to get the document.' : '')
    : link
      ? 'The message carries a link; the customer taps it and the document downloads.'
      : 'This browser can’t hand files to WhatsApp. Download the file, open the chat, and attach it with 📎.';
  $('#toast').hidden = true;
  $('#waModal').hidden = false;
}

function bindWhatsAppSend() {
  const close = () => { $('#waModal').hidden = true; };
  $('#waClose').addEventListener('click', close);
  $('#waModal').addEventListener('mousedown', (ev) => { if (ev.target.id === 'waModal') close(); });
  $('#waShareFile').addEventListener('click', async () => {
    if (!waState) return;
    try {
      await navigator.share({ files: [waState.file], text: waState.text, title: waState.name });
      close();
    } catch (err) {
      if (!err || err.name !== 'AbortError') toast('Could not open sharing: ' + ((err && err.message) || err), true);
    }
  });
  $('#waLink').addEventListener('click', () => setTimeout(close, 300));
  $('#waDownload').addEventListener('click', () => { if (waState) saveBlob(waState.blob, waState.name); });
}

function saveBlob(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1500);
}

async function downloadDoc(doc) {
  // Break the Word file's pages where the preview breaks them.
  const lay = doc === state.estimate ? { breaks: state.breaks, fills: state.fills, scale: state.fontScale } : paginate(doc);
  const res = await fetch('/api/export', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ estimate: doc, breaks: lay.breaks, fills: lay.fills, fontScale: lay.scale || 1 }),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    throw new Error(err.error || 'Export failed.');
  }
  const disp = res.headers.get('content-disposition') || '';
  const m = disp.match(/filename="([^"]+)"/);
  const blob = await res.blob();
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = m ? m[1] : 'Estimate.docx';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function printChecklist(job) {
  const ledgerVendor = (id) => { const v = vendorById(id); return v ? v.name : ''; };
  const sc = job.schedule || {};
  const w = window.open('', '_blank');
  if (!w) return toast('Allow pop-ups to print the checklist.', true);
  w.document.write('<!doctype html><title>Checklist</title><style>' +
    'body{font:12px -apple-system,Segoe UI,sans-serif;margin:16mm}h1{font-size:18px;margin:0 0 4px}' +
    'p{margin:0 0 12px;color:#555}table{border-collapse:collapse;width:100%}td,th{border:1px solid #bbb;padding:5px 6px;text-align:left;vertical-align:top}' +
    'th{background:#eef3f6}td.c{width:18px}.box{display:inline-block;width:11px;height:11px;border:1px solid #333}</style>' +
    '<h1>Checklist — ' + esc(job.eventName || '') + '</h1><p>' +
    esc([job.customerName, sc.date ? fmtDate(sc.date) : job.eventDate, sc.venue, job.refNo].filter(Boolean).join(' · ')) +
    '</p><table><tr><th></th><th>Item</th><th>Qty</th><th>Vendor</th><th>Status</th><th>Note</th></tr>' +
    (job.checklist || []).map((r) => '<tr' + (Jobs.isCancelled(r) ? ' style="text-decoration:line-through;color:#888"' : '') +
      '><td class="c"><span class="box"></span></td><td>' +
      esc(r.desc).replace(/\n/g, '<br>') + '</td><td>' + esc(r.unit || '') + '</td><td>' + esc(ledgerVendor(r.vendorId)) +
      '</td><td>' + esc(r.status) + '</td><td>' + esc(r.note || '') + '</td></tr>').join('') + '</table>');
  w.document.close();
  w.focus();
  w.print();
}

function bindJobs() {
  $('#jobsList').addEventListener('click', async (ev) => {
    const card = ev.target.closest('.job-card');
    if (!card) return;
    const id = card.dataset.id;
    const go = ev.target.closest('.job-go');
    if (!go || go.dataset.act === 'open') { openJob(id, go && go.dataset.step); return; }
    // The card's own button does the step there and then, and opens the job.
    try {
      go.disabled = true;
      const path = go.dataset.act === 'make-quotation' ? '/quotation' : '/invoice';
      await api('estimates/' + id + path, {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}',
      });
      await reloadJobs();
      await openJob(id, path === '/quotation' ? 'quotation' : 'invoice');
      toast(path === '/quotation' ? 'Quotation made — download it or WhatsApp it to the customer'
        : 'Invoice made — download it or WhatsApp it to the customer');
    } catch (err) { go.disabled = false; toast(err.message, true); }
  });
  $('#jobSearch').addEventListener('input', (ev) => { state.jobSearch = ev.target.value; renderSaved(); });
  $('#jobKpis').addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-kpi]');
    if (!b) return;
    const k = b.dataset.kpi;
    state.jobFilter = !k || state.jobFilter === k ? '' : k;
    renderSaved();
  });

  // Drag a card to another column to move the job forwards or back.
  const board = $('#jobsList');
  let drag = null;
  board.addEventListener('dragstart', (ev) => {
    const card = ev.target.closest('.job-card');
    if (!card) return;
    drag = { id: card.dataset.id, from: card.dataset.col };
    card.classList.add('is-dragging');
    ev.dataTransfer.effectAllowed = 'move';
    ev.dataTransfer.setData('text/plain', drag.id);
  });
  board.addEventListener('dragend', () => {
    drag = null;
    $$('.job-card.is-dragging').forEach((c) => c.classList.remove('is-dragging'));
    $$('.board-col.is-over').forEach((c) => c.classList.remove('is-over'));
  });
  board.addEventListener('dragover', (ev) => {
    const col = ev.target.closest('.board-col');
    if (!drag || !col) return;
    ev.preventDefault();
    $$('.board-col.is-over').forEach((c) => { if (c !== col) c.classList.remove('is-over'); });
    col.classList.toggle('is-over', col.dataset.col !== drag.from);
  });
  board.addEventListener('drop', (ev) => {
    const col = ev.target.closest('.board-col');
    if (!drag || !col) return;
    ev.preventDefault();
    const d = drag;
    col.classList.remove('is-over');
    moveJob(d.id, d.from, col.dataset.col);
  });
  $('#btnNewJob').addEventListener('click', () => $('#btnNew').click());
  $('#btnQuick').addEventListener('click', () => startQuickInvoice());
  $('#btnOpenWord').addEventListener('click', () => $('#fileInput').click());

  $('#jobDetail').addEventListener('change', (ev) => {
    if (ev.target.id !== 'jobMove' || !state.job) return;
    const from = Jobs.steps(state.job, state.vendors).column;
    const to = ev.target.value;
    ev.target.value = from;   // stays put unless the move goes through
    moveJob(state.job.id, from, to);
  });

  // Changes on the job page wait for "Save changes" (or Discard) in the bar.
  const onJobEdit = (ev) => {
    const t = ev.target;
    if (!state.job || t.classList.contains('bulk-tick') || t.classList.contains('bulk-all') ||
      t.classList.contains('bulk-vendor') || t.id === 'jobMove') return;
    const inList = t.closest('.chk-row');
    const inSched = t.closest('.sched');
    if (!inList && !(inSched && Jobs.isConfirmed(state.job))) return;
    if (inList && t.classList.contains('c-status')) {
      inList.className = inList.className.replace(/\bstatus-\S+/, 'status-' + t.value.toLowerCase());
    }
    markJobDirty();
  };
  $('#jobDetail').addEventListener('input', onJobEdit);
  $('#jobDetail').addEventListener('change', onJobEdit);
  $('#jobSaveBar').addEventListener('click', async (ev) => {
    if (ev.target.closest('.js-save')) await saveJobEdits();
    else if (ev.target.closest('.js-discard')) discardJobEdits();
  });
  window.addEventListener('beforeunload', (ev) => {
    if (state.jobDirty) { ev.preventDefault(); ev.returnValue = ''; }
  });

  $('#jobDetail').addEventListener('click', async (ev) => {
    const go = ev.target.closest('[data-goto]');
    if (go) {
      const sec = $('#jobDetail [data-step="' + go.dataset.goto + '"]');
      if (sec && sec.tagName === 'DETAILS') sec.open = true;
      if (sec) sec.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    const b = ev.target.closest('[data-act]');
    if (!b || !state.job) return;
    if (b.dataset.act === 'back') {
      if (!(await settleJobEdits())) return;
      showBoard(); $('#view-jobs').scrollTop = 0; return;
    }
    // Anything else on the page acts on the saved job — so save what's pending first.
    if (state.jobDirty && !(await saveJobEdits())) return;
    const job = state.job;
    const id = job.id;
    const post = (path, body, method) => api('estimates/' + id + path, {
      method: method || 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body || {}),
    });
    const act = b.dataset.act;
    try {
      if (act === 'edit') { await editDoc(id, b.dataset.kind); return; }
      if (act === 'download') {
        const kind = b.dataset.kind;
        await downloadDoc(kind === 'estimate' ? Jobs.docOf(job) : job[kind]);
        toast('Downloaded');
        return;
      }
      if (act === 'wa-doc') {
        const kind = b.dataset.kind;
        const doc = kind === 'estimate' ? Jobs.docOf(job) : job[kind];
        await shareDocWhatsApp(doc);
        return;
      }
      if (act === 'delete-job') {
        if (!confirm('Delete this job — its estimate, quotation, invoice, checklist and payment records? This cannot be undone.')) return;
        await api('estimates/' + id, { method: 'DELETE' });
        showBoard();
        await reloadJobs();
        toast('Deleted');
        return;
      }
      if (act === 'make-quotation') {
        if (b.dataset.replace && !confirm('Replace the quotation with a fresh copy of the estimate? Edits to the quotation will be lost.')) return;
        state.job = await post('/quotation', { replace: !!b.dataset.replace });
        toast('Quotation created');
      } else if (act === 'make-extras') {
        state.job = await post('/extras');
        await editDoc(id, 'extras');
        toast('Extras bill made — add the items, then Save');
        return;
      } else if (act === 'del-extras') {
        if (!confirm('Remove the extras bill from this job?')) return;
        state.job = await post('/extras', {}, 'DELETE');
        toast('Extras bill removed');
      } else if (act === 'make-invoice') {
        if (b.dataset.replace && !confirm('Replace the invoice with a fresh copy? Edits to the invoice will be lost.')) return;
        state.job = await post('/invoice', { replace: !!b.dataset.replace });
        toast('Invoice created');
      } else if (act === 'confirm' || act === 'save-schedule') {
        const d = $('#jobDetail');
        const date = d.querySelector('.s-date').value;
        if (!date) { toast('Enter the event date first.', true); return; }
        const sched = {
          date, endDate: d.querySelector('.s-end').value,
          start: d.querySelector('.s-start').value, end: d.querySelector('.s-finish').value,
          venue: d.querySelector('.s-venue').value,
        };
        if (act === 'confirm') {
          state.job = await post('/confirm', sched);
          toast('Work confirmed — on the calendar for ' + fmtDate(date) + '. Now book the vendors.');
        } else {
          state.job = await post('/schedule', { schedule: Object.assign({}, job.schedule || {}, sched) }, 'PUT');
          toast('Saved — on the calendar for ' + fmtDate(date));
        }
      } else if (act === 'unconfirm') {
        if (!confirm('Undo the confirmation? The job goes back to “Quotations”. The booking list is kept.')) return;
        state.job = await post('/confirm', {}, 'DELETE');
        toast('Confirmation undone');
      } else if (act === 'make-checklist') {
        if (job.checklist && job.checklist.length) {
          await post('/checklist', { checklist: checklistFromPage() }, 'PUT');
        }
        state.job = await post('/checklist');
        toast('Checklist ready — vendors filled in where Inventory links them');
      } else if (act === 'save-checklist') {
        state.job = await post('/checklist', { checklist: checklistFromPage() }, 'PUT');
        toast('Checklist saved');
      } else if (act === 'print-checklist') {
        printChecklist(Object.assign({}, job, { checklist: checklistFromPage() }));
        return;
      } else if (act === 'brief-vendor') {
        const fresh = Object.assign({}, job, { checklist: checklistFromPage() });
        const l = Jobs.vendorLedger(fresh, state.vendors).find((x) => x.vendorId === b.dataset.vendor);
        if (l && l.vendor) openWhatsApp(vendorPhone(l.vendor), bookingText(fresh, l));
        return;
      } else if (act === 'show-calendar') {
        const d = new Date(job.schedule.date + 'T00:00:00');
        state.calMonth = new Date(d.getFullYear(), d.getMonth(), 1);
        showView('calendar');
        return;
      } else if (act === 'add-pay' || act === 'add-vpay') {
        const f = b.closest('.mini-form');
        const amount = Calc.num(f.querySelector('.f-amount').value);
        if (!(amount > 0)) { toast('Enter an amount.', true); return; }
        const body = {
          date: f.querySelector('.f-date').value, amount,
          method: f.querySelector('.f-method').value, note: f.querySelector('.f-note').value,
        };
        if (act === 'add-pay') {
          body.receivedBy = f.querySelector('.f-who').value;
          await post('/payments', body);
          state.job = await api('estimates/' + id);
          toast('Payment recorded');
        } else {
          body.paidBy = f.querySelector('.f-who').value;
          body.vendorId = b.dataset.vendor;
          state.job = await post('/vendor-payments', body);
          toast('Vendor payment recorded');
        }
      } else if (act === 'del-pay') {
        if (!confirm('Remove this payment?')) return;
        await api('estimates/' + id + '/payments/' + b.dataset.id, { method: 'DELETE' });
        state.job = await api('estimates/' + id);
      } else if (act === 'del-vpay') {
        if (!confirm('Remove this vendor payment?')) return;
        state.job = await api('estimates/' + id + '/vendor-payments/' + b.dataset.id, { method: 'DELETE' });
      } else if (act === 'request-qr') {
        const pay = Jobs.paymentSummary(job);
        const acc = state.accounts.find((a) => Calc.isUpiId(a.upi));
        if (!acc) {
          showView('payments');
          $('#accountsBox').open = true;
          toast('Add a UPI id to one of the accounts first.', true);
          return;
        }
        receiveQR({ accountId: acc.id, amount: pay.balance, note: job.refNo || job.customerName || '' });
        return;
      } else if (act === 'wa-customer') {
        const doc = Object.assign({}, Jobs.billingDoc(job), { payments: job.payments });
        openWhatsApp(job.phone, whatsappText(doc, job));
        return;
      } else if (act === 'vendor-qr') {
        const v = vendorById(b.dataset.vendor);
        const l = Jobs.vendorLedger(job, state.vendors).find((x) => x.vendorId === b.dataset.vendor);
        if (!v || !l) return;
        const link = Calc.upiLink({ upi: v.gpay, name: v.name, amount: l.balance, note: job.refNo || job.eventName });
        if (link) {
          showQR({
            title: 'Pay ' + v.name, subtitle: '₹' + Calc.inr(l.balance) + ' · ' + v.gpay, payload: link,
            note: 'Scan with GPay or any UPI app — the amount is filled in. Then record the payment here.',
            filename: 'Pay ' + v.name, waPhone: v.phone,
            waText: 'Paying ₹' + Calc.inr(l.balance) + ' for ' + (job.eventName || 'the event') + ' to ' + v.gpay,
          });
        } else {
          showVendorQR(v);
        }
        return;
      } else {
        return;
      }
      await reloadJobs();
      renderJob();
    } catch (err) { toast(err.message, true); }
  });
}

// ── calendar ───────────────────────────────────────────────────────────────

/**
 * When a job is on the calendar. Confirmed work has its own date and venue.
 * A quotation isn't booked yet, so it's shown — marked "Quotation" — on the
 * date read from its Event Date, to show what may be coming.
 */
function calWhen(s) {
  const sc = s.schedule;
  if (sc && sc.date && s.column !== 'quotation') return Object.assign({ tentative: false }, sc);
  if (s.column === 'quotation') {
    const date = (sc && sc.date) || Jobs.guessDate(s.eventDate);
    if (date) return Object.assign({}, sc || {}, { date, tentative: true });
  }
  return null;
}

function renderCalendar() {
  const grid = $('#calGrid');
  if (!grid) return;
  const now = new Date();
  if (!state.calMonth) state.calMonth = new Date(now.getFullYear(), now.getMonth(), 1);
  const m0 = state.calMonth;
  $('#calTitle').textContent = m0.toLocaleDateString('en-IN', { month: 'long', year: 'numeric' });

  const iso = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' +
    String(d.getDate()).padStart(2, '0');
  const today = iso(now);
  const entries = state.saved.map((s) => ({ s, w: calWhen(s) })).filter((e) => e.w);

  // Events spanning several days appear on each of them.
  const byDay = {};
  for (const e of entries) {
    const start = new Date(e.w.date + 'T00:00:00');
    const end = e.w.endDate ? new Date(e.w.endDate + 'T00:00:00') : start;
    for (let d = new Date(start), n = 0; d <= end && n < 31; d.setDate(d.getDate() + 1), n++) {
      (byDay[iso(d)] ||= []).push(e);
    }
  }
  const cls = (e) => 'sig-' + Jobs.signal(e.s, today).level + (e.w.tentative ? ' is-quote' : '');

  // Monday-first grid covering the whole month.
  const first = new Date(m0);
  const lead = (first.getDay() + 6) % 7;
  const cursor = new Date(first);
  cursor.setDate(1 - lead);
  let html = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((d) => '<div class="cal-dow">' + d + '</div>').join('');
  for (let i = 0; i < 42; i++) {
    const key = iso(cursor);
    const inMonth = cursor.getMonth() === m0.getMonth();
    // Stop at the end of the week the month ends in — never a week of next month.
    if (i >= 28 && i % 7 === 0 && !inMonth && cursor > m0) break;
    const events = byDay[key] || [];
    const wkend = cursor.getDay() === 0 || cursor.getDay() === 6;
    html += '<div class="cal-day' + (inMonth ? '' : ' out') + (key === today ? ' today' : '') +
      (wkend ? ' wkend' : '') + (events.length ? ' has-ev' : '') + '">' +
      '<span class="cal-num">' + cursor.getDate() + '</span>' +
      events.map((e) => '<button type="button" class="cal-ev ' + cls(e) + '" data-id="' + esc(e.s.id) +
        '" title="' + esc([e.w.tentative ? 'Quotation — not confirmed yet' : '', e.s.client, e.s.eventName, e.w.venue]
          .filter(Boolean).join(' · ')) + '">' +
        (e.w.tentative ? '<i>Quote</i> ' : (e.w.start && e.w.date === key ? '<i>' + esc(e.w.start) + '</i> ' : '')) +
        esc(e.s.eventName || e.s.client || 'Event') + '</button>').join('') + '</div>';
    cursor.setDate(cursor.getDate() + 1);
  }
  grid.innerHTML = html;

  const upcoming = entries
    .filter((e) => (e.w.endDate || e.w.date) >= today)
    .sort((a, b) => a.w.date.localeCompare(b.w.date))
    .slice(0, 12);
  $('#calUpcoming').innerHTML = upcoming.length ? upcoming.map((e) =>
    '<button type="button" class="cal-up ' + cls(e) + '" data-id="' + esc(e.s.id) + '"><span class="cal-up-date">' +
    fmtDate(e.w.date) + (e.w.endDate ? ' – ' + fmtDate(e.w.endDate) : '') +
    (e.w.tentative ? ' <span class="quote-tag">Quotation</span>' : '') + '</span>' +
    '<b>' + esc(e.s.eventName || 'Event') + '</b><small>' +
    esc([e.s.client, e.w.venue, e.w.start].filter(Boolean).join(' · ')) + '</small>' +
    '<span class="job-next">' + esc(STEP_HINT[e.s.stage] || '') + '</span></button>').join('')
    : '<p class="empty">Nothing coming up. Quotations and confirmed work appear here.</p>';
}

function bindCalendar() {
  const shift = (n) => {
    const m = state.calMonth || new Date();
    state.calMonth = new Date(m.getFullYear(), m.getMonth() + n, 1);
    renderCalendar();
  };
  $('#calPrev').addEventListener('click', () => shift(-1));
  $('#calNext').addEventListener('click', () => shift(1));
  $('#calToday').addEventListener('click', () => { state.calMonth = null; renderCalendar(); });
  for (const id of ['#calGrid', '#calUpcoming']) {
    $(id).addEventListener('click', (ev) => {
      const b = ev.target.closest('[data-id]');
      if (!b) return;
      showView('jobs');
      openJob(b.dataset.id, 'confirmed');
    });
  }
}

// ── views & top-bar actions ────────────────────────────────────────────────

function showView(name) {
  if (state.jobDirty && name !== 'jobs' && !confirm('This job has changes that are not saved.\n\nOK — leave them unsaved for now\nCancel — stay and save')) return;
  if (name !== 'jobs') hideSaveBar();
  else if (state.jobDirty) $('#jobSaveBar').hidden = false;
  document.body.dataset.view = name;
  if (name === 'editor') wtAdoptDoc(); else wtRender();
  updateTitle();
  $$('.view').forEach((v) => v.classList.toggle('is-active', v.id === 'view-' + name));
  $$('.tab').forEach((t) => t.classList.toggle('is-active', t.dataset.view === name));
  if (name === 'editor') requestAnimationFrame(fitPreview);
  if (name === 'jobs' || name === 'payments' || name === 'calendar' || name === 'history') {
    api('estimates')
      .then((list) => {
        state.saved = list;
        renderSaved();
        renderPayments();
        renderCalendar();
        // A job left open stays open, with fresh figures.
        if (name === 'jobs' && state.job && list.some((x) => x.id === state.job.id)) openJob(state.job.id);
      })
      .catch(() => {});
  }
}

/** Print — and "Save as PDF" — under the document's own name ("1900 - SICAME - nov 5"). */
function printDoc() {
  document.title = Jobs.docName(state.estimate);
  window.print();
  setTimeout(updateTitle, 1000);
}

function bindActions() {
  $('#tabs').addEventListener('click', (ev) => {
    if (ev.target.classList.contains('tab')) showView(ev.target.dataset.view);
  });

  $('#btnNew').addEventListener('click', () => {
    // The document open now stays in its own tab — nothing is lost.
    wtStash();
    const ref = nextRef();
    state.estimate = JSON.parse(JSON.stringify(state.blank));
    state.estimate.refNo = ref;
    state.estimate.items = [blankItem(true)];
    state.ctx = newDraftCtx('estimate');
    saveCtx();
    fillForm();
    showView('editor');
    toast('New estimate');
  });

  $('#btnOpen').addEventListener('click', () => $('#fileInput').click());

  $('#fileInput').addEventListener('change', async (ev) => {
    const file = ev.target.files[0];
    ev.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      let bin = '';
      const bytes = new Uint8Array(buf);
      for (let i = 0; i < bytes.length; i += 0x8000) {
        bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
      }
      const est = await api('import', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ data: btoa(bin) }),
      });
      wtStash();
      state.estimate = est;
      state.ctx = newDraftCtx('estimate');
      saveCtx();
      fillForm();
      showView('editor');
      toast('Opened ' + file.name + ' — Save to start a job from it');
    } catch (err) {
      toast('Could not open that file: ' + err.message, true);
    }
  });

  $('#btnSave').addEventListener('click', async () => {
    const c = state.ctx || { kind: 'estimate' };
    if (c.jobId && c.kind !== 'estimate') {
      try {
        state.job = await api('estimates/' + c.jobId + '/doc/' + c.kind, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ doc: state.estimate }),
        });
        state.saved = await api('estimates');
        renderSaved();
        renderPayments();
        wtMarkSaved();
        toast(c.kind === 'quotation' ? 'Quotation saved to the job'
          : c.kind === 'extras' ? 'Extras bill saved to the job' : 'Invoice saved to the job');
      } catch (err) { toast(err.message, true); }
      return;
    }
    try {
      const r = await api('estimates', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ estimate: state.estimate }),
      });
      state.estimate.id = r.id;
      state.estimate.customerId = r.customerId || '';
      if (c.kind === 'quick') {
        // Every step at once: quotation, confirmed, booking list, invoice. From
        // here the editor holds the invoice, so later saves go to it.
        const job = await api('estimates/' + r.id + '/quick', {
          method: 'POST', headers: { 'Content-Type': 'application/json' }, body: '{}',
        });
        state.estimate = Object.assign(Jobs.docOf(job.invoice), {});
        state.ctx = { jobId: r.id, kind: 'invoice' };
        saveCtx();
        histRekey();
        fillForm();
        state.inventory = r.inventory || state.inventory;
        state.customers = r.customers || state.customers;
        state.saved = await api('estimates');
        renderInventory();
        renderCustomers();
        renderSaved();
        renderPayments();
        wtMarkSaved();
        toast('Invoice made — the job is under Invoiced, ready for payments');
        return;
      }
      state.ctx = { jobId: r.id, kind: 'estimate' };
      saveCtx();
      histRekey();
      renderContext();
      // The server files the customer and any newly-quoted services away, and
      // hands back both lists so the pickers are current immediately.
      state.inventory = r.inventory || state.inventory;
      state.customers = r.customers || state.customers;
      state.saved = await api('estimates');
      renderInventory();
      renderCustomers();
      renderSaved();
      renderPayments();

      const bits = ['Saved'];
      if (r.inventoryAdded && r.inventoryAdded.length) {
        bits.push(r.inventoryAdded.length + ' new item' +
          (r.inventoryAdded.length > 1 ? 's' : '') + ' added to inventory');
      }
      if (r.customer) bits.push('customer ' + r.customer.name + ' on file');
      wtMarkSaved();
      toast(bits.join(' · '));
    } catch (err) { toast(err.message, true); }
  });

  $('#btnWhatsapp').addEventListener('click', () => {
    renderPreview();   // page breaks as on screen
    shareDocWhatsApp(state.estimate);
  });

  $('#btnDownload').addEventListener('click', async () => {
    try {
      renderPreview();   // breaks must match what's on screen right now
      await downloadDoc(state.estimate);
      toast('Downloaded');
    } catch (err) { toast(err.message, true); }
  });

  $('#btnPrint').addEventListener('click', printDoc);

  window.addEventListener('resize', fitPreview);

  // ⌘/Ctrl + S save, O open, P print, N new — the four things done repeatedly.
  window.addEventListener('keydown', (ev) => {
    if (!(ev.metaKey || ev.ctrlKey) || ev.altKey) return;
    const key = ev.key.toLowerCase();
    if (key === 's') { ev.preventDefault(); $('#btnSave').click(); }
    else if (key === 'o') { ev.preventDefault(); $('#btnOpen').click(); }
    else if (key === 'p') { ev.preventDefault(); printDoc(); }
    else if (key === 'n' && ev.shiftKey) { ev.preventDefault(); $('#btnNew').click(); }
  });
}

// ── backup ─────────────────────────────────────────────────────────────────

function bindBackup() {
  $('#btnBackup').addEventListener('click', async () => {
    try {
      const res = await fetch('/api/backup');
      if (!res.ok) throw new Error('Backup failed.');
      const m = (res.headers.get('content-disposition') || '').match(/filename="([^"]+)"/);
      const url = URL.createObjectURL(await res.blob());
      const a = document.createElement('a');
      a.href = url;
      a.download = m ? m[1] : 'Estimate Builder backup.json';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      toast('Backup downloaded');
    } catch (err) { toast(err.message, true); }
  });
  $('#btnMerge').addEventListener('click', () => $('#mergeInput').click());
  $('#mergeInput').addEventListener('change', async (ev) => {
    const file = ev.target.files[0];
    ev.target.value = '';
    if (!file) return;
    let backup;
    try { backup = JSON.parse(await file.text()); } catch (_) {
      toast('That file is not a backup (it isn’t JSON).', true);
      return;
    }
    const n = (k) => (Array.isArray(backup[k]) ? backup[k].length : 0);
    if (!confirm('Add what is in this file to what is here?\n\n' + n('estimates') + ' jobs, ' + n('customers') +
      ' customers' + (backup.note ? '\n' + backup.note : '') +
      '\n\nNothing here is changed or removed. Jobs already here are skipped.')) return;
    const btn = $('#btnMerge');
    btn.disabled = true;
    btn.textContent = 'Adding…';
    try {
      const r = await api('merge', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ backup }),
      });
      // Online, give the database a moment to take everything before reloading.
      if (window.cloudFlush) await window.cloudFlush();
      alert('Added ' + r.added.estimates + ' jobs and ' + r.added.customers + ' customers.' +
        (r.skipped.estimates ? '\n' + r.skipped.estimates + ' jobs were already here and were left as they are.' : '') +
        (r.skipped.customers ? '\n' + r.skipped.customers + ' customers were already on file.' : '') +
        '\n\nThe page will now reload.');
      location.reload();
    } catch (err) {
      toast(err.message, true);
      btn.disabled = false;
      btn.textContent = 'Add from a file…';
    }
  });
  $('#btnRestore').addEventListener('click', () => $('#restoreInput').click());
  $('#restoreInput').addEventListener('change', async (ev) => {
    const file = ev.target.files[0];
    ev.target.value = '';
    if (!file) return;
    let backup;
    try { backup = JSON.parse(await file.text()); } catch (_) {
      toast('That file is not a backup (it isn’t JSON).', true);
      return;
    }
    const n = (k) => (Array.isArray(backup[k]) ? backup[k].length : 0);
    if (!confirm('Restore this backup' + (backup.exportedAt ? ' from ' + new Date(backup.exportedAt).toLocaleString('en-IN') : '') +
      '?\n\n' + n('estimates') + ' jobs, ' + n('customers') + ' customers, ' + n('vendors') + ' vendors, ' +
      n('inventory') + ' inventory items.\n\nIt replaces what is here now (which is saved first).')) return;
    try {
      const r = await api('restore', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ backup }),
      });
      try { localStorage.removeItem(CTX_KEY); } catch (_) {}
      alert('Backup restored. The previous data was saved as ' + r.previousSavedAs + '.\n\nThe page will now reload.');
      location.reload();
    } catch (err) { toast(err.message, true); }
  });
}

// ── boot ───────────────────────────────────────────────────────────────────

async function boot() {
  // A thrown error used to leave the interface silently half-working. Surface it
  // instead, so a problem is visible rather than felt.
  window.addEventListener('error', (ev) => {
    console.error(ev.error || ev.message);
    toast('Something went wrong: ' + (ev.message || 'unknown error') +
      ' — your work is kept in this browser; reload to recover.', true);
  });
  window.addEventListener('unhandledrejection', (ev) => {
    console.error(ev.reason);
    toast('Something went wrong: ' +
      ((ev.reason && ev.reason.message) || ev.reason || 'unknown error'), true);
  });

  bindForm();
  bindTarget();
  bindItems();
  bindInventory();
  bindCustomers();
  bindVendors();
  bindAccounts();
  bindQR();
  bindPayments();
  bindJobs();
  bindCalendar();
  bindFmt();
  bindBackup();
  bindVendorDialog();
  bindVendorPicker();
  bindBulk();
  bindOneButtonCards();
  bindMoneyBoxes();
  bindPhoneBoxes();
  bindSpelling();
  bindAutocomplete();
  bindLayout();
  bindResizers();
  bindTabs();
  bindHistory();
  bindCelebrations();
  bindPageTabs();
  $('#btnWaWeb').addEventListener('click', openWhatsAppWeb);
  bindWhatsAppSend();
  bindHistory();
  bindPageTools();
  bindActions();
  $('#page').addEventListener('click', (ev) => {
    const b = ev.target.closest('.page-del');
    if (b) { deletePage(Number(b.dataset.page)); return; }
    const s = ev.target.closest('.split-btn');
    if (s) togglePageBreak(Number(s.dataset.item));
  });
  $$('.m-switch button').forEach((b) => b.addEventListener('click', () => {
    document.body.dataset.pane = b.dataset.pane;
    $$('.m-switch button').forEach((x) => x.classList.toggle('is-on', x === b));
    if (b.dataset.pane === 'preview') { renderPreview(); requestAnimationFrame(fitPreview); }
    window.scrollTo(0, 0);
    $('main').scrollTop = 0;
  }));
  $('#btnBackToJob').addEventListener('click', () => {
    if (state.ctx && state.ctx.jobId) { showView('jobs'); openJob(state.ctx.jobId); }
  });

  try {
    const data = await api('bootstrap');
    state.blank = data.blank;
    state.inventory = data.inventory;
    state.customers = data.customers || [];
    state.vendors = data.vendors || [];
    state.accounts = data.accounts || [];
    state.saved = data.estimates;
    if (data.methods) state.methods = data.methods;
    if (data.receivers) state.receivers = data.receivers;
    if (data.dataDir) $('#dataDir').textContent = data.dataDir;
  } catch (err) {
    toast('Could not reach the server: ' + err.message, true);
    state.blank = { title: 'ESTIMATE', items: [], professional: { enabled: true, percent: 10 } };
  }

  let draft = null;
  try { draft = JSON.parse(localStorage.getItem(DRAFT_KEY) || 'null'); } catch (_) {}
  state.estimate = draft && draft.items
    ? draft
    : Object.assign(JSON.parse(JSON.stringify(state.blank)), { items: [blankItem(true)] });
  if (!state.estimate.professional) state.estimate.professional = { enabled: true, percent: 10 };
  try {
    const c = JSON.parse(localStorage.getItem(CTX_KEY) || 'null');
    if (c && c.kind) state.ctx = c;
  } catch (_) {}
  // A context pointing at a job that no longer exists is dropped.
  if (state.ctx.jobId && !state.saved.some((x) => x.id === state.ctx.jobId)) {
    state.ctx = newDraftCtx('estimate');
  }
  wtLoad();
  noteMilestones(state.saved);

  renderInventory();
  renderCustomers();
  renderVendors();
  renderAccounts();
  renderSaved();
  renderPayments();
  renderCalendar();
  fillForm();
  checkFont();
}

// The web edition signs in first and sets window.cloudReady; locally there's
// nothing to wait for.
(window.cloudReady || Promise.resolve()).then(boot);
