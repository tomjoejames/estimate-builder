'use strict';
/*
 * The workflow a job moves through:
 *
 *   Estimate -> Quotation -> Work confirmed -> Invoice -> Paid -> Vendors paid
 *
 * An estimate or a quotation is not yet work: nothing is owed, so neither
 * appears among payments. Confirming the work is the turning point — that's
 * when vendors are booked (the checklist) and the date goes on the calendar.
 *
 * A job is a saved estimate record. Its top-level fields are the estimate; the
 * later documents hang off it:
 *
 *   job.quotation      a full document, copied from the estimate
 *   job.invoice        a full document, copied from the quotation
 *   job.extras         a second bill for things asked for at the event — the
 *                      invoice's heading, its own lines; owed on top of it
 *   job.checklist      [{ desc, qty, unit, sell, vendorId, cost, status, note }]
 *   job.schedule       { date, start, end, venue, notes }
 *   job.payments       money received from the customer
 *   job.vendorPayments money paid out to vendors
 *
 * Shared by the server and the browser (like calc.js), so the stage shown on
 * screen and the rules the server applies are the same code.
 */

(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./calc'));
  else root.Jobs = factory(root.Calc);
})(typeof self !== 'undefined' ? self : this, function (Calc) {

  /** Keys that belong to the job, not to any one document. */
  const JOB_KEYS = ['id', 'savedAt', 'stage', 'quotation', 'invoice', 'extras', 'checklist',
    'schedule', 'payments', 'vendorPayments', 'createdAt', 'confirmed', 'history'];

  const STEPS = [
    { key: 'estimate', label: 'Estimate' },
    { key: 'quotation', label: 'Quotation' },
    { key: 'confirmed', label: 'Work confirmed' },
    { key: 'invoice', label: 'Invoice' },
    { key: 'received', label: 'Payment received' },
    { key: 'vendors', label: 'Vendors paid' },
  ];

  /** The columns of the workflow board, in order. */
  const COLUMNS = [
    { key: 'estimate', label: 'Estimates', hint: 'Not yet sent as a quotation' },
    { key: 'quotation', label: 'Quotations', hint: 'Waiting for the customer to confirm' },
    { key: 'confirmed', label: 'Confirmed work', hint: 'Booked — invoice still to raise' },
    { key: 'invoiced', label: 'Invoiced', hint: 'Waiting for payment' },
    { key: 'done', label: 'Completed', hint: 'Paid, vendors settled' },
  ];

  /** Work is confirmed once the customer says yes to the quotation. Jobs from
   *  before this step existed count as confirmed if they had a checklist. */
  function isConfirmed(job) {
    if (!job) return false;
    if (job.confirmed === false) return false;   // confirmation was undone
    return !!(job.confirmed || (job.checklist && job.checklist.length));
  }

  const CHECK_STATUS = ['Pending', 'Booked', 'Confirmed', 'Delivered', 'Cancelled'];

  /** A cancelled line stays on the list (crossed out) but costs nothing and
   *  needs no booking: it is left out of what vendors are owed. */
  function isCancelled(row) { return !!row && row.status === 'Cancelled'; }

  /**
   * "Self Supplied": a line we provide ourselves. Chosen like any vendor, but
   * there's no one to book or pay — its cost (₹0 unless an expense is typed)
   * counts toward the margin and nothing else.
   */
  const SELF = 'self';
  const SELF_VENDOR = { id: SELF, name: 'Self Supplied', service: 'We provide it ourselves', category: '' };

  function clone(o) { return o == null ? o : JSON.parse(JSON.stringify(o)); }

  /** Just the document fields of a job — what goes into a .docx. */
  function docOf(job) {
    const d = clone(job) || {};
    for (const k of JOB_KEYS) delete d[k];
    return d;
  }

  /** dd-mm-yyyy, the form the estimates already use. */
  function today(now) {
    const d = now || new Date();
    const p = (n) => String(n).padStart(2, '0');
    return p(d.getDate()) + '-' + p(d.getMonth() + 1) + '-' + d.getFullYear();
  }

  /** The document the customer is actually billed on. */
  function billingDoc(job) {
    if (!job) return null;
    return job.invoice || job.quotation || job;
  }

  /** Paid / balance / status, against what the customer is billed: the
   *  invoice (or quotation) plus the extras bill, if there is one. */
  function paymentSummary(job) {
    const doc = billingDoc(job) || {};
    const p = Calc.payment(Object.assign({}, doc, { payments: (job && job.payments) || [] }));
    if (!(job && job.extras)) return p;
    const extra = Calc.totals(job.extras).grand;
    const grand = Calc.round2(p.grand + extra);
    const balance = Calc.round2(grand - p.paid);
    let status = 'Unpaid';
    if (p.paid > 0 && balance > 0) status = 'Part paid';
    else if ((grand > 0 && balance <= 0) || (p.paid > 0 && grand <= 0)) status = 'Paid';
    return Object.assign({}, p, { grand, balance, status, extras: extra, main: p.grand });
  }

  // --- documents -----------------------------------------------------------

  function makeQuotation(job, now) {
    const q = docOf(job);
    q.title = 'QUOTATION';
    q.date = today(now);
    return q;
  }

  function makeInvoice(job, now) {
    const inv = docOf(job.quotation || job);
    inv.title = 'INVOICE';
    inv.date = today(now);
    return inv;
  }

  const EXTRAS_TITLE = 'INVOICE - EXTRAS';

  /** A separate bill for extras asked for at the event: the invoice's heading
   *  (client, event, ref), no lines yet. */
  function makeExtras(job, now) {
    const x = docOf(job.invoice || job.quotation || job);
    x.title = EXTRAS_TITLE;
    x.date = today(now);
    x.items = [];
    x.discount = 0;
    return x;
  }

  function isExtras(doc) { return /extra/i.test(String((doc && doc.title) || '')); }

  // --- checklist -----------------------------------------------------------

  const norm = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

  const STOP = new Set(['for', 'with', 'and', 'the', 'all', 'types', 'type', 'of', 'nos', 'per',
    'set', 'new', 'fresh', 'from', 'only', 'each', 'at', 'on', 'in']);

  /** Meaningful words — no numbers, sizes or filler — with plurals folded. */
  function words(s) {
    return norm(s).split(' ')
      .filter((w) => w.length >= 3 && !STOP.has(w) && !/^\d/.test(w) && !/^\d*x\d*$/.test(w))
      .map((w) => (w.length > 4 && w.endsWith('s') ? w.slice(0, -1) : w));
  }

  /**
   * The inventory item a line most likely came from. Estimates rarely word an
   * item exactly as inventory does — "LED WALL – P3 – With Processor Laptop &
   * Technician 32 X 12" against "LIVE LED Wall" — so this scores on shared
   * words: the share of the inventory name's words present in the line. A
   * match needs most of the name (60%+) and at least two words, unless the
   * whole name appears in the line. It's a suggestion: shown, and editable.
   */
  function matchInventory(desc, inventory) {
    const d = norm(desc);
    if (!d) return null;
    const dw = new Set(words(desc));
    let best = null;
    let bestScore = 0;
    for (const inv of inventory || []) {
      const n = norm(inv.name);
      if (!n) continue;
      if (n === d) return inv;
      const iw = words(inv.name);
      if (!iw.length) continue;
      const overlap = iw.filter((w) => dw.has(w)).length;
      // A one-word name ("Transportation", "Diesel") only counts when it's what
      // the line is about — its first word. Anywhere in the line is too eager:
      // "Fans – with Transportation + Power Cables" is fans, not transport.
      const whole = iw.length === 1
        ? words(desc)[0] === iw[0]
        : n.length >= 4 && (' ' + d + ' ').indexOf(' ' + n + ' ') >= 0;
      const ratio = whole ? 1 : overlap / iw.length;
      if (ratio < 0.6 || (overlap < 2 && !whole)) continue;
      // More of the name matched wins; then more words; then one with a vendor.
      const score = ratio * 10 + overlap + (inv.vendorId ? 0.5 : 0);
      if (score > bestScore) { best = inv; bestScore = score; }
    }
    return best;
  }

  /**
   * Turn the quotation (or estimate) into a checklist of what has to be booked.
   * Each line is matched to inventory to suggest the vendor and their cost.
   * Re-running keeps whatever was already set by hand on matching lines.
   */
  function buildChecklist(job, inventory) {
    const doc = job.quotation || job;
    const previous = {};
    for (const row of job.checklist || []) previous[norm(row.desc)] = row;

    const rows = [];
    // The quotation's lines, then any extras — those need booking and paying too.
    const lines = (doc.items || []).map((item, i) => ({ item, key: String(i) }))
      .concat(((job.extras && job.extras.items) || []).map((item, i) => ({ item, key: 'x' + i, extra: true })));
    lines.forEach(({ item, key, extra }) => {
      const i = key;
      const desc = String(item.desc || '').trim();
      if (!desc) return;
      const sell = Calc.lineAmount(item);
      const qty = Calc.num(item.qty);
      const prev = previous[norm(desc)];
      if (prev) {
        rows.push(Object.assign({}, prev, { desc, qty, unit: Calc.unitText(item), sell, extra: !!extra }));
        return;
      }
      const inv = matchInventory(desc, inventory);
      const unitCost = inv ? Calc.num(inv.cost) : 0;
      // A cost needs a real quantity. "72 + 121 = 193 Liters" has none we can
      // read, and guessing 1 would put a wrong figure on the vendor's account.
      rows.push({
        id: 'chk_' + i + '_' + norm(desc).slice(0, 12).replace(/ /g, '_'),
        desc,
        qty,
        unit: Calc.unitText(item),
        sell,
        vendorId: (inv && inv.vendorId) || '',
        cost: unitCost && qty > 0 ? Calc.round2(unitCost * qty) : 0,
        status: inv && inv.vendorId === SELF ? 'Confirmed' : 'Pending',
        note: '',
        extra: !!extra,
      });
    });
    return rows;
  }

  /** What each vendor is owed, has been paid, and is still due. */
  function vendorLedger(job, vendors) {
    const byId = {};
    for (const v of vendors || []) byId[v.id] = v;
    const ledger = {};
    for (const row of job.checklist || []) {
      if (!row.vendorId || row.vendorId === SELF || isCancelled(row)) continue;
      const l = ledger[row.vendorId] || (ledger[row.vendorId] = {
        vendorId: row.vendorId, vendor: byId[row.vendorId] || null,
        lines: [], owed: 0, paid: 0, balance: 0,
      });
      l.lines.push(row);
      l.owed = Calc.round2(l.owed + Calc.num(row.cost));
    }
    for (const p of job.vendorPayments || []) {
      const l = ledger[p.vendorId] || (ledger[p.vendorId] = {
        vendorId: p.vendorId, vendor: byId[p.vendorId] || null,
        lines: [], owed: 0, paid: 0, balance: 0,
      });
      l.paid = Calc.round2(l.paid + Calc.num(p.amount));
    }
    return Object.keys(ledger).map((k) => {
      const l = ledger[k];
      l.balance = Calc.round2(l.owed - l.paid);
      return l;
    }).sort((a, b) => b.owed - a.owed);
  }

  /** Selling price, vendor cost and the margin between them. */
  function margin(job) {
    const sell = Calc.round2(Calc.totals(billingDoc(job) || {}).subtotal +
      (job.extras ? Calc.totals(job.extras).subtotal : 0));
    const cost = Calc.round2((job.checklist || []).filter((r) => !isCancelled(r))
      .reduce((s, r) => s + Calc.num(r.cost), 0));
    return { sell, cost, margin: Calc.round2(sell - cost) };
  }

  // --- stages --------------------------------------------------------------

  function steps(job, vendors) {
    const pay = paymentSummary(job);
    const ledger = vendorLedger(job, vendors);
    const hasChecklist = !!(job.checklist && job.checklist.length);
    const confirmed = isConfirmed(job);
    const done = {
      estimate: true,
      quotation: !!job.quotation,
      confirmed,
      invoice: !!job.invoice,
      received: !!job.invoice && pay.status === 'Paid',
      // No vendor costs recorded means nothing to pay out.
      vendors: confirmed && (ledger.length ? ledger.every((l) => l.balance <= 0) : hasChecklist),
    };
    const list = STEPS.map((s) => ({ key: s.key, label: s.label, done: done[s.key] }));
    const next = list.find((s) => !s.done);
    return { list, current: next ? next.key : 'done', complete: !next, column: column(job, done) };
  }

  /** Which board column a job sits in. */
  function column(job, done) {
    if (!job.quotation) return 'estimate';
    if (!done.confirmed) return 'quotation';
    if (!job.invoice) return 'confirmed';
    if (!(done.received && done.vendors)) return 'invoiced';
    return 'done';
  }

  // --- indicator colour ------------------------------------------------------

  /** Whole days from `fromIso` to `toIso` (both YYYY-MM-DD). */
  function daysBetween(fromIso, toIso) {
    const a = Date.UTC(+fromIso.slice(0, 4), +fromIso.slice(5, 7) - 1, +fromIso.slice(8, 10));
    const b = Date.UTC(+toIso.slice(0, 4), +toIso.slice(5, 7) - 1, +toIso.slice(8, 10));
    return Math.round((b - a) / 86400000);
  }

  /**
   * A traffic light for a job (its summary): red needs attention now, amber is
   * coming up or waiting on someone, green is fine, grey is not yet work.
   * `s` needs column, schedule, balance, status, pendingBookings.
   */
  function signal(s, todayIso) {
    const col = s.column || 'estimate';
    if (col === 'done') return { level: 'green', text: 'Completed' };
    if (col === 'estimate') return { level: 'grey', text: 'Estimate only' };
    if (col === 'quotation') return { level: 'amber', text: 'Waiting for the customer' };
    const sc = s.schedule || {};
    const date = /^\d{4}-\d{2}-\d{2}$/.test(sc.date || '') ? sc.date : '';
    const end = /^\d{4}-\d{2}-\d{2}$/.test(sc.endDate || '') ? sc.endDate : date;
    const pending = Number(s.pendingBookings) || 0;
    if (date && todayIso) {
      const days = daysBetween(todayIso, date);
      const over = daysBetween(todayIso, end) < 0;
      if (over && s.balance > 0) return { level: 'red', text: 'Event over — ₹' + Calc.inr(s.balance) + ' to collect' };
      if (!over && days <= 3 && pending > 0) {
        return { level: 'red', text: pending + ' booking' + (pending > 1 ? 's' : '') + ' not confirmed' };
      }
      if (days === 0 || (days < 0 && !over)) return { level: 'amber', text: 'Event today' };
      if (days === 1) return { level: 'amber', text: 'Event tomorrow' };
      if (days > 1 && days <= 7) return { level: 'amber', text: 'Event in ' + days + ' days' };
    }
    if (s.status === 'Paid') return { level: 'green', text: col === 'invoiced' ? 'Paid — settle vendors' : 'Paid' };
    if (s.status === 'Part paid') return { level: 'amber', text: 'Part paid' };
    if (col === 'invoiced') return { level: 'amber', text: 'Invoice sent — unpaid' };
    return { level: 'green', text: date ? 'Booked' : 'Confirmed' };
  }

  // --- file names ----------------------------------------------------------

  const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  /**
   * The name a document is saved under, Word or PDF:
   *
   *   invoice number - client name - event date      e.g.  1900 - SICAME - nov 5
   *
   * The number is the first figure in the Ref. No ("CE 1900 / 2026" -> 1900);
   * the date is read out of "Event Date" ("5th November 2026" -> nov 5).
   */
  function docName(est) {
    const e = est || {};
    const clean = (s) => String(s || '').replace(/[\\/:*?"<>|\n\r\t]+/g, ' ').replace(/\s+/g, ' ').trim();
    const num = (String(e.refNo || '').match(/\d+/) || [''])[0];
    // Imported files often have the name and address on one line
    // ("Spartan International School NO 570, Kannadasan Street") — keep the name.
    const who = String(e.customerName || String(e.clientLines || '').split('\n')[0]);
    const client = clean(who.split(',')[0].replace(/\s+(?:no\.?\s*|#\s*)?\d.*$/i, '')).slice(0, 60);
    const iso = guessDate(e.eventDate);
    const when = iso ? MON[+iso.slice(5, 7) - 1] + ' ' + (+iso.slice(8, 10)) : clean(e.eventDate).slice(0, 30);
    const name = [num, client, when, isExtras(e) ? 'Extras' : ''].filter(Boolean).join(' - ');
    return name || clean(e.title) || 'Estimate';
  }

  // --- bill numbers --------------------------------------------------------

  const FIRST_BILL = 1706;

  /** The number in a reference: "CE 1647 /2026" -> 1647 (0 when there isn't one). */
  function billNumber(ref) {
    const m = String(ref || '').match(/\b(\d{3,6})\b/);
    return m ? Number(m[1]) : 0;
  }

  /**
   * The next bill number: one more than the highest used so far — never below
   * 1706. `refs` are the references already in use (saved jobs, open drafts).
   */
  function nextBillNumber(refs) {
    let max = FIRST_BILL - 1;
    for (const r of refs || []) {
      const n = billNumber(r);
      // Ignore years ("2026") and stray long numbers mistaken for a bill number.
      if (n && n < 100000 && !(n >= 1990 && n <= 2100 && String(r).trim().length <= 4)) max = Math.max(max, n);
    }
    return max + 1;
  }

  /** "CE 1706 / 2026" — the house style. */
  function billRef(n, now) {
    return 'CE ' + n + ' / ' + (now || new Date()).getFullYear();
  }

  // --- dates ---------------------------------------------------------------

  const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

  /**
   * Read a date out of the free text in "Event Date" — "24th & 25th July 2026",
   * "30th July 2026", "12-09-2026" — as YYYY-MM-DD, or '' if it can't tell.
   */
  function guessDate(text, fallbackYear) {
    const s = String(text || '').toLowerCase();
    let m = s.match(/\b(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})\b/);
    if (m) return iso(+m[3], +m[2], +m[1]);
    m = s.match(/\b(\d{4})-(\d{2})-(\d{2})\b/);
    if (m) return iso(+m[1], +m[2], +m[3]);
    const mon = MONTHS.findIndex((x) => s.indexOf(x) >= 0);
    const day = s.match(/\b(\d{1,2})(?:st|nd|rd|th)?\b/);
    const year = s.match(/\b(20\d{2})\b/);
    if (mon >= 0 && day) return iso(year ? +year[1] : (fallbackYear || new Date().getFullYear()), mon + 1, +day[1]);
    return '';
  }

  function iso(y, mo, d) {
    if (!(mo >= 1 && mo <= 12 && d >= 1 && d <= 31)) return '';
    return y + '-' + String(mo).padStart(2, '0') + '-' + String(d).padStart(2, '0');
  }

  return {
    JOB_KEYS, STEPS, COLUMNS, CHECK_STATUS, SELF, SELF_VENDOR, isConfirmed, isCancelled,
    docOf, billingDoc, paymentSummary, today,
    makeQuotation, makeInvoice, makeExtras, isExtras, EXTRAS_TITLE,
    matchInventory, buildChecklist, vendorLedger, margin,
    steps, guessDate, signal, daysBetween, docName, billNumber, nextBillNumber, billRef, FIRST_BILL,
  };
});
