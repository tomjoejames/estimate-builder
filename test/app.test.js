'use strict';
// Automated checks for Estimate Builder. Run with:  npm test
// Uses Node's built-in test runner — nothing to install. Customer files in
// samples/ (not in git) are round-tripped when present, skipped otherwise.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');

const Calc = require('../lib/calc');
const Jobs = require('../lib/jobs');
const docx = require('../lib/docx');
const { createApi } = require('../lib/api');

// ── helpers ────────────────────────────────────────────────────────────────

function memoryApi() {
  const mem = {};
  const safety = [];
  const store = {
    load: (k, d) => (k in mem ? JSON.parse(JSON.stringify(mem[k])) : d),
    save: (k, v) => { mem[k] = JSON.parse(JSON.stringify(v)); },
    keepSafety: (dump) => { safety.push(dump); return 'before-restore-test.json'; },
    dataDir: '(memory)',
  };
  const api = createApi(store);
  const call = (method, route, body) => api.handle(method, route, body || {});
  const ok = (method, route, body) => {
    const r = call(method, route, body);
    assert.ok(r.status < 400, method + ' ' + route + ' → ' + r.status + ' ' + JSON.stringify(r.json));
    return r.json;
  };
  return { call, ok, mem, safety };
}

function sampleEstimate(extra) {
  return Object.assign({
    title: 'ESTIMATE', refNo: 'CE 1900 / 2026', customerName: 'Test Client, Chennai',
    eventName: 'Annual Day', eventDate: '5th Nov 2026', date: '01-11-2026',
    items: [
      { desc: 'LED wall', qty: 1, unit: 'nos', rate: 10000 },
      { desc: 'Chairs', qty: 200, unit: 'nos', rate: 15 },
      { desc: 'Sound system', qty: 1, unit: 'set', rate: 12000 },
    ],
    professional: { enabled: true, percent: 10 },
  }, extra || {});
}

// ── money ──────────────────────────────────────────────────────────────────

test('Indian number formatting', () => {
  assert.equal(Calc.inr(177100), '1,77,100.00');
  assert.equal(Calc.inr(999), '999.00');
  assert.equal(Calc.inr(12345678.5), '1,23,45,678.50');
  assert.equal(Calc.inr(-1500), '-1,500.00');
  assert.equal(Calc.group(125000), '1,25,000');
  assert.equal(Calc.group(1250.5), '1,250.50');
  assert.equal(Calc.group(0), '');
});

test('reading typed amounts: commas, ₹ and spaces are ignored', () => {
  assert.equal(Calc.num('1,25,000'), 125000);
  assert.equal(Calc.num('₹ 2,000.50'), 2000.5);
  assert.equal(Calc.num(''), 0);
  assert.equal(Calc.num('abc'), 0);
  assert.equal(Calc.num(null), 0);
});

test('a size in the description multiplies out: 6 x 3 = 18', () => {
  assert.deepEqual(Calc.sizeQty('LED wall 6 x 3'), { qty: 18, text: '6 x 3' });
  assert.equal(Calc.sizeQty('LED WALL – P3 – 32X12').qty, 384);
  assert.equal(Calc.sizeQty('Barricades 10 × 4 feet').qty, 40);
  assert.equal(Calc.sizeQty('Stage 6.5 x 3').qty, 19.5);
  assert.equal(Calc.sizeQty('Truss 20 x 10 x 2').qty, 400);
  assert.equal(Calc.sizeQty('Platform 8 x 4, wings 6 x 3').qty, 18, 'the last size wins');
  assert.equal(Calc.sizeQty('Sound system'), null);
  assert.equal(Calc.sizeQty('Generator 125 KVA'), null);
});

test('line amounts and totals', () => {
  const e = sampleEstimate();
  assert.equal(Calc.lineAmount(e.items[1]), 3000);
  assert.equal(Calc.lineAmount({ manualAmount: true, amount: 777, qty: 2, rate: 1 }), 777);
  const t = Calc.totals(e);
  assert.deepEqual([t.subtotal, t.professional, t.gross, t.discount, t.grand], [25000, 2500, 27500, 0, 27500]);
  const d = Calc.totals(Object.assign({}, e, { discount: 1500 }));
  assert.deepEqual([d.gross, d.discount, d.grand], [27500, 1500, 26000]);
  const off = Calc.totals(Object.assign({}, e, { professional: { enabled: false, percent: 10 } }));
  assert.equal(off.grand, 25000);
});

test('Grand Total target by adjusting rates lands exactly, quantities untouched', () => {
  for (const goal of [50000, 33333, 120000, 26000]) {
    const e = sampleEstimate();
    const qty = e.items.map((i) => i.qty);
    const r = Calc.scaleToTarget(e, goal);
    assert.equal(Calc.totals(e).grand, goal, 'target ' + goal);
    assert.ok(r.hit);
    assert.deepEqual(e.items.map((i) => i.qty), qty);
    for (const it of e.items) assert.equal(it.rate, Math.round(it.rate), 'rates are whole rupees');
  }
  assert.throws(() => Calc.scaleToTarget(sampleEstimate(), 0));
});

test('Grand Total target by discount keeps rates; cannot raise the total', () => {
  const e = sampleEstimate();
  const rates = e.items.map((i) => i.rate);
  Calc.discountToTarget(e, 25000);
  assert.equal(e.discount, 2500);
  assert.equal(Calc.totals(e).grand, 25000);
  assert.deepEqual(e.items.map((i) => i.rate), rates);
  assert.throws(() => Calc.discountToTarget(sampleEstimate(), 30000), /only bring the total down/);
});

test('payment status', () => {
  const e = sampleEstimate();
  assert.equal(Calc.payment(e).status, 'Unpaid');
  assert.equal(Calc.payment(Object.assign({}, e, { payments: [{ amount: 1000 }] })).status, 'Part paid');
  const full = Calc.payment(Object.assign({}, e, { payments: [{ amount: 27500 }] }));
  assert.equal(full.status, 'Paid');
  assert.equal(full.balance, 0);
});

test('phone boxes: +91 and spaces removed, UPI ids left alone', () => {
  assert.equal(Calc.cleanPhone('+91 94441 67776'), '9444167776');
  assert.equal(Calc.cleanPhone('+91-94441-67776'), '9444167776');
  assert.equal(Calc.cleanPhone('0091 9444167776'), '9444167776');
  assert.equal(Calc.cleanPhone('919444167776'), '9444167776');
  assert.equal(Calc.cleanPhone('94441 67776'), '9444167776');
  assert.equal(Calc.cleanPhone('044 2345 6789'), '04423456789', 'landline keeps its 0');
  assert.equal(Calc.cleanPhone('+9'), '+9', 'half-typed +91 is left until complete');
  assert.equal(Calc.cleanPhone('+91'), '');
  assert.equal(Calc.cleanPhone('shine@okhdfc'), 'shine@okhdfc');
  assert.equal(Calc.cleanPhone(''), '');
  assert.equal(Calc.waNumber(Calc.cleanPhone('+91 94441 67776')), '919444167776', 'WhatsApp still gets the 91');
});

test('WhatsApp numbers and UPI links', () => {
  assert.equal(Calc.waNumber('94441 67776'), '919444167776');
  assert.equal(Calc.waNumber('+91 94441-67776'), '919444167776');
  assert.equal(Calc.waNumber('094441 67776'), '919444167776');
  assert.ok(!Calc.waValid('12345'));
  assert.ok(Calc.isUpiId('shine@okhdfc'));
  assert.ok(!Calc.isUpiId('9444167776'));
  assert.equal(Calc.upiLink({ upi: '9444167776', amount: 10 }), null);
  const link = Calc.upiLink({ upi: 'shine@okhdfc', name: 'Shine', amount: 1500, note: 'CE 1900' });
  assert.match(link, /^upi:\/\/pay\?pa=shine%40okhdfc&pn=Shine&am=1500\.00&cu=INR&tn=CE%201900$/);
});

// ── autocorrect ────────────────────────────────────────────────────────────

test('autocorrect fixes known mistakes and keeps the case they were typed in', () => {
  const Spell = require('../lib/spell');
  assert.equal(Spell.correct('recieve'), 'receive');
  assert.equal(Spell.correct('Chiars'), 'Chairs');
  assert.equal(Spell.correct('GENRATOR'), 'GENERATOR');
  assert.equal(Spell.correct('quotaion'), 'quotation');
  assert.equal(Spell.correct('chairs'), null, 'correct words are left alone');
  assert.equal(Spell.correct('Spartan'), null, 'names it does not know are left alone');
  assert.equal(Spell.correct('recieve', new Set(['recieve'])), null, 'a word put back is not corrected again');
  // No entry may "correct" a word into itself, and every fix is a different word.
  for (const [k, v] of Object.entries(Spell.FIXES)) {
    assert.equal(k, k.toLowerCase(), k + ' is lower case');
    assert.notEqual(k, v.toLowerCase(), k + ' changes something');
  }
});

// ── jobs ───────────────────────────────────────────────────────────────────

test('file names: number - client - date, extras marked', () => {
  assert.equal(Jobs.docName(sampleEstimate()), '1900 - Test Client - nov 5');
  assert.equal(Jobs.docName(sampleEstimate({ title: 'INVOICE - EXTRAS' })), '1900 - Test Client - nov 5 - Extras');
  assert.equal(Jobs.docName({ customerName: 'Spartan International School NO 570, Kannadasan St' }), 'Spartan International School');
  assert.equal(Jobs.docName({}), 'Estimate');
  assert.ok(!/[\\/:*?"<>|]/.test(Jobs.docName({ refNo: '1/2', customerName: 'A/B: C?' })));
});

test('bill numbers: next after the highest used, never below 1706', () => {
  assert.equal(Jobs.nextBillNumber([]), 1706);
  assert.equal(Jobs.nextBillNumber(['CE 1428 /2025', 'CE 1702/2026', '']), 1706, 'older numbers: start at 1706');
  assert.equal(Jobs.nextBillNumber(['CE 1706 / 2026', 'CE 1709 /2026', 'CE 1650']), 1710);
  assert.equal(Jobs.nextBillNumber(['CE 000/ 22', 'no number']), 1706);
  assert.equal(Jobs.billNumber('CE 1647 /2026'), 1647);
  assert.equal(Jobs.billRef(1706, new Date('2026-11-09')), 'CE 1706 / 2026');
});

test('reading event dates', () => {
  assert.equal(Jobs.guessDate('24th & 25th July 2026'), '2026-07-24');
  assert.equal(Jobs.guessDate('12-09-2026'), '2026-09-12');
  assert.equal(Jobs.guessDate('30th July 2026'), '2026-07-30');
  assert.equal(Jobs.guessDate('sometime'), '');
});

test('vendor ledger skips Self Supplied and cancelled lines', () => {
  const job = {
    checklist: [
      { desc: 'a', vendorId: 'v1', cost: 1000, status: 'Booked' },
      { desc: 'b', vendorId: 'v1', cost: 500, status: 'Cancelled' },
      { desc: 'c', vendorId: Jobs.SELF, cost: 300, status: 'Confirmed' },
      { desc: 'd', vendorId: 'v2', cost: 200, status: 'Pending' },
    ],
    vendorPayments: [{ vendorId: 'v1', amount: 400 }],
  };
  const l = Jobs.vendorLedger(job, [{ id: 'v1', name: 'One' }]);
  assert.deepEqual(l.map((x) => [x.vendorId, x.owed, x.paid, x.balance]), [['v1', 1000, 400, 600], ['v2', 200, 0, 200]]);
  job.items = [{ desc: 'a', qty: 1, rate: 5000 }];
  assert.deepEqual(Jobs.margin(job), { sell: 5000, cost: 1500, margin: 3500 });   // self's ₹300 counts, cancelled doesn't
});

test('extras bill: copied heading, no lines, owed on top of the invoice', () => {
  const job = sampleEstimate({ id: 'j', payments: [{ amount: 5000 }], confirmed: { at: 'x' } });
  job.quotation = Jobs.makeQuotation(job);
  job.invoice = Jobs.makeInvoice(job);
  job.extras = Jobs.makeExtras(job);
  assert.equal(job.extras.title, 'INVOICE - EXTRAS');
  assert.equal(job.extras.items.length, 0);
  assert.equal(job.extras.customerName, job.customerName);
  job.extras.items = [{ desc: 'Extra fans', qty: 2, rate: 500 }];
  const p = Jobs.paymentSummary(job);
  assert.deepEqual([p.main, p.extras, p.grand, p.balance, p.status], [27500, 1100, 28600, 23600, 'Part paid']);
  const rows = Jobs.buildChecklist(job, []);
  assert.ok(rows.some((r) => r.desc === 'Extra fans' && r.extra));
});

test('workflow steps and board column', () => {
  const job = sampleEstimate();
  assert.equal(Jobs.steps(job).column, 'estimate');
  job.quotation = Jobs.makeQuotation(job);
  assert.equal(Jobs.steps(job).column, 'quotation');
  job.confirmed = { at: 'x' };
  job.checklist = Jobs.buildChecklist(job, []);
  assert.equal(Jobs.steps(job).column, 'confirmed');
  job.invoice = Jobs.makeInvoice(job);
  assert.equal(Jobs.steps(job).column, 'invoiced');
  job.payments = [{ amount: 27500 }];
  assert.equal(Jobs.steps(job).column, 'done');
  job.confirmed = false;
  assert.ok(!Jobs.isConfirmed(job));
});

// ── Word files ─────────────────────────────────────────────────────────────

test('a document written and read back keeps its content and totals', () => {
  const e = sampleEstimate({ headline: 'Main Auditorium · 5th Nov' });
  const back = docx.parse(docx.generate(e));
  assert.equal(back.title, 'ESTIMATE');
  assert.deepEqual(back.items.filter((i) => i.desc).map((i) => i.desc), ['LED wall', 'Chairs', 'Sound system']);
  assert.equal(Calc.totals(back).grand, Calc.totals(e).grand);
  assert.equal(back.headline, 'Main Auditorium · 5th Nov');
});

test('with a discount: no "Less: Discount" line, Grand Total and Payable both shown, discount read back', () => {
  const bodyText = (buf) => {
    const doc = require('../lib/zip').unzip(buf).find((x) => x.name === 'word/document.xml');
    return doc.data.toString('utf8').replace(/<[^>]+>/g, '');
  };
  const e = sampleEstimate({ discount: 1500 });
  const buf = docx.generate(e);
  const text = bodyText(buf);
  assert.ok(!/Less: Discount/.test(text), 'no discount line printed');
  assert.match(text, /Grand Total/);
  assert.match(text, /Total Amount Payable \(after discount\)/);
  assert.match(text, /27,500\.00/);
  assert.match(text, /26,000\.00/);
  const back = docx.parse(buf);
  assert.equal(back.discount, 1500);
  assert.equal(Calc.totals(back).grand, 26000);
  // Without a discount there is no "payable" line at all.
  assert.ok(!/Payable/.test(bodyText(docx.generate(sampleEstimate()))));
});

test('page breaks, fills and fit-on-one-page produce a valid file', () => {
  const e = sampleEstimate();
  for (let i = 0; i < 30; i++) e.items.push({ desc: 'Line ' + i, qty: 1, rate: 100 });
  const back = docx.parse(docx.generate(e, { breaks: [10, 25], fills: [{ page: 0, twips: 600 }], fontScale: 0.8 }));
  assert.equal(back.items.filter((i) => i.desc).length, 33, 'filler rows are not read back as lines');
  assert.equal(Calc.totals(back).subtotal, Calc.totals(e).subtotal);
});

test('a blank "Total payable" row under the Grand Total is not a discount', () => {
  // Older bills have the row with nothing in it; reading it as ₹0 payable
  // once turned the whole bill into a discount.
  const zip = require('../lib/zip');
  const buf = docx.generate(sampleEstimate({ discount: 1500 }));
  const entries = zip.unzip(buf);
  const doc = entries.find((x) => x.name === 'word/document.xml');
  // Blank out the payable figure, keep its label.
  let xml = doc.data.toString('utf8');
  xml = xml.replace(/26,000\.00/, '');
  doc.data = Buffer.from(xml, 'utf8');
  const back = docx.parse(zip.zip(entries.map((x) => ({ name: x.name, data: x.data }))));
  assert.equal(back.discount || 0, 0);
  assert.equal(Calc.totals(back).grand, 27500);
});

test('bills as typed: "--" professional charge means none; "1,000,00" means 1,000.00', () => {
  const zip = require('../lib/zip');
  const edit = (est, fn) => {
    const entries = zip.unzip(docx.generate(est));
    const doc = entries.find((x) => x.name === 'word/document.xml');
    doc.data = Buffer.from(fn(doc.data.toString('utf8')), 'utf8');
    return docx.parse(zip.zip(entries.map((x) => ({ name: x.name, data: x.data }))));
  };
  // Professional Charges @ 10%  --  -> not charged
  const noPro = edit(sampleEstimate(), (xml) => xml.replace('2,500.00', '--'));
  assert.equal(noPro.professional.enabled, false);
  assert.equal(Calc.totals(noPro).grand, 25000);
  // A line typed as "3,000,00"
  const typo = edit(sampleEstimate({ items: [{ desc: 'Transportation', manualAmount: true, amount: 3000 }] }),
    (xml) => xml.replace(/3,000\.00/, '3,000,00'));
  assert.equal(Calc.lineAmount(typo.items.find((i) => i.desc === 'Transportation')), 3000);
  // A dot where a comma goes: "27.500.00"-style typos in the Grand Total.
  const dot = edit(sampleEstimate(), (xml) => xml.replace('3,000.00', '3.00,000.00'));
  assert.equal(Calc.lineAmount(dot.items[1]), 300000);
  // "Discounted Rate" under the Grand Total is the price after the discount.
  const dr = edit(sampleEstimate({ discount: 2500 }), (xml) => xml.replace('Total Amount Payable (after discount)', 'Discounted Rate'));
  assert.equal(dr.discount, 2500);
  assert.equal(Calc.totals(dr).grand, 25000);
  // The printed Grand Total is kept for checking.
  assert.equal(docx.parse(docx.generate(sampleEstimate())).printedGrand, 27500);
});

const SAMPLES = path.join(__dirname, '..', 'samples');
const sampleFiles = fs.existsSync(SAMPLES) ? fs.readdirSync(SAMPLES).filter((f) => f.endsWith('.docx')) : [];
test('real estimates in samples/ round-trip unchanged', { skip: !sampleFiles.length && 'no samples/ folder' }, () => {
  for (const f of sampleFiles) {
    const a = docx.parse(fs.readFileSync(path.join(SAMPLES, f)));
    const b = docx.parse(docx.generate(a));
    assert.equal(b.items.length, a.items.length, f + ': line count');
    assert.equal(Calc.totals(b).grand, Calc.totals(a).grand, f + ': grand total');
    assert.equal(b.title, a.title, f + ': title');
  }
});

// ── the API, end to end ────────────────────────────────────────────────────

test('full job: estimate → quotation → confirm → invoice → extras → payments → vendors', () => {
  const { ok, call } = memoryApi();
  const boot = ok('GET', 'bootstrap');
  assert.ok(boot.blank && Array.isArray(boot.estimates));

  const saved = ok('POST', 'estimates', { estimate: sampleEstimate() });
  const id = saved.id;
  assert.ok(saved.customer, 'customer filed');
  const est = ok('GET', 'estimates/' + id);
  assert.equal(est.customerName, 'Test Client, Chennai');

  // Order is enforced.
  assert.equal(call('POST', 'estimates/' + id + '/payments', { amount: 100 }).status, 400);
  assert.equal(call('POST', 'estimates/' + id + '/invoice').status, 400);
  assert.equal(call('POST', 'estimates/' + id + '/confirm').status, 400);

  ok('POST', 'estimates/' + id + '/quotation');
  assert.equal(call('POST', 'estimates/' + id + '/quotation').status, 409, 'no second quotation by accident');
  let job = ok('POST', 'estimates/' + id + '/confirm', { date: '2026-11-05', venue: 'Hall A' });
  assert.equal(job.schedule.date, '2026-11-05');
  assert.equal(job.checklist.length, 3);

  assert.equal(call('POST', 'estimates/' + id + '/extras').status, 400, 'extras need the invoice first');
  ok('POST', 'estimates/' + id + '/invoice');
  job = ok('POST', 'estimates/' + id + '/extras');
  job.extras.items = [{ desc: 'Extra fans', qty: 2, rate: 500 }];
  job = ok('PUT', 'estimates/' + id + '/doc/extras', { doc: job.extras });
  assert.ok(job.checklist.some((r) => r.desc === 'Extra fans'), 'extras join the booking list');

  // A save from the editor must not wipe the later documents.
  ok('POST', 'estimates', { estimate: Object.assign(Jobs.docOf(job), { id }) });
  job = ok('GET', 'estimates/' + id);
  assert.ok(job.quotation && job.invoice && job.extras && job.checklist.length === 4);

  // Booking list: sanitised, cancelled lines saved.
  const rows = job.checklist.map((r, i) => Object.assign({}, r, {
    vendorId: i < 2 ? 'v1' : '', cost: i === 0 ? '4,000' : 2000, status: i === 1 ? 'Cancelled' : 'Nonsense',
  }));
  job = ok('PUT', 'estimates/' + id + '/checklist', { checklist: rows });
  assert.equal(job.checklist[0].cost, 4000, 'comma amount read');
  assert.equal(job.checklist[1].status, 'Cancelled');
  assert.equal(job.checklist[2].status, 'Pending', 'unknown status falls back');

  // Payments: against invoice + extras.
  assert.equal(call('POST', 'estimates/' + id + '/payments', { amount: 0 }).status, 400);
  const p = ok('POST', 'estimates/' + id + '/payments', { amount: 28600, method: 'UPI', receivedBy: 'Tom' });
  assert.equal(p.summary.status, 'Paid');
  assert.equal(p.summary.grand, 28600);

  // Vendor owed only for the live line (₹4,000), not the cancelled one.
  const sum = ok('GET', 'estimates').find((s) => s.id === id);
  assert.equal(sum.vendorDue, 4000);
  assert.equal(sum.hasExtras, true);
  ok('POST', 'estimates/' + id + '/vendor-payments', { vendorId: 'v1', amount: 4000 });
  assert.equal(ok('GET', 'estimates').find((s) => s.id === id).column, 'done');

  // Can't go back before confirmation while payments exist.
  assert.equal(call('POST', 'estimates/' + id + '/back', { to: 'quotation' }).status, 400);
  // Word file of the extras bill, named after the job.
  const ex = call('POST', 'export', { estimate: job.extras });
  assert.equal(ex.status, 200);
  assert.equal(ex.file.name, '1900 - Test Client - nov 5 - Extras.docx');

  ok('DELETE', 'estimates/' + id);
  assert.equal(call('GET', 'estimates/' + id).status, 404);
});

test('quick invoice: one call does quotation, confirmation, booking list and invoice', () => {
  const { ok, call } = memoryApi();
  const id = ok('POST', 'estimates', { estimate: sampleEstimate({ title: 'INVOICE', date: '03-11-2026' }) }).id;
  const job = ok('POST', 'estimates/' + id + '/quick');
  assert.equal(job.title, 'ESTIMATE');
  assert.equal(job.quotation.title, 'QUOTATION');
  assert.equal(job.invoice.title, 'INVOICE');
  assert.equal(job.invoice.date, '03-11-2026', 'keeps the date typed');
  assert.ok(Jobs.isConfirmed(job));
  assert.equal(job.schedule.date, '2026-11-05');
  assert.equal(call('POST', 'estimates/' + id + '/quick').status, 409);
});

test('sending a job back keeps what was taken off in its history', () => {
  const { ok } = memoryApi();
  const id = ok('POST', 'estimates', { estimate: sampleEstimate() }).id;
  ok('POST', 'estimates/' + id + '/quotation');
  ok('POST', 'estimates/' + id + '/confirm', { date: '2026-11-05' });
  ok('POST', 'estimates/' + id + '/invoice');
  const job = ok('POST', 'estimates/' + id + '/back', { to: 'estimate' });
  assert.ok(!job.quotation && !job.invoice && !Jobs.isConfirmed(job));
  assert.deepEqual(job.history.map((h) => h.kind), ['invoice', 'quotation']);
});

test('vendors, customers, inventory and accounts save and clean their input', () => {
  const { ok, call } = memoryApi();
  const v = ok('POST', 'vendors/new', { vendor: { name: '  Sri Balaji Sounds ', phone: '98400 12345' } }).vendor;
  assert.equal(v.name, 'Sri Balaji Sounds');
  assert.equal(call('POST', 'vendors/new', { vendor: { name: '' } }).status, 400);
  const vs = ok('PUT', 'vendors', { vendors: [Object.assign({}, v, { name: 'Renamed' })] });
  assert.equal(vs[0].name, 'Renamed');
  assert.ok(Array.isArray(ok('PUT', 'inventory', { inventory: [{ name: 'LED wall', rate: '1,500' }] })));
  assert.ok(Array.isArray(ok('GET', 'customers')));
  assert.ok(Array.isArray(ok('GET', 'accounts')));
  assert.equal(call('GET', 'nothing-here').status, 404);
});

test('backup and restore: everything out, everything back, old data kept first', () => {
  const { ok, call, safety } = memoryApi();
  ok('POST', 'estimates', { estimate: sampleEstimate() });
  const b = call('GET', 'backup');
  assert.equal(b.status, 200);
  const dump = JSON.parse(String(b.file.data));
  assert.equal(dump.app, 'estimate-builder');
  assert.equal(dump.estimates.length, 1);
  assert.equal(call('POST', 'restore', { backup: { app: 'other' } }).status, 400);
  const r = ok('POST', 'restore', { backup: Object.assign({}, dump, { estimates: [] }) });
  assert.equal(r.restored.estimates, 0);
  assert.equal(safety.length, 1, 'previous data kept before restoring');
  assert.equal(ok('GET', 'estimates').length, 0);
});

test('add from a file: new jobs and customers added, nothing here replaced, twice is harmless', () => {
  const { ok, call, safety } = memoryApi();
  // Already here: one job and the customer "Test Client".
  const mine = ok('POST', 'estimates', { estimate: sampleEstimate({ customerName: 'Test Client' }) });
  const before = ok('GET', 'estimates/' + mine.id);
  const file = {
    app: 'estimate-builder', version: 1,
    customers: [{ id: 'cus_x1', name: 'test client' }, { id: 'cus_x2', name: 'New School' }],
    estimates: [
      Object.assign(sampleEstimate({ customerName: 'Test Client' }), { id: 'imp_1', customerId: 'cus_x1', createdAt: '2025-01-01' }),
      Object.assign(sampleEstimate({ customerName: 'New School' }), { id: 'imp_2', customerId: 'cus_x2', createdAt: '2025-02-01' }),
      Object.assign(sampleEstimate(), { id: mine.id, customerName: 'SHOULD NOT REPLACE' }),
    ],
  };
  const r = ok('POST', 'merge', { backup: file });
  assert.deepEqual([r.added.estimates, r.skipped.estimates, r.added.customers, r.skipped.customers], [2, 1, 1, 1]);
  assert.equal(safety.length, 1, 'what was here is kept first');
  assert.deepEqual(ok('GET', 'estimates/' + mine.id), before, 'the job already here is untouched');
  const imp1 = ok('GET', 'estimates/imp_1');
  const here = ok('GET', 'customers').find((c) => c.name === 'Test Client');
  assert.equal(imp1.customerId, here.id, 'an incoming customer with a name already on file points at that one');
  assert.equal(ok('GET', 'customers').length, 2);
  const again = ok('POST', 'merge', { backup: file });
  assert.equal(again.added.estimates, 0, 'adding the same file again adds nothing');
  assert.equal(ok('GET', 'estimates').length, 3);
  assert.equal(call('POST', 'merge', { backup: { app: 'nope' } }).status, 400);
});

// ── the code that ships ────────────────────────────────────────────────────

test('browser files parse, and the web build is up to date', () => {
  const { execFileSync } = require('child_process');
  const root = path.join(__dirname, '..');
  for (const f of ['public/app.js', 'webapp/cloud.js', 'webapp/node-shim.js']) {
    execFileSync(process.execPath, ['--check', path.join(root, f)]);
  }
  const html = fs.readFileSync(path.join(root, 'public/index.html'), 'utf8');
  const app = fs.readFileSync(path.join(root, 'public/app.js'), 'utf8');
  // Every #id the script looks up exists in the page (ids made at run time excepted).
  const madeAtRunTime = new Set(['vpickPop', 'acPop', 'measure', 'jobMove']);
  const ids = new Set([...html.matchAll(/id="([^"]+)"/g)].map((m) => m[1]));
  const used = [...app.matchAll(/\$\('#([A-Za-z][\w-]*)'\)/g)].map((m) => m[1]);
  const missing = [...new Set(used)].filter((id) => !ids.has(id) && !madeAtRunTime.has(id));
  assert.deepEqual(missing, [], 'ids used by app.js but missing from index.html');
});

test('database rules: only the allowed login reads or writes; shared files are get-only', () => {
  const rules = fs.readFileSync(path.join(__dirname, '..', 'firestore.rules'), 'utf8');
  assert.match(rules, /request\.auth != null/);
  assert.match(rules, /match \/shared\/\{key\} \{\s*allow get: if true;/);
  assert.ok(!/allow (read|write|list)[^;]*: if true/.test(rules), 'nothing is open to everyone except single-file get');
});
