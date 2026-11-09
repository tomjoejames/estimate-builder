'use strict';
/*
 * Everything the app can be asked to do — save a job, make a quotation, record
 * a payment, build a Word file — as one function: handle(method, route, body).
 *
 * The same code runs in two places:
 *   - the local app (server.js), where the store is JSON files on disk;
 *   - the web app (Firebase), where the store is Firestore, in the browser.
 * So both behave the same, and a fix in one is a fix in both.
 *
 * `store` provides load(name, fallback), save(name, value), keepSafety(snapshot)
 * (returns a name for it) and dataDir (shown on the Backup page).
 */

const docx = require('./docx');
const Calc = require('./calc');
const Jobs = require('./jobs');

// Every list the app keeps.
const STORES = ['estimates', 'customers', 'vendors', 'inventory', 'accounts'];

let nextIdCounter = 0;
function newId(prefix) {
  nextIdCounter += 1;
  return prefix + '_' + Date.now().toString(36) + '_' + nextIdCounter.toString(36) +
    Math.random().toString(36).slice(2, 5);
}

/** A vendor's contact people: [{ name, role, phone }], blanks dropped. */
function cleanContacts(list) {
  return (Array.isArray(list) ? list : []).map((c) => ({
    name: String((c && c.name) || '').trim(),
    role: String((c && c.role) || '').trim(),
    phone: String((c && c.phone) || '').trim(),
  })).filter((c) => c.name || c.phone);
}

function out(status, json) { return { status, json }; }
function file(data, name, type) { return { status: 200, file: { data, name, type } }; }

/** A filesystem-safe filename for a downloaded estimate. */
/** e.g. "1900 - SICAME - nov 5.docx" — see Jobs.docName. */
function docFilename(est) {
  return Jobs.docName(est).replace(/"/g, '') + '.docx';
}

function createApi(store) {
  const load = store.load;
  const save = store.save;

/**
   * The people money is received by. Seeded with the names already used on the
   * payments page; the UPI id against each is left blank on purpose — inventing
   * one would produce a QR code that quietly pays the wrong place.
   */
  function loadAccounts() {
    const stored = load('accounts', null);
    if (Array.isArray(stored) && stored.length) return stored;
    return Calc.RECEIVERS.map((name) => ({
      id: 'acc_' + name.toLowerCase(),
      name,
      upi: '',
      phone: '',
    }));
  }

  function summary(e) {
    const p = Jobs.paymentSummary(e);
    const st = Jobs.steps(e, []);
    const vendorDue = Jobs.vendorLedger(e, []).reduce((s, l) => s + Math.max(0, l.balance), 0);
    return {
      stage: st.current,
      column: st.column,
      confirmed: Jobs.isConfirmed(e),
      steps: st.list.map((x) => x.done),
      schedule: e.schedule || null,
      hasQuotation: !!e.quotation,
      hasInvoice: !!e.invoice,
      hasExtras: !!e.extras,
      checklistCount: (e.checklist || []).length,
      pendingBookings: (e.checklist || []).filter((r) => r.vendorId && r.vendorId !== Jobs.SELF &&
      r.status === 'Pending').length,
      vendorDue: Calc.round2(vendorDue),
      id: e.id,
      savedAt: e.savedAt,
      title: e.title,
      refNo: e.refNo,
      date: e.date,
      client: e.customerName || String(e.clientLines || '').split('\n')[0],
      phone: e.phone || '',
      eventName: e.eventName,
      eventDate: e.eventDate,
      items: (e.items || []).length,
      grand: p.grand,
      paid: p.paid,
      balance: p.balance,
      status: p.status,
      payments: e.payments || [],
    };
  }
  
  /**
   * Record (or refresh) the customer this document is addressed to, so the next
   * estimate for them can be started by picking a name.
   */
  function upsertCustomer(est) {
    const name = String(est.customerName || '').trim();
    if (!name) return null;
  
    const list = load('customers', []);
    const phone = String(est.phone || '').trim();
    let found = est.customerId ? list.find((c) => c.id === est.customerId) : null;
    if (!found) {
      // Match on name, and on phone too when we have one, so two schools with
      // similar names don't collapse into one record.
      const key = name.toLowerCase();
      found = list.find((c) => c.name.trim().toLowerCase() === key &&
        (!phone || !c.phone || c.phone.replace(/\D/g, '') === phone.replace(/\D/g, '')));
    }
  
    const record = found || { id: newId('cus') };
    record.name = name;
    if (phone) record.phone = phone;
    if (est.contact) record.contact = String(est.contact).trim();
    if (est.clientLines) record.address = String(est.clientLines).trim();
    if (!found) list.unshift(record);
  
    save('customers', list);
    est.customerId = record.id;
    return record;
  }
  
  /**
   * File any newly-quoted service into inventory. Matched case-insensitively on
   * the description so quoting the same thing repeatedly doesn't pile up
   * duplicates.
   *
   * Only priced lines qualify: a line needs a per-unit rate to be reusable. That
   * deliberately skips heading and note rows ("CARPET for stage front", "NO
   * Parking") and one-off lines whose amount was typed in directly, since neither
   * carries a rate worth offering next time.
   */
  function absorbIntoInventory(est) {
    const list = load('inventory', []);
    const seen = new Set(list.map((i) => String(i.name || '').trim().toLowerCase()).filter(Boolean));
    const added = [];
  
    for (const item of est.items || []) {
      const name = String(item.desc || '').trim();
      // Prefer the pre-scale rate when this document was re-targeted, so a quote
      // rounded up to a nicer number doesn't become the new standard price.
      const rate = Calc.num(item.baseRate > 0 ? item.baseRate : item.rate);
      if (!name || item.numbered === false || rate <= 0) continue;
  
      const key = name.toLowerCase();
      if (seen.has(key)) continue;
      seen.add(key);
  
      list.push({
        id: newId('inv'),
        name,
        unit: String(item.unit || '').trim(),
        rate,
        category: '',
      });
      added.push(name);
    }
  
    if (added.length) save('inventory', list);
    return added;
  }

  /** Answer one request. Returns { status, json } or { status, file }. */
  function handle(method, route, input) {
  if (route === 'bootstrap' && method === 'GET') {
    return out(200, {
      blank: docx.blank(),
      inventory: load('inventory', []),
      customers: load('customers', []),
      vendors: load('vendors', []),
      accounts: loadAccounts(),
      estimates: load('estimates', []).map(summary),
      methods: Calc.METHODS,
      receivers: Calc.RECEIVERS,
      dataDir: store.dataDir,
    });
  }

  // --- backup: everything, as one JSON file ------------------------------
  if (route === 'backup' && method === 'GET') {
    const dump = { app: 'estimate-builder', version: 1, exportedAt: new Date().toISOString() };
    for (const k of STORES) dump[k] = k === 'accounts' ? loadAccounts() : load(k, []);
    const stamp = new Date().toISOString().slice(0, 10);
    return file(JSON.stringify(dump, null, 2), 'Estimate Builder backup ' + stamp + '.json',
      'application/json; charset=utf-8');
  }

  if (route === 'restore' && method === 'POST') {
    const body = input;
    const data = body.backup;
    if (!data || data.app !== 'estimate-builder' || !Array.isArray(data.estimates)) {
      return out(400, { error: 'That is not an Estimate Builder backup file.' });
    }
    // Keep what's there now before replacing it, so a wrong file can be undone.
    const now = { app: 'estimate-builder', version: 1, exportedAt: new Date().toISOString() };
    for (const k of STORES) now[k] = load(k, []);
    const safety = store.keepSafety(now);
    const counts = {};
    for (const k of STORES) {
      if (Array.isArray(data[k])) { save(k, data[k]); counts[k] = data[k].length; }
    }
    return out(200, { restored: counts, previousSavedAs: safety });
  }

  // --- add from a file: everything in it that isn't here yet, nothing replaced ---
  if (route === 'merge' && method === 'POST') {
    const data = input.backup;
    if (!data || data.app !== 'estimate-builder' || !Array.isArray(data.estimates)) {
      return out(400, { error: 'That is not an Estimate Builder backup file.' });
    }
    const now = { app: 'estimate-builder', version: 1, exportedAt: new Date().toISOString() };
    for (const k of STORES) now[k] = load(k, []);
    const safety = store.keepSafety(now);
    const lc = (s) => String(s || '').trim().toLowerCase();
    const added = { estimates: 0, customers: 0, vendors: 0, inventory: 0 };
    const skipped = { estimates: 0, customers: 0, vendors: 0, inventory: 0 };

    // Customers, vendors and inventory: new ones added; one already here (same id
    // or same name) is kept as it is, and jobs pointing at the incoming copy are
    // pointed at the one here.
    const remap = { customers: {}, vendors: {} };
    for (const k of ['customers', 'vendors', 'inventory']) {
      const list = load(k, []);
      for (const item of Array.isArray(data[k]) ? data[k] : []) {
        if (!item) continue;
        const same = list.find((x) => (item.id && x.id === item.id) || (lc(x.name) && lc(x.name) === lc(item.name)));
        if (same) {
          skipped[k]++;
          if (remap[k] && item.id) remap[k][item.id] = same.id;
          continue;
        }
        list.push(Object.assign({}, item, { id: item.id || newId(k.slice(0, 3)) }));
        added[k]++;
      }
      save(k, list);
    }

    // Jobs: added unless one with the same id is already here (so adding the
    // same file twice adds nothing the second time).
    const jobs = load('estimates', []);
    const have = new Set(jobs.map((j) => j.id));
    for (const job of data.estimates) {
      if (!job || !job.id || have.has(job.id)) { skipped.estimates++; continue; }
      const j = JSON.parse(JSON.stringify(job));
      if (j.customerId && remap.customers[j.customerId]) j.customerId = remap.customers[j.customerId];
      for (const r of j.checklist || []) if (r.vendorId && remap.vendors[r.vendorId]) r.vendorId = remap.vendors[r.vendorId];
      jobs.push(j);
      have.add(j.id);
      added.estimates++;
    }
    jobs.sort((a, b) => String(b.createdAt || b.savedAt || '').localeCompare(String(a.createdAt || a.savedAt || '')));
    save('estimates', jobs);
    return out(200, { added, skipped, previousSavedAs: safety });
  }

  if (route === 'accounts') {
    if (method === 'GET') return out(200, loadAccounts());
    if (method === 'PUT') {
      const body = input;
      const list = Array.isArray(body.accounts) ? body.accounts : [];
      const clean = list.map((a) => ({
        id: a.id || newId('acc'),
        name: String(a.name || '').trim(),
        upi: String(a.upi || '').trim(),
        phone: String(a.phone || '').trim(),
      })).filter((a) => a.name);
      save('accounts', clean);
      return out(200, clean);
    }
  }

  if (route === 'vendors') {
    if (method === 'GET') return out(200, load('vendors', []));
    if (method === 'PUT') {
      const body = input;
      const list = Array.isArray(body.vendors) ? body.vendors : [];
      const clean = list.map((v) => ({
        id: v.id || newId('ven'),
        name: String(v.name || '').trim(),
        service: String(v.service || '').trim(),
        category: String(v.category || '').trim(),
        phone: String(v.phone || '').trim(),
        gpay: String(v.gpay || '').trim(),
        note: String(v.note || '').trim(),
        contacts: cleanContacts(v.contacts),
      })).filter((v) => v.name);
      save('vendors', clean);
      return out(200, clean);
    }
  }

  // One new vendor, added straight from wherever a vendor is being picked.
  if (route === 'vendors/new' && method === 'POST') {
    const body = input;
    const v = body.vendor || {};
    const vendor = {
      id: newId('ven'),
      name: String(v.name || '').trim(),
      service: String(v.service || '').trim(),
      category: String(v.category || '').trim(),
      phone: String(v.phone || '').trim(),
      gpay: String(v.gpay || '').trim(),
      note: '',
      contacts: cleanContacts(v.contacts),
    };
    if (!vendor.name) return out(400, { error: 'Enter the vendor’s name.' });
    const list = load('vendors', []);
    list.push(vendor);
    save('vendors', list);
    return out(200, { vendor });
  }

  let vm = route.match(/^vendors\/([\w-]+)$/);
  if (vm && method === 'DELETE') {
    save('vendors', load('vendors', []).filter((v) => v.id !== vm[1]));
    return out(200, { ok: true });
  }

  if (route === 'inventory') {
    if (method === 'GET') return out(200, load('inventory', []));
    if (method === 'PUT') {
      const body = input;
      const list = Array.isArray(body.inventory) ? body.inventory : [];
      const clean = list.map((it) => ({
        id: it.id || newId('inv'),
        name: String(it.name || '').trim(),
        unit: String(it.unit || '').trim(),
        rate: Calc.num(it.rate),
        category: String(it.category || '').trim(),
        vendorId: String(it.vendorId || '').trim(),
        cost: Calc.num(it.cost),
      })).filter((it) => it.name);
      save('inventory', clean);
      return out(200, clean);
    }
  }

  if (route === 'customers') {
    if (method === 'GET') return out(200, load('customers', []));
    if (method === 'PUT') {
      const body = input;
      const list = Array.isArray(body.customers) ? body.customers : [];
      const clean = list.map((c) => ({
        id: c.id || newId('cus'),
        name: String(c.name || '').trim(),
        phone: String(c.phone || '').trim(),
        contact: String(c.contact || '').trim(),
        address: String(c.address || '').trim(),
      })).filter((c) => c.name);
      save('customers', clean);
      return out(200, clean);
    }
  }

  let cm = route.match(/^customers\/([\w-]+)$/);
  if (cm && method === 'DELETE') {
    save('customers', load('customers', []).filter((c) => c.id !== cm[1]));
    return out(200, { ok: true });
  }

  if (route === 'estimates') {
    if (method === 'GET') return out(200, load('estimates', []).map(summary));
    if (method === 'POST') {
      const body = input;
      const est = body.estimate || {};
      const all = load('estimates', []);
      const idx = est.id ? all.findIndex((e) => e.id === est.id) : -1;

      // Saving a document also files away who it was for and anything new that
      // was quoted on it, so both are there next time without re-typing.
      const customer = upsertCustomer(est);
      const added = absorbIntoInventory(est);

      est.id = est.id || newId('est');
      est.savedAt = new Date().toISOString();
      // The editor sends the estimate document. Everything the job has gained
      // since — quotation, checklist, schedule, invoice, payments in and out —
      // lives on the stored record, and a save from the editor must not wipe it.
      const prev = idx >= 0 ? all[idx] : {};
      for (const k of ['stage', 'quotation', 'invoice', 'extras', 'checklist', 'schedule',
        'payments', 'vendorPayments', 'createdAt', 'confirmed', 'history']) {
        if (est[k] === undefined && prev[k] !== undefined) est[k] = prev[k];
      }
      if (!Array.isArray(est.payments)) est.payments = [];
      if (!est.createdAt) est.createdAt = est.savedAt;
      if (idx >= 0) all[idx] = est;
      else all.unshift(est);
      save('estimates', all);

      return out(200, {
        id: est.id,
        savedAt: est.savedAt,
        customerId: est.customerId,
        customer,
        inventoryAdded: added,
        inventory: load('inventory', []),
        customers: load('customers', []),
      });
    }
  }

  // --- payments
  let pm = route.match(/^estimates\/([\w-]+)\/payments$/);
  if (pm && method === 'POST') {
    const body = input;
    const all = load('estimates', []);
    const est = all.find((e) => e.id === pm[1]);
    if (!est) return out(404, { error: 'Estimate not found.' });
    if (!Jobs.isConfirmed(est)) {
      return out(400, { error: 'This is still an estimate or quotation — confirm the work before taking payments.' });
    }

    const amount = Calc.round2(Calc.num(body.amount));
    if (!(amount > 0)) return out(400, { error: 'Enter a payment amount greater than zero.' });
    const method = Calc.METHODS.includes(body.method) ? body.method : Calc.METHODS[0];
    const receivedBy = Calc.RECEIVERS.includes(body.receivedBy) ? body.receivedBy : Calc.RECEIVERS[0];

    est.payments = est.payments || [];
    est.payments.push({
      id: newId('pay'),
      date: String(body.date || '').trim() || new Date().toISOString().slice(0, 10),
      amount,
      method,
      receivedBy,
      note: String(body.note || '').trim(),
    });
    save('estimates', all);
    return out(200, { payments: est.payments, summary: Jobs.paymentSummary(est) });
  }

  let pd = route.match(/^estimates\/([\w-]+)\/payments\/([\w-]+)$/);
  if (pd && method === 'DELETE') {
    const all = load('estimates', []);
    const est = all.find((e) => e.id === pd[1]);
    if (!est) return out(404, { error: 'Estimate not found.' });
    est.payments = (est.payments || []).filter((p) => p.id !== pd[2]);
    save('estimates', all);
    return out(200, { payments: est.payments, summary: Jobs.paymentSummary(est) });
  }

  // --- the workflow: each step acts on one job ---------------------------
  const wf = route.match(/^estimates\/([\w-]+)\/(quotation|confirm|back|invoice|extras|checklist|schedule|vendor-payments|quick|doc\/quotation|doc\/invoice|doc\/extras)(?:\/([\w-]+))?$/);
  if (wf) {
    const all = load('estimates', []);
    const job = all.find((e) => e.id === wf[1]);
    if (!job) return out(404, { error: 'Job not found.' });
    const step = wf[2];
    const body = input;
    const done = () => {
      job.savedAt = new Date().toISOString();
      save('estimates', all);
      return out(200, job);
    };

    if (step === 'quotation' && method === 'POST') {
      if (job.quotation && !body.replace) {
        return out(409, { error: 'This job already has a quotation.' });
      }
      job.quotation = Jobs.makeQuotation(job);
      return done();
    }
    if (step === 'confirm' && method === 'POST') {
      // The customer has said yes to the quotation: book the vendors (the
      // checklist) and put the date on the calendar.
      if (!job.quotation) {
        return out(400, { error: 'Make the quotation first — the customer confirms a quotation.' });
      }
      job.confirmed = { at: new Date().toISOString(), note: String(body.note || '').trim() };
      if (!job.checklist || !job.checklist.length) {
        job.checklist = Jobs.buildChecklist(job, load('inventory', []));
      }
      const date = String(body.date || '').trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(date)) {
        const endDate = String(body.endDate || '').trim();
        job.schedule = Object.assign({}, job.schedule || {}, {
          date,
          endDate: /^\d{4}-\d{2}-\d{2}$/.test(endDate) && endDate >= date ? endDate : '',
          start: String(body.start || (job.schedule && job.schedule.start) || '').trim(),
          end: String(body.end || (job.schedule && job.schedule.end) || '').trim(),
          venue: String(body.venue || (job.schedule && job.schedule.venue) || '').trim(),
          notes: String((job.schedule && job.schedule.notes) || '').trim(),
        });
      }
      return done();
    }
    if (step === 'confirm' && method === 'DELETE') {
      if (job.invoice) return out(400, { error: 'This job has been invoiced, so it can’t be un-confirmed.' });
      job.confirmed = false;   // explicit: an older job's booking list no longer counts as confirmed
      return done();
    }
    if (step === 'back' && method === 'POST') {
      // Send a job back to an earlier stage. Documents taken off it are kept in
      // job.history, never thrown away; the booking list and dates stay too.
      const ORDER = ['estimate', 'quotation', 'confirmed', 'invoiced'];
      const to = ORDER.indexOf(String(body.to || ''));
      if (to < 0) return out(400, { error: 'Unknown stage.' });
      const owed = (job.payments || []).length || (job.vendorPayments || []).length;
      if (to < 2 && owed) {
        return out(400, { error: 'Payments are recorded on this job. Remove them first, then send it back.' });
      }
      const keep = (kind) => {
        job.history = (job.history || []).concat([{ kind, doc: job[kind], at: new Date().toISOString() }]).slice(-20);
        delete job[kind];
      };
      if (to < 3 && job.extras) keep('extras');
      if (to < 3 && job.invoice) keep('invoice');
      if (to < 2 && Jobs.isConfirmed(job)) job.confirmed = false;
      if (to < 1 && job.quotation) keep('quotation');
      return done();
    }
    if (step === 'invoice' && method === 'POST') {
      if (!Jobs.isConfirmed(job)) {
        return out(400, { error: 'Confirm the work first — an invoice is only raised for confirmed work.' });
      }
      if (job.invoice && !body.replace) {
        return out(409, { error: 'This job already has an invoice.' });
      }
      job.invoice = Jobs.makeInvoice(job);
      return done();
    }
    if (step === 'quick' && method === 'POST') {
      // Quick invoice: straight to an invoice, every step in between done for you.
      if (job.invoice) return out(409, { error: 'This job already has an invoice.' });
      if (/invoice/i.test(job.title || '')) job.title = 'ESTIMATE';
      if (!job.quotation) job.quotation = Jobs.makeQuotation(job);
      if (!Jobs.isConfirmed(job)) job.confirmed = { at: new Date().toISOString(), note: 'Quick invoice' };
      const d = Jobs.guessDate(job.eventDate);
      if (d && !(job.schedule && job.schedule.date)) {
        job.schedule = { date: d, endDate: '', start: '', end: '', venue: '', notes: '' };
      }
      if (!job.checklist || !job.checklist.length) job.checklist = Jobs.buildChecklist(job, load('inventory', []));
      job.invoice = Jobs.makeInvoice(job);
      if (job.date) job.invoice.date = job.date;   // keep the date typed on it
      return done();
    }
    if (step === 'extras' && method === 'POST') {
      if (!job.invoice) return out(400, { error: 'Make the invoice first — extras are billed alongside it.' });
      if (job.extras && !body.replace) return out(409, { error: 'This job already has an extras bill.' });
      job.extras = Jobs.makeExtras(job);
      return done();
    }
    if (step === 'extras' && method === 'DELETE') {
      if (job.extras) {
        job.history = (job.history || []).concat([{ kind: 'extras', doc: job.extras, at: new Date().toISOString() }]).slice(-20);
        delete job.extras;
      }
      return done();
    }
    if ((step === 'doc/quotation' || step === 'doc/invoice' || step === 'doc/extras') && method === 'PUT') {
      const kind = step.slice(4);
      if (!body.doc || typeof body.doc !== 'object') return out(400, { error: 'No document supplied.' });
      job[kind] = Jobs.docOf(body.doc);
      // New extras go straight onto the booking list, so their vendors get booked and paid.
      if (kind === 'extras' && job.checklist && job.checklist.length) {
        job.checklist = Jobs.buildChecklist(job, load('inventory', []));
      }
      return done();
    }
    if (step === 'checklist' && method === 'POST') {
      job.checklist = Jobs.buildChecklist(job, load('inventory', []));
      return done();
    }
    if (step === 'checklist' && method === 'PUT') {
      const rows = Array.isArray(body.checklist) ? body.checklist : [];
      job.checklist = rows.map((r, i) => ({
        id: r.id || newId('chk'),
        desc: String(r.desc || '').trim(),
        qty: Calc.num(r.qty),
        unit: String(r.unit || '').trim(),
        sell: Calc.num(r.sell),
        vendorId: String(r.vendorId || '').trim(),
        cost: Calc.round2(Calc.num(r.cost)),
        status: Jobs.CHECK_STATUS.includes(r.status) ? r.status : 'Pending',
        note: String(r.note || '').trim(),
        extra: !!r.extra,
      })).filter((r) => r.desc);
      return done();
    }
    if (step === 'schedule' && method === 'PUT') {
      const sc = body.schedule || {};
      const date = String(sc.date || '').trim();
      if (date && !/^\d{4}-\d{2}-\d{2}$/.test(date)) return out(400, { error: 'Pick a date.' });
      const endDate = String(sc.endDate || '').trim();
      job.schedule = {
        date,
        endDate: /^\d{4}-\d{2}-\d{2}$/.test(endDate) && endDate >= date ? endDate : '',
        start: String(sc.start || '').trim(),
        end: String(sc.end || '').trim(),
        venue: String(sc.venue || '').trim(),
        notes: String(sc.notes || '').trim(),
      };
      return done();
    }
    if (step === 'vendor-payments' && method === 'POST') {
      const amount = Calc.round2(Calc.num(body.amount));
      if (!(amount > 0)) return out(400, { error: 'Enter an amount greater than zero.' });
      if (!body.vendorId) return out(400, { error: 'Choose the vendor being paid.' });
      job.vendorPayments = job.vendorPayments || [];
      job.vendorPayments.push({
        id: newId('vpay'),
        vendorId: String(body.vendorId),
        date: String(body.date || '').trim() || new Date().toISOString().slice(0, 10),
        amount,
        method: Calc.METHODS.includes(body.method) ? body.method : Calc.METHODS[0],
        paidBy: Calc.RECEIVERS.includes(body.paidBy) ? body.paidBy : Calc.RECEIVERS[0],
        note: String(body.note || '').trim(),
      });
      return done();
    }
    if (step === 'vendor-payments' && method === 'DELETE' && wf[3]) {
      job.vendorPayments = (job.vendorPayments || []).filter((p) => p.id !== wf[3]);
      return done();
    }
    return out(405, { error: 'That action is not available.' });
  }

  let m = route.match(/^estimates\/([\w-]+)$/);
  if (m) {
    const all = load('estimates', []);
    if (method === 'GET') {
      const found = all.find((e) => e.id === m[1]);
      return found
        ? out(200, found)
        : out(404, { error: 'Estimate not found.' });
    }
    if (method === 'DELETE') {
      const rest = all.filter((e) => e.id !== m[1]);
      save('estimates', rest);
      return out(200, { ok: true });
    }
  }

  if (route === 'import' && method === 'POST') {
    const body = input;
    if (!body.data) return out(400, { error: 'No file supplied.' });
    const buf = Buffer.from(body.data, 'base64');
    const est = docx.parse(buf); // throws → caught by the caller, reported to the UI
    return out(200, est);
  }

  if (route === 'export' && method === 'POST') {
    const body = input;
    const est = body.estimate || {};
    const buf = docx.generate(est, {
      breaks: Array.isArray(body.breaks) ? body.breaks : [],
      fills: Array.isArray(body.fills) ? body.fills : [],
      fontScale: Number(body.fontScale) || 1,
    });
    return file(buf, docFilename(est), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  }

  return out(404, { error: 'Unknown API route: ' + route });
  }

  return { handle, summary, loadAccounts };
}

module.exports = { createApi, STORES, newId };
