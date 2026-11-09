'use strict';
// Shared money/total logic. Loaded by the Node server AND served to the browser
// so the on-screen figures and the generated .docx can never disagree.

(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Calc = factory();
})(typeof self !== 'undefined' ? self : this, function () {

  /** Indian digit grouping: 177100 -> "1,77,100.00" */
  function inr(n) {
    const num = Number(n) || 0;
    const neg = num < 0;
    const [whole, frac] = Math.abs(num).toFixed(2).split('.');
    const last3 = whole.slice(-3);
    const rest = whole.slice(0, -3);
    const grouped = rest
      ? rest.replace(/\B(?=(\d{2})+(?!\d))/g, ',') + ',' + last3
      : last3;
    return (neg ? '-' : '') + grouped + '.' + frac;
  }

  function num(v) {
    // Amounts are typed with Indian commas ("1,25,000") and sometimes a ₹.
    const n = parseFloat(String(v == null ? '' : v).replace(/[,\s₹]/g, ''));
    return Number.isFinite(n) ? n : 0;
  }

  /** For an input box: 125000 -> "1,25,000", 1250.5 -> "1,250.50", 0 -> "". */
  function group(n) {
    const x = round2(num(n));
    if (!x) return '';
    const s = inr(x);
    return s.endsWith('.00') ? s.slice(0, -3) : s;
  }

  /** Amount for one line: qty x rate, unless the user pinned a manual amount. */
  function lineAmount(item) {
    if (item && item.manualAmount) return num(item.amount);
    return round2(num(item && item.qty) * num(item && item.rate));
  }

  function round2(n) {
    return Math.round((n + Number.EPSILON) * 100) / 100;
  }

  /**
   * The "Rate / unit" column text. Auto-derived unless overridden.
   * Mirrors the shapes used in the source estimates: "48 Sqft", "2 units",
   * "40 X 500/-" when both a count and a per-unit rate are meaningful.
   */
  function unitText(item) {
    if (!item) return '';
    if (item.unitLabel && item.unitLabel.trim()) return item.unitLabel.trim();
    const qty = num(item.qty);
    const unit = (item.unit || '').trim();
    if (!qty && !unit) return '';
    if (!qty) return unit;
    const q = Number.isInteger(qty) ? String(qty) : String(qty);
    return unit ? q + ' ' + unit : q;
  }

  /**
   * Totals for the whole estimate. `items` rows that are blank (no description
   * and no amount) still print — they're spacers in the source document — but
   * contribute nothing.
   */
  function totals(est) {
    const items = (est && est.items) || [];
    const subtotal = round2(items.reduce((s, it) => s + lineAmount(it), 0));
    const pro = est && est.professional ? est.professional : {};
    const percent = pro.enabled === false ? 0 : num(pro.percent);
    const professional = round2((subtotal * percent) / 100);
    // A discount comes off after professional charges, so it is exactly the
    // amount the customer saves on the figure they would otherwise pay.
    const discount = Math.max(0, round2(num(est && est.discount)));
    // gross: the Grand Total before any discount; grand: what is payable.
    const gross = round2(subtotal + professional);
    const grand = round2(gross - discount);
    return { subtotal, percent, professional, gross, discount, grand };
  }

  /**
   * A size written in a description — "LED wall 6 x 3", "32X12", "10 × 4 feet",
   * "6.5 x 3" — multiplied out: { qty: 18, text: '6 x 3' }. The last size in
   * the text wins. Null when there is none.
   */
  function sizeQty(text) {
    const re = /(\d+(?:\.\d+)?)\s*[x×*]\s*(\d+(?:\.\d+)?)(?:\s*[x×*]\s*(\d+(?:\.\d+)?))?/gi;
    let m;
    let last = null;
    while ((m = re.exec(String(text || '')))) last = m;
    if (!last) return null;
    const nums = [last[1], last[2], last[3]].filter((x) => x != null).map(Number);
    const qty = round2(nums.reduce((a, b) => a * b, 1));
    return qty > 0 ? { qty, text: last[0].trim() } : null;
  }

  // ── payments ─────────────────────────────────────────────────────────────

  const METHODS = ['Cash', 'NEFT', 'UPI'];
  const RECEIVERS = ['Shine', 'Nimitha', 'Tom', 'Sojan'];

  /** Paid / balance / status for a document, from its recorded payments. */
  function payment(est) {
    const grand = totals(est).grand;
    const list = (est && est.payments) || [];
    const paid = round2(list.reduce((s, p) => s + num(p.amount), 0));
    const balance = round2(grand - paid);
    let status = 'Unpaid';
    if (paid > 0 && balance > 0) status = 'Part paid';
    else if (grand > 0 && balance <= 0) status = 'Paid';
    else if (paid > 0 && grand <= 0) status = 'Paid';
    return { grand, paid, balance, status, count: list.length };
  }

  // ── proportional total ───────────────────────────────────────────────────

  function grandFrom(subtotal, percent) {
    return round2(subtotal + round2((subtotal * percent) / 100));
  }

  /**
   * The subtotal that yields `target` as the grand total. Solving directly can
   * land a paisa off once both roundings are applied, so nudge across a small
   * window looking for an exact hit.
   *
   * Some targets simply aren't reachable: at 10%, a subtotal of 45,454.54 gives
   * a grand total of 49,999.99 and 45,454.55 gives 50,000.01 — nothing gives
   * 50,000.00. When that happens the closest achievable figure is returned, and
   * the caller reports the difference rather than pretending it hit.
   */
  function subtotalForGrand(target, percent) {
    const want = round2(target);
    const seed = round2(want / (1 + percent / 100));
    let best = seed;
    let bestGap = Math.abs(grandFrom(seed, percent) - want);

    for (let k = 1; k <= 10 && bestGap > 0; k++) {
      for (const dir of [1, -1]) {
        const s = round2(seed + dir * k * 0.01);
        if (s <= 0) continue;
        const gap = Math.abs(grandFrom(s, percent) - want);
        if (gap < bestGap) { best = s; bestGap = gap; }
        if (bestGap === 0) break;
      }
    }
    return best;
  }

  /**
   * A rate rounded *up* to a figure that reads cleanly on an estimate:
   * whole rupees under ₹100, tens under ₹1,000, hundreds above that.
   * (Rounding a ₹12 chair up to ₹100 would make the discount absurd.)
   */
  function niceCeil(v) {
    if (!(v > 0)) return 0;
    const step = v < 100 ? 1 : v < 1000 ? 10 : 100;
    return Math.ceil(round2(v) / step - 1e-9) * step;
  }

  /**
   * Bring the Grand Total to a chosen figure without touching any quantity.
   *
   * Every line is scaled by the same proportion, then its rate is rounded UP to
   * a clean figure (no paise, no ₹216.86), which overshoots the target slightly.
   * A Discount line then takes off exactly the overshoot, so the Grand Total
   * lands precisely on the figure asked for. Lines whose amount was typed in by
   * hand (no quantity) are rounded up to the next ₹100 instead.
   *
   * Mutates `est`; returns a report.
   */
  function scaleToTarget(est, target) {
    const goal = round2(num(target));
    if (!(goal > 0)) throw new Error('Enter the Grand Total you want, greater than zero.');

    est.discount = 0;
    const before = totals(est);
    const contributing = (est.items || []).filter((it) => lineAmount(it) !== 0);
    if (!contributing.length || before.subtotal <= 0) {
      throw new Error('Add at least one line with an amount first.');
    }

    // The exact subtotal that would give the goal, before any rounding.
    const exactSubtotal = subtotalForGrand(goal, before.percent);
    const factor = exactSubtotal / before.subtotal;

    for (const it of contributing) {
      const wanted = lineAmount(it) * factor;
      const qty = num(it.qty);
      // Remember the rate before the first change. Inventory files this one,
      // so rounding a quote up never becomes the new standard price.
      if (it.baseRate == null && num(it.rate) > 0) it.baseRate = num(it.rate);
      if (!it.manualAmount && qty > 0) {
        let rate = niceCeil(wanted / qty);
        // Keep the line amount a multiple of ₹10, so 10% charges — and so the
        // discount — come out in whole rupees. Only small rates (rounded to the
        // rupee) can miss; nudging them up a rupee or two fixes it.
        for (let k = 0; k < 10 && Number.isInteger(qty) && (rate * qty) % 10 !== 0; k++) rate += 1;
        it.rate = rate;
      } else {
        it.manualAmount = true;
        it.amount = Math.ceil(round2(wanted) / 100 - 1e-9) * 100;
      }
    }

    const rounded = totals(est);
    const overshoot = round2(rounded.grand - goal);
    est.discount = overshoot > 0 ? overshoot : 0;
    const after = totals(est);
    return {
      factor,
      before,
      after,
      discount: est.discount,
      hit: after.grand === goal,
      lines: contributing.length,
    };
  }

  /**
   * Bring the Grand Total down to a figure with a discount alone — every rate
   * and quantity stays as it is. Any discount already there is replaced.
   * Mutates `est`; returns a report like scaleToTarget's.
   */
  function discountToTarget(est, target) {
    const goal = round2(num(target));
    if (!(goal > 0)) throw new Error('Enter the Grand Total you want, greater than zero.');
    const before = totals(est);
    const full = round2(before.subtotal + before.professional);   // the total with no discount
    if (goal > full) {
      throw new Error('A discount can only bring the total down — it is ₹' + inr(full) +
        ' before any discount. Choose “Adjust rates” to raise it.');
    }
    est.discount = round2(full - goal);
    const after = totals(est);
    return { before, after, discount: est.discount, hit: after.grand === goal, lines: 0 };
  }

  // ── WhatsApp ─────────────────────────────────────────────────────────────

  /**
   * A phone number as typed in a box: "+91 94441 67776" -> "9444167776".
   * Drops +91 / 0091 (and a bare 91 in front of a 10-digit number), spaces,
   * dashes, dots and brackets. Anything with letters or an @ — a UPI id — is
   * left exactly as it is.
   */
  function cleanPhone(value) {
    const v = String(value == null ? '' : value);
    if (/[a-z@]/i.test(v)) return v;
    let d = v.replace(/[\s\-().]/g, '');
    if (d.startsWith('+91')) d = d.slice(3);
    else if (d.startsWith('0091')) d = d.slice(4);
    else if (/^91\d{10}$/.test(d)) d = d.slice(2);
    return d;
  }

  /** Normalise an Indian phone number to the digits wa.me expects. */
  function waNumber(phone) {
    let d = String(phone == null ? '' : phone).replace(/\D/g, '');
    if (d.startsWith('00')) d = d.slice(2);
    while (d.startsWith('0')) d = d.slice(1);
    if (d.length === 10) d = '91' + d;
    return d;
  }

  function waValid(phone) {
    const d = waNumber(phone);
    return d.length >= 11 && d.length <= 15;
  }

  // ── UPI ──────────────────────────────────────────────────────────────────

  /**
   * A UPI id looks like `name@bank`. This matters: the `pa=` field of a payment
   * link must be one. A plain phone number is *not* a UPI id — there is no
   * universal way to turn one into a valid handle, because it depends on which
   * app the person banks with. So a number can be put in a QR code as text, but
   * it cannot make a working payment code.
   */
  function isUpiId(value) {
    const v = String(value == null ? '' : value).trim();
    // Deliberately permissive on the handle: refusing someone's real UPI id is
    // worse than accepting an odd one, which they'd spot the first time they
    // test the code. A bare phone number has no `@` and is rejected either way.
    return /^[a-zA-Z0-9][a-zA-Z0-9._-]*@[a-zA-Z][a-zA-Z0-9.]+$/.test(v);
  }

  /**
   * Build a `upi://pay?…` link. Returns null when there's no UPI id to pay to,
   * rather than producing a link that would fail on scanning.
   */
  function upiLink(o) {
    const opts = o || {};
    const pa = String(opts.upi == null ? '' : opts.upi).trim();
    if (!isUpiId(pa)) return null;

    const parts = ['pa=' + encodeURIComponent(pa)];
    if (opts.name) parts.push('pn=' + encodeURIComponent(String(opts.name).trim()));
    const amount = round2(num(opts.amount));
    if (amount > 0) parts.push('am=' + amount.toFixed(2));
    parts.push('cu=INR');
    if (opts.note) parts.push('tn=' + encodeURIComponent(String(opts.note).trim().slice(0, 50)));
    return 'upi://pay?' + parts.join('&');
  }

  return {
    inr, num, group, round2, lineAmount, unitText, totals, sizeQty,
    payment, METHODS, RECEIVERS,
    scaleToTarget, discountToTarget, subtotalForGrand, grandFrom, niceCeil,
    waNumber, waValid, cleanPhone,
    isUpiId, upiLink,
  };
});
