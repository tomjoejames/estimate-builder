'use strict';
// Reads and writes the estimate .docx.
//
// Generation works by *reusing the original file as a template*: we swap only
// the estimate table inside word/document.xml and leave every other part
// (letterhead image, footer image, styles, theme, fonts) untouched. That is why
// generated files are visually identical to the source document.
//
// The estimates in circulation don't all share one table layout — some use five
// grid columns, others eight with a leading spacer, and they disagree on column
// headings ("Serial" vs "Sl.", "Rate / unit" vs "Units"). So nothing here
// hard-codes a shape: reading a document works out its layout, and writing one
// reproduces the layout it came in with. New documents use DEFAULT_LAYOUT.

const fs = require('fs');
const path = require('path');
const { zipPrepared, prepare, unzip } = require('./zip');
const Calc = require('./calc');

const TEMPLATE = path.join(__dirname, '..', 'template', 'base.docx');

const RED = 'C00000';   // heading / grand-total red used throughout the original
const NOTE = '330033';  // dark plum used for the footer notes block

/**
 * The layout of the estimate table. `info`/`item`/`totals`/`notes` are the cell
 * runs for each kind of row — a width in DXA plus an optional gridSpan — and the
 * `*Roles` maps say which position in that run carries which piece of content.
 * Anything not named by a role is emitted as an empty spacer cell.
 */
const DEFAULT_LAYOUT = {
  style: 'MediumGrid1-Accent5',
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

  columns: {
    serial: 'Serial',
    desc: 'Detailed Description of each Service',
    unit: 'Rate / unit',
    cost: 'Cost',
  },
  labels: {
    eventName: 'Event Name : ',
    eventDate: 'Event Date   : ',
    eventTime: 'Event Time  : ',
    ref: 'Ref. No    : ',
    date: 'Date :',
    contact: 'Contact :',
    payment: 'Payment :',
  },
  totalLabel: '  Total ',
  grandLabel: 'Grand Total ',

  // Font sizes in half-points, as Word stores them. The documents don't agree
  // on these — one sets 12pt line items and an 18pt grand total, another 11pt
  // and 15pt — so they are read from the file rather than assumed. 22 is the
  // documents' own default (11pt) where a run sets nothing.
  sizes: {
    title: 32,
    info: 22,
    head: 24,
    item: 24,
    totalLabel: 24,
    totalValue: 28,
    grandLabel: 36,
    grandValue: 32,
    notes: 20,
  },
};

const DEFAULT_SZ = 22;

// Left indent of the table, in twips: the original text box sat ~5mm from the
// page edge, and the 1in margin is 1440, so pull the table ~1150 into it.
const TABLE_INDENT = -1150;

// ---------------------------------------------------------------------------
// XML helpers
// ---------------------------------------------------------------------------

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/** cnfStyle hint. Word recomputes banding from tblLook, but the first-column
 *  flag drives the style's bold first column, so we keep it faithful. */
const CNF_FIRSTCOL =
  '<w:cnfStyle w:val="001000000000" w:firstRow="0" w:lastRow="0" w:firstColumn="1" w:lastColumn="0"' +
  ' w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0"' +
  ' w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>';

const CNF_PLAIN =
  '<w:cnfStyle w:val="000000000000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0"' +
  ' w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0"' +
  ' w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>';

const CNF_FIRSTROW =
  '<w:cnfStyle w:val="100000000000" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0"' +
  ' w:oddVBand="0" w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0"' +
  ' w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>';

/** Build a <w:rPr> from a small options object. */
function rPr(o) {
  o = o || {};
  let x = '';
  // Element order follows the schema: rFonts, b, i, color, sz, u.
  if (o.cs) x += '<w:rFonts w:cstheme="minorHAnsi"/>';
  if (o.b) x += '<w:b/><w:bCs/>';
  if (o.bOff) x += '<w:b w:val="0"/><w:bCs w:val="0"/>';
  if (o.i) x += '<w:i/><w:iCs/>';
  if (o.color) x += '<w:color w:val="' + o.color + '"/>';
  if (o.sz) x += '<w:sz w:val="' + o.sz + '"/><w:szCs w:val="' + (o.szCs || o.sz) + '"/>';
  if (o.u) x += '<w:u w:val="single"/>';
  return x ? '<w:rPr>' + x + '</w:rPr>' : '';
}

function run(text, o) {
  return '<w:r>' + rPr(o) + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
}

/** A paragraph. `opts.jc` = alignment, `opts.cnf` = cnfStyle hint, `opts.spacing` = 1.15 line. */
function para(text, o) {
  o = o || {};
  let pPr = '';
  // pPr order: keepNext, spacing, jc, cnfStyle, rPr.
  if (o.keepNext) pPr += '<w:keepNext/>';
  if (o.spacing) pPr += '<w:spacing w:line="276" w:lineRule="auto"/>';
  if (o.jc) pPr += '<w:jc w:val="' + o.jc + '"/>';
  if (o.cnf) pPr += o.cnf;
  const rp = rPr(o);
  if (rp) pPr += rp;
  return '<w:p>' + (pPr ? '<w:pPr>' + pPr + '</w:pPr>' : '') +
    (text === null ? '' : run(text, o)) + '</w:p>';
}

/** A table cell. `spec` is {w, span}; `body` is paragraph XML. */
function cell(spec, body, o) {
  o = o || {};
  let tcPr = '';
  if (o.firstCol) tcPr += CNF_FIRSTCOL;
  tcPr += '<w:tcW w:w="' + spec.w + '" w:type="dxa"/>';
  if (spec.span && spec.span > 1) tcPr += '<w:gridSpan w:val="' + spec.span + '"/>';
  if (o.vMerge) tcPr += '<w:vMerge' + (o.vMerge === 'restart' ? ' w:val="restart"' : '') + '/>';
  if (o.extra) tcPr += o.extra;   // tcBorders / shd, in schema order after vMerge
  return '<w:tc><w:tcPr>' + tcPr + '</w:tcPr>' + body + '</w:tc>';
}

/**
 * Emit a full row from a cell-spec run. `bodies` maps a position in the run to
 * its paragraph XML; every other position becomes an empty spacer cell.
 */
function row(specs, bodies, opts) {
  const o = opts || {};
  let xml = '<w:tr>' + (o.trPr || '');
  specs.forEach((spec, i) => {
    const body = Object.prototype.hasOwnProperty.call(bodies, i) ? bodies[i] : para(null);
    xml += cell(spec, body, {
      firstCol: i === 0,
      vMerge: o.vMerge && i === (o.vMergeAt == null ? 0 : o.vMergeAt) ? o.vMerge : null,
      extra: o.cellPr || '',
    });
  });
  return xml + '</w:tr>';
}

/**
 * Apply a user's formatting — { b, i, u, color: '#rrggbb', size: pt } — on top
 * of a cell's own options. Only what the user set is changed.
 */
function styled(base, style) {
  const o = Object.assign({}, base);
  const st = style || {};
  if (st.b) { o.b = true; delete o.bOff; }
  if (st.i) o.i = true;
  if (st.u) o.u = true;
  const c = String(st.color || '').replace('#', '');
  if (/^[0-9a-fA-F]{6}$/.test(c)) o.color = c.toUpperCase();
  const pt = Number(st.size);
  if (pt >= 6 && pt <= 72) { o.sz = Math.round(pt * 2); delete o.szCs; }
  return o;
}

function splitLines(s) {
  return String(s == null ? '' : s).replace(/\r\n?/g, '\n').split('\n');
}

/**
 * One paragraph per line. Several descriptions and unit cells in the source
 * documents are genuinely multi-line ("Moving Head Sharpy" over four lines with
 * its counts stacked alongside), and collapsing them would misalign the figures.
 */
function paraLines(text, o) {
  const lines = splitLines(text);
  return lines.map((l) => para(l, o)).join('');
}

/** Plain text of rich-text lines: [[{ t, b, i, u, color, size }]] -> "a\nb". */
function plainOfRuns(runs) {
  return runs.map((line) => (line || []).map((r) => r.t || '').join('')).join('\n');
}

/** Rich lines for `text`, if they're present and still say the same thing. */
function runsFor(text, runs) {
  if (!Array.isArray(runs) || !runs.length) return null;
  return plainOfRuns(runs).trim() === String(text || '').trim() ? runs : null;
}

/** One paragraph built from rich runs; `base` supplies the paragraph's own look. */
function paraRuns(lineRuns, base) {
  const o = base || {};
  let pPr = '';
  if (o.keepNext) pPr += '<w:keepNext/>';
  if (o.spacing) pPr += '<w:spacing w:line="276" w:lineRule="auto"/>';
  if (o.jc) pPr += '<w:jc w:val="' + o.jc + '"/>';
  if (o.cnf) pPr += o.cnf;
  const rp = rPr(o);
  if (rp) pPr += rp;
  const body = (lineRuns || []).filter((r) => r && r.t).map((r) => run(r.t, styled(o, r))).join('');
  return '<w:p>' + (pPr ? '<w:pPr>' + pPr + '</w:pPr>' : '') + body + '</w:p>';
}

/** Text lines as paragraphs, using rich runs where the line has them. */
function richLines(text, runs, base) {
  const rr = runsFor(text, runs);
  if (!rr) return paraLines(text, base);
  return rr.map((line) => paraRuns(line, base)).join('');
}

function layoutOf(est) {
  const L = est && est.layout ? est.layout : null;
  // Guard against a partially-formed layout arriving from an older saved file.
  if (!L || !Array.isArray(L.item) || !L.itemRoles) return DEFAULT_LAYOUT;
  return Object.assign({}, DEFAULT_LAYOUT, L, {
    columns: Object.assign({}, DEFAULT_LAYOUT.columns, L.columns),
    labels: Object.assign({}, DEFAULT_LAYOUT.labels, L.labels),
    sizes: Object.assign({}, DEFAULT_LAYOUT.sizes, L.sizes),
  });
}

// ---------------------------------------------------------------------------
// Table generation
// ---------------------------------------------------------------------------

/** Documents don't print a "Payment" line; a slot relabelled (e.g. "Venue") still prints. */
function hidesPayment(L) {
  return /^\s*payment/i.test(String((L.labels && L.labels.payment) || ''));
}

function infoRows(est, L, page) {
  const R = L.infoRoles;
  const SZ = L.sizes;

  // The customer name prints as the first line of the block, the address under
  // it. Older documents carry everything in clientLines and still print fine.
  const blockLines = [];
  if (est.customerName && String(est.customerName).trim()) blockLines.push(est.customerName);
  for (const l of splitLines(est.clientLines)) blockLines.push(l);
  const clientBody = para('To,') + blockLines.map((l) => para(l)).join('');

  const left = [
    null, // row 0 carries the document title instead of a label/value pair
    { label: L.labels.eventName, value: est.eventName },
    { label: L.labels.eventDate, value: est.eventDate },
    { label: L.labels.eventTime, value: est.eventTime },
  ];
  const right = [
    { label: L.labels.ref, value: est.refNo },
    { label: L.labels.date, value: est.date },
    { label: L.labels.contact, value: est.contact },
    hidesPayment(L) ? { label: '', value: '' } : { label: L.labels.payment, value: est.payment },
  ];

  let out = '';
  for (let i = 0; i < 4; i++) {
    const first = i === 0;
    const cnf = first ? CNF_FIRSTROW : CNF_PLAIN;
    const bodies = {};

    bodies[R.client] = first ? clientBody : para(null, { spacing: true });

    bodies[R.mid] = first
      ? para(est.title || 'ESTIMATE', { jc: 'center', spacing: true, cnf, color: RED, sz: L.sizes.title, b: true }) +
        // "Page 2 of 3" under the title ties every page to the same document.
        (page && page.of > 1
          ? para('Page ' + page.n + ' of ' + page.of, { jc: 'center', cnf, color: '595959', sz: 18 })
          : '')
      : '<w:p><w:pPr>' + cnf + '<w:rPr><w:b/></w:rPr></w:pPr>' +
        run(left[i].label, { b: true, sz: SZ.info }) +
        run(left[i].value, { b: true, sz: SZ.info }) + '</w:p>';

    bodies[R.label] = first
      ? para(right[i].label, { jc: 'right', spacing: true, cnf })
      : '<w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto"/><w:jc w:val="right"/>' + cnf +
        '<w:rPr><w:b/></w:rPr></w:pPr>' + run(right[i].label, { b: true, sz: SZ.info }) + '</w:p>';

    bodies[R.value] = first
      ? para(right[i].value, { spacing: true, cnf })
      : '<w:p><w:pPr><w:spacing w:line="276" w:lineRule="auto"/>' + cnf +
        '<w:rPr><w:b/></w:rPr></w:pPr>' + run(right[i].value, { b: true, sz: SZ.info }) + '</w:p>';

    out += row(L.info, bodies, {
      // Repeated at the top of every page, so page 2 carries the same details.
      trPr: '<w:trPr>' + (first ? CNF_FIRSTROW : '') + '<w:cantSplit/><w:tblHeader/></w:trPr>',
      vMerge: first ? 'restart' : true,
      vMergeAt: R.client,
    });
  }
  return out;
}

function headerRow(L) {
  const R = L.itemRoles;
  const bodies = {};
  const head = (text, sz) => para(text, {
    jc: 'center', spacing: true, cnf: CNF_PLAIN, b: true, color: RED, sz,
  });
  if (R.serial != null) {
    bodies[R.serial] = para(L.columns.serial, {
      jc: 'center', spacing: true, color: RED, sz: L.sizes.head, szCs: 36,
    });
  }
  bodies[R.desc] = head(L.columns.desc, L.sizes.head);
  if (R.unit != null) bodies[R.unit] = head(L.columns.unit, L.sizes.head);
  bodies[R.cost] = head(L.columns.cost, L.sizes.head);
  return row(L.item, bodies, {
    trPr: '<w:trPr><w:cantSplit/><w:trHeight w:val="199"/><w:tblHeader/></w:trPr>',
  });
}

function itemRow(item, serial, L) {
  const R = L.itemRoles;
  const amount = Calc.lineAmount(item);
  // A zero line prints an empty Cost cell, matching how the source documents
  // handle spacer and note rows. Only real figures are shown.
  const bodies = {};
  const sz = L.sizes.item;
  if (R.serial != null) {
    bodies[R.serial] = para(serial == null ? '' : String(serial),
      { jc: 'center', bOff: true, sz });
  }
  const st = item.style;
  // Words formatted individually (rich runs) sit on top of the line's own style.
  bodies[R.desc] = richLines(item.desc || '', item.runs, styled({ cnf: CNF_PLAIN, sz }, st));
  if (R.unit != null) {
    bodies[R.unit] = paraLines(Calc.unitText(item),
      styled({ jc: 'center', cnf: CNF_PLAIN, sz }, st));
  }
  bodies[R.cost] = para(amount !== 0 ? Calc.inr(amount) : '',
    styled({ jc: 'center', cnf: CNF_PLAIN, cs: true, b: true, sz }, st));
  return row(L.item, bodies, {
    trPr: '<w:trPr><w:cantSplit/><w:trHeight w:val="48"/></w:trPr>',
  });
}

/**
 * A full-width, centred row of event details ("Annual Day — Main Auditorium,
 * 24th July") between the event block and the column headings. Part of the
 * header, so it repeats on every page. Formatted like a description: a
 * whole-row style, plus words formatted on their own.
 */
function headlineRow(est, L) {
  if (!String(est.headline || '').trim()) return '';
  const bodies = {};
  bodies[L.notesRoles.body] = richLines(est.headline, est.headlineRuns,
    styled({ jc: 'center', cnf: CNF_PLAIN, sz: L.sizes.item, b: true, color: '000000' }, est.headlineStyle));
  return row(L.notes, bodies, {
    trPr: '<w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>',
    cellPr: '<w:shd w:val="clear" w:color="auto" w:fill="FFFFFF"/>',
  });
}

/**
 * Blank table rows taking up what's left of a page the user ended early (✂),
 * so the table runs to the bottom instead of stopping in white space — like
 * the empty rows in the original estimates. Exact height, so Word can't grow
 * it onto another page; read back, it's recognised and dropped.
 */
function fillerRow(L, twips) {
  const h = Math.max(0, Math.min(15000, Math.round(twips)));
  if (h < 200) return '';
  return row(L.item, {}, { trPr: '<w:trPr><w:cantSplit/><w:trHeight w:val="' + h + '" w:hRule="exact"/></w:trPr>' });
}

const PAYABLE_LABEL = 'Total Amount Payable (after discount)';

/** One of the three summary rows: a wide right-aligned label + a value. */
function totalRow(label, value, L, opts) {
  const o = opts || {};
  const R = L.totalsRoles;
  const bodies = {};
  // Total and Professional Charges are kept with the row below them, so the
  // three totals always land on the same page.
  bodies[R.label] = para(label, {
    jc: 'right', spacing: true, keepNext: !o.last, sz: o.labelSz || L.sizes.totalLabel, szCs: 28,
    b: o.bold || undefined, color: o.bold ? o.color : undefined,
  });
  bodies[R.value] = para(value, {
    jc: 'center', spacing: true, keepNext: !o.last, cnf: CNF_PLAIN, cs: true, b: true,
    color: o.color, sz: o.valueSz || L.sizes.totalValue, szCs: 28,
  });
  return row(L.totals, bodies, {
    trPr: '<w:trPr><w:cantSplit/><w:trHeight w:val="195"/></w:trPr>',
  });
}

// The company seal and signature, 45mm wide (it's 700x401px).
const SEAL_REL = 'rIdCeoSeal';
const SEAL_CX = 1620000;
const SEAL_CY = Math.round(SEAL_CX * 401 / 700);

function sealParagraph(k) {
  const f = k > 0 && k < 1 ? k : 1;
  const cx = Math.round(SEAL_CX * f);
  const cy = Math.round(SEAL_CY * f);
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  return '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:jc w:val="right"/></w:pPr><w:r>' +
    '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
    '<wp:docPr id="9001" name="Seal"/>' +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="' + A + '" noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    '<a:graphic xmlns:a="' + A + '"><a:graphicData uri="' + PIC + '">' +
    '<pic:pic xmlns:pic="' + PIC + '"><pic:nvPicPr><pic:cNvPr id="9001" name="seal.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="' + SEAL_REL + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}

/**
 * The terms (notes) and the signature with the seal are two rows, so each can
 * move to the next page on its own. As one block — more than a third of a page
 * — a single extra line pushed all of it over, and page 2 stayed until many
 * lines were deleted.
 */
// Terms and signature share one background; when on the same page, the line
// between them is dropped too, so they read as a single block.
const BLOCK_FILL = '<w:shd w:val="clear" w:color="auto" w:fill="D2EAF1"/>';
function blockPr(edge) {
  return (edge ? '<w:tcBorders><w:' + edge + ' w:val="nil"/></w:tcBorders>' : '') + BLOCK_FILL;
}

function notesRow(est, L, joined) {
  const base = styled({ color: NOTE, sz: L.sizes.notes }, est.notesStyle);
  let body = '';
  const nr = runsFor(est.notes, est.notesRuns);
  if (nr) {
    for (const line of nr) {
      const text = (line || []).map((r) => r.t || '').join('');
      body += text.trim() === '' ? '<w:p/>' : paraRuns(line, base);
    }
  } else {
    for (const line of splitLines(est.notes)) {
      body += line.trim() === '' ? '<w:p/>' : para(line, base);
    }
  }
  if (!body) return '';
  const bodies = {};
  bodies[L.notesRoles.body] = body;
  return row(L.notes, bodies, { trPr: '<w:trPr><w:cantSplit/></w:trPr>', cellPr: blockPr(joined ? 'bottom' : '') });
}

function signatureRow(est, L, joined) {
  const base = styled({ color: NOTE, sz: L.sizes.notes }, est.notesStyle);
  let body = '';
  // The seal goes after the signature's first line ("for Creative Event
  // Organizers") and before the name, where a signature belongs.
  const sig = splitLines(est.signature).filter((l, i, a) => l.trim() !== '' || i < a.length - 1);
  sig.forEach((line, i) => {
    body += para(line, Object.assign({}, base, { jc: 'right' }));
    if (i === 0 && est.showSeal !== false) body += sealParagraph(est._fontScale);
  });
  if (!sig.length && est.showSeal !== false) body += sealParagraph(est._fontScale);
  if (!body) return '';
  const bodies = {};
  bodies[L.notesRoles.body] = body;
  return row(L.notes, bodies, { trPr: '<w:trPr><w:cantSplit/></w:trPr>', cellPr: blockPr(joined ? 'top' : '') });
}

/**
 * The estimate as one or more tables. With `opts.breaks` — the indices of the
 * rows that start a new page, worked out by the preview — each page gets its
 * own complete table: letterhead and address band (from the Word header and
 * footer), customer block, event details, column headings and "Page n of m".
 * That holds in every viewer, not just Word: Pages, Preview, Google Docs and
 * phone viewers ignore Word's repeating header rows, which is all a single
 * long table can offer. Rows are numbered 0..n-1 for the lines, n for the
 * totals block, n+1 for the notes.
 */
function buildTable(est, opts) {
  const L = layoutOf(est);
  const t = Calc.totals(est);

  // The table sits in the page body (so it can run onto page 2) rather than in
  // a fixed-size text box. The body's margins are 1in; the table is pulled left
  // into the margin to the same position the text box used to hold it.
  const open = '<w:tbl><w:tblPr><w:tblStyle w:val="' + esc(L.style) + '"/>' +
    '<w:tblW w:w="' + L.width + '" w:type="dxa"/>' +
    '<w:tblInd w:w="' + TABLE_INDENT + '" w:type="dxa"/><w:tblLayout w:type="fixed"/>' +
    '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0"' +
    ' w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>' +
    L.grid.map((w) => '<w:gridCol w:w="' + w + '"/>').join('') +
    '</w:tblGrid>';

  const units = [];
  const headline = headlineRow(est, L);
  let serial = 0;
  for (const item of est.items || []) {
    // Unnumbered rows (the sources use them for notes such as "CARPET for stage
    // front") keep the serial column blank but still print.
    const numbered = item.numbered !== false;
    units.push(itemRow(item, numbered ? ++serial : '', L));
  }

  let totals = totalRow(L.totalLabel, Calc.inr(t.subtotal), L);
  if (est.professional && est.professional.enabled !== false) {
    const pct = Calc.num(est.professional.percent);
    totals += totalRow('Professional Charges @ ' + pct + '% ', Calc.inr(t.professional), L);
  }
  if (t.discount > 0) {
    // With a discount: the Grand Total as quoted, then what is actually
    // payable — both bold and red. The discount itself isn't printed; it's the
    // difference between the two.
    totals += totalRow(L.grandLabel, Calc.inr(t.gross), L, {
      labelSz: L.sizes.grandLabel, valueSz: L.sizes.grandValue, color: RED, bold: true,
    });
    totals += totalRow(PAYABLE_LABEL, Calc.inr(t.grand), L, {
      labelSz: L.sizes.grandLabel, valueSz: L.sizes.grandValue, color: RED, last: true, bold: true,
    });
  } else {
    totals += totalRow(L.grandLabel, Calc.inr(t.grand), L, {
      labelSz: L.sizes.grandLabel, valueSz: L.sizes.grandValue, color: RED, last: true,
    });
  }
  units.push(totals);
  // Terms, then signature — each its own unit (see notesRow). The preview
  // makes the same units in the same order, so its page breaks line up.
  // Each is kept in two forms — joined to the other, or standing alone — and
  // the right one is picked once it's known whether they share a page.
  if (notesRow(est, L, false)) units.push({ kind: 'notes', joined: notesRow(est, L, true), alone: notesRow(est, L, false) });
  if (signatureRow(est, L, false)) units.push({ kind: 'sign', joined: signatureRow(est, L, true), alone: signatureRow(est, L, false) });

  const starts = Array.from(new Set(((opts && opts.breaks) || [])
    .map(Number).filter((n) => Number.isInteger(n) && n > 0 && n < units.length))).sort((a, b) => a - b);
  const pages = [];
  let from = 0;
  for (const b of starts.concat([units.length])) {
    pages.push(units.slice(from, b));
    from = b;
  }

  const fills = {};
  for (const f of (opts && opts.fills) || []) {
    if (f && Number.isInteger(f.page) && f.twips > 0) fills[f.page] = f.twips;
  }
  const pick = (rows) => rows.map((u, j) => {
    if (typeof u === 'string') return u;
    const next = rows[j + 1];
    const prev = rows[j - 1];
    const together = u.kind === 'notes' ? next && next.kind === 'sign' : prev && prev.kind === 'notes';
    return together ? u.joined : u.alone;
  });
  return pages.map((rows, i) =>
    open + infoRows(est, L, { n: i + 1, of: pages.length }) + headline + headerRow(L) + pick(rows).join('') +
    (fills[i] && i < pages.length - 1 ? fillerRow(L, fills[i]) : '') + '</w:tbl>'
  ).join(PAGE_BREAK);
}

// Between per-page tables: a hairline paragraph holding the page break, so the
// next page's table starts flush at the top of the body.
const PAGE_BREAK = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' +
  '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr>' +
  '<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:br w:type="page"/></w:r></w:p>';

// ---------------------------------------------------------------------------
// Locating the table(s) inside document.xml
// ---------------------------------------------------------------------------

/**
 * Find every top-level <w:tbl>…</w:tbl> span. The sources store the table twice
 * — once under mc:Choice and once under mc:Fallback — and both must be replaced
 * or Word and LibreOffice will disagree about what the document says.
 */
function findTables(xml) {
  const spans = [];
  const re = /<w:tbl(?:\s[^>]*)?>|<\/w:tbl>/g;
  let depth = 0, start = 0, m;
  while ((m = re.exec(xml))) {
    if (m[0] === '</w:tbl>') {
      if (--depth === 0) spans.push([start, m.index + m[0].length]);
    } else {
      if (depth === 0) start = m.index;
      depth++;
    }
  }
  return spans;
}

// ---------------------------------------------------------------------------
// Public: generate
// ---------------------------------------------------------------------------

/**
 * The template, read and compressed once. Only word/document.xml differs
 * between exports; everything else — two large JPEGs, styles, theme — is
 * identical every time, and re-deflating it per export cost far more than
 * building the table did.
 */
let templateCache = null;

const SEAL_FILE = path.join(__dirname, '..', 'public', 'assets', 'seal.png');

/**
 * Lay the template out once. The body is replaced wholesale: the originals
 * keep the table in a floating text box of fixed size, which can't flow onto a
 * second page — a long estimate was simply cut off. Generated documents put the
 * table straight into the body instead, between the page header and footer
 * (which carry the letterhead and the address band, and so repeat on every
 * page). The seal, which floated at a fixed spot on page 1, moves into the
 * signature block so it lands with the signature on whichever page that is.
 */
function loadTemplate() {
  const stat = fs.statSync(TEMPLATE);
  const sealStat = fs.existsSync(SEAL_FILE) ? fs.statSync(SEAL_FILE) : null;
  const stamp = stat.mtimeMs + ':' + stat.size + ':' + (sealStat ? sealStat.mtimeMs : 0);
  if (templateCache && templateCache.stamp === stamp) return templateCache;

  const entries = unzip(fs.readFileSync(TEMPLATE));
  const find = (name) => entries.findIndex((e) => e.name === name);
  const docIndex = find('word/document.xml');
  if (docIndex < 0) throw new Error('Template is missing word/document.xml.');

  const xml = entries[docIndex].data.toString('utf8');
  const bodyOpen = xml.indexOf('<w:body>');
  const sectAt = xml.lastIndexOf('<w:sectPr');
  if (bodyOpen < 0 || sectAt < 0) throw new Error('Template document has no body.');
  const head = xml.slice(0, bodyOpen + '<w:body>'.length);
  const tail = xml.slice(sectAt);

  if (sealStat) {
    const relIndex = find('word/_rels/document.xml.rels');
    let rels = entries[relIndex].data.toString('utf8');
    if (rels.indexOf(SEAL_REL) < 0) {
      rels = rels.replace('</Relationships>',
        '<Relationship Id="' + SEAL_REL + '" Type="http://schemas.openxmlformats.org/' +
        'officeDocument/2006/relationships/image" Target="media/ceo-seal.png"/></Relationships>');
      entries[relIndex].data = Buffer.from(rels, 'utf8');
    }
    const ctIndex = find('[Content_Types].xml');
    let ct = entries[ctIndex].data.toString('utf8');
    if (!/Extension="png"/i.test(ct)) {
      ct = ct.replace('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '$&<Default Extension="png" ContentType="image/png"/>');
      entries[ctIndex].data = Buffer.from(ct, 'utf8');
    }
    entries.push({ name: 'word/media/ceo-seal.png', data: fs.readFileSync(SEAL_FILE) });
  }

  templateCache = {
    stamp,
    docIndex,
    head,
    tail,
    prepared: entries.map((e, i) => (i === docIndex ? null : prepare(e))),
  };
  return templateCache;
}

// A table must be followed by a paragraph before the section ends. Kept
// hairline-small so it can never push a blank page on its own.
const END_PARAGRAPH = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" ' +
  'w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';

/**
 * "Fit on one page": the same document with every font size — the layout's
 * own sizes and any the user set — and the seal shrunk by one factor, worked
 * out by the preview so the whole document fits one page.
 */
function scaleFonts(est, k) {
  if (!(k > 0 && k < 1)) return est;
  const e = JSON.parse(JSON.stringify(est));
  const L = layoutOf(e);
  const sizes = {};
  for (const key of Object.keys(L.sizes)) sizes[key] = Math.max(8, Math.round(L.sizes[key] * k));
  e.layout = Object.assign({}, L, { sizes });
  const st = (o) => { if (o && Number(o.size) > 0) o.size = Math.max(4, Math.round(Number(o.size) * k * 2) / 2); };
  const runs = (lines) => (lines || []).forEach((line) => (line || []).forEach(st));
  for (const it of e.items || []) { st(it.style); runs(it.runs); }
  st(e.notesStyle); runs(e.notesRuns);
  st(e.headlineStyle); runs(e.headlineRuns);
  e._fontScale = k;
  return e;
}

function generate(est, opts) {
  const t = loadTemplate();
  const k = Number(opts && opts.fontScale);
  if (k > 0 && k < 1) est = scaleFonts(est, k);
  const xml = t.head + buildTable(est, opts) + END_PARAGRAPH + t.tail;
  const out = t.prepared.slice();
  out[t.docIndex] = prepare({ name: 'word/document.xml', data: Buffer.from(xml, 'utf8') });
  return zipPrepared(out);
}

// ---------------------------------------------------------------------------
// Public: parse (so an existing .docx can be opened and edited)
// ---------------------------------------------------------------------------

function stripTags(s) {
  return s
    .replace(/<w:tab\s*\/>/g, ' ')
    .replace(/<w:(?:br|cr)(?:\s[^>]*)?\s*\/>/g, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

/**
 * The font size of the first run in a cell that actually carries text, in
 * half-points. Reading the first <w:sz> in the cell would instead pick up the
 * paragraph mark's own properties, which Word often leaves at a different size
 * from the visible text. Returns null for a cell with no text.
 */
function firstRunSize(xml) {
  const re = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
  let m;
  while ((m = re.exec(xml))) {
    const body = m[1];
    const text = (body.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [])
      .map((t) => t.replace(/<[^>]+>/g, '')).join('');
    if (!text.trim()) continue;
    const sz = body.match(/<w:sz w:val="(\d+)"\s*\/>/);
    return sz ? parseInt(sz[1], 10) : DEFAULT_SZ;
  }
  return null;
}

/** Bold / italic / underline / colour / size on the first run carrying text. */
function firstRunProps(xml) {
  const re = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
  let m;
  while ((m = re.exec(xml))) {
    const body = m[1];
    const text = (body.match(/<w:t[^>]*>([\s\S]*?)<\/w:t>/g) || [])
      .map((t) => t.replace(/<[^>]+>/g, '')).join('');
    if (!text.trim()) continue;
    const rp = (body.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/) || ['', ''])[1];
    const on = (tag) => new RegExp('<w:' + tag + '(?:\\s+w:val="(?:1|true|on)")?\\s*/>').test(rp);
    const u = rp.match(/<w:u w:val="(\w+)"/);
    const color = rp.match(/<w:color w:val="([0-9A-Fa-f]{6})"/);
    const sz = rp.match(/<w:sz w:val="(\d+)"/);
    return {
      b: on('b'),
      i: on('i'),
      u: !!u && u[1] !== 'none',
      color: color ? color[1].toUpperCase() : null,
      sz: sz ? parseInt(sz[1], 10) : null,
    };
  }
  return null;
}

function unescapeXml(s) {
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

/** A run's formatting: bold, italic, underline, colour, size (half-points). */
function runProps(body) {
  const rp = (body.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/) || ['', ''])[1];
  const on = (tag) => new RegExp('<w:' + tag + '(?:\\s+w:val="(?:1|true|on)")?\\s*/>').test(rp);
  const u = rp.match(/<w:u w:val="(\w+)"/);
  const color = rp.match(/<w:color w:val="([0-9A-Fa-f]{6})"/);
  const sz = rp.match(/<w:sz w:val="(\d+)"/);
  return {
    b: on('b'), i: on('i'), u: !!u && u[1] !== 'none',
    color: color ? color[1].toUpperCase() : null,
    sz: sz ? parseInt(sz[1], 10) : null,
  };
}

/** A cell as lines of runs, each run carrying its own formatting. */
function cellRuns(tcXml) {
  const lines = [];
  const paras = tcXml.match(/<w:p(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/w:p>)/g) || [];
  for (const p of paras) {
    let line = [];
    lines.push(line);
    const re = /<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
    let m;
    while ((m = re.exec(p))) {
      const props = runProps(m[1]);
      const tok = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:(?:br|cr)(?:\s[^>]*)?\/>/g;
      let k;
      while ((k = tok.exec(m[1]))) {
        if (k[0].startsWith('<w:t')) {
          if (k[0].startsWith('<w:tab')) line.push({ t: ' ', p: props });
          else line.push({ t: unescapeXml(k[1]), p: props });
        } else {
          line = [];
          lines.push(line);
        }
      }
    }
  }
  return lines;
}

/**
 * If a cell mixes formatting — some words bold, others not — return it as rich
 * lines ([[{ t, b, i, u, color, size }]]) for the editor; otherwise null, and
 * the line's single style is used instead.
 */
function richFrom(lines, itemSz) {
  // Compare only what shows: black is the same as no colour, and the item size
  // the same as no size. Blank runs don't count — a trailing space carrying a
  // different size isn't formatting anyone can see.
  const norm = (p) => {
    const o = {};
    if (p.b) o.b = true;
    if (p.i) o.i = true;
    if (p.u) o.u = true;
    if (p.color && p.color !== '000000') o.color = '#' + p.color;
    if (p.sz && p.sz !== itemSz) o.size = p.sz / 2;
    return o;
  };
  const sig = (o) => [o.b, o.i, o.u, o.color, o.size].join('|');

  const out = lines.map((line) => {
    const merged = [];
    for (const r of line) {
      if (!r.t) continue;
      const o = norm(r.p);
      // Whitespace takes the formatting of the run before it.
      const prev = merged[merged.length - 1];
      if (prev && (prev.sig === sig(o) || !r.t.trim())) { prev.t += r.t; continue; }
      merged.push(Object.assign({ t: r.t, sig: sig(o) }, o));
    }
    return merged;
  });

  while (out.length && !plainOfRuns([out[0]]).trim()) out.shift();
  while (out.length && !plainOfRuns([out[out.length - 1]]).trim()) out.pop();
  if (out.length) {
    out[0][0].t = out[0][0].t.replace(/^\s+/, '');
    const last = out[out.length - 1];
    last[last.length - 1].t = last[last.length - 1].t.replace(/\s+$/, '');
  }

  const seen = new Set();
  for (const line of out) for (const r of line) if (r.t.trim()) seen.add(r.sig);
  if (seen.size <= 1) return null;
  for (const line of out) for (const r of line) delete r.sig;
  return out.map((line) => line.filter((r) => r.t));
}

/** Text of one cell. Each <w:p> is a line, and <w:br/> inside one splits too. */
function cellLines(tcXml) {
  const paras = tcXml.match(/<w:p(?:\s[^>]*)?(?:\/>|>[\s\S]*?<\/w:p>)/g) || [];
  return paras.flatMap((p) => stripTags(p).split('\n'));
}

function parseRow(trXml) {
  const cells = [];
  const re = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g;
  let m;
  while ((m = re.exec(trXml))) {
    const inner = m[1];
    const spanM = inner.match(/<w:gridSpan w:val="(\d+)"\/>/);
    const widthM = inner.match(/<w:tcW w:w="(\d+)"/);
    const lines = cellLines(inner);
    cells.push({
      span: spanM ? parseInt(spanM[1], 10) : 1,
      w: widthM ? parseInt(widthM[1], 10) : 0,
      sz: firstRunSize(inner),
      props: firstRunProps(inner),
      runs: cellRuns(inner),
      lines,
      text: lines.join('\n').trim(),
    });
  }
  cells.exact = /w:hRule="exact"/.test(trXml);
  return cells;
}

function splitRows(tableXml) {
  const rows = [];
  const re = /<w:tr(?:\s[^>]*)?>|<\/w:tr>/g;
  let depth = 0, start = 0, m;
  while ((m = re.exec(tableXml))) {
    if (m[0] === '</w:tr>') {
      if (--depth === 0) rows.push(tableXml.slice(start, m.index + m[0].length));
    } else {
      if (depth === 0) start = m.index;
      depth++;
    }
  }
  return rows;
}

const specOf = (cells) => cells.map((c) => ({ w: c.w, span: c.span }));
const flat = (s) => String(s || '').replace(/\s+/g, ' ').trim();

/** Split "Label : value" on the first colon. */
function afterColon(s) {
  const i = String(s).indexOf(':');
  return i < 0 ? String(s).trim() : String(s).slice(i + 1).trim();
}

/** Everything up to and including the first colon, e.g. "Booked by :". */
function upToColon(s, fallback) {
  const str = String(s == null ? '' : s);
  const i = str.indexOf(':');
  return i < 0 ? fallback : str.slice(0, i + 1);
}

function parseMoney(s) {
  // Some cells stack several figures ("4,000.00 3,200.00 2,400.00"); the line's
  // cost is their sum, which is how the printed documents read them.
  // "3.46,720.00" is 3,46,720.00 typed with a dot where a comma goes.
  const text = String(s == null ? '' : s).replace(/(\d)\.(\d{2},\d{3})/g, '$1,$2');
  const found = text.match(/-?[\d,]+(?:\.\d+)?/g);
  if (!found) return 0;
  let total = 0;
  for (let f of found) {
    // "1,000,00" is a typo for 1,000.00: Indian grouping never ends in a
    // two-digit group, so a final ",dd" with no decimal point is the paise.
    if (!f.includes('.') && /\d,\d{2}$/.test(f)) f = f.replace(/,(\d{2})$/, '.$1');
    const n = parseFloat(f.replace(/,/g, ''));
    if (Number.isFinite(n)) total += n;
  }
  return Calc.round2(total);
}

/** Split "48 Sqft" / "2 units" into { qty, unit }; keep the raw text otherwise. */
function parseUnit(text) {
  const t = flat(text);
  if (!t) return { qty: 0, unit: '', unitLabel: '' };
  const m = t.match(/^(\d+(?:\.\d+)?)\s*([A-Za-z][A-Za-z.\s]*)?$/);
  if (m && !/[X×]/i.test(t)) {
    return { qty: parseFloat(m[1]), unit: (m[2] || '').trim(), unitLabel: '' };
  }
  // Composite forms like "40 X 500/-" or stacked units round-trip verbatim.
  return { qty: 0, unit: '', unitLabel: t };
}

const RE_SERIAL = /^(serial|sl\.?|s\.?\s*no\.?|no\.?|#)$/i;
const RE_DESC = /descript/i;
const RE_COST = /^(cost|amount|price|total)\b/i;
const RE_UNIT = /^(rate\s*\/?\s*unit|units?|qty|quantity|nos)\b/i;

/**
 * Work out the table's shape from the document itself: which row is the column
 * header, which position in a row holds which field, and the cell runs to reuse
 * when writing the document back out.
 */
function detectLayout(tableXml, rows) {
  const L = JSON.parse(JSON.stringify(DEFAULT_LAYOUT));

  L.style = (tableXml.match(/<w:tblStyle w:val="([^"]+)"/) || [])[1] || L.style;
  L.width = parseInt((tableXml.match(/<w:tblW w:w="(\d+)"/) || [])[1], 10) || L.width;
  const gridBlock = (tableXml.match(/<w:tblGrid>[\s\S]*?<\/w:tblGrid>/) || [''])[0];
  const grid = (gridBlock.match(/w:w="(\d+)"/g) || []).map((g) => parseInt(g.match(/\d+/)[0], 10));
  if (grid.length) L.grid = grid;

  // The header row is the one naming the description column.
  let headerIdx = rows.findIndex((r) => r.some((c) => RE_DESC.test(c.text)));
  if (headerIdx < 0) {
    // Fall back to a row that looks like "<serial> ... <cost>".
    headerIdx = rows.findIndex((r) => r.length >= 3 &&
      r.some((c) => RE_SERIAL.test(flat(c.text))) && r.some((c) => RE_COST.test(flat(c.text))));
  }
  if (headerIdx < 0) return { layout: L, headerIdx: -1 };

  const head = rows[headerIdx];
  const descAt = head.findIndex((c) => RE_DESC.test(c.text));
  const desc = descAt >= 0 ? descAt : Math.max(0, head.length - 3);

  // Cost is the last cell carrying a heading; units sit between it and the
  // description when there is room for them.
  let cost = head.length - 1;
  for (let i = head.length - 1; i > desc; i--) {
    if (flat(head[i].text)) { cost = i; break; }
  }
  const unit = cost - desc > 1 ? cost - 1 : null;
  // The serial column is the last titled cell before the description; documents
  // that open with a narrow spacer cell leave position 0 blank.
  let serial = null;
  for (let i = desc - 1; i >= 0; i--) {
    if (flat(head[i].text) || i === desc - 1) { serial = i; break; }
  }

  L.item = specOf(head);
  L.itemRoles = { serial, desc, unit, cost };
  L.sizes.head = head[desc].sz || L.sizes.head;
  // Line items are printed at the size most of them use. Taking just the first
  // line would let one emphasised line redefine the whole document's default.
  const counts = {};
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    if (r.length !== head.length || !r[desc].sz || !flat(r[desc].text)) continue;
    counts[r[desc].sz] = (counts[r[desc].sz] || 0) + 1;
  }
  const common = Object.keys(counts).sort((a, b) => counts[b] - counts[a])[0];
  if (common) L.sizes.item = parseInt(common, 10);
  L.columns = {
    serial: serial == null ? DEFAULT_LAYOUT.columns.serial : head[serial].text || 'Serial',
    desc: head[desc].text || DEFAULT_LAYOUT.columns.desc,
    unit: unit == null ? DEFAULT_LAYOUT.columns.unit : head[unit].text || 'Rate / unit',
    cost: head[cost].text || 'Cost',
  };

  // Info rows: everything above the header that has the same cell count.
  const infoRows = rows.slice(0, headerIdx).filter((r) => r.length >= 3);
  if (infoRows.length) {
    const spec = infoRows[0];
    L.info = specOf(spec);
    // The client block is the vertically-merged cell — in practice the widest
    // of the leading cells; the remaining three are title, label and value.
    L.infoRoles = {
      client: 0,
      mid: Math.max(1, spec.length - 3),
      label: Math.max(2, spec.length - 2),
      value: spec.length - 1,
    };
    L.sizes.title = spec[L.infoRoles.mid].sz || L.sizes.title;
    if (infoRows[1]) L.sizes.info = infoRows[1][L.infoRoles.mid].sz || L.sizes.info;
  }

  return { layout: L, headerIdx };
}

function parse(buffer) {
  // A .doc from Word 97–2003 is an OLE compound file, not a ZIP. Say so plainly
  // rather than letting the ZIP reader complain about a missing directory.
  if (buffer.length > 8 && buffer.readUInt32BE(0) === 0xd0cf11e0) {
    throw new Error(
      'That is an old-style .doc file. Open it in Word and use ' +
      'File → Save As → Word Document (.docx), then try again.'
    );
  }
  if (buffer.length < 100) throw new Error('That file is empty or truncated.');

  const entries = unzip(buffer);
  const doc = entries.find((e) => e.name === 'word/document.xml');
  if (!doc) {
    const looksLikeOffice = entries.some((e) => e.name.startsWith('xl/') || e.name.startsWith('ppt/'));
    throw new Error(looksLikeOffice
      ? 'That looks like an Excel or PowerPoint file, not a Word estimate.'
      : 'That file is not a Word document (no word/document.xml inside).');
  }

  const xml = doc.data.toString('utf8');
  const spans = findTables(xml);
  if (!spans.length) throw new Error('No table found in that document.');

  // Older files hold the table twice — under mc:Choice and again under
  // mc:Fallback for old readers. Only the first copy counts.
  const inFallback = (at) => xml.lastIndexOf('<mc:Fallback', at) > xml.lastIndexOf('</mc:Fallback>', at);

  // Tables naming a description column are estimate pages. A file made by this
  // app has one per page; join them, taking the lines from each page and the
  // totals and notes from wherever they fall.
  let tableXml = null;
  let rows = null;
  let best = null;
  for (const [s, e] of spans) {
    if (inFallback(s)) continue;
    const candidate = xml.slice(s, e);
    const parsed = splitRows(candidate).map(parseRow);
    if (!parsed.length) continue;
    if (!best || parsed.length > best.rows.length) best = { xml: candidate, rows: parsed };
    const head = parsed.findIndex((r) => r.some((c) => RE_DESC.test(c.text)));
    if (head < 0) continue;
    if (!rows) {
      tableXml = candidate;
      rows = parsed;
    } else {
      rows = rows.concat(parsed.slice(head + 1));
    }
  }
  if (!rows && best) { tableXml = best.xml; rows = best.rows; }
  if (!rows || !rows.length) throw new Error('No estimate table found in that document.');

  const { layout, headerIdx } = detectLayout(tableXml, rows);
  if (headerIdx < 0) {
    throw new Error(
      'Could not find the line-item table in that document — no column header ' +
      'naming a description was found. Check that it is one of the estimate ' +
      'documents rather than a different kind of file.'
    );
  }

  const est = blank();
  est.layout = layout;
  const IR = layout.itemRoles;
  const NR = layout.infoRoles;

  // --- info block: the rows above the column header
  const infoRows = rows.slice(0, headerIdx).filter((r) => r.length >= 3);

  // The event-details line sits just above the column headings: a narrow row
  // (one wide cell) among the info rows.
  const above = rows.slice(0, headerIdx).filter((r) => r.length < 3 && r.some((c) => flat(c.text)));
  if (above.length) {
    const r = above[above.length - 1];
    const cell = r.reduce((a, b) => (b.text.length > a.text.length ? b : a), r[0]);
    est.headline = cell.text.trim();
    const st = styleFrom(cell.props, layout.sizes.item);
    if (st) est.headlineStyle = st;
    const rich = richFrom(cell.runs || [], layout.sizes.item);
    if (rich && plainOfRuns(rich) === est.headline) {
      est.headlineRuns = rich;
      delete est.headlineStyle;
    }
  }
  for (let i = 0; i < Math.min(4, infoRows.length); i++) {
    const r = infoRows[i];
    const mid = r[NR.mid] ? r[NR.mid].text : '';
    const label = r[NR.label] ? r[NR.label].text : '';
    const value = r[NR.value] ? r[NR.value].text.trim() : '';

    if (i === 0) {
      // First cell holds "To," then the customer name, then the address lines.
      const lines = r[NR.client].lines
        .map((l) => l.trim())
        .filter((l, idx) => !(idx === 0 && /^to,?$/i.test(l)))
        .filter((l) => l !== '');
      est.customerName = lines.shift() || '';
      est.clientLines = lines.join('\n');
      est.title = mid.replace(/\s*Page \d+ of \d+\s*$/i, '').trim() || est.title;
      est.refNo = value;
      est.layout.labels.ref = upToColon(label, est.layout.labels.ref);
    } else if (i === 1) {
      est.eventName = afterColon(mid);
      est.date = value;
      est.layout.labels.eventName = upToColon(mid, est.layout.labels.eventName);
      est.layout.labels.date = upToColon(label, est.layout.labels.date);
    } else if (i === 2) {
      est.eventDate = afterColon(mid);
      est.contact = value;
      est.layout.labels.eventDate = upToColon(mid, est.layout.labels.eventDate);
      est.layout.labels.contact = upToColon(label, est.layout.labels.contact);
    } else if (i === 3) {
      est.eventTime = afterColon(mid);
      est.payment = value;
      est.layout.labels.eventTime = upToColon(mid, est.layout.labels.eventTime);
      est.layout.labels.payment = upToColon(label, est.layout.labels.payment);
    }
  }

  // --- everything below the header
  est.items = [];
  let proFound = false;
  let notesFound = false;
  let grandSeen = null;
  const width = rows[headerIdx].length;

  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r.length) continue;
    // A blank filler row (see fillerRow) isn't a line of the estimate.
    if (r.exact && !r.some((c) => flat(c.text))) continue;

    const joined = flat(r.map((c) => c.text).join(' '));

    // Notes block — the widest single cell, and where the standing text lives.
    const bodyCell = r.reduce((a, b) => (b.text.length > a.text.length ? b : a), r[0]);

    // The signature, in its own row after the terms (documents made since the
    // two were split).
    if (notesFound && r.length < width && !/\d\.\d\d\s*$/.test(joined)) {
      const sigLines = bodyCell.lines.map((l) => l.replace(/\s+$/, '')).filter((l) => l.trim() !== '');
      if (sigLines.length) est.signature = sigLines.join('\n');
      continue;
    }
    if (r.length < width && /GST|Regards|IFSC|PAN/i.test(joined)) {
      const lines = bodyCell.lines.map((l) => l.replace(/\s+$/, ''));
      // The block ends with a sign-off. Most documents introduce it with
      // "Thanks & Regards,"; some go straight into "for Creative Event
      // Organizers". Split on whichever appears, so the signature isn't left
      // inside the notes and then written out a second time.
      let cut = lines.findIndex((l) => /^\s*Thanks\s*&\s*Regards/i.test(l));
      let keepMarker = true;
      if (cut < 0) {
        cut = lines.findIndex((l) => /^\s*for\s+Creative\s+Event\s+Organi[sz]ers/i.test(l));
        keepMarker = false;
      }
      if (cut >= 0) {
        const upto = keepMarker ? cut + 1 : cut;
        est.notes = lines.slice(0, upto).join('\n').replace(/\n{3,}/g, '\n\n').trim();
        est.signature = lines.slice(upto).filter((l) => l.trim() !== '').join('\n');
      } else {
        est.notes = lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
        est.signature = '';
      }
      notesFound = true;
      est.layout.notes = specOf(r);
      est.layout.notesRoles = { body: r.indexOf(bodyCell) };
      est.layout.sizes.notes = bodyCell.sz || est.layout.sizes.notes;
      continue;
    }

    // The event-details row: narrower than an item row, before any item, and
    // not a figure.
    if (r.length < width && !est.items.length && !est.headline && !/\d\.\d\d\s*$/.test(joined) &&
        !/total|discount|charges/i.test(joined) && joined) {
      const cell = r.reduce((a, b) => (b.text.length > a.text.length ? b : a), r[0]);
      est.headline = cell.text.trim();
      const st = styleFrom(cell.props, est.layout.sizes.item);
      if (st) est.headlineStyle = st;
      const rich = richFrom(cell.runs || [], est.layout.sizes.item);
      if (rich && plainOfRuns(rich) === est.headline) {
        est.headlineRuns = rich;
        delete est.headlineStyle;
      }
      continue;
    }

    // Totals rows — narrower than an item row, ending in a figure.
    if (r.length < width) {
      const valueCell = r[r.length - 1];
      let labelIdx = -1;
      for (let k = r.length - 2; k >= 0; k--) if (flat(r[k].text)) { labelIdx = k; break; }
      const label = labelIdx >= 0 ? flat(r[labelIdx].text) : '';
      // "Discounted Rate 2,55,000" is the price after the discount, not the discount.
      const finalPrice = /payable|discounted\s*(rate|price|amount|total)|net\s*amount/i.test(label);
      if (/discount/i.test(label) && !finalPrice) {
        est.discount = parseMoney(valueCell.text);
        continue;
      }
      if (finalPrice) {
        // "Total Amount Payable (after discount)": the discount is what lies
        // between it and the Grand Total above (when no discount line is printed).
        const payable = parseMoney(valueCell.text);
        if (payable > 0) est.printedGrand = payable;
        // A blank "Total payable" row (some older bills have one) means no discount.
        if (grandSeen != null && !est.discount && payable > 0 && grandSeen > payable) {
          est.discount = Calc.round2(grandSeen - payable);
        }
        est.layout.sizes.grandLabel = r[labelIdx].sz || est.layout.sizes.grandLabel;
        est.layout.sizes.grandValue = valueCell.sz || est.layout.sizes.grandValue;
        continue;
      }
      if (/grand/i.test(label)) grandSeen = parseMoney(valueCell.text);
      // The total as printed on the bill, kept to check the lines against.
      if (/grand/i.test(label) && grandSeen > 0) est.printedGrand = grandSeen;
      const pct = label.match(/@\s*([\d.]+)\s*%/);
      if (pct) {
        proFound = true;
        // "Professional Charges @ 10%   --" (no figure, or 0): none charged.
        const charged = parseMoney(valueCell.text) > 0;
        est.professional = { enabled: charged, percent: parseFloat(pct[1]) };
      } else if (/grand/i.test(label)) {
        est.layout.grandLabel = r[labelIdx].text;
      } else if (/total/i.test(label)) {
        est.layout.totalLabel = r[labelIdx].text;
      }
      if (labelIdx >= 0) {
        est.layout.totals = specOf(r);
        est.layout.totalsRoles = { label: labelIdx, value: r.length - 1 };
        if (/grand/i.test(label)) {
          est.layout.sizes.grandLabel = r[labelIdx].sz || est.layout.sizes.grandLabel;
          est.layout.sizes.grandValue = valueCell.sz || est.layout.sizes.grandValue;
        } else if (!pct) {
          est.layout.sizes.totalLabel = r[labelIdx].sz || est.layout.sizes.totalLabel;
          est.layout.sizes.totalValue = valueCell.sz || est.layout.sizes.totalValue;
        }
      }
      continue;
    }

    // Ordinary line item.
    const serialText = IR.serial == null ? '' : flat(r[IR.serial].text);
    const desc = r[IR.desc].text.trim();
    const unitRaw = IR.unit == null ? '' : r[IR.unit].text.trim();
    const cost = parseMoney(r[IR.cost].text);

    if (!serialText && !desc && !unitRaw && !cost) {
      est.items.push({
        desc: '', qty: 0, unit: '', rate: 0, unitLabel: '',
        amount: 0, manualAmount: false, numbered: false,
      });
      continue;
    }

    const u = parseUnit(unitRaw);
    // Imported files record a cost but no rate, so derive the rate where a
    // quantity is known. If the derived rate doesn't reproduce the cost exactly
    // (e.g. 2000 over 48 units), pin the amount so importing and re-exporting
    // can never silently change a figure.
    const rate = u.qty ? Calc.round2(cost / u.qty) : 0;
    est.items.push({
      desc,
      qty: u.qty,
      unit: u.unit,
      unitLabel: u.unitLabel,
      rate,
      amount: cost,
      manualAmount: !u.qty || Calc.round2(rate * u.qty) !== cost,
      numbered: serialText !== '',
      style: styleFrom(r[IR.desc].props, est.layout.sizes.item),
    });
    const rich = richFrom(r[IR.desc].runs || [], est.layout.sizes.item);
    if (rich && plainOfRuns(rich) === desc) {
      const it = est.items[est.items.length - 1];
      it.runs = rich;
      delete it.style;   // the runs carry the formatting word by word
    }
  }

  if (!proFound) est.professional = { enabled: false, percent: 0 };
  return est;
}

/** A line's formatting, keeping only what differs from the document default. */
function styleFrom(props, itemSz) {
  if (!props) return undefined;
  const st = {};
  if (props.b) st.b = true;
  if (props.i) st.i = true;
  if (props.u) st.u = true;
  if (props.color && props.color !== '000000') st.color = '#' + props.color;
  if (props.sz && props.sz !== itemSz) st.size = props.sz / 2;
  return Object.keys(st).length ? st : undefined;
}

// ---------------------------------------------------------------------------

/** The terms printed under the totals of every new document. */
const STANDARD_NOTES = [
  'All Materials are kept for Rental only',
  'GST is not applicable as the turnover is below the threshold limit.',
  'Proprietor PAN – Shine Thomas – EQOPS 7134B',
  'Udayam Registration Number: TN-34-0025293',
  '',
  'Creative Event Organizers',
  'Current A/C.  No.6241 869 212',
  'IFSC:- IDIB 000 R 053',
  '',
  'Thanks & Regards,',
].join('\n');

function blank() {
  return {
    title: 'ESTIMATE',
    customerId: '',
    customerName: '',
    clientLines: '',
    phone: '',
    refNo: '',
    date: '',
    contact: '',
    payment: 'Cheque/NEFT/ Cash',
    eventName: '',
    eventDate: '',
    eventTime: '',
    items: [],
    payments: [],
    professional: { enabled: true, percent: 10 },
    discount: 0,
    showSeal: true,
    layout: JSON.parse(JSON.stringify(DEFAULT_LAYOUT)),
    notes: STANDARD_NOTES,
    signature: [
      'for Creative Event Organizers Chennai',
      'Shine Thomas',
      '+91 94441 67776',
      '+91 90929 67776',
    ].join('\n'),
  };
}

module.exports = { STANDARD_NOTES, generate, parse, blank, buildTable, findTables, plainOfRuns, hidesPayment, DEFAULT_LAYOUT };
