/* BH Project Hub - read a submitted Attachment G pay app PDF (1 Dec 2026).
   Text-based PDFs only (Excel/Word printed to PDF, portal PDFs). A scanned page has no text and is reported as such.
   lines(pdfjsLib, bytes) -> [{ page, text }] rebuilt from the PDF's text items by row.
   parse(lines) -> { cover figures, sov lines, totals, math checks, notes }. Nothing here calls the network. */
(function (root) {
  'use strict';
  var MONEY = /\(?-?\$\s*-?[\d,]*\.?\d+\)?|\(?-?[\d]{1,3}(?:,\d{3})+\.\d{2}\)?|\(?-?\d+\.\d{2}\)?/g;
  var num = function (s) {
    if (s == null) return null; s = String(s).trim(); var neg = /^\(.*\)$/.test(s) || /^-|\$\s*-/.test(s);
    var v = Number(s.replace(/[^\d.]/g, '')); if (isNaN(v)) return null; return neg ? -v : v;
  };
  var r2 = function (v) { return Math.round(Number(v || 0) * 100) / 100; };
  /* accounting format writes zero as "$ -" (Excel); count it as 0.00 so a row keeps all five columns (1 Dec 2026) */
  var moneyOf = function (t) { return (String(t).replace(/\$\s*-(?=\s|$)/g, '$ 0.00').match(MONEY) || []).filter(function (m) { return /\d/.test(m); }).map(num); };
  var lastMoney = function (t) { var a = moneyOf(t); return a.length ? a[a.length - 1] : null; };

  async function lines(pdfjsLib, bytes) {
    var doc = await pdfjsLib.getDocument({ data: bytes }).promise, out = [];
    for (var p = 1; p <= doc.numPages; p++) {
      var tc = await (await doc.getPage(p)).getTextContent(), rows = [];
      tc.items.forEach(function (it) {
        if (!it.str || !it.str.trim()) return;
        var x = it.transform[4], y = it.transform[5], h = Math.abs(it.transform[3]) || 8;
        var row = rows.find(function (r) { return Math.abs(r.y - y) <= Math.max(2, h * 0.35); });
        if (!row) { row = { y: y, items: [] }; rows.push(row); }
        row.items.push({ x: x, s: it.str });
      });
      rows.sort(function (a, b) { return b.y - a.y; });
      rows.forEach(function (r) { r.items.sort(function (a, b) { return a.x - b.x; }); out.push({ page: p, text: r.items.map(function (i) { return i.s; }).join(' ').replace(/\s+/g, ' ').trim() }); });
    }
    return out;
  }

  /* cover labels, most specific first; each takes the last amount on its line, or on the next line when the line has none */
  var LABELS = [
    ['totalLessRet', /TOTAL\s+COMPLETED\s+WORK\s*&?\s*(AND\s+)?STORED\s+MATERIALS\s*,?\s*LESS\s+RETAINAGE/i],
    ['completedToDate', /TOTAL\s+COMPLETED\s+WORK\s*&?\s*(AND\s+)?STORED\s+MATERIALS\s+TO\s+DATE/i],
    ['original', /(AMOUNT\s+OF\s+)?ORIGINAL\s+CONTRACT(\s+AMOUNT|\s+SUM)?/i],
    ['changeOrders', /APPROVED\s+CHANGE\s+ORDER/i],
    ['adjusted', /ADJUSTED\s+CONTRACT|CONTRACT\s+SUM\s+TO\s+DATE/i],
    ['workInPlace', /VALUE\s+OF\s+WORK\s+IN\s+PLACE/i],
    ['stored', /VALUE\s+OF\s+STORED\s+MATERIALS/i],
    ['retainage', /LESS\s+RETAINAGE|RETAINAGE\s*-?\s*\d/i],
    ['previous', /LESS\s+PREVIOUS\s+(PAYMENTS|APPROVED|APPLICATIONS|CERTIFICATES)/i],
    ['balanceDue', /BALANCE\s+DUE\s+THIS|CURRENT\s+PAYMENT\s+DUE/i]
  ];
  var labelOf = function (t) { for (var i = 0; i < LABELS.length; i++) if (LABELS[i][1].test(t)) return LABELS[i][0]; return null; };

  function parse(L) {
    var R = { text: L.length > 0, cover: {}, sov: [], sovTotal: null, notes: [], checks: [] };
    var all = L.map(function (l) { return l.text; });
    if (!all.join('').replace(/\s/g, '').length) { R.text = false; R.notes.push('No text in this PDF (likely a scan), so it cannot be read. Enter the figures by hand or ask for the Excel/PDF export.'); return R; }
    var joined = all.join('\n');
    var grab = function (re) { var m = joined.match(re); return m ? m[1].trim() : ''; };
    R.subcontract = grab(/Subcontract\s*(?:No\.?|#|Number)\s*:?\s*([A-Z0-9][A-Z0-9-]{3,})/i);
    R.project = grab(/BH\s+Project\s*(?:No\.?|#|Number)\s*:?\s*([A-Z0-9][A-Z0-9-]{3,})/i);
    R.payRequest = grab(/PAY\s+REQUEST\s*#?\s*:?\s*(\d{1,3})\b/i);
    R.periodEnding = (function () { var m = joined.match(/PERIOD\s+ENDING\s*:?\s*(\d{1,2})\/(\d{1,2})\/(\d{2,4})/i); if (!m) return ''; var y = m[3].length === 2 ? '20' + m[3] : m[3]; return y + '-' + String(m[1]).padStart(2, '0') + '-' + String(m[2]).padStart(2, '0'); })();
    R.from = grab(/FROM\s*:\s*(.+?)(?:\s{2,}|\s+BH\s+Project|\s+Subcontract|$)/im);
    R.projectName = grab(/PROJECT\s*:\s*(.+?)(?:\s{2,}|\s+Cost\s+Code|\s+BH\s+Project|$)/im);
    R.finalWaiver = /FINAL\s+WAIVER|WAIVER\s+AND\s+RELEASE\s+OF\s+LIEN\s+UPON\s+FINAL|UNCONDITIONAL\s+FINAL|CONDITIONAL\s+FINAL/i.test(joined);
    /* the amount written on a final waiver, if any ("final payment of $X", "sum of $X", "amount of $X") */
    R.waiverAmount = null;
    if (R.finalWaiver) { var wi = joined.search(/FINAL\s+WAIVER|WAIVER\s+AND\s+RELEASE|RELEASE\s+OF\s+LIEN/i), wt = wi >= 0 ? joined.slice(wi, wi + 2500) : '';
      var wm = wt.match(/(?:final\s+payment|sum|amount|payment)\s+of\s+\$?\s*_*\s*([\d,]+\.\d{2})/i); if (wm) R.waiverAmount = num(wm[1]); }
    var stop = all.findIndex(function (t) { return /SCHEDULE\s+OF\s+(CONTRACT\s+)?VALUES/i.test(t) && !/see\s+attached/i.test(t); });
    var cover = stop > 0 ? all.slice(0, stop) : all;
    cover.forEach(function (t, i) {
      var k = labelOf(t); if (!k || R.cover[k] != null) return;
      var v = lastMoney(t.replace(/\d+(\.\d+)?\s*%/g, ''));
      if (k === 'changeOrders') { var nums = t.replace(/APPROVED\s+CHANGE\s+ORDER\(?S?\)?/i, ''); if (v != null && moneyOf(nums).length) R.coNote = t; }
      for (var j = 1; v == null && j <= 2 && cover[i + j] && !labelOf(cover[i + j]); j++) v = lastMoney(cover[i + j].replace(/\d+(\.\d+)?\s*%/g, ''));
      R.cover[k] = v;
      if (k === 'retainage') { var m = t.match(/(\d+(?:\.\d+)?)\s*%/); R.retPct = m ? Number(m[1]) : null; R.retText = (t.match(/(\d+(?:\.\d+)?\s*%[^…$]*?)\s*(?:…|\.{2,}|\$|$)/) || [, ''])[1].trim(); }
    });
    /* schedule of values: item no, description, then scheduled / previous / this period / stored / to date, then % */
    var sovStart = stop >= 0 ? stop : 0;
    all.slice(sovStart).forEach(function (t) {
      if (/^TOTAL\b/i.test(t) || /TOTAL\s+CONTRACT\s+AMOUNT|^GRAND\s+TOTAL/i.test(t)) { var a = moneyOf(t.replace(/\d+(\.\d+)?\s*%/g, '')); if (a.length >= 5 && !R.sovTotal) R.sovTotal = { scheduled: a[0], previous: a[1], thisPeriod: a[2], stored: a[3], toDate: a[4] }; return; }
      var m = t.match(/^(\d{1,3})\s+(.*)$/); if (!m) return;
      var rest = m[2], pct = (rest.match(/(-?\d+(?:\.\d+)?)\s*%\s*$/) || [])[1];
      var body = rest.replace(/(-?\d+(?:\.\d+)?)\s*%\s*$/, '').replace(/#DIV\/0!\s*$/i, '').replace(/\$\s*-(?=\s|$)/g, '$ 0.00').trim(), amts = moneyOf(body);
      if (amts.length < 5) return;
      var five = amts.slice(-5), firstAmt = body.search(MONEY); MONEY.lastIndex = 0;
      var desc = body.slice(0, body.indexOf(String(body.match(MONEY)[0]))).trim();
      desc = desc.replace(/[\s$(]+$/, '').trim();
      if (!desc && five.every(function (v) { return !v; })) return;   // an unused numbered row ("4  $ -  $ - ... #DIV/0!")
      R.sov.push({ item: Number(m[1]), desc: desc, scheduled: five[0], previous: five[1], thisPeriod: five[2], stored: five[3], toDate: five[4], pct: pct != null ? Number(pct) : null });
    });
    arith(R);
    return R;
  }
  function arith(R) {
    R.checks = [];
    var c = R.cover, ok = function (a, b) { return a == null || b == null || Math.abs(a - b) <= 1; }, chk = function (pass, t) { R.checks.push({ ok: !!pass, t: t }); };
    if (c.original != null && c.changeOrders != null && c.adjusted != null) chk(ok(r2(c.original + c.changeOrders), c.adjusted), 'Original + change orders = adjusted contract (' + fmt(r2(c.original + c.changeOrders)) + ' vs ' + fmt(c.adjusted) + ')');
    if (c.workInPlace != null && c.stored != null && c.completedToDate != null) chk(ok(r2(c.workInPlace + c.stored), c.completedToDate), 'Work in place + stored = completed to date');
    if (c.completedToDate != null && c.retainage != null && c.totalLessRet != null) chk(ok(r2(c.completedToDate - c.retainage), c.totalLessRet), 'Completed to date − retainage = total less retainage');
    if (c.totalLessRet != null && c.previous != null && c.balanceDue != null) chk(ok(r2(c.totalLessRet - c.previous), c.balanceDue), 'Total less retainage − previous = balance due (' + fmt(r2(c.totalLessRet - c.previous)) + ' vs ' + fmt(c.balanceDue) + ')');
    if (R.retPct != null && c.completedToDate != null && c.retainage != null && !/50/.test(R.retText || '')) chk(ok(r2(c.completedToDate * R.retPct / 100), c.retainage), 'Retainage ' + R.retPct + '% of completed to date');
    if (R.sov.length) {
      var S = R.sov.reduce(function (a, l) { ['scheduled', 'previous', 'thisPeriod', 'stored', 'toDate'].forEach(function (k) { a[k] = r2(a[k] + (l[k] || 0)); }); return a; }, { scheduled: 0, previous: 0, thisPeriod: 0, stored: 0, toDate: 0 });
      R.sovSum = S;
      if (R.sovTotal) chk(ok(S.toDate, R.sovTotal.toDate) && ok(S.scheduled, R.sovTotal.scheduled), 'Schedule of values lines add up to its total row');
      chk(ok(S.scheduled, c.adjusted), 'Schedule of values scheduled total = adjusted contract (' + fmt(S.scheduled) + ' vs ' + fmt(c.adjusted) + ')');
      chk(ok(S.toDate, c.completedToDate), 'Schedule of values to date = completed to date');
      chk(ok(S.stored, c.stored), 'Schedule of values stored = stored materials');
      var bad = R.sov.filter(function (l) { return !ok(r2(l.previous + l.thisPeriod + l.stored), l.toDate); });
      chk(!bad.length, bad.length ? 'Line(s) ' + bad.map(function (l) { return l.item; }).join(', ') + ': previous + this period + stored ≠ to date' : 'Every line: previous + this period + stored = to date');
      var over = R.sov.filter(function (l) { return l.toDate > l.scheduled + 1; });
      if (over.length) chk(false, 'Line(s) ' + over.map(function (l) { return l.item; }).join(', ') + ' billed over their scheduled value');
    } else R.notes.push('No schedule of values lines were read.');
    return R;
  }
  /* a pay app already on file (portal submission or keyed figures): same shape as parse(), same checks */
  function fromFigures(cover, sov, meta) {
    var R = Object.assign({ text: true, cover: cover || {}, sov: sov || [], sovTotal: null, notes: [], checks: [] }, meta || {});
    return arith(R);
  }
  var fmt = function (v) { return v == null ? '—' : (v < 0 ? '−$' : '$') + Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); };

  var api = { lines: lines, parse: parse, fromFigures: fromFigures, arith: arith, _num: num, _money: moneyOf };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.BHPayRead = api;
})(this);
