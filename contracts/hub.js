/* Project Hub (dashboard.baileyharris.com/contracts) — 24 Nov 2026.
   The Buyout list (with cost codes), Pay apps and Reminder email tabs. Uses window.BHDesk from contracts.js
   (sign-in, Procore through the bh-contracts Worker, the job and its verified prime contract).
   Pay apps come from the "AP Pay Applications" list on /sites/APDesk (the portal and payables@ intake write
   it). PM approval happens here; approving emails payables@ with the Attachment G, backup and approval
   history, and Drew enters it in ComputerEase as he does today. Nothing is written to ComputerEase.
   The reminder template and each job's settings are JSON files on the APDesk site's Documents library,
   under hub/, for send_billing_reminders.js to read. */
(function () {
  'use strict';
  var GRAPH = 'https://graph.microsoft.com/v1.0', SP_HOST = 'baileyharris.sharepoint.com', AP_SITE = '/sites/APDesk', AP_LIST = 'AP Pay Applications';
  var PAYABLES = 'payables@baileyharris.com', TPL_PATH = 'hub/reminder_template.json', JOB_DIR = 'hub/jobs/';
  var APPROVED = { 'ready for entry': 1, 'PM approved': 1, 'approved as noted': 1, 'approved and entered': 1 };
  var MAIL_ATTACH_MAX = 3 * 1024 * 1024;
  /* 24 Nov 2026: the portal makes fresh links for return emails; people files hold each PM's email setting */
  var PORTAL = 'https://pay.baileyharris.com', PEOPLE_DIR = 'hub/people/';
  /* same as the launcher's Pay App Queue (BH Dashboards\site\index.html PAYAPP_ALL / PAYAPP_DONE / PM_ROLE) - keep in step */
  var PAYAPP_ALL = ['tiffany.blackmon@baileyharris.com', 'bsims@baileyharris.com'];
  var PAYAPP_DONE = { 'ready for entry': 1, 'PM approved': 1, 'approved as noted': 1, 'approved and entered': 1, 'revise and resubmit': 1, 'duplicate archived': 1, 'email only': 1, 'handled outside desk': 1, 'no billing this period': 1 };
  var PM_ROLE = /^(project manager|project management team)$/i, RES_SITE = '/sites/Resources';
  /* one subject format per kind, so payables@ can sort them with an Outlook rule ("subject contains Pay App Approved") */
  var subjectFor = function (kind, f, vendor) { return kind + ' - ' + [f.JobNumber, vendor || f.Vendor, f.Subcontract].filter(Boolean).join(' - ') + (f.PayRequest ? ' - Pay App #' + f.PayRequest : ''); };
  var D = function () { return window.BHDesk; };
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var esc = function (s) { return D().esc(s); }, money = function (v) { return v != null && v !== '' && Number(v) < 0 ? '−' + D().money(-Number(v)) : D().money(v); };   // negatives as −$1.00, not $-1.00
  var r2 = function (v) { return Math.round(Number(v || 0) * 100) / 100; };
  var H = { view: (location.hash.match(/^#(prime|commitments|pay|email)\b/) || [])[1] || 'prime', q: null, rows: null, period: null, sel: null, tpl: null, job: null, lines: {}, open: {}, busy: false };

  /* ---------------- Graph ---------------- */
  async function gcall(method, path, body, headers) {
    var t = await D().tokens();
    var h = Object.assign({ Authorization: 'Bearer ' + t.accessToken }, headers || {});
    if (body != null && !(body instanceof Uint8Array) && typeof body !== 'string') { h['Content-Type'] = 'application/json'; body = JSON.stringify(body); }
    var r = await fetch(path.indexOf('http') === 0 ? path : GRAPH + path, { method: method, headers: h, body: body });
    var txt = r.status === 204 ? '' : await r.text(), j = null; try { j = txt ? JSON.parse(txt) : null; } catch (_) { j = txt; }
    return { ok: r.ok, status: r.status, body: j };
  }
  async function gbytes(path) {
    var t = await D().tokens();
    var r = await fetch(GRAPH + path, { headers: { Authorization: 'Bearer ' + t.accessToken } });
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return new Uint8Array(await r.arrayBuffer());
  }
  var encPath = function (p) { return p.split('/').map(encodeURIComponent).join('/'); };
  async function queue() {
    if (H.q) return H.q;
    var s = await gcall('GET', '/sites/' + SP_HOST + ':' + AP_SITE + '?$select=id');
    if (!s.ok) throw new Error('Could not reach the AP Desk SharePoint site (' + s.status + ').');
    var l = await gcall('GET', '/sites/' + s.body.id + '/lists/' + encodeURIComponent(AP_LIST) + '?$select=id');
    if (!l.ok) throw new Error('Could not open the "' + AP_LIST + '" list (' + l.status + ').');
    H.q = { sid: s.body.id, lid: l.body.id }; return H.q;
  }
  /* a commitment CO counts when Procore has it Approved - or, on a job marked "owner slow to approve" (job settings,
     hub/jobs/<job>.json ownerSlow), when it is Pending - Proceeding: BH has paid on a verbal approval (4 Dec 2026) */
  /* change orders count when approved as of the review date (today), not the pay app's period end (Tiffany, 4 Dec 2026):
     BH pays a CO once it is approved. A CO approved after the period end is still flagged, as information. */
  var coAsOf = function () { var t = new Date(); return t.getFullYear() + '-' + ('0' + (t.getMonth() + 1)).slice(-2) + '-' + ('0' + t.getDate()).slice(-2); };
  var pnKey = function (pn) { return String(pn || '').replace(/[^A-Za-z0-9_-]/g, '_'); };
  H.slow = H.slow || {};
  var slowJob = function (pc) { return !!(pc && H.slow[pnKey(pc.project_number)]); };
  var proceeding = function (x) { return /pending_proceeding|^proceeding$/i.test(x.state || x.status || ''); };
  function coOk(x, pc) { var s = x.state || x.status || ''; return (/approved/i.test(s) && !/not/i.test(s)) || (slowJob(pc) && proceeding(x)); }
  async function loadSlow(pn) {
    var k = pnKey(pn); if (!k || H.slow[k] !== undefined) return;
    try { var jb = await readJson(JOB_DIR + k + '.json', {}); H.slow[k] = !!(jb && jb.ownerSlow); } catch (_) { H.slow[k] = false; }
  }
  async function readJson(path, dflt) {
    var Q = await queue(), r = await gcall('GET', '/sites/' + Q.sid + '/drive/root:/' + encPath(path) + ':/content');
    if (r.status === 404) return dflt;
    if (!r.ok) throw new Error('Could not read ' + path + ' (' + r.status + ').');
    return typeof r.body === 'object' && r.body ? r.body : dflt;
  }
  async function writeJson(path, obj) {
    var Q = await queue(), r = await gcall('PUT', '/sites/' + Q.sid + '/drive/root:/' + encPath(path) + ':/content', JSON.stringify(obj, null, 2), { 'Content-Type': 'application/json' });
    if (!r.ok) throw new Error('Could not save ' + path + ' (' + r.status + (r.body && r.body.error ? ': ' + r.body.error.message : '') + ').');
  }
  function b64(bytes) { var s = '', CH = 0x8000; for (var i = 0; i < bytes.length; i += CH) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CH)); return btoa(s); }
  async function sendMail(to, subject, html, attachments, cc) {
    var m = { subject: subject, body: { contentType: 'HTML', content: html }, toRecipients: to.map(function (a) { return { emailAddress: { address: a } }; }) };
    if (cc && cc.length) m.ccRecipients = cc.map(function (a) { return { emailAddress: { address: a } }; });
    if (attachments && attachments.length) m.attachments = attachments.map(function (a) { return { '@odata.type': '#microsoft.graph.fileAttachment', name: a.name, contentType: a.type || 'application/octet-stream', contentBytes: b64(a.bytes) }; });
    var r = await gcall('POST', '/me/sendMail', { message: m, saveToSentItems: true });
    if (!r.ok) throw new Error((r.body && r.body.error && r.body.error.message) || ('HTTP ' + r.status) + (r.status === 403 ? ' (Mail.Send permission not granted yet)' : ''));
  }
  function me() { var a = D().account() || {}; return { email: String(a.username || '').toLowerCase(), name: a.name || a.username || 'PM' }; }

  /* ---------------- dates: due date = the job's Monthly Billing Date, next business day ---------------- */
  var iso = function (d) { return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  var nth = function (y, m, dow, n) { var d = new Date(y, m, 1); while (d.getDay() !== dow) d.setDate(d.getDate() + 1); d.setDate(d.getDate() + 7 * (n - 1)); return d; };
  function holidays(y) {
    var obs = function (d) { if (d.getDay() === 6) d.setDate(d.getDate() - 1); else if (d.getDay() === 0) d.setDate(d.getDate() + 1); return iso(d); };
    var last = new Date(y, 5, 0); while (last.getDay() !== 1) last.setDate(last.getDate() - 1);
    var h = {}; [obs(new Date(y, 0, 1)), iso(last), obs(new Date(y, 6, 4)), iso(nth(y, 8, 1, 1)), iso(nth(y, 10, 4, 4)), obs(new Date(y, 11, 25))].forEach(function (k) { h[k] = 1; });
    return h;
  }
  function nextBusiness(d) { while (d.getDay() === 0 || d.getDay() === 6 || holidays(d.getFullYear())[iso(d)]) d.setDate(d.getDate() + 1); return d; }
  function billingDay() { var T = D().pcTerms(), n = parseInt(String((T && T.billing) || '20'), 10); return n >= 1 && n <= 28 ? n : 20; }
  function leadDays() { var n = Number(H.job && H.job.leadDays); return n >= 1 && n <= 14 ? n : 7; }
  function periodInfo(key) {
    var y = +key.slice(0, 4), m = +key.slice(5, 7), day = billingDay();
    var due = nextBusiness(new Date(y, m - 1, day)), end = new Date(y, m - 1, 0), rem = new Date(due); rem.setDate(rem.getDate() - leadDays());
    while (rem.getDay() === 0 || rem.getDay() === 6 || holidays(rem.getFullYear())[iso(rem)]) rem.setDate(rem.getDate() - 1);   // same rule as the reminder script
    return { key: key, due: due, end: end, rem: rem, moved: due.getDate() !== day, day: day };
  }
  var ord = function (n) { var s = ['th', 'st', 'nd', 'rd'], v = n % 100; return n + (s[(v - 20) % 10] || s[v] || s[0]); };
  var pkey = function (y, m) { return y + '-' + String(m).padStart(2, '0'); };
  function periodKeys() {
    var now = new Date(), y = now.getFullYear(), m = now.getMonth() + 1, today = new Date(y, now.getMonth(), now.getDate());
    if (periodInfo(pkey(y, m)).due < today) { m++; if (m > 12) { m = 1; y++; } }
    var out = []; for (var i = 0; i < 6; i++) { out.push(pkey(y, m)); m--; if (m < 1) { m = 12; y--; } }
    return out;
  }
  var fmtD = function (d, long) { return d.toLocaleDateString('en-US', long ? { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' } : { weekday: 'short', month: 'short', day: 'numeric' }); };
  var monthName = function (key) { return new Date(+key.slice(0, 4), +key.slice(5, 7) - 1, 1).toLocaleDateString('en-US', { month: 'long', year: 'numeric' }); };
  function parseD(v) {
    if (!v) return null; var s = String(v), m;
    if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(+m[3], +m[1] - 1, +m[2]);
    return null;
  }

  /* ---------------- job summary and tab captions ---------------- */
  function summary() {
    var S = D().S, r = S.pcRec, el = $('#hub-sum');
    $('#hub-title').textContent = S.project ? S.project.name : 'Pick a job';
    if (!r || !S.project) { el.hidden = true; $('#hub-kick').textContent = S.project ? String(S.project.project_number || '') : 'PROJECT HUB'; return; }
    var T = D().pcTerms(), val = r.grand_total || r.revised_contract_amount || r.original_contract_amount, owner = r.vendor && (r.vendor.name || r.vendor.company);
    $('#hub-kick').textContent = [S.project.project_number, owner].filter(Boolean).join(' · ').toUpperCase();
    var sc = r.substantial_completion_date ? new Date(r.substantial_completion_date + 'T12:00:00').toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }) : '—';
    var P = periodInfo(periodKeys()[0]);
    el.innerHTML = [['Prime contract', val ? money(val).replace(/\.00$/, '') : '—'], ['Retainage', T.retPct + '% ' + T.retDuration], ['Pay apps due', T.billing + ' monthly'], ['Tax exempt', T.taxExempt ? 'Yes' : 'No'], ['Substantial completion', sc], ['Status', T.verified ? 'Verified' : 'Not verified']]
      .map(function (x, i) { return '<div' + (i === 5 && !T.verified ? ' class="is-bad"' : '') + '><dt>' + esc(x[0]) + '</dt><dd>' + esc(x[1]) + '</dd></div>'; }).join('');
    el.hidden = false;
    $('#t-prime').textContent = T.verified ? 'Prime contract verified' : 'Verify the prime contract';
    $('#t-pay').textContent = monthName(P.key).split(' ')[0] + ' · due ' + fmtD(P.due);
    $('#t-email').textContent = 'Sends ' + fmtD(P.rem);
  }

  /* =====================================================================
     BUYOUT — commitments in Procore, click a row for its cost codes
     ===================================================================== */
  function typeOf(c, ep) {
    if (ep === 'purchase_order_contracts') return 'PO';
    var n = String(c.number || ''), d = n.charAt(0);
    var m = n.match(/^(\d)\d\d/) || n.match(/(\d)\d\d$/); d = m ? m[1] : d;
    return d === '4' ? 'Long Form' : d === '9' ? 'Short Form' : d === '1' ? 'PSA' : 'Subcontract';
  }
  /* commitment number format (Tiffany, 10 Dec 2026: SC-2607-05-001 should have been 2607-05900). The job number then a
     3-digit series: 1xx PSA, 3xx PO, 4xx Long Form, 9xx Short Form (2607-05900). Older job numbers (25AU010, 1234) are
     series-first or series-last (40025AU010). The form comes from the commitments pull (contract_form) when it has it. */
  var SERIES = { PSA: '1', PO: '3', LF: '4', SF: '9' }, SERIES_NAME = { 1: 'PSA', 3: 'PO', 4: 'Long Form', 9: 'Short Form' };
  function formOf(c, ep) {
    if (ep === 'purchase_order_contracts') return 'PO';
    var A = H.apd && H.apd.cm, a = null;
    if (A) Object.keys(A).some(function (k) { if (String(A[k].commitment_id) === String(c.id)) { a = A[k]; return true; } return false; });
    var f = String((a && a.contract_form) || '');
    return /short/i.test(f) ? 'SF' : /professional|psa/i.test(f) ? 'PSA' : /standard|long/i.test(f) ? 'LF' : '';
  }
  function numCheck(c, ep) {
    var pn = String(D().S.project.project_number || '').trim(), n = String(c.number || '').trim(), ser = null;
    if (!pn) return null;
    if (/^\d{4}-\d{2}$/.test(pn)) { if (n.indexOf(pn) === 0 && /^\d{3}$/.test(n.slice(pn.length))) ser = n.slice(pn.length); }
    else if (n.length === pn.length + 3) { if (n.slice(3) === pn && /^\d{3}$/.test(n.slice(0, 3))) ser = n.slice(0, 3); else if (n.indexOf(pn) === 0 && /^\d{3}$/.test(n.slice(pn.length))) ser = n.slice(pn.length); }
    var form = formOf(c, ep), want = form ? SERIES[form] : '';
    var eg = /^\d{4}-\d{2}$/.test(pn) ? pn + (want || '4') + '00' : (want || '4') + '00' + pn;
    if (!ser) return { t: n + ' is not in the BH numbering format. It should be the job number then a 3-digit series' + (want ? ' (' + SERIES_NAME[want] + 's are ' + want + 'xx)' : ': 1xx PSA, 3xx PO, 4xx Long Form, 9xx Short Form') + ', e.g. ' + eg + '. Renumber it in Procore.' };
    if (!/^[1349]/.test(ser)) return { t: 'Series ' + ser + ' is not a BH commitment series (1xx PSA, 3xx PO, 4xx Long Form, 9xx Short Form).' };
    if (want && ser.charAt(0) !== want) return { t: 'Series ' + ser.charAt(0) + 'xx is for ' + SERIES_NAME[ser.charAt(0)] + 's, but this is a ' + SERIES_NAME[want] + ' (' + want + 'xx).' };
    return null;
  }
  /* cost types on a commitment's lines (Tiffany, 10 Dec 2026: 2507-01301 Jobsite Trailer was 01-401.S). POs are O, M or X;
     dumpsters, portable toilets, handwash stations and jobsite trailers are always O. Lines from the commitments pull. */
  var SITE_O = { test: (function (s) { s = String(s || ''); return /dumpster|roll[- ]?off|porta[- ]?(john|let|potty)|portalet|portable toilet|temporary toilet|toilet rental|holding tank|handwash|hand[- ]wash|trailer/i.test(s) && !/partition|accessor|fixture|compartment/i.test(s); }) };   // portable toilets only, not toilet partitions or accessories (11 Dec 2026)
  function typeCheck(c, ep) {
    var A = H.apd && H.apd.cm, a = null; if (!A) return null;
    Object.keys(A).some(function (k) { if (String(A[k].commitment_id) === String(c.id)) { a = A[k]; return true; } return false; });
    if (!a || !(a.codes || []).length) return null;
    /* only Long Forms and Short Forms take S (Tiffany, 10 Dec 2026); PSAs are O; POs are O, M or X */
    var po = ep === 'purchase_order_contracts', form = formOf(c, ep), ser = String(c.number || '').replace(String(D().S.project.project_number || ''), '').match(/^\d/);
    if (!form && ser) form = { 1: 'PSA', 3: 'PO', 4: 'LF', 9: 'SF' }[ser[0]] || '';
    var bad = [];
    a.codes.forEach(function (x) {
      var t = String(x.type || '').toUpperCase(), lbl = x.code + '.' + t;
      if (SITE_O.test((x.name || '') + ' ' + (a.title || '')) && t !== 'O') bad.push(lbl + ' should be ' + x.code + '.O (dumpsters, portable toilets, handwash, holding tanks and trailers are always O)');
      else if (po && 'OMX'.indexOf(t) < 0) bad.push(lbl + ' should be O, M or X on a PO');
      else if (form === 'PSA' && t !== 'O') bad.push(lbl + ' should be ' + x.code + '.O on a PSA');
      else if (t === 'S' && form && form !== 'LF' && form !== 'SF') bad.push(lbl + ': S is only for Long Form and Short Form subcontracts');
    });
    return bad.length ? { t: 'Cost type: ' + bad.join('; ') + '. Fix the line in Procore, and the budget if it is typed the same way.' } : null;
  }
  function buyCheck(c, type) {
    var T = D().pcTerms(), rp = c.retainage_percent == null || c.retainage_percent === '' ? null : Number(c.retainage_percent);
    if (rp == null) return { k: 'mut', t: '—' };
    if ((type === 'PO' || type === 'PSA') && rp > 0) return { k: 'bad', t: 'Retainage ' + rp + '%: ' + type + 's carry none' };
    if ((type === 'Long Form' || type === 'Short Form') && T && rp !== Number(T.retPct)) return { k: 'warn', t: 'Retainage ' + rp + '%; prime contract ' + T.retPct + '%' };
    return { k: 'ok', t: 'Matches' };
  }
  var pcUrl = function (ep, id) { return 'https://app.procore.com/' + encodeURIComponent(D().S.project.id) + '/project/commitments/' + ep + '/' + encodeURIComponent(id); };
  async function renderBuy() {
    var S = D().S, el = $('#buy-list');
    if (!S.project) { el.innerHTML = ''; return; }
    if (!S.pcRec) { el.innerHTML = '<p class="bh-caption">No prime contract loaded for this job.</p>'; return; }
    el.innerHTML = '<p class="bh-caption">Loading commitments from Procore…</p>';
    var pid0 = S.project.id, stale = function () { return !D().S.project || D().S.project.id !== pid0; };   // you switched jobs while this loaded (7 Dec 2026)
    var R = await D().loadRef();
    if (stale() || R.pid !== pid0) return;
    if (!H.sov) { H.sov = {}; await Promise.all((R.woc || []).map(function (c) { return readJson(sovPath(c.number), null).then(function (b) { H.sov[String(c.number).toUpperCase()] = b; }).catch(function () {}); })); }
    if (!H.apd) { try { await apData(); } catch (_) {} }
    if (stale()) return;
    var all = (R.woc || []).map(function (c) { return { c: c, ep: 'work_order_contracts' }; }).concat((R.poc || []).map(function (c) { return { c: c, ep: 'purchase_order_contracts' }; }));
    all.sort(function (a, b) { return String(a.c.number).localeCompare(String(b.c.number)); });
    var total = 0, exec = 0, issues = 0, badNum = 0, badType = 0;
    var rows = all.map(function (x) {
      var c = x.c, type = typeOf(c, x.ep), ck = buyCheck(c, type), nk = numCheck(c, x.ep), tk = typeCheck(c, x.ep), v = Number(c.grand_total || 0), key = x.ep + ':' + c.id, open = !!H.open[key];
      total += v; if (c.executed) exec++; if (nk) badNum++; if (tk) badType++; if (ck.k === 'bad' || ck.k === 'warn') issues++;
      var st = c.status === 'Approved' && c.executed ? ['ok', 'Executed'] : c.status === 'Draft' ? ['mut', 'Draft'] : c.status === 'Approved' ? ['warn', 'Not executed'] : ['warn', c.status || '—'];
      var lines = H.lines[key];
      return '<tr class="hub-buyrow' + (open ? ' is-open' : '') + '" data-key="' + esc(key) + '" tabindex="0" aria-expanded="' + open + '">' +
        '<td><span class="hub-caret" aria-hidden="true">' + (open ? '▾' : '▸') + '</span><a class="hub-pclink" href="' + esc(pcUrl(x.ep, c.id)) + '" target="_blank" rel="noopener" title="Open ' + esc(c.number) + ' in Procore"><b>' + esc(c.number) + '</b> <span aria-hidden="true">↗</span></a>' + (nk ? '<div class="hub-numflag" title="' + esc(nk.t) + '">⚠ ' + esc(nk.t) + '</div>' : '') + (tk ? '<div class="hub-numflag" title="' + esc(tk.t) + '">⚠ ' + esc(tk.t) + '</div>' : '') + '</td><td>' + esc((c.vendor && (c.vendor.company || c.vendor.name)) || '') + '</td><td class="mut">' + esc(c.title || '') + '</td><td>' + esc(type) + '</td>' +
        '<td class="num">' + money(v) + '</td><td><span class="hub-pill ' + st[0] + '">' + esc(st[1]) + '</span></td><td class="hub-ck ' + ck.k + '">' + esc(ck.t) + '</td><td>' + sovChip(x) + '</td></tr>' +
        (open ? '<tr class="hub-lines"><td colspan="8">' + (x.ep === 'work_order_contracts' ? sovPanel(c) : '') + '<a class="hub-pclink small" href="' + esc(pcUrl(x.ep, c.id)) + '" target="_blank" rel="noopener">Open ' + esc(c.number) + ' in Procore ↗</a>' +
          (c.status === 'Draft' ? '<span class="hub-draftacts"><button type="button" class="bh-btn-outline" data-editdraft="' + esc(key) + '">Edit this Draft</button><button type="button" class="bh-btn-outline" data-deldraft="' + esc(key) + '">Delete Draft</button></span><div class="hub-editslot" data-editslot="' + esc(c.id) + '"></div>' : '') + (lines === 'loading' ? '<span class="bh-caption">Loading cost codes…</span>' : lines && lines.error ? '<span class="hub-ck bad">' + esc(lines.error) + '</span>' : linesTable(lines || [])) + '</td></tr>' : '');
    });
    /* 10 Dec 2026 (Thomas Carroll: a commitment changed in Procore still showed its old status, title and vendor here): the list is
       read from Procore when the job opens, so say when, and let the PM read it again. Same calls as opening the job. */
    var asOf = R.at ? new Date(R.at).toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' }) : '';
    el.innerHTML = '<div class="hub-fresh">From Procore' + (asOf ? ' at ' + esc(asOf) : '') + '. Changed something in Procore since then? <button type="button" class="su-link" data-buyrefresh>Refresh from Procore</button></div>' +
      '<div class="hub-kpis small">' + [['Commitments', all.length], ['Committed', money(total).replace(/\.\d\d$/, '')], ['Executed', exec + ' of ' + all.length], ['Prime contract issues', issues]].concat(badNum ? [['Wrong number format', badNum]] : []).concat(badType ? [['Wrong cost type', badType]] : []).map(function (k) { return '<div><span>' + esc(k[0]) + '</span><b>' + esc(String(k[1])) + '</b></div>'; }).join('') + '</div>' +
      '<div class="bh-table-wrap"><table class="bh-table hub-table"><thead><tr><th>Number</th><th>Trade partner</th><th>Scope</th><th>Type</th><th class="num">Value</th><th>Status</th><th>Prime contract check</th><th>SOV breakdown</th></tr></thead><tbody>' + rows.join('') + '</tbody></table></div>';
    $('#t-commitments').textContent = all.length + ' commitments · ' + (all.length - exec) + ' not executed';
    if (D().redraw) D().redraw();   // puts an open Edit this Draft card back under its row
  }
  function linesTable(L) {
    if (!L.length) return '<span class="bh-caption">No line items on this commitment.</span>';
    var tot = 0;
    return '<table class="hub-subtable"><thead><tr><th>Cost code</th><th>Cost type</th><th>Description</th><th class="num">Amount</th></tr></thead><tbody>' + L.map(function (l) {
      var cc = l.cost_code || {}, ty = l.line_item_type || {}, a = Number(l.amount != null ? l.amount : (l.extended_amount || 0)); tot += a;
      return '<tr><td>' + esc((cc.full_code || cc.code || '') + (cc.name ? ' · ' + cc.name : '')) + '</td><td>' + esc(ty.code ? ty.code + ' · ' + ty.name : ty.name || '') + '</td><td>' + esc(l.description || '') + '</td><td class="num">' + money(a) + '</td></tr>';
    }).join('') + '<tr class="tot"><td colspan="3">Total</td><td class="num">' + money(tot) + '</td></tr></tbody></table>' + (L.from ? '<div class="mut small">From the commitments pull, ' + esc(new Date(L.from).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })) + '.</div>' : '');
  }
  async function delDraft(key, btn) {
    var p = key.split(':'), R = D().S.ref || {}, c = ((R.woc || []).concat(R.poc || [])).find(function (x) { return String(x.id) === p[1]; });
    if (!c) return;
    var label = c.number + ' (' + ((c.vendor && (c.vendor.company || c.vendor.name)) || 'no vendor') + ', ' + money(Number(c.grand_total || 0)) + ')';
    btn.disabled = true;
    var done = await D().deleteDraft(p[0], p[1], label);
    btn.disabled = false;
    if (!done) return;
    H.open[key] = false; delete H.lines[key]; D().S.ref = null;
    renderBuy();
  }
  async function toggleBuy(key) {
    H.open[key] = !H.open[key];
    if (H.open[key] && !H.lines[key]) {
      H.lines[key] = 'loading'; renderBuy();
      var p = key.split(':'), pid = D().S.project.id, ref = D().S.ref || {};
      /* cost codes from the shared ap_commitments.json first (no Procore call; 7 Dec 2026: Procore's PO line_items call
         failed on 30025AU010 with its own server error). Only a commitment newer than the pull asks Procore live. */
      var cm = ((ref.woc || []).concat(ref.poc || [])).find(function (c) { return String(c.id) === p[1]; });
      var sh = cm && H.apd && H.apd.cm[String(cm.number || '').trim().toUpperCase()], codes = sh && Array.isArray(sh.codes) ? sh.codes : null;
      if (codes && codes.length) {
        H.lines[key] = codes.map(function (x) { return { cost_code: { full_code: x.code, name: x.name || '' }, line_item_type: { code: '', name: x.type || '' }, description: '', amount: Number(x.amount) || 0 }; });
        H.lines[key].from = H.apd.cmAsOf;
      } else {
        try { var got = await D().pcAll('/rest/v1.0/' + p[0] + '/' + p[1] + '/line_items?project_id=' + pid); H.lines[key] = Array.isArray(got) ? got.filter(function (l) { return l && typeof l === 'object' && !l.error; }) : []; }
        catch (e) { H.lines[key] = { error: 'Could not load the cost codes from Procore (' + e.message + '). They will show here after the next commitments pull.' }; }
      }
    }
    renderBuy();
  }

  /* =====================================================================
     SOV BREAKDOWN (24 Nov 2026): the trade partner splits each Procore commitment line (cost code + type)
     into detail lines on the portal, "remaining to allocate" $0.00 on every line; the PM approves here.
     File: APDesk Documents hub/sov/<subcontract>.json (the portal Worker reads and writes the same file).
     ===================================================================== */
  var sovPath = function (num) { return 'hub/sov/' + String(num || '').trim().toUpperCase().replace(/[^A-Z0-9_-]/g, '_') + '.json'; };
  var sovDom = function (num) { return String(num || '').replace(/[^A-Za-z0-9_-]/g, '_'); };   // safe for element ids (numbers like "06162026 01-510.O")
  var sovKey = function (code, type) { return (String(code || '').trim() || '(no code)') + '|' + String(type || '').trim(); };
  var SOVK = { requested: ['Requested', 'warn'], submitted: ['To review', 'info'], returned: ['Returned', 'bad'], approved: ['Approved', 'ok'] };
  function sovChip(x) {
    if (x.ep !== 'work_order_contracts') return '<span class="mut">—</span>';
    var b = H.sov && H.sov[String(x.c.number).toUpperCase()];
    return b && SOVK[b.status] ? '<span class="hub-pill ' + SOVK[b.status][1] + '">' + SOVK[b.status][0] + '</span>' : '<span class="mut">Not asked</span>';
  }
  /* Procore commitment line items -> one line per cost code + type (same rule as commitment_lines_pull.js) */
  function sovLines(items) {
    var m = {}, order = [];
    (items || []).forEach(function (li) {
      var cc = li.cost_code || {}, ty = li.line_item_type || {}, cd = String(cc.full_code || cc.code || '').trim(), t = String(ty.code || '').trim();
      var mm = cd.match(/^(.+)\.([A-Za-z0-9]{1,3})$/); if (mm && (!t || t.toUpperCase() === mm[2].toUpperCase())) { cd = mm[1]; t = t || mm[2]; }
      var k = sovKey(cd, t);
      if (!m[k]) { m[k] = { key: k, code: cd, type: t, desc: cc.name || li.description || '', amount: 0, n: 0 }; order.push(k); }
      m[k].amount = r2(m[k].amount + Number(li.amount != null ? li.amount : (li.extended_amount || 0))); m[k].n++;
      if (m[k].n === 1 && li.description) m[k].desc = li.description;
      if (m[k].n === 2) m[k].desc = cc.name || m[k].desc;
    });
    return order.map(function (k) { var x = m[k]; delete x.n; return x; }).filter(function (x) { return x.amount; });
  }
  async function liveLines(c) { return sovLines(await D().pcAll('/rest/v1.0/work_order_contracts/' + c.id + '/line_items?project_id=' + D().S.project.id)); }
  function sovTable(b) {
    return '<table class="hub-subtable"><thead><tr><th>Cost code</th><th>Breakdown</th><th class="num">Amount</th></tr></thead><tbody>' + b.lines.map(function (L) {
      var ds = (b.breakdown || {})[L.key] || [];
      return '<tr class="tot"><td>' + esc([L.code, L.type].filter(Boolean).join('.')) + '</td><td>' + esc(L.desc || '') + '</td><td class="num">' + money(L.amount) + '</td></tr>' +
        ds.map(function (d) { return '<tr><td></td><td>' + esc(d.desc) + '</td><td class="num">' + money(d.amount) + '</td></tr>'; }).join('');
    }).join('') + '</tbody></table>';
  }
  function sovPanel(c) {
    var num = String(c.number).toUpperCase(), b = H.sov && H.sov[num], A = H.apd && H.apd.cm[num];
    var to = (b && b.to) || (A && (A.signer_email || A.vendor_primary_email)) || '';
    var ask = function (label) { return '<div class="hub-sovask"><label class="hub-inline">Send to <input type="email" class="bh-input" id="sov-to-' + sovDom(num) + '" value="' + esc(to) + '" placeholder="trade partner email"></label><button class="bh-btn-outline" data-sovask="' + esc(num) + '">' + label + '</button></div>'; };
    var h = '<div class="hub-sov"><div class="hub-eyebrow small">Subcontractor SOV breakdown</div>';
    var log = (b && b.log) || [], last = log[log.length - 1] || {};
    if (!b) h += '<p class="mut small">The trade partner splits each line below into the items they will bill against. Every line must allocate to $0.00 before they can submit.</p>' + ask('Ask for SOV breakdown');
    else if (b.status === 'requested' || b.status === 'returned') h += '<p class="small">' + (b.status === 'returned' ? 'Returned ' : 'Asked ') + esc(String(last.at || b.requestedAt || '').slice(0, 10)) + ' · waiting on ' + esc(b.to || 'the trade partner') + '.</p>' + ask('Send the link again');
    else if (b.status === 'submitted') h += '<p class="small"><b>Submitted ' + esc(String(b.submittedAt || '').slice(0, 10)) + '</b> by ' + esc(b.submittedBy || '') + (last.note ? ' · note: ' + esc(last.note) : '') + '</p>' + sovTable(b) +
      '<label class="hub-note">Note (required to return)<textarea id="sov-note-' + sovDom(num) + '" rows="2"></textarea></label><div class="hub-actions"><button class="bh-btn" data-sovok="' + esc(num) + '">Approve breakdown</button><button class="bh-btn-outline hub-danger" data-sovback="' + esc(num) + '">Return to trade partner</button></div>';
    else if (b.status === 'approved') h += '<p class="small"><b>Approved</b> ' + esc(String(b.approvedAt || '').slice(0, 10)) + ' by ' + esc(b.approvedBy || '') + '. Pay apps bill against these lines.</p>' + sovTable(b) + ask('Ask for a new breakdown');
    return h + '</div>';
  }
  async function sovLink(num) {
    var t = await D().tokens();
    var r = await fetch(PORTAL + '/api/link', { method: 'POST', headers: { Authorization: 'Bearer ' + t.accessToken, 'Content-Type': 'application/json' }, body: JSON.stringify({ kind: 'sov', number: num }) });
    var j = await r.json().catch(function () { return {}; }); if (!r.ok || !j.link) throw new Error(j.error || ('HTTP ' + r.status)); return j;
  }
  function sovMail(b, lk, kind, note) {
    var btn = '<p><a href="' + esc(lk.link) + '" style="display:inline-block;background:#211e1e;color:#ffffff;padding:10px 18px;text-decoration:none;font-weight:700">' + (kind === 'returned' ? 'Fix my schedule of values' : 'Break down my schedule of values') + '</a></p>';
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#211e1e">' +
      (kind === 'returned' ? '<p>Your schedule of values breakdown for subcontract ' + esc(b.number) + ' on ' + esc(b.project_number) + ' ' + esc(b.project) + ' needs a change before it can be approved:</p><p><b>' + esc(note) + '</b></p>'
        : '<p>Please break down the schedule of values for subcontract <b>' + esc(b.number) + '</b>' + (b.title ? ' (' + esc(b.title) + ')' : '') + ' on ' + esc(b.project_number) + ' ' + esc(b.project) + ', ' + money(b.total) + '.</p><p>Split each line into the items you will bill against each month. Each line must add up exactly: the page shows what is left to allocate and lets you submit once every line reads $0.00. Your monthly pay applications will use these lines.</p>') +
      btn + '<p style="font-size:12px;color:#6b6b6b">Private link for your company, works until ' + esc(new Date(lk.until + 'T12:00:00').toLocaleDateString('en-US', { month: 'long', day: 'numeric' })) + '. Please don\'t forward it outside your company.</p>' +
      '<p>Questions? Reply to this email or contact ' + esc(me().name) + ' at ' + esc(me().email) + '.</p><p>Thank you,<br>Bailey-Harris Construction</p></div>';
  }
  /* ask (also called by the commitment creator right after it creates a subcontract) */
  async function sovAsk(c, to, opts) {
    opts = opts || {};
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(to || ''))) throw new Error('Enter the trade partner\'s email.');
    var num = String(c.number).toUpperCase(), old = (H.sov && H.sov[num]) || await readJson(sovPath(num), null), m = me(), now = new Date().toISOString();
    var resend = old && (old.status === 'requested' || old.status === 'returned');
    var lines = resend ? old.lines : (opts.lines || await liveLines(c));   // one Procore read, only for a new request
    if (!lines.length) throw new Error(c.number + ' has no line items in Procore yet.');
    var b = resend ? old : { number: c.number, title: c.title || '', vendor: (c.vendor && (c.vendor.company || c.vendor.name)) || '', vendor_id: c.vendor && c.vendor.id, procore_id: c.id,
      project_number: D().S.project.project_number || '', project: D().S.project.name || '', total: r2(lines.reduce(function (t, L) { return t + L.amount; }, 0)), lines: lines,
      status: 'requested', breakdown: {}, requestedAt: now, log: (old && old.log) || [] };
    b.to = to; b.requestedBy = m.email; b.requestedByName = m.name;
    if (!resend && old && old.status === 'approved') b.log.push({ s: 'superseded', at: now, by: m.name + ' <' + m.email + '>', note: 'Replaced by a new request; the earlier approved breakdown is kept in this history.', previous: { lines: old.lines, breakdown: old.breakdown, approvedAt: old.approvedAt } });
    b.log.push({ s: resend ? 'link sent again' : 'requested', at: now, by: m.name + ' <' + m.email + '>', note: 'Sent to ' + to + (opts.fromCreator ? ' by the commitment creator' : '') });
    var lk = await sovLink(num);
    await writeJson(sovPath(num), b); if (H.sov) H.sov[num] = b;
    await sendMail([to], 'SOV Breakdown Requested - ' + b.project_number + ' - ' + b.vendor + ' - ' + b.number, sovMail(b, lk, 'requested'), [], [m.email]);
    return b;
  }
  async function sovAction(kind, num) {
    var c = subs().concat(D().S.ref.woc || []).find(function (x) { return String(x.number).toUpperCase() === num; }), b = H.sov[num], m = me(), now = new Date().toISOString();
    try {
      if (kind === 'ask') { D().msg('Sending…'); var bb = await sovAsk(c, (document.getElementById('sov-to-' + sovDom(num)) || {}).value); D().msg('Asked ' + bb.to + ' for the SOV breakdown on ' + num + '.'); }
      else if (kind === 'ok') {
        D().msg('Checking the commitment in Procore…');
        var live = await liveLines(c), diff = [];
        b.lines.forEach(function (L) { var x = live.find(function (y) { return y.key === L.key; }); if (!x || Math.abs(x.amount - L.amount) > 0.004) diff.push([L.code, L.type].filter(Boolean).join('.') + ' was ' + money(L.amount) + ', now ' + (x ? money(x.amount) : 'removed')); });
        live.forEach(function (x) { if (!b.lines.some(function (L) { return L.key === x.key; })) diff.push([x.code, x.type].filter(Boolean).join('.') + ' added (' + money(x.amount) + ')'); });
        if (diff.length) { D().msg('Not approved: the commitment changed in Procore since the breakdown was asked for (' + diff.join('; ') + '). Ask for a new breakdown.', true); return; }
        b.status = 'approved'; b.approvedAt = now; b.approvedBy = m.name + ' <' + m.email + '>'; b.log.push({ s: 'approved', at: now, by: b.approvedBy, note: 'Checked against the Procore commitment lines.' });
        await writeJson(sovPath(num), b); D().msg('Breakdown approved for ' + num + '. Pay apps will bill against these lines.');
      } else if (kind === 'back') {
        var note = String((document.getElementById('sov-note-' + sovDom(num)) || {}).value || '').trim(); if (!note) { D().msg('Add a note first: it goes to the trade partner.', true); return; }
        b.status = 'returned'; b.log.push({ s: 'returned', at: now, by: m.name + ' <' + m.email + '>', note: note });
        var lk = await sovLink(num); await writeJson(sovPath(num), b);
        await sendMail([b.to], 'SOV Breakdown Returned - ' + b.project_number + ' - ' + b.vendor + ' - ' + b.number, sovMail(b, lk, 'returned', note), [], [m.email]);
        D().msg('Returned to ' + b.to + ' with your note and a new link.');
      }
    } catch (e) { D().msg(e.message, true); }
    renderBuy().catch(function (e) { D().msg(e.message, true); });
  }

  /* =====================================================================
     PAY APPS
     ===================================================================== */
  function subs() {
    var R = D().S.ref || {};
    return (R.woc || []).filter(function (c) { return c.status === 'Approved' && c.executed; }).sort(function (a, b) { return String(a.number).localeCompare(String(b.number)); });
  }
  async function loadRows() {
    var Q = await queue(), pn = String(D().S.project.project_number || '').trim(), out = [], pref = { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' };
    var base = '/sites/' + Q.sid + '/lists/' + Q.lid + '/items?$expand=fields&$top=500';
    var url = base + '&$filter=' + encodeURIComponent("fields/JobNumber eq '" + pn.replace(/'/g, "''") + "'");
    var first = await gcall('GET', url, null, pref);
    if (!first.ok) { url = base; first = null; }
    for (var p = 0; url && p < 40; p++) {
      var r = first || await gcall('GET', url, null, pref); first = null;
      if (!r.ok) throw new Error('Could not read the pay app list (' + r.status + ').');
      (r.body.value || []).forEach(function (it) { out.push({ id: it.id, f: it.fields || {} }); });
      url = r.body['@odata.nextLink'] || null;
    }
    var set = {}; subs().forEach(function (c) { set[String(c.number).toUpperCase()] = 1; });
    return out.filter(function (x) { return set[String(x.f.Subcontract || '').toUpperCase()] && x.f.DocType !== 'message' && x.f.DocType !== 'invoice'; });
  }
  function rowsOf(sub) { return (H.rows || []).filter(function (r) { return String(r.f.Subcontract || '').toUpperCase() === String(sub).toUpperCase(); }); }
  function answerFor(sub, P) {
    var same = function (a, b) { return a && b && a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate(); };
    var inP = rowsOf(sub).filter(function (r) { return r.f.BillingPeriod === P.key || (!r.f.BillingPeriod && same(parseD(r.f.PeriodEnding), P.end)); });
    inP.sort(function (a, b) { return String(b.f.ReceivedAt || b.f.Created || '').localeCompare(String(a.f.ReceivedAt || a.f.Created || '')); });
    return inP[0] || null;
  }
  function kindOf(row) {
    if (!row) return 'waiting';
    if (row.f.DocType === 'no billing') return 'nobill';
    if (APPROVED[row.f.Status]) return 'approved';
    if (row.f.Status === 'revise and resubmit') return 'returned';
    return 'submitted';
  }
  var KIND = { submitted: ['Submitted', 'info'], approved: ['Approved', 'ok'], returned: ['Returned', 'bad'], nobill: ['No billing', 'mut'], waiting: ['Waiting', 'warn'] };
  function parseLog(row) { try { var l = JSON.parse(row.f.StatusLog || '[]'); return Array.isArray(l) ? l : []; } catch (_) { return []; } }
  function checks(row, c) {
    var f = row.f, T = D().pcTerms(), out = [];
    var ok = function (t) { out.push({ k: 'ok', t: t }); }, warn = function (t) { out.push({ k: 'warn', t: t }); }, bad = function (t) { out.push({ k: 'bad', t: t }); };
    var adj = Number(f.AdjustedContract || 0), ctd = Number(f.CompletedToDate || 0), ret = Number(f.RetainageHeld || 0), prev = Number(f.PreviousPayments || 0), due = Number(f.BalanceDue || 0), pv = Number(c.grand_total || 0);
    if (!adj && !ctd) { warn('No Attachment G figures on this row (an emailed pay app not keyed yet). Open the PDF to review.'); return out; }
    if (pv && Math.abs(adj - pv) > 1) warn('Adjusted contract ' + money(adj) + '; Procore shows ' + money(pv) + '. Check change orders.'); else if (pv) ok('Contract matches Procore: ' + money(pv) + '.');
    if (ctd > adj + 1) bad('Completed to date ' + money(ctd) + ' is more than the adjusted contract ' + money(adj) + '.');
    var pct = c.retainage_percent != null && c.retainage_percent !== '' ? Number(c.retainage_percent) : T.retPct;
    var exp = r2(ctd * pct / 100); if (/50/.test(T.retDuration)) exp = Math.min(exp, r2(adj * 0.5 * pct / 100));
    if (Math.abs(ret - exp) > 1) bad('Retainage ' + money(ret) + '; expected ' + money(exp) + ' (' + pct + '% ' + T.retDuration + ').'); else ok('Retainage matches: ' + pct + '% ' + T.retDuration + '.');
    var calc = r2(ctd - ret - prev); if (Math.abs(calc - due) > 1) bad('Due ' + money(due) + ' does not add up: ' + money(ctd) + ' − ' + money(ret) + ' − ' + money(prev) + ' = ' + money(calc) + '.'); else ok('Attachment G figures add up.');
    var last = rowsOf(f.Subcontract).filter(function (r) { return r.id !== row.id && APPROVED[r.f.Status] && r.f.DocType !== 'no billing' && Number(r.f.PayRequest || 0) < Number(f.PayRequest || 1e9); })
      .sort(function (a, b) { return Number(b.f.PayRequest || 0) - Number(a.f.PayRequest || 0); })[0];
    if (last) { var lp = r2(Number(last.f.CompletedToDate || 0) - Number(last.f.RetainageHeld || 0)); if (Math.abs(lp - prev) > 1) warn('Previous approved applications ' + money(prev) + '; approved pay app #' + last.f.PayRequest + ' earned ' + money(lp) + '.'); else ok('Previous approved applications match pay app #' + last.f.PayRequest + '.'); }
    else if (H.apd && H.apd.ce[String(f.Subcontract || '').trim().toUpperCase()]) { var Kp = compare(row); if (Kp.ce && Math.abs(Kp.ce.prev - prev) <= 1) ok('Previous approved applications match CE: ' + money(Kp.ce.prev) + (Kp.ce.lastPr ? ' through ' + Kp.ce.lastPr : '') + '.'); }
    else warn('No earlier approved pay app on file to check previous payments against.');
    var K = H.apd ? compare(row) : null;
    if (K && K.disc) { if (/2% early-payment discount/i.test(f.StatusLog || '') || f.MatchBasis !== 'portal') ok('2% discount applies (' + K.discFrom + '): ' + money(K.disc) + ' off, net ' + money(K.net) + '.'); else warn('The subcontract has the 2% discount but the portal did not take it: ' + money(K.disc) + ' off, net ' + money(K.net) + '. Check the Attachment G.'); }
    else if (/2% early-payment discount/i.test(f.StatusLog || '')) warn('The portal took a 2% discount, but neither Procore nor CE shows one on this subcontract now.');
    if (K && K.ce && Math.abs(K.ce.prev - prev) > 1 && !last) warn('Previous approved applications ' + money(prev) + '; CE has ' + money(K.ce.prev) + '.');
    if (f.ParseNote) warn(f.ParseNote);
    return out;
  }
  async function loadPay(force) {
    var S = D().S, el = $('#pay-list');
    if (!S.project) { el.innerHTML = ''; return; }
    var sel = $('#pay-period'), keys = periodKeys();
    if (!H.period || keys.indexOf(H.period) < 0) H.period = keys[0];
    sel.innerHTML = keys.map(function (k) { var P = periodInfo(k); return '<option value="' + k + '"' + (k === H.period ? ' selected' : '') + '>' + monthName(k) + ' · work through ' + P.end.toLocaleDateString('en-US', { month: 'short', day: 'numeric' }) + '</option>'; }).join('');
    el.innerHTML = '<p class="bh-caption">Loading pay apps…</p>';
    try {
      await D().loadRef();
      if (!H.job) H.job = await readJson(JOB_DIR + jobKey() + '.json', { leadDays: 7, note: '' });
      if (force || !H.rows) H.rows = await loadRows();
      if (!H.apd) { try { await apData(); } catch (e) { H.apdErr = e.message; } }
    } catch (e) { el.innerHTML = '<div class="cd-msg is-bad">' + esc(e.message) + ' The Project Hub needs read and write access to the AP Desk site (the same grant the AP desk uses).</div>'; return; }
    applyPending();
    if (H.period) { var ps = $('#pay-period'); if (ps) ps.value = H.period; }
    renderPay();
  }
  var jobKey = function () { return String(D().S.project.project_number || D().S.project.id).replace(/[^A-Za-z0-9_-]/g, '_'); };
  function renderPay() {
    var P = periodInfo(H.period), list = subs(), counts = { submitted: 0, approved: 0, returned: 0, nobill: 0, waiting: 0 };
    $('#pay-when').innerHTML = 'Due <b>' + esc(fmtD(P.due)) + '</b>' + (P.moved ? ' <span class="mut">(the ' + ord(P.day) + ' is not a business day)</span>' : '') +
      ' · reminder <b>' + esc(fmtD(P.rem)) + '</b> <span class="mut">(' + leadDays() + ' days before)</span> · work through <b>' + esc(P.end.toLocaleDateString('en-US', { month: 'long', day: 'numeric' })) + '</b>';
    var rows = list.map(function (c) {
      var a = answerFor(c.number, P), k = kindOf(a); counts[k]++;
      var ck = a && k !== 'nobill' ? checks(a, c) : [], nb = ck.filter(function (x) { return x.k === 'bad'; }).length, nw = ck.filter(function (x) { return x.k === 'warn'; }).length;
      var ckText = k === 'waiting' ? 'No answer yet' : k === 'nobill' ? 'No billing this period' : nb ? nb + ' to fix' : nw ? nw + ' to check' : 'All checks pass';
      var ckK = k === 'waiting' ? 'warn' : k === 'nobill' ? 'mut' : nb ? 'bad' : nw ? 'warn' : 'ok';
      return '<tr' + (H.sel && a && H.sel.id === a.id ? ' class="is-sel"' : '') + '><td><b>' + esc((c.vendor && (c.vendor.company || c.vendor.name)) || '') + '</b><div class="mut">' + esc(c.number) + ' · ' + esc(c.title || '') + '</div></td>' +
        '<td class="num">' + money(c.grand_total) + '</td><td class="num"><b>' + (a && a.f.BalanceDue != null && k !== 'nobill' ? money(a.f.BalanceDue) : '—') + '</b></td>' +
        '<td><span class="hub-pill ' + KIND[k][1] + '">' + KIND[k][0] + '</span>' + (a && a.f.PayRequest ? '<div class="mut">Pay app ' + esc(a.f.PayRequest) + '</div>' : '') + '</td><td class="hub-ck ' + ckK + '">' + esc(ckText) + '</td>' +
        '<td class="num">' + (a && k !== 'nobill' ? '<button class="bh-btn-outline" data-review="' + esc(a.id) + '" data-sub="' + esc(c.number) + '">Review</button>' : '') + '</td></tr>';
    });
    $('#pay-kpis').innerHTML = [['Subcontracts', list.length, ''], ['Submitted', counts.submitted, 'info'], ['No billing', counts.nobill, 'mut'], ['Waiting', counts.waiting, 'warn'], ['Approved', counts.approved, 'ok'], ['Returned', counts.returned, 'bad']]
      .map(function (k) { return '<div class="' + k[2] + '"><span>' + k[0] + '</span><b>' + k[1] + '</b></div>'; }).join('');
    $('#pay-list').innerHTML = list.length ? '<div class="bh-table-wrap"><table class="bh-table hub-table"><thead><tr><th>Trade partner</th><th class="num">Contract</th><th class="num">Due this period</th><th>Answer</th><th>Checks</th><th><span class="vh">Action</span></th></tr></thead><tbody>' + rows.join('') + '</tbody></table></div>'
      : '<p class="bh-caption">No approved, executed subcontracts on this job.</p>';
    renderReview();
  }
  async function fileItem(path) { var Q = await queue(); return gcall('GET', '/sites/' + Q.sid + '/drive/root:/' + encodeURI(path) + '?$select=webUrl,size,name'); }
  function filesOf(row) {
    var out = []; if (row.f.PdfPath) out.push({ name: String(row.f.PdfPath).split('/').pop(), path: row.f.PdfPath, main: true });
    parseLog(row).forEach(function (e) { (e.files || []).forEach(function (x) { if (x.path && !out.some(function (o) { return o.path === x.path; })) out.push({ name: x.name || x.path.split('/').pop(), path: x.path }); }); });
    return out;
  }
  /* PM review opens in the same window as "Upload pay app for sub" (1 Dec 2026): portal pay apps from their saved figures and
     schedule of values, emailed ones by reading their Attachment G PDF; the review actions sit at the bottom. */
  function reviewFoot(row) {
    var c = subs().find(function (x) { return String(x.number).toUpperCase() === String(row.f.Subcontract).toUpperCase(); }) || {};
    var k = kindOf(row), ck = checks(row, c), log = parseLog(row), files = filesOf(row);
    return '<h3 class="pp-sec">PM review <span>· ' + esc(KIND[k][0].toLowerCase()) + (row.f.ReceivedAt ? ' ' + esc(new Date(row.f.ReceivedAt).toLocaleDateString('en-US')) : '') + '</span></h3>' +
      '<div class="hub-eyebrow small">Checked against the commitment and prime contract</div><ul class="hub-checks">' + ck.map(function (x) { return '<li class="' + x.k + '">' + esc(x.t) + '</li>'; }).join('') + '</ul>' +
      '<div class="hub-files">' + (files.length ? files.map(function (x, i) { return '<button class="hub-link" data-file="' + i + '">' + esc(x.main ? 'Attachment G · ' + x.name : x.name) + '</button>'; }).join('') : '<span class="mut">No files on this row.</span>') + '</div>' +
      '<details class="hub-hist"><summary>Approval history (' + log.length + ')</summary><ol>' + log.map(function (e) { return '<li><b>' + esc(e.s || '') + '</b> · ' + esc(e.at ? new Date(e.at).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : '') + ' · ' + esc(e.by || '') + (e.note ? '<div class="mut">' + esc(e.note) + '</div>' : '') + '</li>'; }).join('') + '</ol></details>' +
      (k === 'submitted' ? '<label class="hub-note">Note (required to approve as noted or return)<textarea id="rv-note" rows="3"></textarea></label>' +
        '<div class="hub-actions"><button class="bh-btn" data-decide="approve">Approve and email payables@</button><button class="bh-btn-outline" data-decide="noted">Approve as noted</button><button class="bh-btn-outline hub-danger" data-decide="return">Return to the trade partner</button></div>'
        : k === 'approved' ? '<div class="hub-actions"><button class="bh-btn-outline" data-decide="resend">Email payables@ again</button></div>' : '') +
      '<p class="mut small">Approving emails payables@ with the figures, the Attachment G and backup, and this approval history. Drew enters it in ComputerEase as he does today.</p>';
  }
  function figuresOf(row) {
    var f = row.f, sv = null; try { sv = JSON.parse(f.SOVLines || 'null'); } catch (_) {}
    var sov = Array.isArray(sv) ? sv.map(function (l, i) { return { item: l.item || i + 1, desc: l.desc || l.k || '', scheduled: Number(l.scheduled) || 0, previous: Number(l.prev) || 0, thisPeriod: Number(l.this) || 0, stored: Number(l.stored) || 0, toDate: Number(l.toDate != null ? l.toDate : (Number(l.prev) || 0) + (Number(l.this) || 0) + (Number(l.stored) || 0)) || 0, pct: l.pct }; }) : [];
    var ctd = nn(f.CompletedToDate), ret = nn(f.RetainageHeld), st = sov.length ? r2(sov.reduce(function (t, l) { return t + l.stored; }, 0)) : null;
    return BHPayRead.fromFigures({ original: nn(f.OriginalContract), changeOrders: nn(f.ChangeOrders), adjusted: nn(f.AdjustedContract), completedToDate: ctd, retainage: ret, previous: nn(f.PreviousPayments), balanceDue: nn(f.BalanceDue),
      stored: st, workInPlace: st != null && ctd != null ? r2(ctd - st) : null, totalLessRet: ctd != null && ret != null ? r2(ctd - ret) : null }, sov,
      { subcontract: f.Subcontract, payRequest: f.PayRequest, periodEnding: String(f.PeriodEnding || '').slice(0, 10), from: f.Vendor });
  }
  async function renderReview() {
    var row = H.sel, side = $('#pay-review'); if (side) side.hidden = true;
    var el = $('#pay-check'); if (!el) return;
    if (!row) { if (H.check && H.check.row) { H.check = null; el.hidden = true; el.innerHTML = ''; } return; }
    var files = filesOf(row), main = files.find(function (x) { return x.main; });
    H.rcache = H.rcache || {};
    var key = row.id + '|' + (row.f.Modified || row.f.Status || '');
    if (!H.rcache[key]) {
      el.hidden = false; el.innerHTML = '<div class="pp-win"><div class="pp-bar"><div class="pp-brand"><span class="pp-sq"></span>BAILEY-HARRIS CONSTRUCTION</div><div class="pp-acts"><button class="pp-btn" data-closechk>Close ✕</button></div></div><div class="pp-body"><div class="pp-card"><p>Opening ' + esc(row.f.Vendor || row.f.Subcontract || 'the pay app') + '…</p></div></div></div>';
      var R = null;
      try {
        if (row.f.SOVLines || !main || !/\.pdf$/i.test(main.name)) R = figuresOf(row);
        else {
          var Q = await queue(); var bytes = await gbytes('/sites/' + Q.sid + '/drive/root:/' + encodeURI(main.path) + ':/content');
          pdfjsLib.GlobalWorkerOptions.workerSrc = '/contracts/pdf.worker.min.js';
          R = BHPayRead.parse(await BHPayRead.lines(pdfjsLib, new Uint8Array(bytes)));
          if (!R.text || R.cover.completedToDate == null) { var fr = figuresOf(row); fr.notes = (R.notes || []).concat(['The PDF could not be read, so the figures keyed on the row are shown.']); R = fr; }
          if (row.f.Subcontract) R.subcontract = row.f.Subcontract;
        }
        await apData().catch(function () {});
      } catch (err) { R = figuresOf(row); R.notes.push('Could not read the Attachment G (' + err.message + '); showing the figures keyed on the row.'); }
      H.rcache[key] = R;
    }
    var pcR = H.apd && H.apd.cm[String(row.f.Subcontract || '').trim().toUpperCase()]; if (pcR) await loadSlow(pcR.project_number);
    if (H.sel !== row) return;
    H.check = { file: main ? main.name : 'Pay app ' + (row.f.PayRequest || ''), R: H.rcache[key], row: row };
    renderCheck(); el._files = files;
  }
  async function openFile(x) {
    try { var Q = await queue(); var bytes = await gbytes('/sites/' + Q.sid + '/drive/root:/' + encodeURI(x.path) + ':/content');
      var type = /\.pdf$/i.test(x.name) ? 'application/pdf' : /\.png$/i.test(x.name) ? 'image/png' : /\.jpe?g$/i.test(x.name) ? 'image/jpeg' : 'application/octet-stream';
      window.open(URL.createObjectURL(new Blob([bytes], { type: type })), '_blank'); }
    catch (e) { D().msg('Could not open ' + x.name + ': ' + e.message, true); }
  }
  async function packet(row) {   // attachments up to the mail size limit, links for the rest
    var atts = [], links = [], size = 0;
    for (var i = 0, fs = filesOf(row); i < fs.length; i++) {
      var x = fs[i], it = await fileItem(x.path);
      var sz = it.ok ? Number(it.body.size || 0) : 0;
      if (it.ok && size + sz <= MAIL_ATTACH_MAX) {
        try { var Q = await queue(); var bytes = await gbytes('/sites/' + Q.sid + '/drive/root:/' + encodeURI(x.path) + ':/content'); atts.push({ name: x.name, bytes: bytes, type: /\.pdf$/i.test(x.name) ? 'application/pdf' : undefined }); size += bytes.length; continue; } catch (_) {}
      }
      links.push({ name: x.name, url: it.ok ? it.body.webUrl : '' });
    }
    return { atts: atts, links: links };
  }
  function payablesHtml(row, c, decision, note) {
    var f = row.f, P = periodInfo(H.period), log = parseLog(row), ck = checks(row, c), pj = D().S.project;
    var tr = function (l, v) { return '<tr><td style="padding:3px 16px 3px 0;color:#484b4d">' + esc(l) + '</td><td style="padding:3px 0;text-align:right">' + (v == null || v === '' ? '—' : money(v)) + '</td></tr>'; };
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#211e1e">' +
      '<p><b>' + esc(decision) + '</b> by ' + esc(me().name) + ' in the Project Hub. Ready to enter in ComputerEase.</p>' + (note ? '<p><b>PM note:</b> ' + esc(note) + '</p>' : '') +
      '<table style="border-collapse:collapse;font-size:14px">' + [['Job', (pj.project_number || '') + ' ' + pj.name], ['Trade partner', f.Vendor || (c.vendor && (c.vendor.company || c.vendor.name))], ['Subcontract', f.Subcontract], ['Pay app', f.PayRequest], ['Billing period', monthName(P.key) + ' (work through ' + P.end.toLocaleDateString('en-US') + ')'], ['AP list item', 'AP-' + row.id]]
        .map(function (x) { return '<tr><td style="padding:3px 16px 3px 0;color:#484b4d">' + esc(x[0]) + '</td><td>' + esc(x[1] || '—') + '</td></tr>'; }).join('') + '</table><br>' +
      compareTable(row, compare(row), true) +
      '<p><b>Checks</b></p><ul>' + ck.map(function (x) { return '<li>' + (x.k === 'ok' ? '' : x.k === 'bad' ? '<b>Issue:</b> ' : '<b>Check:</b> ') + esc(x.t) + '</li>'; }).join('') + '</ul>' +
      '<p><b>Approval history</b></p><ol>' + log.map(function (e) { return '<li>' + esc(e.s || '') + ' · ' + esc(e.at ? new Date(e.at).toLocaleString('en-US') : '') + ' · ' + esc(e.by || '') + (e.note ? '<br><span style="color:#484b4d">' + esc(e.note) + '</span>' : '') + '</li>'; }).join('') + '</ol></div>';
  }
  async function emailPayables(row, c, decision, note) {
    var pk = await packet(row);
    var html = payablesHtml(row, c, decision, note) + (pk.links.length ? '<p>Files too large to attach (open in SharePoint):</p><ul>' + pk.links.map(function (l) { return '<li>' + (l.url ? '<a href="' + esc(l.url) + '">' + esc(l.name) + '</a>' : esc(l.name) + ' (not found)') + '</li>'; }).join('') + '</ul>' : '');
    var subj = subjectFor('Pay App Approved', row.f, row.f.Vendor || (c.vendor && (c.vendor.company || c.vendor.name)) || '') + (/noted/i.test(decision) ? ' (as noted)' : '');
    await sendMail([PAYABLES], subj, html, pk.atts);
  }
  async function decide(kind) {
    if (H.busy) return;
    var row = H.sel, note = ($('#rv-note') || {}).value || ''; note = note.trim();
    var c = subs().find(function (x) { return String(x.number).toUpperCase() === String(row.f.Subcontract).toUpperCase(); }) || {};
    if ((kind === 'noted' || kind === 'return') && !note) { D().msg('Add a note first: it goes to ' + (kind === 'return' ? 'the trade partner' : 'payables@') + ' with the decision.', true); return; }
    var bad = checks(row, c).filter(function (x) { return x.k === 'bad'; });
    if (kind === 'approve' && bad.length && !confirm('This pay app has ' + bad.length + ' issue(s):\n\n' + bad.map(function (x) { return '• ' + x.t; }).join('\n') + '\n\nApprove anyway? Consider "Approve as noted" with a note instead.')) return;
    H.busy = true; D().msg('Saving…');
    try {
      var Q = await queue(), now = new Date().toISOString(), m = me();
      if (kind !== 'resend') {
        var st = kind === 'approve' ? 'PM approved' : kind === 'noted' ? 'approved as noted' : 'revise and resubmit';
        var log = parseLog(row);
        log.push({ s: st, at: now, by: m.name + ' <' + m.email + '>', note: (kind === 'approve' ? 'Approved in the Project Hub.' : kind === 'noted' ? 'Approved as noted in the Project Hub: ' + note : 'Returned to the trade partner from the Project Hub: ' + note) + (kind !== 'return' ? ' Emailed to ' + PAYABLES + '.' : '') + (kind === 'approve' && note ? ' Note: ' + note : '') });
        var fields = { Status: st, StatusLog: JSON.stringify(log) };
        if (kind !== 'return') { fields.ApprovedBy = m.email; fields.ApprovedAt = now; }
        else fields.AssignedApprover = m.email;   // the portal sends the resubmission straight back to this PM
        var r = await gcall('PATCH', '/sites/' + Q.sid + '/lists/' + Q.lid + '/items/' + encodeURIComponent(row.id) + '/fields', fields);
        if (!r.ok) throw new Error('Could not save the decision (' + r.status + (r.body && r.body.error ? ': ' + r.body.error.message : '') + ').');
        Object.assign(row.f, fields);
      }
      if (kind === 'return') {
        var to = (parseLog(row).map(function (e) { var x = String(e.by || '').match(/<([^>]+@[^>]+)>/); return x && x[1]; }).find(Boolean)) || '';
        if (to && !/baileyharris\.com$/i.test(to)) {
          var lk = null; try { lk = await portalLink(c, row.f.BillingPeriod); } catch (e) { console.warn('portal link', e); }
          var btn = lk ? '<p><a href="' + esc(lk.link) + '" style="display:inline-block;background:#211e1e;color:#ffffff;padding:10px 18px;text-decoration:none;font-weight:700">Open my pay apps</a></p><p style="font-size:12px;color:#6b6b6b">This private link shows every Bailey-Harris pay app you have due this period and works until ' + esc(new Date(lk.until + 'T12:00:00').toLocaleDateString('en-US', { month: 'long', day: 'numeric' })) + '. Please don\'t forward it outside your company.</p>'
            : '<p>Please resubmit it with the link from your last pay app reminder email.</p>';
          try { await sendMail([to], subjectFor('Pay App Returned', row.f, ''), '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#211e1e"><p>Your pay application for subcontract ' + esc(row.f.Subcontract) + (row.f.PayRequest ? ' (Pay App #' + esc(row.f.PayRequest) + ')' : '') + ' on ' + esc(row.f.JobNumber || '') + ' needs a correction before it can be paid:</p><p><b>' + esc(note) + '</b></p>' + btn + '<p>Questions? Reply to this email or contact ' + esc(m.name) + ' at ' + esc(m.email) + '.</p><p>Thank you,<br>Bailey-Harris Construction</p></div>', [], [m.email]);
            D().msg('Returned. ' + to + ' was emailed the note' + (lk ? ' and a new portal link.' : ', but a new portal link could not be made (pay.baileyharris.com not reachable), so they were told to use their last reminder link.'), !lk); }
          catch (e) { D().msg('Returned and saved, but the email to ' + to + ' failed: ' + e.message, true); }
        } else D().msg('Returned and saved. No trade partner email on this pay app: send them the note yourself.', true);
      } else {
        try { await emailPayables(row, c, kind === 'noted' ? 'Approved as noted' : 'Approved', note); D().msg('Approved and emailed to payables@.'); }
        catch (e) { D().msg('Approved and saved, but the email to payables@ failed: ' + e.message + '. Use "Email payables@ again".', true); }
      }
      renderPay();
      if (H.mine) { H.mine = H.mine.filter(function (x) { return String(x.id) !== String(row.id); }); renderMine(); }
    } catch (e) { D().msg(e.message, true); }
    finally { H.busy = false; }
  }

  /* =====================================================================
     REMINDER EMAIL — company template + this job's settings
     ===================================================================== */
  /* the email itself is built by reminder-email.js (window.BHReminder), the same file the reminder script uses */
  var R = function () { return window.BHReminder; };
  var DEFAULT_TPL = window.BHReminder ? window.BHReminder.DEFAULT_TPL : { subject: '', body: '' };
  var FIELDS = window.BHReminder ? window.BHReminder.FIELDS : [];
  async function loadEmail() {
    var S = D().S, ed = $('#em-edit');
    if (!S.project) { ed.innerHTML = ''; $('#em-preview').innerHTML = ''; return; }
    ed.innerHTML = '<p class="bh-caption">Loading the template…</p>';
    try {
      await D().loadRef();
      if (!H.tpl) H.tpl = await readJson(TPL_PATH, DEFAULT_TPL);
      if (!H.job) H.job = await readJson(JOB_DIR + jobKey() + '.json', { leadDays: 7, note: '' });
      if (!H.rows) { try { H.rows = await loadRows(); } catch (_) { H.rows = []; } }
    } catch (e) { ed.innerHTML = '<div class="cd-msg is-bad">' + esc(e.message) + '</div>'; return; }
    renderEmail();
  }
  function renderEmail() {
    var t = H.tpl, j = H.job, list = subs();
    $('#em-edit').innerHTML = '<div class="hub-card"><div class="hub-cardh"><h3>Company template</h3><span class="mut small">' + (t.updatedBy ? 'Last saved by ' + esc(t.updatedBy) + ' · ' + esc(new Date(t.updatedAt).toLocaleDateString('en-US')) : 'Default wording, not saved yet') + '</span></div>' +
      '<label class="hub-field">Subject<input id="em-subject" type="text" value="' + esc(t.subject) + '"></label>' +
      '<label class="hub-field">Message<textarea id="em-body" rows="16">' + esc(t.body) + '</textarea></label>' +
      '<div class="mut small">Insert a field at the cursor:</div><div class="hub-chips">' + FIELDS.map(function (f) { return '<button type="button" class="hub-chip" data-field="' + esc(f) + '">' + esc(f) + '</button>'; }).join('') + '</div>' +
      '<div class="hub-actions"><button class="bh-btn" id="em-save-tpl">Save company template</button><button class="bh-btn-outline" id="em-reset">Back to default wording</button></div></div>' +
      '<div class="hub-card"><div class="hub-cardh"><h3>This job · ' + esc(D().S.project.project_number || '') + '</h3><span class="mut small">' + (j.updatedBy ? 'Saved by ' + esc(j.updatedBy) : '') + '</span></div>' +
      '<label class="hub-field">Send the reminder<select id="em-lead">' + [5, 7, 10].map(function (n) { return '<option value="' + n + '"' + (Number(j.leadDays || 7) === n ? ' selected' : '') + '>' + n + ' days before the due date</option>'; }).join('') + '</select></label>' +
      '<label class="hub-field">Job note (added to every reminder on this job)<textarea id="em-note" rows="3">' + esc(j.note || '') + '</textarea></label>' +
      '<label class="hub-optin"><input type="checkbox" id="em-slow"' + (j.ownerSlow ? ' checked' : '') + '> Owner is slow to approve change orders. On pay app checks for this job, count change orders marked <b>Pending - Proceeding</b> in Procore as approved (BH pays on the verbal approval).</label>' +
      '<p class="mut small">Due date: the prime contract\'s Monthly Billing Date (' + esc(D().pcTerms().billing) + '), moved to the next business day. Sent to each subcontract\'s signer, then the vendor\'s primary contact.</p>' +
      '<div class="hub-actions"><button class="bh-btn" id="em-save-job">Save job settings</button></div></div>';
    $('#em-preview').innerHTML = '<div class="hub-cardh"><span class="hub-eyebrow">Preview</span><label class="hub-inline">as <select id="em-as">' + list.map(function (c, i) { return '<option value="' + i + '">' + esc((c.vendor && (c.vendor.company || c.vendor.name)) || '') + ' · ' + esc(c.number) + '</option>'; }).join('') + '</select></label>' +
      '<button class="bh-btn-outline" id="em-test">Send me a test</button></div><div id="em-render"></div>';
    renderPreview();
  }
  /* preview figures from Procore and the pay app list; the monthly email itself uses the ComputerEase records and Billy compliance */
  function previewData(c, note) {
    var P = periodInfo(periodKeys()[0]), pj = D().S.project, m = me(), T = D().pcTerms();
    var last = rowsOf(c.number).filter(function (r) { return APPROVED[r.f.Status] && r.f.DocType !== 'no billing'; }).sort(function (a, b) { return Number(b.f.PayRequest || 0) - Number(a.f.PayRequest || 0); })[0];
    var pct = c.retainage_percent != null && c.retainage_percent !== '' ? Number(c.retainage_percent) : T.retPct;
    var rec = last ? { pr: Number(last.f.PayRequest || 0), ctd: Number(last.f.CompletedToDate || 0), ret: Number(last.f.RetainageHeld || 0), prev: r2(Number(last.f.CompletedToDate || 0) - Number(last.f.RetainageHeld || 0)) } : null;
    var isoD = function (x) { return iso(x); }, until = new Date(P.due); until.setDate(until.getDate() + 31);
    return { vendor: (c.vendor && (c.vendor.company || c.vendor.name)) || '', firstName: '', job: { number: pj.project_number || '', name: pj.name }, due: isoD(P.due), periodEnd: isoD(P.end), linkUntil: isoD(until),
      link: 'https://pay.baileyharris.com/', note: note || '', pm: { name: m.name, email: m.email },
      subs: [{ number: c.number, title: c.title || '', nextPr: rec ? rec.pr + 1 : 1, orig: Number(c.grand_total || 0), earlier: 0, fresh: 0, adj: Number(c.grand_total || 0), cos: [], rec: rec,
        retText: pct + '% ' + (/50/.test(T.retDuration) ? 'through 50%' : 'throughout'), last: null, comp: null }] };
  }
  function render(tpl, c, note) { return R().build(tpl, previewData(c, note)); }
  function current() { return { subject: ($('#em-subject') || {}).value || H.tpl.subject, body: ($('#em-body') || {}).value || H.tpl.body }; }
  function renderPreview() {
    var list = subs(), c = list[Number(($('#em-as') || {}).value || 0)];
    if (!c) { $('#em-render').innerHTML = '<p class="bh-caption">No approved, executed subcontracts to preview with.</p>'; return; }
    var r = render(current(), c, ($('#em-note') || {}).value), asText = H.emText;
    $('#em-render').innerHTML = '<div class="hub-viewtoggle" role="group" aria-label="Preview format"><button type="button" class="hub-chip' + (asText ? '' : ' is-on') + '" data-emview="html" aria-pressed="' + !asText + '">HTML</button><button type="button" class="hub-chip' + (asText ? ' is-on' : '') + '" data-emview="text" aria-pressed="' + !!asText + '">Plain text</button></div>' +
      '<div class="mut small">To: ' + esc((c.vendor && (c.vendor.company || c.vendor.name)) || '') + ' (subcontract signer) · first name, change orders, our records, last check and Billy compliance come from ComputerEase and Billy when it sends</div><div class="hub-subj">' + esc(r.subject) + '</div>' +
      (asText ? '<pre class="hub-plain">' + esc(r.text) + '</pre>' : '<div class="hub-mail">' + r.inner + '</div>');
  }
  async function saveTpl(reset) {
    var m = me(), t = reset ? Object.assign({}, DEFAULT_TPL) : current();
    if (!reset && !confirm('Save this wording as the company template? It is used for every job\'s reminders.')) return;
    t.updatedBy = m.name; t.updatedAt = new Date().toISOString();
    try { await writeJson(TPL_PATH, t); H.tpl = t; renderEmail(); D().msg(reset ? 'Template set back to the default wording.' : 'Company template saved.'); } catch (e) { D().msg(e.message, true); }
  }
  async function saveJob() {
    var m = me(), j = { project: D().S.project.project_number || '', procoreProjectId: D().S.project.id, leadDays: Number($('#em-lead').value), note: $('#em-note').value.trim(), ownerSlow: !!($('#em-slow') && $('#em-slow').checked), billing: D().pcTerms().billing, updatedBy: m.name, updatedAt: new Date().toISOString() };
    try { await writeJson(JOB_DIR + jobKey() + '.json', j); H.job = j; H.slow[jobKey()] = j.ownerSlow; renderEmail(); summary(); D().msg('Job settings saved.'); } catch (e) { D().msg(e.message, true); }
  }
  async function sendTest() {
    var list = subs(), c = list[Number($('#em-as').value || 0)]; if (!c) return;
    var r = render(current(), c, $('#em-note').value), m = me();
    r.subject = '[TEST] ' + r.subject;
    try {
      var res = await gcall('POST', '/me/sendMail', R().mime(r, m.email, [m.email]), { 'Content-Type': 'text/plain' });   // MIME: HTML with a plain-text part
      if (!res.ok) throw new Error((res.body && res.body.error && res.body.error.message) || ('HTTP ' + res.status) + (res.status === 403 ? ' (Mail.Send permission not granted yet)' : ''));
      D().msg('Test sent to ' + m.email + ' (HTML with a plain-text version).');
    } catch (e) { D().msg('Test not sent: ' + e.message, true); }
  }
  function insertField(f) {
    var a = document.activeElement && (document.activeElement.id === 'em-subject' || document.activeElement.id === 'em-body') ? document.activeElement : (H.lastFocus || $('#em-body'));
    var s = a.selectionStart || a.value.length, e = a.selectionEnd || s;
    a.value = a.value.slice(0, s) + f + a.value.slice(e); a.focus(); a.selectionStart = a.selectionEnd = s + f.length; renderPreview();
  }

  /* ---------------- CE and Procore figures for the comparison (shared files, no Procore calls) ----------------
     ap_commitments.json (the Procore commitments pull) and ap_ce_invoices.json (CE Subcontractor Detail), both in
     APData on /sites/Dashboard - the same files the AP desk and the portal read. */
  async function apData() {
    if (H.apd) return H.apd;
    var s = await gcall('GET', '/sites/' + SP_HOST + ':/sites/Dashboard?$select=id'); if (!s.ok) throw new Error('Dashboard site ' + s.status);
    var d = await gcall('GET', '/sites/' + s.body.id + '/drives?$select=id,name'); var lib = ((d.body && d.body.value) || []).find(function (x) { return x.name === 'APData'; });
    if (!lib) throw new Error('APData library not found');
    var get = async function (f) { var r = await gcall('GET', '/drives/' + lib.id + '/root:/' + f + ':/content'); return r.ok && r.body && typeof r.body === 'object' ? r.body : null; };
    var cm = await get('ap_commitments.json'), ce = await get('ap_ce_invoices.json'), byNum = {};
    ((cm && cm.commitments) || []).forEach(function (c) { byNum[String(c.number || '').trim().toUpperCase()] = c; });
    H.apd = { cm: byNum, ce: (ce && ce.subcontracts) || {}, ceAsOf: ce && (ce.as_of || ce.generated_at), cmAsOf: cm && (cm.generated_at || cm.as_of) };
    return H.apd;
  }
  var nn = function (v) { return v == null || v === '' || isNaN(Number(v)) ? null : Number(v); };
  /* pay app CO lines Procore doesn't have at all (no CO with that number, none for that amount): their billed-to-date total.
     BH's figures leave these out of completed to date until the CO is entered (1 Dec 2026). */
  function unknownCos(sov, pc) {
    var pcos = (pc && pc.change_orders) || [], t = 0, names = [];
    (sov || []).forEach(function (l) {
      var m = String(l.desc || '').match(/\bC\.?\s?O\.?\s*#?\s*0*(\d{1,3})\b|CHANGE\s+ORDER\s*#?\s*0*(\d{1,3})\b/i); if (!m) return;
      var n = Number(m[1] || m[2]), amt = Number(l.scheduled) || 0;
      if (pcos.some(function (p) { return Number(p.number) === n || Math.abs((Number(p.amount) || 0) - amt) <= 1; })) return;
      t = r2(t + (Number(l.toDate) || 0)); names.push(String(l.desc).trim());
    });
    return { amt: t, names: names };
  }
  /* the figures, three ways: what the trade partner billed, what CE has, what Procore has (portal rules) */
  function compare(row) {
    var f = row.f, num = String(f.Subcontract || '').trim().toUpperCase(), A = H.apd || { cm: {}, ce: {} }, pc = A.cm[num] || null, ce = A.ce[num] || null;
    var per = String(f.PeriodEnding || '').slice(0, 10) || (f.BillingPeriod ? iso(periodInfo(f.BillingPeriod).end) : iso(new Date()));
    /* CE: base + RFCs approved by the period end; prior invoices; previous approved applications = what CE certified */
    var C = null;
    if (ce) {
      var cos = ce.change_orders || [], sum = function (a) { return r2(a.reduce(function (t, x) { return t + (Number(x.amount) || 0); }, 0)); };
      var inP = cos.filter(function (x) { return (!x.status || /approv/i.test(x.status)) && (!x.date_approved || String(x.date_approved).slice(0, 10) <= coAsOf()); });
      var base = ce.base_amount != null ? Number(ce.base_amount) : r2((Number(ce.amount) || 0) - sum(cos));
      var inv = (ce.invoices || []).filter(function (x) { return !x.date || String(x.date).slice(0, 10) <= per; });
      var cert = function (x) { var p = nn(x.payable) || 0, pd = nn(x.paid) || 0; return p < 0 ? p : p + Math.max(0, pd - p); };
      C = { orig: base, cos: sum(inP), adj: r2(base + sum(inP)), ctd: r2(inv.reduce(function (t, x) { return t + (nn(x.total) || 0); }, 0)), ret: r2(inv.reduce(function (t, x) { return t + (nn(x.retention) || 0); }, 0)),
        prev: r2(inv.reduce(function (t, x) { return t + cert(x); }, 0)), lastPr: inv.length ? inv[inv.length - 1].number : '', n: inv.length, disc: /^y/i.test(String(ce.discount_2pct || '')) };
    }
    /* Procore (ap_commitments.json): original, COs approved by the period end, retainage rule on the billed amount */
    var P = null;
    if (pc) {
      var pcos = Array.isArray(pc.change_orders) ? r2(pc.change_orders.filter(function (x) { return coOk(x, pc) && (!x.approved_date || String(x.approved_date).slice(0, 10) <= coAsOf()); }).reduce(function (t, x) { return t + (Number(x.amount) || 0); }, 0)) : nn(pc.approved_change_orders);
      var orig = nn(pc.contract_value), adj = orig != null && pcos != null ? r2(orig + pcos) : nn(pc.revised_contract);
      var rp = nn(pc.retainage_percent), thru50 = /50/.test(pc.retainage_duration || '') && /thru|through/i.test(pc.retainage_duration || ''), ctd = nn(f.CompletedToDate) != null ? r2(nn(f.CompletedToDate) - (nn(f._UnknownCOs) || 0)) : null;
      P = { orig: orig, cos: pcos, adj: adj, ret: rp != null && ctd != null ? r2((thru50 && adj ? Math.min(ctd, adj / 2) : adj != null ? Math.min(ctd, adj) : ctd) * rp / 100) : null, rule: rp != null ? rp + '% ' + (thru50 ? 'thru 50%' : 'throughout') : '', disc: /^y/i.test(String(pc.discount_2pct || '')) };
    }
    /* previous approved applications on the desk: the latest earlier approved pay app's line 6 (portal rule) */
    var last = rowsOf(f.Subcontract).filter(function (r) { return r.id !== row.id && APPROVED[r.f.Status] && r.f.DocType !== 'no billing' && Number(r.f.PayRequest || 0) < Number(f.PayRequest || 1e9); })
      .sort(function (a, b) { return Number(b.f.PayRequest || 0) - Number(a.f.PayRequest || 0); })[0];
    var deskPrev = last ? { v: r2(Number(last.f.CompletedToDate || 0) - Number(last.f.RetainageHeld || 0)), pr: last.f.PayRequest } : null;
    var due = nn(f.BalanceDue), hasDisc = !!((P && P.disc) || (C && C.disc));
    var disc = hasDisc && due > 0 ? r2(due * 0.02) : 0;
    return { pc: P, ce: C, deskPrev: deskPrev, disc: disc, discFrom: hasDisc ? (P && P.disc ? 'Procore' : 'CE') + ' subcontract says 2% discount' : '', net: due != null ? r2(due - disc) : null };
  }
  function compareTable(row, K, forEmail) {
    var f = row.f, ctd = nn(f.CompletedToDate), ret = nn(f.RetainageHeld), prev = nn(f.PreviousPayments), earned = ctd != null && ret != null ? r2(ctd - ret) : null;
    /* work in place and stored materials, from the portal's schedule of values (an emailed pay app has no SOV lines) */
    var sov = null; try { sov = JSON.parse(f.SOVLines || 'null'); } catch (_) {}
    var stored = Array.isArray(sov) ? r2(sov.reduce(function (t, l) { return t + (Number(l.stored) || 0); }, 0)) : null, inPlace = stored != null && ctd != null ? r2(ctd - stored) : null;
    var dif = function (a, b) { return a != null && b != null && Math.abs(a - b) > 1; };
    var cell = function (v, ref) { if (v == null) return forEmail ? '—' : '<span class="mut">—</span>'; var off = dif(ref, v);
      return money(v) + (forEmail ? (off ? ' *' : '') : (ref == null ? '' : off ? ' <span class="hub-pill bad">' + (ref - v > 0 ? '+' : '−') + money(Math.abs(r2(ref - v))) + '</span>' : ' <span class="hub-pill ok">✓</span>')); };
    var C = K.ce || {}, P = K.pc || {}, mny = function (v) { return v < 0 ? '−' + money(-v) : money(v); };
    var plain = function (v) { return v == null ? (forEmail ? '—' : '<span class="mut">—</span>') : money(v); };   // shown, not compared
    var prevNote = K.deskPrev ? 'Previous approved pay app #' + K.deskPrev.pr + ': ' + money(K.deskPrev.v) : (K.ce ? 'CE approved applications' + (C.lastPr ? ' through ' + C.lastPr : '') : 'No earlier approved application on file');
    /* BH's own lines 8 and 10 (1 Dec 2026): work to date (capped at the contract) less retainage at the Procore rule, less what CE shows BH paid */
    var BH = null; if (K.ce && P.ret != null && ctd != null) { var xu = nn(f._UnknownCOs) || 0, capd = P.adj != null ? Math.min(r2(ctd - xu), P.adj) : r2(ctd - xu); BH = { earned: r2(capd - P.ret) }; BH.due = r2(BH.earned - C.prev); }
    var rows = [
      ['1. Original contract', nn(f.OriginalContract), C.orig, P.orig],
      ['2. Approved change orders', nn(f.ChangeOrders), C.cos, P.cos],
      ['3. Adjusted contract', nn(f.AdjustedContract), C.adj, P.adj],
      ['4. Value of work in place', inPlace, null, null, stored == null ? 'Not split on this pay app (no schedule of values)' : ''],
      ['5. Value of stored materials', stored, null, null, ''],
      ['6. Total completed work and stored materials to date', ctd, K.ce ? { plain: C.ctd } : null, null, K.ce && ctd != null ? 'CE has ' + money(C.ctd) + ' billed through ' + (C.lastPr || 'its last invoice') + '; this pay app adds ' + money(r2(ctd - C.ctd)) : ''],
      ['7. Less retainage', ret, K.ce ? { plain: C.ret } : null, P.ret, (P.rule ? 'Procore: ' + P.rule + ' on line 6' : '') + (K.ce ? (P.rule ? '. ' : '') + 'CE column: held through ' + (C.lastPr || 'last invoice') : '')],
      ['8. Total completed and stored, less retainage', earned, BH ? BH.earned : null, null, BH ? 'CE column: BH\'s figure, line 6 less retainage at the subcontract rate' : ''],
      ['9. Less previous approved applications for payment', prev, K.ce ? C.prev : null, K.deskPrev ? K.deskPrev.v : null, prevNote + (K.deskPrev ? ' (Procore column)' : '')],
      ['10. Balance due this payment estimate', nn(f.BalanceDue), BH ? BH.due : null, null, BH ? 'CE column: BH\'s figure, line 8 less what BH has paid to date' + (earned != null && prev != null && dif(r2(earned - prev), nn(f.BalanceDue)) ? '. Pay app lines 8 − 9 = ' + money(r2(earned - prev)) : '') : (earned != null && prev != null && dif(r2(earned - prev), nn(f.BalanceDue)) ? 'Lines 8 − 9 = ' + money(r2(earned - prev)) : '')]
    ];
    if (K.disc) { rows.push(['Less 2% discount', -K.disc, null, null, K.discFrom]); rows.push(['Net payment after discount', K.net, null, null, '']); }
    var tdS = forEmail ? ' style="padding:4px 10px;border-bottom:1px solid #e8e6e7;text-align:right"' : ' class="num"', thS = forEmail ? ' style="padding:4px 10px;text-align:right;color:#484b4d"' : ' class="num"';
    var lab = forEmail ? ' style="padding:4px 10px 4px 0;border-bottom:1px solid #e8e6e7"' : '';
    return '<table class="hub-cmp"' + (forEmail ? ' style="border-collapse:collapse;font-size:13px"' : '') + '><thead><tr><th' + (forEmail ? ' style="text-align:left;color:#484b4d"' : '') + '>Attachment G</th><th' + thS + '>Pay app</th><th' + thS + '>CE</th><th' + thS + '>Procore</th></tr></thead><tbody>' +
      rows.map(function (x, i) { var b = x[0].indexOf('10.') === 0 || x[0].indexOf('Net') === 0;
        return '<tr' + (b && !forEmail ? ' class="tot"' : '') + '><td' + lab + '>' + (b ? '<b>' + esc(x[0]) + '</b>' : esc(x[0])) + (x[4] ? '<div class="mut small"' + (forEmail ? ' style="color:#6b6b6b;font-size:11px"' : '') + '>' + esc(x[4]) + '</div>' : '') + '</td><td' + tdS + '>' + (x[1] == null ? '—' : (b ? '<b>' + mny(x[1]) + '</b>' : mny(x[1]))) + '</td><td' + tdS + '>' + (x[2] && typeof x[2] === 'object' ? plain(x[2].plain) : cell(x[2], x[1])) + '</td><td' + tdS + '>' + cell(x[3], x[1]) + '</td></tr>'; }).join('') +
      '</tbody></table>' + (forEmail ? '<p style="font-size:11px;color:#6b6b6b">* differs from the pay app by more than $1. CE as of ' + esc(H.apd && H.apd.ceAsOf ? String(H.apd.ceAsOf).slice(0, 10) : '?') + '; Procore from the commitments pull.</p>' : '');
  }

  /* ---------------- portal link (return email) ---------------- */
  async function portalLink(c, period) {
    var vid = c && c.vendor && c.vendor.id; if (!vid || !period) return null;
    var t = await D().tokens();
    var r = await fetch(PORTAL + '/api/link', { method: 'POST', headers: { Authorization: 'Bearer ' + t.accessToken, 'Content-Type': 'application/json' }, body: JSON.stringify({ vendor_id: String(vid), period: period }) });
    var j = await r.json().catch(function () { return {}; });
    if (!r.ok || !j.link) throw new Error(j.error || ('HTTP ' + r.status));
    return j;
  }

  /* ---------------- waiting for your approval (every job) ---------------- */
  var normJob = function (v) { return String(v || '').trim().toUpperCase().replace(/\s+/g, ''); };
  async function myJobs(email) {
    var s = await gcall('GET', '/sites/' + SP_HOST + ':' + RES_SITE + '?$select=id'); if (!s.ok) return null;
    var get = function (f) { return gcall('GET', '/sites/' + s.body.id + '/drive/root:/' + encPath('Compliance Dashboard/' + f) + ':/content'); };
    var r = await get('jobs_public.json'); if (r.status === 404) r = await get('projects_data.json');
    if (!r.ok || !r.body || typeof r.body !== 'object') return null;
    var out = {}; (r.body.projects || []).forEach(function (p) { if ((p.team || []).some(function (t) { return String(t.email || '').trim().toLowerCase() === email && PM_ROLE.test(String(t.role || '').trim()); })) out[normJob(p.project_number)] = 1; });
    return out;
  }
  async function loadMine() {
    var el = $('#pay-mine'); if (!el) return;
    var m = me(); if (!m.email) return;
    try {
      var Q = await queue(), all = [], pref = { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' };
      var url = '/sites/' + Q.sid + '/lists/' + Q.lid + '/items?$expand=fields($select=Title,OriginalTitle,Revision,Status,DocType,MatchBasis,JobNumber,Vendor,Subcontract,PayRequest,BalanceDue,ReceivedAt,BillingPeriod,AssignedApprover)&$top=999';
      for (var p = 0; url && p < 40; p++) { var r = await gcall('GET', url, null, pref); if (!r.ok) throw new Error('Could not read the pay app list (' + r.status + ').');
        (r.body.value || []).forEach(function (it) { all.push({ id: it.id, f: it.fields || {} }); }); url = r.body['@odata.nextLink'] || null; }
      var g = {}; all.filter(function (x) { return x.f.MatchBasis === 'portal' && x.f.DocType !== 'no billing' && x.f.DocType !== 'invoice'; })
        .forEach(function (x) { var k = String(x.f.OriginalTitle || x.f.Title || '').trim(); (g[k] = g[k] || []).push(x); });
      var open = Object.keys(g).map(function (k) { return g[k].sort(function (a, b) { return ((Number(a.f.Revision) || 1) - (Number(b.f.Revision) || 1)) || (a.id - b.id); })[g[k].length - 1]; })
        .filter(function (x) { return !PAYAPP_DONE[String(x.f.Status || '')]; });
      var every = PAYAPP_ALL.indexOf(m.email) >= 0, jobs = every ? null : await myJobs(m.email);
      H.mine = open.filter(function (x) { return every || String(x.f.AssignedApprover || '').toLowerCase() === m.email || (jobs && jobs[normJob(x.f.JobNumber)]); })
        .sort(function (a, b) { return String(a.f.ReceivedAt || '').localeCompare(String(b.f.ReceivedAt || '')); });
      H.mineEvery = every; H.mineNoJobs = !every && !jobs;
      if (H.notify == null) { var pf = await readJson(PEOPLE_DIR + m.email + '.json', {}); H.notify = !(pf && pf.payAppEmails === false); }
    } catch (e) { el.innerHTML = '<div class="cd-msg is-bad">' + esc(e.message) + '</div>'; return; }
    renderMine();
  }
  function renderMine() {
    var el = $('#pay-mine'); if (!el || !H.mine) return;
    var rows = H.mine.map(function (x) {
      var rd = x.f.ReceivedAt ? new Date(x.f.ReceivedAt).toLocaleDateString('en-US', { month: 'short', day: 'numeric' }) : '';
      return '<tr><td><b>' + esc(x.f.JobNumber || '') + '</b></td><td><b>' + esc(x.f.Vendor || '') + '</b><div class="mut">' + esc(x.f.Subcontract || '') + (Number(x.f.Revision) > 1 ? ' · resubmitted' : '') + '</div></td>' +
        '<td>' + (x.f.PayRequest ? 'Pay App #' + esc(x.f.PayRequest) : '') + '</td><td class="num"><b>' + money(x.f.BalanceDue) + '</b></td><td>' + esc(rd) + '</td>' +
        '<td class="num"><button class="bh-btn-outline" data-openpay="' + esc(x.id) + '">Review</button></td></tr>';
    });
    el.innerHTML = '<div class="hub-mine-head"><div class="bh-section-title">Waiting for your approval <span class="bh-count">' + H.mine.length + '</span>' + (H.mineEvery ? ' <span class="mut">every job</span>' : '') + '</div>' +
      '<label class="hub-inline"><input type="checkbox" id="pay-notify"' + (H.notify ? ' checked' : '') + '> Email me when a pay app comes in</label></div>' +
      (H.mineNoJobs ? '<p class="bh-caption">Your PM jobs could not be read, so this shows only pay apps returned by you.</p>' : '') +
      (rows.length ? '<div class="bh-table-wrap"><table class="bh-table hub-table"><thead><tr><th>Job</th><th>Trade partner</th><th>Pay app</th><th class="num">Balance due</th><th>Received</th><th><span class="vh">Action</span></th></tr></thead><tbody>' + rows.join('') + '</tbody></table></div>'
        : '<p class="bh-caption">Nothing waiting for you. Portal pay apps on your jobs show here until you approve or return them.</p>');
  }
  async function saveNotify(on) {
    var m = me();
    try { await writeJson(PEOPLE_DIR + m.email + '.json', { email: m.email, payAppEmails: !!on, updatedAt: new Date().toISOString() }); H.notify = !!on;
      D().msg(on ? 'You will get an email when a pay app comes in on your jobs.' : 'Pay app emails are off. Check the Pay App Queue on the launcher or this tab instead.'); }
    catch (e) { D().msg(e.message, true); renderMine(); }
  }
  /* open one pay app: pick its job, its billing period, and select it (also #pay/item/<id> from the PM email) */
  async function openPay(id) {
    try {
      var Q = await queue(), r = await gcall('GET', '/sites/' + Q.sid + '/lists/' + Q.lid + '/items/' + encodeURIComponent(id) + '?$expand=fields');
      if (!r.ok) { D().msg('That pay app (AP-' + id + ') could not be found.', true); return; }
      var f = r.body.fields || {}, S = D().S;
      if (!S.projects || !S.projects.length) { D().msg('Connect Procore (top bar) to open ' + (f.JobNumber || 'the job') + '.', true); H.pendingId = id; return; }
      var pj = S.projects.find(function (p) { return normJob(p.project_number) === normJob(f.JobNumber); });
      if (!pj) { D().msg('Job ' + (f.JobNumber || '?') + ' is not in your Procore project list.', true); return; }
      H.pending = { id: String(id), period: f.BillingPeriod || null }; H.pendingId = null;
      if (location.hash.indexOf('#pay') !== 0 || /item/.test(location.hash)) history.replaceState(null, '', '#pay');
      var nav = document.querySelector('[data-view="pay"]'); if (nav && H.view !== 'pay') nav.click();
      var sel = $('#job');
      if (!S.project || String(S.project.id) !== String(pj.id)) { sel.value = String(pj.id); if (sel.onchange) await sel.onchange(); }
      else await loadPay(true);
      var top = $('#pay-when'); if (top && top.scrollIntoView) top.scrollIntoView({ behavior: 'smooth', block: 'start' });
    } catch (e) { D().msg(e.message, true); }
  }
  function applyPending() {
    if (!H.pending || !H.rows) return;
    var p = H.pending; H.pending = null;
    if (p.period && periodKeys().indexOf(p.period) >= 0) H.period = p.period;
    H.sel = H.rows.find(function (r) { return String(r.id) === p.id; }) || null;
  }

  /* ---------------- wiring ---------------- */
  document.addEventListener('click', function (e) {
    var t = e.target;
    if (t.closest && t.closest('a.hub-pclink')) return;   // the commitment number opens Procore in a new tab
    var br = t.closest && t.closest('.hub-buyrow'); if (br) { toggleBuy(br.dataset.key); return; }
    if (t.dataset && t.dataset.review) { H.sel = (H.rows || []).find(function (r) { return String(r.id) === t.dataset.review; }) || null; renderPay(); var rv = $('#pay-review'); if (rv && rv.scrollIntoView && window.innerWidth < 1100) rv.scrollIntoView({ behavior: 'smooth' }); return; }
    if (t.dataset && t.dataset.decide) { decide(t.dataset.decide); return; }
    if (t.dataset && t.dataset.openpay) { openPay(t.dataset.openpay); return; }
    if (t.dataset && t.dataset.sovask) { sovAction('ask', t.dataset.sovask); return; }
    if (t.dataset && t.dataset.sovok) { sovAction('ok', t.dataset.sovok); return; }
    if (t.dataset && t.dataset.sovback) { sovAction('back', t.dataset.sovback); return; }
    /* Draft commitments (PM request 2, 9 Dec 2026): edit on the Commitments tab, or delete in Procore after an "are you sure" */
    if (t.hasAttribute && t.hasAttribute('data-buyrefresh')) { t.disabled = true; t.textContent = 'Refreshing…'; D().S.ref = null; H.lines = {}; H.apd = null; renderBuy().then(function () { if (window.BHSetup) { var X = window.BHSetup._t && window.BHSetup._t.X; if (X) X.pid = null; window.BHSetup.ensure(); } }).catch(function (e) { D().msg(e.message, true); }); return; }
    if (t.dataset && t.dataset.editdraft) { var ek = t.dataset.editdraft.split(':'); D().editDraft(ek[0], ek[1]); return; }
    if (t.dataset && t.dataset.deldraft) { delDraft(t.dataset.deldraft, t); return; }
    if (t.closest && t.closest('.hub-sov')) return;   // clicks inside the panel don't collapse the row
    if (t.dataset && t.dataset.file != null) { var pc = $('#pay-check'), fs = (pc && !pc.hidden && pc._files) || $('#pay-review')._files || []; if (fs[+t.dataset.file]) openFile(fs[+t.dataset.file]); return; }
    if (t.hasAttribute && t.hasAttribute('data-close')) { H.sel = null; renderPay(); return; }
    if (t.dataset && t.dataset.field) { insertField(t.dataset.field); return; }
    if (t.dataset && t.dataset.emview) { H.emText = t.dataset.emview === 'text'; renderPreview(); return; }
    if (t.id === 'em-save-tpl') saveTpl(false); else if (t.id === 'em-reset') { if (confirm('Put the default wording back in the company template?')) saveTpl(true); }
    else if (t.id === 'em-save-job') saveJob(); else if (t.id === 'em-test') sendTest(); else if (t.id === 'pay-refresh') loadPay(true);
    else if (t.id === 'pay-upload') { var fi = $('#pay-file'); if (fi) { fi.value = ''; fi.click(); } }
    else if (t.hasAttribute && t.hasAttribute('data-closechk')) { H.check = null; H.sel = null; var ck = $('#pay-check'); if (ck) { ck.hidden = true; ck.innerHTML = ''; } }
    else if (t.dataset && t.dataset.soved) sovEdAction(t.dataset.soved, t.dataset.i);
    else if (t.dataset && t.dataset.fed) coverEdAction(t.dataset.fed);
    else if (t.hasAttribute && t.hasAttribute('data-exportg')) exportG();
    else if (t.hasAttribute && t.hasAttribute('data-exportw')) exportWaiver();
    else if (t.hasAttribute && t.hasAttribute('data-copychk')) { var ck2 = $('#pay-check'); if (ck2 && ck2._summary && navigator.clipboard) navigator.clipboard.writeText(ck2._summary).then(function () { t.textContent = 'Copied'; setTimeout(function () { t.textContent = 'Copy findings'; }, 1500); }); }
  });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && H.check) { H.check = null; H.sel = null; var ck = $('#pay-check'); if (ck) { ck.hidden = true; ck.innerHTML = ''; } return; } if (e.target.closest && e.target.closest('a.hub-pclink')) return; var br = e.target.closest && e.target.closest('.hub-buyrow'); if (br && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); toggleBuy(br.dataset.key); } });
  document.addEventListener('input', function (e) { if (/^em-(subject|body|note)$/.test(e.target.id)) { H.lastFocus = e.target.id === 'em-note' ? H.lastFocus : e.target; renderPreview(); } });
  document.addEventListener('focusin', function (e) { if (e.target.id === 'em-subject' || e.target.id === 'em-body') H.lastFocus = e.target; });
  document.addEventListener('change', function (e) { if (e.target.id === 'pay-file' && e.target.files && e.target.files[0]) { checkPdf(e.target.files[0]); return; } if (e.target.id === 'pay-notify') saveNotify(e.target.checked); if (e.target.id === 'pay-period') { H.period = e.target.value; H.sel = null; renderPay(); } if (e.target.id === 'em-as') renderPreview(); });


  /* ---------------- upload pay app for sub (1 Dec 2026) ----------------
     A PM drops in a pay app the sub emailed (an Attachment G PDF). It is read in the browser and compared with CE
     (ap_ce_invoices.json) and Procore (ap_commitments.json): shared files only, no Procore call. Nothing is saved or sent. */
  async function checkPdf(file) {
    var el = $('#pay-check'); if (!el) return;
    el.hidden = false; el.innerHTML = '<div class="pp-win"><div class="pp-bar"><div class="pp-brand"><span class="pp-sq"></span>BAILEY-HARRIS CONSTRUCTION</div><div class="pp-acts"><button class="pp-btn" data-closechk>Close ✕</button></div></div><div class="pp-body"><div class="pp-card"><p>Reading ' + esc(file.name) + '…</p></div></div></div>';
    try {
      if (!/\.pdf$/i.test(file.name) && file.type !== 'application/pdf') throw new Error('That is not a PDF. Upload the pay app as a PDF.');
      if (!window.pdfjsLib || !window.BHPayRead) throw new Error('The PDF reader did not load. Reload the page and try again.');
      pdfjsLib.GlobalWorkerOptions.workerSrc = '/contracts/pdf.worker.min.js';
      var bytes = new Uint8Array(await file.arrayBuffer());
      var R = BHPayRead.parse(await BHPayRead.lines(pdfjsLib, bytes.slice()));
      if (!R.text) {   // a scan: read it with OCR in the browser (4 Dec 2026)
        var card = el.querySelector('.pp-card'), say = function (t) { if (card) card.innerHTML = '<p>' + esc(t) + '</p>'; };
        say('This PDF is a scan (no text in it). Reading it with OCR in your browser - about 10 seconds a page…');
        try {
          await loadOcr();
          R = BHPayRead.parse(await BHPayRead.ocrLines(pdfjsLib, window.Tesseract, bytes.slice(), '/contracts/ocr/', function (p, n) { say('This PDF is a scan. Reading page ' + p + ' of ' + n + ' with OCR…'); }));
        } catch (oe) { R = BHPayRead.parse([]); R.text = true; R.ocrFailed = oe.message || String(oe); }
        R.scan = true;
      }
      await apData();
      var pcS = H.apd && H.apd.cm[String(R.subcontract || '').trim().toUpperCase()]; if (pcS) await loadSlow(pcS.project_number);
      var got = Object.keys(R.cover || {}).filter(function (k) { return R.cover[k] != null; }).length;
      H.sel = null; H.check = { file: file.name, R: R, fed: R.scan && got < 6 }; renderCheck(); el._files = [];
    } catch (e) { var pb = el.querySelector('.pp-card'); if (pb) pb.innerHTML = '<div class="cd-msg is-bad">' + esc(e.message) + '</div>'; }
  }
  function checkFindings(R, K, num, row) {
    var A = H.apd, pc = A.cm[num] || null, ce = A.ce[num] || null, C = K.ce, P = K.pc, c = R.cover, out = [], per = row.f.PeriodEnding;
    var dif = function (a, b) { return a != null && b != null && Math.abs(a - b) > 1; }, d = function (s) { return s ? new Date(String(s).slice(0, 10) + 'T12:00:00').toLocaleDateString('en-US') : ''; };
    var add = function (k, t) { out.push({ k: k, t: t }); };
    if (!pc && !ce) { add('bad', 'Subcontract ' + (num || '(not found on the pay app)') + ' is not in CE or Procore. Check the number on the pay app.'); return out; }
    if (!ce) add('warn', num + ' is not in CE yet.'); if (!pc) add('warn', num + ' is not in Procore.');
    var byFlag = ((pc && pc.change_orders) || []).filter(function (x) { return slowJob(pc) && proceeding(x); });
    if (byFlag.length) add('info', 'Owner slow to approve on this job: Procore change orders marked Pending - Proceeding count as approved (' + byFlag.map(function (x) { return 'CO ' + x.number + ' ' + money(Number(x.amount) || 0); }).join(', ') + '). Get the owner\'s approval and move them to Approved in Procore and CE.');
    var late = ((pc && pc.change_orders) || []).filter(function (x) { return coOk(x, pc) && x.approved_date && per && String(x.approved_date).slice(0, 10) > per; });
    late.forEach(function (x) { add('info', 'CO ' + x.number + ' (' + String(x.title || '').slice(0, 60) + ', ' + money(Number(x.amount) || 0) + ') was approved ' + d(x.approved_date) + ', after this pay app\'s ' + d(per) + ' period end. Counted because it is approved now.'); });
    /* figures changed with PDF markups (white-out box + typed number) - read as shown, but say so (1 Dec 2026) */
    if ((R.markups || []).length) {
      var FL = { totalLessRet: 'Total completed less retainage', balanceDue: 'Balance due', retainage: 'Retainage', previous: 'Previous payments', completedToDate: 'Completed to date', adjusted: 'Adjusted contract', changeOrders: 'Change orders', original: 'Original contract', workInPlace: 'Work in place', stored: 'Stored materials' };
      var mnum = function (s) { var v = BHPayRead._num(s); return v == null ? s : money(v); };
      add('warn', 'The Attachment G was marked up after it was printed (figures covered with a box and retyped). Read as shown: ' + R.markups.map(function (m) { return (FL[m.field] || ('"' + String(m.line || '').slice(0, 40) + '"')) + ' ' + (m.was ? mnum(m.was) : '') + (m.now ? ' → ' + mnum(m.now) : ' → blanked out'); }).join('; ') + '. Ask for a clean Attachment G with the corrected figures typed in.');
    }
    /* change orders, one by one, as of the period end */
    var pcos = ((pc && pc.change_orders) || []).map(function (x) { return { no: x.number, t: x.title || '', amt: Number(x.amount) || 0, ok: coOk(x, pc) && (!x.approved_date || String(x.approved_date).slice(0, 10) <= coAsOf()), st: x.state || x.status || '', on: x.approved_date }; });
    var ccos = ((ce && ce.change_orders) || []).map(function (x) { return { no: x.rfc, t: x.description || '', amt: Number(x.amount) || 0, ok: (!x.status || /approv/i.test(x.status)) && (!x.date_approved || String(x.date_approved).slice(0, 10) <= coAsOf()), st: x.status || '', on: x.date_approved }; });
    pcos.forEach(function (p) {
      var m = ccos.find(function (x) { return Math.abs(x.amt - p.amt) <= 1; });
      if (p.ok && m && !m.ok) add('bad', 'CO ' + p.no + ' (' + p.t + ', ' + money(p.amt) + ') was approved in Procore on ' + d(p.on) + ' but is ' + (m.st || 'not approved') + ' in CE (RFC ' + m.no + '). The pay app counts it.');
      else if (p.ok && !m && ce) add('bad', 'CO ' + p.no + ' (' + p.t + ', ' + money(p.amt) + ') is ' + (/proceed/i.test(p.st) ? 'Pending - Proceeding in Procore (counted: owner slow to approve)' : 'approved in Procore') + ' but has no matching RFC in CE.');
      else if (!p.ok && m && m.ok) add('warn', 'RFC ' + m.no + ' (' + money(m.amt) + ') is approved in CE, but CO ' + p.no + ' is ' + (p.st || 'not approved') + ' in Procore.');
    });
    /* change orders the PAY APP lists (its SOV lines "CO #4", "C.O. 4", "Change Order 4"), checked against Procore and CE (1 Dec 2026) */
    var pad = function (n) { return ('00' + n).slice(-3); }, unk = 0; R._unkCo = { amt: 0, names: [] };
    var appCos = (R.sov || []).map(function (l) { var m = String(l.desc || '').match(/\bC\.?\s?O\.?\s*#?\s*0*(\d{1,3})\b|CHANGE\s+ORDER\s*#?\s*0*(\d{1,3})\b/i); return m ? { n: Number(m[1] || m[2]), desc: String(l.desc).trim(), amt: Number(l.scheduled) || 0, td: Number(l.toDate) || 0 } : null; }).filter(Boolean);
    if (pc) appCos.forEach(function (a) {
      var byNo = pcos.find(function (p) { return Number(p.no) === a.n; }), byAmt = pcos.find(function (p) { return Math.abs(p.amt - a.amt) <= 1; });
      var inCe = ccos.find(function (x) { return Math.abs(x.amt - a.amt) <= 1; });
      if (byNo && Math.abs(byNo.amt - a.amt) <= 1) { if (!byNo.ok) add('bad', 'Pay app bills ' + a.desc + ' (' + money(a.amt) + '), but Procore CO ' + byNo.no + ' is ' + (byNo.st || 'not approved') + '.'); return; }
      if (byAmt) { if (!byAmt.ok) add('bad', 'Pay app bills ' + a.desc + ' (' + money(a.amt) + '), which looks like Procore CO ' + byAmt.no + ' (' + byAmt.t + '): ' + (byAmt.st || 'not approved') + ' as of ' + d(per) + '.'); return; }
      if (byNo) { add('bad', 'Pay app lists ' + a.desc + ' at ' + money(a.amt) + '; Procore CO ' + byNo.no + ' (' + byNo.t + ') is ' + money(byNo.amt) + '.'); return; }
      unk = r2(unk + a.amt); R._unkCo.amt = r2(R._unkCo.amt + a.td); R._unkCo.names.push(a.desc);
      add('bad', 'Pay app lists ' + a.desc + ' (' + money(a.amt) + '): Procore has no CO ' + pad(a.n) + (inCe ? '; CE has RFC ' + inCe.no + ' for that amount (' + (inCe.st || 'status unknown') + ').' : ' and CE has no RFC for that amount.') + ' Ask the trade partner what it is. If it is agreed, enter it in Procore and CE before approving; if not, it comes off the pay app.');
    });
    /* no CO lines on the SOV: fall back to the cover's "Number(s) 1 through 4" */
    if (pc && !appCos.length && R.coNote) {
      var thr = String(R.coNote).match(/(?:through|thru|\bto)\W*?(\d{1,3})\b/i), top = thr ? Number(thr[1]) : 0;
      /* name each CO up to that number that Procore doesn't count by the period end, and any number it has no CO for */
      var notIn = []; for (var q = 1; q <= top && top <= 99; q++) { var pq = pcos.find(function (p) { return Number(p.no) === q; });
        if (!pq) notIn.push('CO ' + pad(q) + ' is not in Procore'); else if (!pq.ok) notIn.push('CO ' + pad(q) + ' (' + pq.t + ', ' + money(pq.amt) + ') is ' + (/approved/i.test(pq.st) ? 'approved ' + d(pq.on) + ', after the period end' : (pq.st || 'not approved').replace(/_/g, ' '))); }
      /* the number on the cover can be missing or misread (OCR): if every Procore CO, approved or not, adds up to the pay app's
         change orders, the pay app is counting all of them - name the ones Procore doesn't count yet */
      var allSum = r2(pcos.reduce(function (t, p) { return t + p.amt; }, 0)), okSum = r2(pcos.filter(function (p) { return p.ok; }).reduce(function (t, p) { return t + p.amt; }, 0));
      if (!notIn.length && c.changeOrders != null && dif(c.changeOrders, okSum) && !dif(c.changeOrders, allSum)) {
        top = pcos.length; pcos.filter(function (p) { return !p.ok; }).forEach(function (pq) { notIn.push('CO ' + pq.no + ' (' + pq.t + ', ' + money(pq.amt) + ') is ' + (/approved/i.test(pq.st) ? 'approved ' + d(pq.on) + ', after the period end' : (pq.st || 'not approved').replace(/_/g, ' '))); });
        if (notIn.length) add('bad', 'Pay app change orders (' + money(c.changeOrders) + ') are every CO in Procore, approved or not; ' + notIn.join('; ') + '.');
      } else if (notIn.length) add('bad', 'Pay app counts change orders 1 through ' + top + '; ' + notIn.join('; ') + '.');
    }
    var ref = P && P.adj != null ? P.adj : C && C.adj;
    /* one finding when Procore and CE agree with each other and the pay app differs from both (1 Dec 2026) */
    var why = unk && P && !dif(r2(P.adj + unk), c.adjusted) ? ' The difference is the change order(s) above that Procore does not have.' : '';
    if (dif(c.adjusted, P && P.adj) && dif(c.adjusted, C && C.adj) && !dif(P.adj, C.adj)) add('bad', 'Adjusted contract: pay app ' + money(c.adjusted) + '; Procore and CE both have ' + money(P.adj) + ' (approved COs as of today).' + why);
    else {
    if (dif(c.adjusted, P && P.adj)) add('bad', 'Adjusted contract: pay app ' + money(c.adjusted) + ', Procore ' + money(P.adj) + ' (approved COs as of today).' + why);
    if (dif(c.adjusted, C && C.adj)) add(dif(c.adjusted, P && P.adj) ? 'bad' : 'warn', 'Adjusted contract: pay app ' + money(c.adjusted) + ', CE ' + money(C.adj) + (dif(c.adjusted, P && P.adj) ? '.' : ' — CE is behind Procore; enter the approved CO in CE.'));
    }
    if (c.completedToDate != null && ref != null && c.completedToDate > ref + 1) add('bad', 'Billed to date ' + money(c.completedToDate) + ' is more than the contract (' + money(ref) + ').');
    /* retainage */
    if (P && P.ret != null && dif(c.retainage, P.ret)) {
      var held = C ? C.ret : null;
      /* released = less than the rate on the pay app's OWN completed to date; short only because of an unentered CO = the CO note */
      var xuR = nn(row.f._UnknownCOs) || 0, rateR = parseFloat(P.rule) / 100, ownShould = c.completedToDate != null && !isNaN(rateR) && !/50/.test(P.rule) ? r2(c.completedToDate * rateR) : P.ret, released = c.retainage < ownShould - 1;
      add('bad', 'Retainage: pay app holds ' + money(c.retainage) + (R.retText ? ' (' + R.retText + ')' : '') + '; Procore says ' + P.rule + ' = ' + money(P.ret) + '.' + (released ? ' BH does not release retainage on pay apps: accounting releases it at the end of the job, after the owner pays the retainage held, and no retainage pay app is needed. The pay app needs to hold ' + money(P.ret) + ', like any other pay app.' : '') + (xuR ? (released ? ' That is ' : ' The difference is ') + P.rule + ' on ' + money(r2(c.completedToDate - xuR)) + ' billed without the change order(s) Procore does not have.' : '') + (held != null && c.retainage < held - 1 ? ' (CE holds ' + money(held) + ' to date.)' : ''));
    }
    /* retainage CE actually held on each earlier pay request, against Procore's rate (throughout only: a thru-50% cap needs the running total) */
    var early = 0;
    if (ce && pc && P && P.rule && /throughout/i.test(P.rule)) {
      var rate = Number(pc.retainage_percent) / 100, byPr = {};
      (ce.invoices || []).filter(function (x) { return !x.date || String(x.date).slice(0, 10) <= per; }).forEach(function (x) { var k = String(x.number || '').trim(); byPr[k] = byPr[k] || { t: 0, r: 0 }; byPr[k].t += Number(x.total) || 0; byPr[k].r += Number(x.retention) || 0; });
      Object.keys(byPr).forEach(function (k) { var want = r2(byPr[k].t * rate), short = r2(want - byPr[k].r); if (short > 1) { early = r2(early + short); add('bad', k + ': CE held ' + money(r2(byPr[k].r)) + ' retainage on ' + money(r2(byPr[k].t)) + '; ' + P.rule + ' = ' + money(want) + '. ' + money(short) + ' of retainage was paid early; it is held back on this pay app.'); } });
    }
    /* previous */
    if (C && dif(c.previous, C.prev)) { var gap = r2(C.prev - c.previous);
      var expl = early && gap > 0 && Math.abs(gap - early) <= 1;
      add('bad', 'Previous approved applications: pay app ' + money(c.previous) + ', CE ' + money(C.prev) + ' (what BH has paid through ' + (C.lastPr || 'its last invoice') + '); ' + (gap > 0 ? 'short ' : 'over ') + money(Math.abs(gap)) + '.' + (expl ? ' That is the retainage paid early above: the pay app should show what BH actually paid (' + money(C.prev) + ') and hold full retainage, which takes the ' + money(early) + ' back on this pay app.' : '')); }
    if (C && c.completedToDate != null && R.sovSum && dif(R.sovSum.previous, C.ctd)) add('warn', 'Schedule of values "from previous application" totals ' + money(R.sovSum.previous) + '; CE has ' + money(C.ctd) + ' billed.');
    /* what BH would pay, by its own figures */
    if (c.completedToDate != null && C) {
      var xu0 = nn(row.f._UnknownCOs) || 0, ctd0 = r2(c.completedToDate - xu0), ctd = ref != null ? Math.min(ctd0, ref) : ctd0, ret = P && P.ret != null ? P.ret : c.retainage;
      /* BH rules (1 Dec 2026, accounting): every pay app holds retainage at the subcontract rate on everything billed to date, and
         previous payments are what BH actually paid. Retainage paid early on an earlier pay app is held back on this one, so CE
         shows the full retainage held. Retainage is never released on a pay app: the full amount held goes out as one final payment
         after the owner pays, no pay app needed - the amount on the final waiver. */
      var due = r2(ctd - ret - C.prev);
      if (dif(due, c.balanceDue)) add('info', 'Balance due by BH\'s figures: ' + money(due) + ' (completed ' + money(ctd) + (xu0 ? ' without the change order(s) Procore does not have' : '') + ', less retainage ' + (P && P.rule ? P.rule + ' ' : '') + money(ret) + ', less BH paid to date ' + money(C.prev) + ')' + (early ? ', which holds back the ' + money(early) + ' paid early' : '') + '. The pay app asks ' + money(c.balanceDue) + '.' + (K.disc ? ' Less 2% discount.' : ''));
    }
    /* last pay app (bills 100% of the Procore contract): the final retainage the waiver should list, and whether CE held it right */
    R._final = null;
    /* last pay app: billed to date reaches the Procore contract. Change orders Procore has no record of are left out first,
       so a pay app at 100% with an unentered CO (Kone 40425AU010 PR7, CO#4 deduct) still counts as the last one (1 Dec 2026) */
    var xuF = nn(row.f._UnknownCOs) || 0;
    if (pc && P && P.adj != null && c.completedToDate != null && r2(c.completedToDate - xuF) >= P.adj - 1 && /throughout/i.test(P.rule || '')) {
      var rt = Number(pc.retainage_percent) / 100, full = r2(P.adj * rt), prior = C ? r2((C.ctd || 0) * rt) : null, held = C ? r2(C.ret || 0) : null;
      R._final = { rate: pc.retainage_percent, contract: P.adj, full: full, priorBilled: C ? C.ctd : null, priorShould: prior, priorHeld: held, short: held != null ? r2(prior - held) : null, thisHold: held != null ? r2(full - held) : null, waiver: R.finalWaiver, waiverAmt: R.waiverAmount };
      add(R.finalWaiver && (R.waiverAmount == null || dif(R.waiverAmount, full)) ? 'warn' : 'info', 'This pay app bills 100% of the contract' + (xuF ? ' (leaving out the change order(s) Procore does not have)' : '') + '. Final retainage is ' + money(full) + ' (' + pc.retainage_percent + '% of the ' + money(P.adj) + ' contract), paid at closeout; it does not change this pay app.' +
        (R.finalWaiver ? (R.waiverAmount == null ? ' A conditional final lien waiver is attached but lists no amount: it should say ' + money(full) + '.' : dif(R.waiverAmount, full) ? ' The waiver attached says ' + money(R.waiverAmount) + '; it should say ' + money(full) + '.' : ' The waiver attached matches.') : ' No final lien waiver yet: you can ask the sub for a conditional final waiver for ' + money(full) + ' now or later.') +
        (held != null && Math.abs(prior - held) > 1 ? ' CE held ' + money(held) + ' through ' + (C.lastPr || 'its last invoice') + '; ' + pc.retainage_percent + '% of the ' + money(C.ctd) + ' billed is ' + money(prior) + ', so this pay app holds ' + money(r2(full - held)) + ' to bring CE to ' + money(full) + '.' : ''));
    }
    if (R.finalWaiver && !R._final) add('info', 'A conditional final lien waiver is attached. It takes effect on final payment, which for BH is the retainage release accounting makes at the end of the job (no pay app needed), so keep it on file for closeout. No progress waiver is needed unless this job\'s owner requires one.');
    R.checks.filter(function (x) { return !x.ok; }).forEach(function (x) { add('bad', 'Pay app math: ' + x.t); });
    if (!out.some(function (x) { return x.k === 'bad'; })) add('ok', 'No discrepancies against CE or Procore.');
    return out;
  }
  /* the window looks like the sub's portal page: contract tiles, schedule of values, Attachment G - with CE and Procore beside the pay app */
  /* ---------------- SOV by hand (1 Dec 2026) ----------------
     When the PDF's schedule of values can't be read (a scan, an odd layout) - or was read wrong - the lines can be typed
     or pasted from Excel here. They replace the read lines for this check and for Export Attachment G. Nothing is saved. */
  var SOV_COLS = [['desc', 'Description of work'], ['scheduled', 'Scheduled value'], ['previous', 'From previous application'], ['thisPeriod', 'This period'], ['stored', 'Stored materials']];
  var edNum = function (v) { v = String(v == null ? '' : v).trim(); if (!v || /^[-–—$\s]+$/.test(v)) return 0; var n = BHPayRead._num(v); return n == null ? 0 : n; };
  function sovSeed(X, pc) {
    if (X.R.sov.length) return X.R.sov.map(function (l) { return { desc: l.desc, scheduled: l.scheduled, previous: l.previous, thisPeriod: l.thisPeriod, stored: l.stored }; });
    /* start from the Procore commitment's lines and approved change orders: descriptions and scheduled values only */
    var out = ((pc && pc.codes) || []).filter(function (x) { return Number(x.amount); }).map(function (x) { return { desc: x.name || x.code || '', scheduled: Number(x.amount) || 0, previous: 0, thisPeriod: 0, stored: 0 }; });
    ((pc && pc.change_orders) || []).filter(function (x) { return coOk(x, pc) && Number(x.amount); }).forEach(function (x) { out.push({ desc: 'CO #' + x.number + ' ' + String(x.title || '').slice(0, 40), scheduled: Number(x.amount) || 0, previous: 0, thisPeriod: 0, stored: 0 }); });
    return out.length ? out : [{ desc: '', scheduled: 0, previous: 0, thisPeriod: 0, stored: 0 }];
  }
  function sovEditor(X, pc) {
    if (!X.ed) X.ed = sovSeed(X, pc);
    var v = function (n) { return n ? String(n) : ''; }, tot = { scheduled: 0, previous: 0, thisPeriod: 0, stored: 0 };
    X.ed.forEach(function (l) { Object.keys(tot).forEach(function (k) { tot[k] = r2(tot[k] + (Number(l[k]) || 0)); }); });
    var seeded = !X.R.sov.length && ((pc && pc.codes) || []).length;
    return '<div class="pp-sovedit">' +
      '<p class="pp-note">' + (X.R.sov.length ? 'Edit the lines read from the PDF.' : 'The schedule of values could not be read from this PDF. Type the lines from the pay app, or paste them from Excel.' + (seeded ? ' Descriptions and scheduled values start from the Procore commitment; check them against the pay app.' : '')) + '</p>' +
      '<table class="pp-sov"><thead><tr><th>#</th>' + SOV_COLS.map(function (c) { return '<th' + (c[0] === 'desc' ? '' : ' class="num"') + '>' + c[1] + '</th>'; }).join('') + '<th class="num">To date</th><th></th></tr></thead><tbody>' +
      X.ed.map(function (l, i) { return '<tr data-edrow="' + i + '"><td>' + (i + 1) + '</td>' + SOV_COLS.map(function (c) { return '<td' + (c[0] === 'desc' ? '' : ' class="num"') + '><input class="pp-in' + (c[0] === 'desc' ? '' : ' num') + '" data-k="' + c[0] + '" value="' + esc(c[0] === 'desc' ? l.desc || '' : v(l[c[0]])) + '"' + (c[0] === 'desc' ? '' : ' inputmode="decimal" placeholder="0.00"') + ' aria-label="Line ' + (i + 1) + ' ' + c[1] + '"></td>'; }).join('') +
        '<td class="num">' + money(r2((Number(l.previous) || 0) + (Number(l.thisPeriod) || 0) + (Number(l.stored) || 0))) + '</td><td><button class="pp-x" data-soved="del" data-i="' + i + '" title="Remove line" aria-label="Remove line ' + (i + 1) + '">✕</button></td></tr>'; }).join('') +
      '<tr class="tot"><td></td><td>Totals</td><td class="num">' + money(tot.scheduled) + '</td><td class="num">' + money(tot.previous) + '</td><td class="num">' + money(tot.thisPeriod) + '</td><td class="num">' + money(tot.stored) + '</td><td class="num">' + money(r2(tot.previous + tot.thisPeriod + tot.stored)) + '</td><td></td></tr></tbody></table>' +
      '<div class="pp-edacts"><button class="pp-btn pp-btn-sm" data-soved="add">+ Add line</button><button class="pp-btn pp-btn-sm" data-soved="paste">Paste from Excel</button>' +
      '<span class="pp-sp"></span>' + (X.R.sov.length ? '<button class="pp-btn pp-btn-sm" data-soved="cancel">Cancel</button>' : '') + '<button class="pp-btn pp-btn-sm pp-btn-go" data-soved="apply">Use these lines</button></div>' +
      (X.paste ? '<div class="pp-paste"><label>Copy the SOV rows in Excel (description and the amount columns, in pay app order: scheduled, previous, this period, stored) and paste them here. An item no. column, a to-date column and a % column are fine; a total row is skipped.<textarea id="pp-paste" rows="5"></textarea></label><div class="pp-edacts"><button class="pp-btn pp-btn-sm" data-soved="pastecancel">Cancel</button><button class="pp-btn pp-btn-sm pp-btn-go" data-soved="pasteok">Replace lines with pasted rows</button></div></div>' : '') +
      '</div>';
  }
  /* rows pasted from Excel (tab separated) or a PDF copy (2+ spaces): text cell = description; amounts in pay app order */
  function sovPaste(txt) {
    var isAmt = function (s) { return /^\s*\(?-?\s*\$?\s*\(?-?\s*([\d,]*\.?\d+|-)\s*\)?\s*$/.test(s); };
    return String(txt || '').split(/\r?\n/).map(function (ln) {
      if (!ln.trim() || /\btotal\b/i.test(ln)) return null;
      /* Excel keeps a blank cell as an empty column, so a blank amount stays in its place as 0 */
      var tab = ln.indexOf('\t') >= 0;
      var cells = (tab ? ln.split('\t') : ln.split(/\s{2,}/)).map(function (s) { return s.trim(); }).filter(function (s) { return !/%$|#DIV\/0!/i.test(s) && !/^\$$/.test(s) && (tab || s !== ''); });
      var desc = '', amts = [], lead = true;
      cells.forEach(function (s) {
        if (lead) { if (s === '') return; lead = false; if (/^\d{1,3}$/.test(s) && cells.length > 2) { lead = 'item'; return; } }
        if (lead === 'item' && s === '' && !desc && !amts.length) { lead = false; desc = ' '; return; }   // blank description column
        lead = false;
        if (!amts.length && !isAmt(s) && s !== '') { desc = (desc.trim() ? desc.trim() + ' ' : '') + s; return; }
        if (!amts.length && s === '' && !desc) return;
        amts.push(edNum(s));
      });
      desc = desc.trim();
      if (!amts.length) return null;
      if (!desc && amts.every(function (n) { return !n; })) return null;
      return { desc: desc, scheduled: amts[0] || 0, previous: amts[1] || 0, thisPeriod: amts[2] || 0, stored: amts[3] || 0 };
    }).filter(Boolean);
  }
  function sovEdRead(X) {
    document.querySelectorAll('#pay-check [data-edrow]').forEach(function (tr) {
      var l = X.ed[+tr.dataset.edrow]; if (!l) return;
      tr.querySelectorAll('input[data-k]').forEach(function (inp) { l[inp.dataset.k] = inp.dataset.k === 'desc' ? inp.value.trim() : edNum(inp.value); });
    });
  }
  function sovEdAction(act, i) {
    var X = H.check; if (!X) return;
    if (X.ed) sovEdRead(X);
    if (act === 'edit') { X.ed = null; X.ed = sovSeed(X, null); }
    else if (act === 'add') X.ed.push({ desc: '', scheduled: 0, previous: 0, thisPeriod: 0, stored: 0 });
    else if (act === 'del') { X.ed.splice(+i, 1); if (!X.ed.length) X.ed.push({ desc: '', scheduled: 0, previous: 0, thisPeriod: 0, stored: 0 }); }
    else if (act === 'paste') X.paste = true;
    else if (act === 'pastecancel') X.paste = false;
    else if (act === 'pasteok') { var rows = sovPaste(($('#pp-paste') || {}).value); if (!rows.length) { D().msg('No rows with amounts found in what was pasted.', true); return; } X.ed = rows; X.paste = false; }
    else if (act === 'cancel') { X.ed = null; X.paste = false; }
    else if (act === 'apply') {
      var L = X.ed.filter(function (l) { return l.desc || l.scheduled || l.previous || l.thisPeriod || l.stored; });
      if (!L.length) { D().msg('Enter at least one line.', true); return; }
      var R = X.R;
      R.sov = L.map(function (l, k) { var td = r2((l.previous || 0) + (l.thisPeriod || 0) + (l.stored || 0)); return { item: k + 1, desc: l.desc, scheduled: l.scheduled || 0, previous: l.previous || 0, thisPeriod: l.thisPeriod || 0, stored: l.stored || 0, toDate: td, pct: l.scheduled ? r2(td / l.scheduled * 100) : null }; });
      R._manualSov = true; R.sovTotal = null; R.sovSum = null; R.notes = (R.notes || []).filter(function (n) { return !/schedule of values/i.test(n); });
      BHPayRead.arith(R); X.ed = null; X.paste = false;
    }
    var ov = $('#pay-check'), sc = ov ? ov.scrollTop : 0; renderCheck(); if (ov) ov.scrollTop = sc;
    if (act === 'paste') { var ta = $('#pp-paste'); if (ta) ta.focus(); }
  }

  /* OCR library, loaded only when a scanned PDF comes in (files in /contracts/ocr/, ~11 MB, cached by the browser) */
  var ocrP = null;
  function loadOcr() {
    if (window.Tesseract) return Promise.resolve();
    if (!ocrP) ocrP = new Promise(function (ok, no) { var s = document.createElement('script'); s.src = '/contracts/ocr/tesseract.min.js'; s.onload = function () { ok(); }; s.onerror = function () { ocrP = null; no(new Error('The OCR reader did not load.')); }; document.head.appendChild(s); });
    return ocrP;
  }
  /* cover figures by hand (4 Dec 2026): for a scan OCR could not read, or any figure read wrong */
  var FED = [['subcontract', 'Subcontract no.', 't'], ['payRequest', 'Pay request #', 't'], ['periodEnding', 'Period ending', 'd'], ['retText', 'Retainage as written (e.g. 5% thru 50%)', 't'],
    ['original', '1. Original contract'], ['changeOrders', '2. Approved change orders'], ['adjusted', '3. Adjusted contract'], ['workInPlace', '4. Value of work in place'], ['stored', '5. Stored materials'],
    ['completedToDate', '6. Total completed & stored to date'], ['retainage', '7. Less retainage'], ['totalLessRet', '8. Total less retainage'], ['previous', '9. Less previous payments'], ['balanceDue', '10. Balance due this estimate']];
  function coverEditor(R) {
    var c = R.cover || {}, v = function (k, t) { var x = t ? R[k] : c[k]; return x == null ? '' : String(x); };
    return '<div class="pp-fedit"><p class="pp-note">' + (R.scan && R.ocrFailed ? 'This PDF is a scan and the OCR reader could not run (' + esc(R.ocrFailed) + '). Type the figures from the Attachment G.' : R.scan ? 'Figures read by OCR from a scanned PDF. Check each one against the PDF, fix any that are wrong, then use them.' : 'Correct any figure read wrong. Nothing is saved; the check and Export Attachment G use these.') + '</p><div class="pp-fgrid">' +
      FED.map(function (f) { var t = f[2]; return '<label><span>' + esc(f[1]) + '</span><input class="pp-in' + (t ? '' : ' num') + '" data-fk="' + f[0] + '"' + (t === 'd' ? ' type="date"' : t ? '' : ' inputmode="decimal" placeholder="0.00"') + ' value="' + esc(t ? v(f[0], 1) : v(f[0])) + '"></label>'; }).join('') +
      '</div><div class="pp-edacts"><span class="pp-sp"></span>' + (Object.keys(c).length ? '<button class="pp-btn pp-btn-sm" data-fed="cancel">Cancel</button>' : '') + '<button class="pp-btn pp-btn-sm pp-btn-go" data-fed="apply">Use these figures</button></div></div>';
  }
  function coverEdAction(act) {
    var X = H.check; if (!X) return;
    if (act === 'open') X.fed = true;
    else if (act === 'cancel') X.fed = false;
    else if (act === 'apply') {
      var R = X.R; R.cover = R.cover || {};
      document.querySelectorAll('#pay-check [data-fk]').forEach(function (inp) {
        var k = inp.dataset.fk, f = FED.find(function (x) { return x[0] === k; }), s = inp.value.trim();
        if (f[2]) R[k] = k === 'subcontract' ? s.toUpperCase() : s; else R.cover[k] = s === '' ? null : edNum(s);
      });
      var m = String(R.retText || '').match(/(\d+(?:\.\d+)?)\s*%/); R.retPct = m ? Number(m[1]) : null;
      R._manualCover = true; R.notes = (R.notes || []).filter(function (n) { return !/no text/i.test(n); });
      BHPayRead.arith(R); X.fed = false;
    }
    var ov = $('#pay-check'), sc = ov ? ov.scrollTop : 0; renderCheck(); if (ov) ov.scrollTop = sc;
  }

  /* retainage at a glance, top of the check window (1 Dec 2026): the rule, what this pay app should hold by BH's figures
     (rate x completed to date, capped at the Procore contract; thru 50% caps the base at half the contract), what it holds,
     what CE has held, and the final retainage on the full contract */
  function retStrip(R, P, C) {
    var c = R.cover || {}; if (!P || !P.rule) return '<div class="pp-ret"><div><span>Retainage</span><b>Not set on the Procore commitment</b></div>' + (c.retainage != null ? '<div><span>Pay app holds</span><b>' + money(c.retainage) + '</b></div>' : '') + '</div>';
    var rate = parseFloat(P.rule) / 100, thru50 = /50/.test(P.rule), adj = P.adj;
    /* change orders the pay app bills that Procore doesn't have are left out of the base (checkFindings sets R._unkCo) */
    var U = R._unkCo && R._unkCo.amt ? R._unkCo : null, billed = c.completedToDate != null ? r2(c.completedToDate - (U ? U.amt : 0)) : null;
    var base = billed != null ? (adj != null ? Math.min(billed, adj) : billed) : null;
    var capped = base != null && thru50 && adj ? Math.min(base, adj / 2) : base, should = capped != null ? r2(capped * rate) : null;
    var fin = adj != null ? r2((thru50 ? adj / 2 : adj) * rate) : null, off = should != null && c.retainage != null && Math.abs(should - c.retainage) > 1;
    var how = base == null ? '' : (Math.round(rate * 10000) / 100) + '% × ' + money(capped) + (thru50 ? ' (completed to date, up to 50% of the contract)' : ' completed to date') + (billed != null && adj != null && billed > adj + 1 ? ', capped at the Procore contract' : '') + (U ? ', leaving out ' + U.names.join(', ') + ' (' + money(U.amt) + ', not in Procore)' : '');
    return '<div class="pp-ret">' +
      '<div><span>Retainage (Procore)</span><b>' + esc(P.rule) + '</b></div>' +
      '<div><span>This pay app should hold</span><b>' + (should == null ? '—' : money(should)) + '</b><i>' + esc(how) + '</i></div>' +
      '<div' + (off ? ' class="off"' : '') + '><span>Pay app holds</span><b>' + (c.retainage == null ? '—' : money(c.retainage)) + '</b><i>' + (c.retainage == null ? '' : off ? (c.retainage < should ? 'short ' : 'over ') + money(Math.abs(r2(should - c.retainage))) : 'matches ✓') + '</i></div>' +
      (C && C.ret != null ? '<div><span>CE held to date</span><b>' + money(C.ret) + '</b><i>through ' + esc(C.lastPr || 'last invoice') + '</i></div>' : '') +
      (fin != null ? '<div><span>Final retainage</span><b>' + money(fin) + '</b><i>' + (Math.round(rate * 10000) / 100) + '% of the ' + money(adj) + ' contract' + (thru50 ? ', first 50%' : '') + ', paid at closeout</i></div>' : '') +
      '</div>';
  }

  function renderCheck() {
    var el = $('#pay-check'), X = H.check; if (!el || !X) return;
    var R = X.R, c = R.cover, num = String(R.subcontract || R.project || '').trim().toUpperCase(), A = H.apd || { cm: {}, ce: {} }, pc = A.cm[num], ce = A.ce[num];
    var row = X.row ? X.row : { id: 'upload', f: { Subcontract: num, PayRequest: R.payRequest, PeriodEnding: R.periodEnding, OriginalContract: c.original, ChangeOrders: c.changeOrders, AdjustedContract: c.adjusted,
      CompletedToDate: c.completedToDate, RetainageHeld: c.retainage, PreviousPayments: c.previous, BalanceDue: c.balanceDue, SOVLines: R.sov.length ? JSON.stringify(R.sov.map(function (l) { return { k: l.item, prev: l.previous, this: l.thisPeriod, stored: l.stored }; })) : '' } };
    var U0 = unknownCos(R.sov, pc); if (U0.amt) row = Object.assign({}, row, { f: Object.assign({}, row.f, { _UnknownCOs: U0.amt }) });
    var K = compare(row), F = checkFindings(R, K, num, row), C = K.ce || {}, P = K.pc || {};
    var icon = { bad: '✗', warn: '!', info: 'i', ok: '✓' }, dif = function (a, b) { return a != null && b != null && Math.abs(a - b) > 1; };
    var d = function (s) { return s ? new Date(String(s).slice(0, 10) + 'T12:00:00').toLocaleDateString('en-US') : ''; };
    var who = (pc && pc.vendor) || (ce && ce.vendor) || R.from || '', jobNo = (pc && pc.project_number) || (ce && ce.job) || '', jobName = (pc && pc.project) || (ce && ce.job_name) || R.projectName || '';
    var bad = F.filter(function (x) { return x.k === 'bad'; }).length;
    var tile = function (lab, v, refs, sub) {
      var off = refs.some(function (r) { return dif(v, r[1]); });
      return '<div class="pp-tile' + (off ? ' off' : '') + '"><div class="pp-lab">' + esc(lab) + '</div><div class="pp-val">' + (v == null ? '—' : money(v)) + '</div>' +
        refs.filter(function (r) { return r[1] != null; }).map(function (r) { return '<div class="pp-ref' + (dif(v, r[1]) ? ' off' : '') + '">' + esc(r[0]) + ' ' + money(r[1]) + (dif(v, r[1]) ? '' : ' ✓') + '</div>'; }).join('') + (sub ? '<div class="pp-ref">' + esc(sub) + '</div>' : '') + '</div>';
    };
    var coLines = ((pc && pc.change_orders) || []).map(function (x) {
      var m = ((ce && ce.change_orders) || []).find(function (y) { return Math.abs((Number(y.amount) || 0) - (Number(x.amount) || 0)) <= 1; });
      var ceSt = m ? (m.status || '') + (m.date_approved ? ' ' + d(m.date_approved) : '') : 'not in CE';
      var mismatch = coOk(x, pc) && (!m || !/approv/i.test(m.status || ''));
      return '<div class="pp-co' + (mismatch ? ' off' : '') + '">CO ' + esc(x.number) + ' ' + esc(String(x.title || '').slice(0, 70)) + ' (' + money(Number(x.amount) || 0) + ') · Procore: ' + esc(x.state || x.status || '') + (x.approved_date ? ' ' + d(x.approved_date) : '') + ' · CE: ' + esc(ceSt) + '</div>';
    }).join('');
    var S = R.sovSum || {}, overLine = function (l) { return l.toDate > l.scheduled + 1 || Math.abs(r2(l.previous + l.thisPeriod + l.stored) - l.toDate) > 1; };
    var sov = R.sov.length ? '<table class="pp-sov"><thead><tr><th>Item no.</th><th>Description of work</th><th class="num">Scheduled value</th><th class="num">Work completed from previous application</th><th class="num">Work completed this period</th><th class="num">Stored materials</th><th class="num">Total completed to date</th><th class="num">%</th></tr></thead><tbody>' +
      R.sov.map(function (l) { return '<tr' + (overLine(l) ? ' class="off"' : '') + '><td>' + (/^CO\b|CO\s*#/i.test(l.desc) ? '<b>CO</b>' : l.item) + '</td><td>' + esc(l.desc) + '</td><td class="num">' + money(l.scheduled) + '</td><td class="num">' + money(l.previous) + '</td><td class="num">' + (l.thisPeriod ? money(l.thisPeriod) : '<span class="mut">—</span>') + '</td><td class="num">' + (l.stored ? money(l.stored) : '<span class="mut">—</span>') + '</td><td class="num">' + money(l.toDate) + '</td><td class="num">' + (l.pct != null ? Math.round(l.pct) + '%' : '') + '</td></tr>'; }).join('') +
      '<tr class="tot"><td></td><td>Totals</td><td class="num">' + money(S.scheduled) + '</td><td class="num">' + money(S.previous) + '</td><td class="num">' + money(S.thisPeriod) + '</td><td class="num">' + money(S.stored) + '</td><td class="num">' + money(S.toDate) + '</td><td class="num">' + (S.scheduled ? Math.round(S.toDate / S.scheduled * 100) + '%' : '') + '</td></tr></tbody></table>' +
      (C.ctd != null ? '<p class="pp-note' + (dif(S.previous, C.ctd) ? ' off' : '') + '">"From previous application" totals ' + money(S.previous) + '; CE has ' + money(C.ctd) + ' billed through ' + esc(C.lastPr || 'its last invoice') + '.</p>' : '')
      : '';
    if (X.ed || !R.sov.length) sov = sovEditor(X, pc);
    else sov += '<p class="pp-note"><button class="pp-btn pp-btn-sm" data-soved="edit">Edit lines</button>' + (R._manualSov ? ' <span class="mut">Entered by hand.</span>' : '') + '</p>';
    el._summary = 'Pay app check - ' + num + ' ' + (who ? who + ' ' : '') + '- Pay App #' + (R.payRequest || '?') + ', period ending ' + d(R.periodEnding) + '\n' + F.map(function (x) { return '- ' + x.t; }).join('\n');
    el.innerHTML = '<div class="pp-win" role="dialog" aria-modal="true" aria-label="Pay app check">' +
      '<div class="pp-bar"><div><div class="pp-brand"><span class="pp-sq" aria-hidden="true"></span>BAILEY-HARRIS CONSTRUCTION</div><div class="pp-sub">' + (X.row ? 'PM review · ' + esc(X.row.f.Status || '') : 'Uploaded for the sub') + ' · ' + esc(who) + ' · period ending <b>' + esc(d(R.periodEnding) || '?') + '</b> · ' + esc(X.file) + '</div></div>' +
      '<div class="pp-acts">' + (R._final ? '<button class="pp-btn" data-exportw title="Download BH\'s conditional final lien waiver, filled in for the final retainage">Export final lien waiver</button>' : '') + '<button class="pp-btn" data-exportg title="Download BH\'s Excel Attachment G for this subcontract, filled with BH\'s figures (Procore contract and change orders, CE previous payments) and this pay app\'s schedule of values">Export Attachment G</button><button class="pp-btn" data-copychk>Copy findings</button><button class="pp-btn" data-closechk aria-label="Close">Close ✕</button></div></div>' +
      '<div class="pp-body"><div class="pp-card">' +
      '<div class="pp-kick">ATTACHMENT G · APPLICATION FOR PAYMENT · PAY APP #' + esc(R.payRequest || '?') + '</div>' +
      '<h2 class="pp-h">' + esc((jobNo ? jobNo + ' ' : '') + jobName) + '</h2>' +
      '<div class="pp-meta">Subcontract ' + esc(num || '?') + ' · ' + esc(who) + (K.disc ? ' <span class="pp-badge">2% DISCOUNT</span>' : '') + (!pc && !ce ? ' <span class="pp-badge bad">NOT FOUND IN CE OR PROCORE</span>' : '') + '</div>' +
      retStrip(R, P, C) +
      '<div class="pp-alert' + (bad ? ' bad' : ' ok') + '"><b>' + (bad ? bad + ' discrepanc' + (bad > 1 ? 'ies' : 'y') + ' to resolve.' : 'No discrepancies against CE or Procore.') + '</b><ul class="hub-findings">' + F.filter(function (x) { return x.k !== 'ok'; }).map(function (x) { return '<li class="' + x.k + '"><span aria-hidden="true">' + icon[x.k] + '</span> ' + esc(x.t) + '</li>'; }).join('') + '</ul></div>' +
      '<h3 class="pp-sec">1 · Contract <span>· ' + (R._manualCover ? 'figures entered by hand' : R.scan ? 'read by OCR from a scanned PDF: check against the PDF' : 'as submitted') + ', with BH\'s records beside it</span>' + (X.fed ? '' : ' <button class="pp-btn pp-btn-sm" data-fed="open">Edit figures</button>') + '</h3>' + (X.fed ? coverEditor(R) : '') +
      '<div class="pp-tiles">' + tile('1 · Original contract', c.original, [['CE', C.orig], ['Procore', P.orig]]) + tile('2 · Approved change orders', c.changeOrders, [['CE', C.cos], ['Procore', P.cos]], 'approved as of today') +
        tile('3 · Adjusted contract', c.adjusted, [['CE', C.adj], ['Procore', P.adj]]) + tile('9 · Previous approved applications', c.previous, [['CE', C.prev]], C.lastPr ? 'certified through ' + C.lastPr : '') + '</div>' + coLines +
      '<h3 class="pp-sec">2 · Schedule of values <span>· ' + (R._manualSov ? 'entered by hand' : R.sov.length ? 'read from the PDF' : 'could not be read from the PDF') + '</span></h3>' + sov +
      '<h3 class="pp-sec">3 · Attachment G <span>· pay app, CE and Procore</span></h3>' + compareTable(row, K, false) +
      (R._final ? (function (F) { var fr = function (l, v, n, off) { return '<tr' + (off ? ' class="off"' : '') + '><td>' + esc(l) + (n ? '<div class="mut small">' + esc(n) + '</div>' : '') + '</td><td class="num">' + (v == null ? '—' : money(v)) + '</td></tr>'; };
        return '<h3 class="pp-sec">4 · Final retainage <span>· last pay app: what the final lien waiver should list</span></h3><table class="pp-sov pp-final"><tbody>' +
          fr('Procore contract', F.contract) + fr('Retainage at ' + F.rate + '% (Procore)', F.full, 'What CE should hold after this pay app, and the final waiver amount') +
          (F.priorHeld != null ? fr('CE held through the last pay app', F.priorHeld, Math.abs(F.short) <= 1 ? 'Matches Procore: ' + F.rate + '% of ' + money(F.priorBilled) + ' billed' : '') +
            (Math.abs(F.short) > 1 ? fr('Should have been held (' + F.rate + '% of ' + money(F.priorBilled) + ' billed)', F.priorShould, F.short > 1 ? 'Short ' + money(F.short) + ': retainage paid early' : 'Over ' + money(-F.short) + ': more retainage held than the rate', true) + fr('This pay app holds', F.thisHold, 'Brings CE to ' + money(F.full)) : '') : '') +
          '<tr class="tot"><td>Final lien waiver amount <button class="bh-btn-outline small" data-exportw style="margin-left:10px">Export final lien waiver</button></td><td class="num">' + money(F.full) + '</td></tr>' +
          fr('Waiver attached', F.waiver ? F.waiverAmt : null, F.waiver ? (F.waiverAmt == null ? 'Final waiver attached, no amount filled in' : (Math.abs(F.waiverAmt - F.full) > 1 ? 'Does not match' : 'Matches')) : 'None yet: the PM can ask for one now or later', !F.waiver || F.waiverAmt == null || Math.abs(F.waiverAmt - F.full) > 1) +
          '</tbody></table>'; })(R._final) : '') +
      '<details class="hub-chk-more"><summary>Pay app arithmetic (' + R.checks.filter(function (x) { return x.ok; }).length + ' of ' + R.checks.length + ' pass)</summary><ul class="hub-findings">' + R.checks.map(function (x) { return '<li class="' + (x.ok ? 'ok' : 'bad') + '"><span aria-hidden="true">' + (x.ok ? '✓' : '✗') + '</span> ' + esc(x.t) + '</li>'; }).join('') + '</ul></details>' +
      (X.row ? reviewFoot(X.row) : '') + (R.notes && R.notes.length ? '<p class="mut small">' + esc(R.notes.join(' ')) + '</p>' : '') +
      '<p class="pp-foot">' + (X.row ? 'Figures read from the pay app on file.' : 'Read from the PDF in your browser: nothing is saved or sent.') + ' CE as of ' + esc(String(A.ceAsOf || '?').slice(0, 10)) + '; Procore from the commitments pull ' + esc(String(A.cmAsOf || '?').slice(0, 16).replace('T', ' ')) + '. If a figure looks wrong, check it against the PDF.</p>' +
      '</div></div></div>';
    var cl = el.querySelector('[data-closechk]'); if (cl) cl.focus();
  }


  /* Export Attachment G (1 Dec 2026): BH's Excel template from the Operations commitments folder, picked by the subcontract's
     retainage, filled as is with BH's figures - Procore contract and COs approved by the period end, CE previous payments, the
     pay app's schedule of values. The template's own formulas do retainage and balance due. Nothing is saved or sent. */
  var OPS_G = null;
  async function opsTemplate(name, dir) {
    var G = D().G, host = 'baileyharris.sharepoint.com';
    if (!OPS_G) { var s = await G('/sites/' + host + ':/sites/Operations?$select=id'), d = await G('/sites/' + s.id + '/drives?$select=id,name');
      OPS_G = ((d.value || []).find(function (x) { return x.name === 'Documents'; }) || d.value[0]).id; }
    var r = await G('/drives/' + OPS_G + '/root:/' + encPath((dir || '03 Forms and Templates/Contract Documents/Commitments') + '/' + name) + ':/content', true);
    return new Uint8Array(await r.arrayBuffer());
  }
  async function exportG() {
    var X = H.check; if (!X || H.busy) return;
    var R = X.R, c = R.cover, num = String(R.subcontract || '').trim().toUpperCase(), A = H.apd || { cm: {}, ce: {} }, pc = A.cm[num], ce = A.ce[num];
    var btn = $('[data-exportg]');
    try {
      if (!pc) throw new Error('Subcontract ' + (num || '?') + ' is not in the Procore commitments pull, so its retainage and contract are unknown.');
      var pct = Number(pc.retainage_percent), thru = /50/.test(pc.retainage_duration || '') && /thru|through/i.test(pc.retainage_duration || '');
      if ([5, 10].indexOf(pct) < 0) throw new Error('No Attachment G template for ' + (isNaN(pct) ? 'no' : pct + '%') + ' retainage (templates: 5% and 10%, throughout or thru 50%).');
      H.busy = true; if (btn) { btn.disabled = true; btn.textContent = 'Building…'; }
      var tplName = 'Attachment G - Subs Pay App - ' + pct + (thru ? ' thru 50' : '') + '.xlsx';
      var K = compare(X.row || { id: 'upload', f: { Subcontract: num, PayRequest: R.payRequest, PeriodEnding: R.periodEnding, CompletedToDate: c.completedToDate, BalanceDue: c.balanceDue } });
      var per = String(R.periodEnding || (X.row && X.row.f.PeriodEnding) || '').slice(0, 10);
      var cos = (pc.change_orders || []).filter(function (x) { return coOk(x, pc) && (!x.approved_date || String(x.approved_date).slice(0, 10) <= coAsOf()); }).map(function (x) { return String(x.number || ''); }).filter(Boolean).sort();
      var pd = per ? per.slice(5, 7) + '/' + per.slice(8, 10) + '/' + per.slice(2, 4) : '';
      var d = { sub: pc.vendor || R.from || '', project: pc.project || R.projectName || '', jobNo: pc.project_number || '', subNo: num,
        costCode: (pc.codes || []).map(function (x) { return x.code + (x.type ? '.' + x.type : ''); }).join(', '),
        pr: R.payRequest ? Number(R.payRequest) : null, periodEnd: pd,
        original: K.pc && K.pc.orig != null ? K.pc.orig : c.original, cos: K.pc && K.pc.cos != null ? K.pc.cos : c.changeOrders,
        coFrom: cos[0] || '', coTo: cos.length > 1 ? cos[cos.length - 1] : '', previous: K.ce && K.ce.prev != null ? K.ce.prev : c.previous,
        lines: (R.sov || []).map(function (l) { return { desc: l.desc, scheduled: l.scheduled, prev: l.previous, this: l.thisPeriod, stored: l.stored }; }) };
      if (!d.lines.length) throw new Error('No schedule of values lines to fill in.');
      var out = await BHPayG.build(JSZip, await opsTemplate(tplName), d);
      var name = 'Attachment G - ' + num + ' - Pay App ' + (d.pr || '') + ' - ' + String(d.sub).replace(/[\\/:*?"<>|]+/g, '').replace(/[.\s]+$/, '') + '.xlsx';
      var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); a.download = name;
      document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
      D().msg('Downloaded ' + name + ' (' + tplName + ', BH figures: previous payments ' + money(d.previous) + '). Excel recalculates retainage and the balance due when it opens.');
    } catch (e) { D().msg('Could not export the Attachment G: ' + e.message, true); }
    H.busy = false; if (btn) { btn.disabled = false; btn.textContent = 'Export Attachment G'; }
  }

  /* Export final lien waiver (1 Dec 2026): only on a pay app that bills 100% of the contract. BH's "Subcontractor Conditional Final
     Lien Waiver.docx" (Operations > 03 Forms and Templates > Financial Templates > Lien Waivers), as is, with the job, location
     (Procore project), owner (compliance data), commitment, claimant and the final retainage amount. Architect is not in any
     shared file, so it is left for the PM. Nothing is saved or sent. */
  async function compRows() {
    if (H.compRows) return H.compRows;
    var s = await gcall('GET', '/sites/' + SP_HOST + ':' + RES_SITE + '?$select=id'); if (!s.ok) return [];
    var r = await gcall('GET', '/sites/' + s.body.id + '/drive/root:/' + encPath('Compliance Dashboard/compliance_data.json') + ':/content');
    H.compRows = r.ok && r.body && r.body.rows ? r.body.rows : []; return H.compRows;
  }
  async function exportWaiver() {
    var X = H.check; if (!X || H.busy) return;
    var R = X.R, F = R._final, num = String(R.subcontract || '').trim().toUpperCase(), A = H.apd || { cm: {}, ce: {} }, pc = A.cm[num];
    var btns = document.querySelectorAll('[data-exportw]');
    try {
      if (!F || !pc) throw new Error('This pay app does not bill 100% of a Procore subcontract, so there is no final retainage to put on a waiver.');
      H.busy = true; btns.forEach(function (b) { b.disabled = true; b.textContent = 'Building…'; });
      var jobNo = String(pc.project_number || ''), pj = (D().S.projects || []).find(function (p) { return String(p.project_number || '').toUpperCase() === jobNo.toUpperCase(); }) || {};
      var cr = (await compRows().catch(function () { return []; })).find(function (x) { return String(x.project_number || '').toUpperCase() === jobNo.toUpperCase(); }) || {};
      var addr = String(cr.project_address || '').split(',').map(function (x) { return x.trim(); });
      var d = { amount: F.full.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }), fields: {
        jobname: (jobNo + ' ' + (pc.project || '')).trim(), jobcity: pj.city || addr[1] || '', jobstate: pj.state_code || (addr[2] || '').split(' ')[0] || '',
        cusname: cr.project_owner || '', jobudf_architectfirm: '', connum: num, venname: pc.vendor || R.from || '' } };
      var out = await BHPayG.buildWaiver(JSZip, await opsTemplate('Subcontractor Conditional Final Lien Waiver.docx', '03 Forms and Templates/Financial Templates/Lien Waivers'), d);
      var name = 'Conditional Final Lien Waiver - ' + num + ' - ' + String(d.fields.venname).replace(/[\\/:*?"<>|]+/g, '').replace(/[.\s]+$/, '') + '.docx';
      var a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })); a.download = name;
      document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
      D().msg('Downloaded ' + name + ' for $' + d.amount + '.' + (d.fields.cusname ? '' : ' Owner not found in the compliance data: fill it in.') + ' Architect is left blank to fill in.');
    } catch (e) { D().msg('Could not export the lien waiver: ' + e.message, true); }
    H.busy = false; btns.forEach(function (b) { b.disabled = false; b.textContent = 'Export final lien waiver'; });
  }
  /* drop a PDF anywhere on the Pay apps tab */
  document.addEventListener('dragover', function (e) { if (e.target.closest && e.target.closest('#v-pay') && e.dataTransfer && [].indexOf.call(e.dataTransfer.types || [], 'Files') >= 0) { e.preventDefault(); } });
  document.addEventListener('drop', function (e) { var v = e.target.closest && e.target.closest('#v-pay'); if (!v || !e.dataTransfer || !e.dataTransfer.files || !e.dataTransfer.files[0]) return; e.preventDefault(); checkPdf(e.dataTransfer.files[0]); });

  window.BHHub = {
    numCheck: function (c, ep) { return numCheck(c, ep); },
    readJson: function (p, d) { return readJson(p, d); }, apData: function () { return apData(); }, writeJson: function (p, o) { return writeJson(p, o); },
    refreshBuy: function () { H.lines = {}; if (H.view === 'commitments' && D() && D().S.project) renderBuy().catch(function (e) { D().msg(e.message, true); }); },
    sovAsk: function (c, to, opts) { return sovAsk(c, to, opts); },
    job: function () { H.sov = null; H.rows = null; H.sel = null; H.job = null; H.lines = {}; H.open = {}; H.period = null; summary(); if (H.view !== 'prime') this.show(H.view); },
    summary: summary,
    signedIn: function () { if (H.view === 'pay') loadMine(); },
    ready: function () { var m = location.hash.match(/^#pay\/item\/(\d+)/); if (m || H.pendingId) openPay(m ? m[1] : H.pendingId); },
    show: function (v) { H.view = v; if (v === 'pay' && D() && D().account()) loadMine(); if (!D() || !D().S.project) return; if (v === 'commitments' && window.BHSetup) window.BHSetup.ensure(); if (v === 'commitments') renderBuy().catch(function (e) { D().msg(e.message, true); }); else if (v === 'pay') loadPay(false); else if (v === 'email') loadEmail(); }
  };
})();
