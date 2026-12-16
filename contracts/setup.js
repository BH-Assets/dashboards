/* Project Hub - SETUP LIST (PM request 1, 9 Dec 2026).
   A job's planned commitments, started from its budget before anything is in Procore.
   - Budget: Resources › Compliance Dashboard/snapshot_lines/<job>.json (import_snapshot_lines.js; the same file the
     Project Information dashboard reads). current.rows = { "09-720 - Wall Coverings": [budget, JTD, committed, EAC] },
     current.types = { same key: { S: [budget, committed], ... } }. No Procore call.
   - Buyout rules (claude/buyout-by-cost-code.md): leave out 00 allowances, 01 general conditions, 50 reserve and 90 fee;
     self-perform types L, T and P are not bought out; a code is bought out when committed >= 95% of its buyout budget.
   - Saved per job on the APDesk site: hub/setup/<job>.json (read and written through BHHub.readJson / writeJson).
   - Ready rows become normal New commitment cards (BHDesk.addRows); a created card marks its row Created.
   - Export to the bulk template / fill from a workbook, so a PM can move between the list and Excel. */
(function () {
  'use strict';
  var D = function () { return window.BHDesk; }, HB = function () { return window.BHHub; };
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var esc = function (s) { return D().esc(s); }, money = function (v) { return D().money(v); };
  var r2 = function (v) { return Math.round(Number(v || 0) * 100) / 100; };
  var SITE_O = (function (s) { s = String(s || ''); return /dumpster|roll[- ]?off|porta[- ]?(john|let|potty)|portalet|portable toilet|temporary toilet|toilet rental|holding tank|handwash|hand[- ]wash|trailer/i.test(s) && !/partition|accessor|fixture|compartment/i.test(s); });   // dumpsters, portable toilets, handwash, holding tanks, trailers; not toilet partitions/accessories (11 Dec 2026)
  var SKIP = /^(00|01|50|90)-/, SELF = { L: 1, T: 1, P: 1 };
  var TYPE_OPTS = [['', 'Pick…'], ['LF', 'Long Form'], ['SF', 'Short Form'], ['PSA', 'PSA'], ['POON', 'PO on site'], ['POOFF', 'PO off site']];
  var TYPE_LABEL = { LF: 'Long Form', SF: 'Short Form', PSA: 'PSA', POON: 'PO on site', POOFF: 'PO off site' };
  var STATUS = [['planned', 'Planned'], ['ready', 'Ready'], ['notbuying', 'No commitment needed'], ['created', 'Created']];
  /* why a code needs no commitment (Tiffany, 9-10 Dec 2026: everything is bought out somehow, not always on a commitment). The row stays, so the code is accounted for and is not re-added */
  var REASONS = [['', 'Pick a reason…'], ['direct', 'Bought direct, invoiced to cost (e.g. HD Supply)'], ['included', 'Included in another commitment'], ['self', 'Self-performing'], ['owner', 'By owner / others'], ['removed', 'Scope removed'], ['other', 'Other']];
  var reasonText = function (r) { var n = r.notBuying || {}, o = REASONS.find(function (x) { return x[0] === n.reason; }); return (o && n.reason ? o[1] : 'No reason given') + (n.reason === 'included' && n.inRef ? ' (Ref ' + n.inRef + ')' : '') + (n.note ? ': ' + n.note : ''); };
  var live = function (r) { return r.status === 'planned' || r.status === 'ready'; };
  /* amounts shown with commas (11 Dec 2026); typed values are read back without them */
  var fmtN = function (v) { if (v === '' || v == null || isNaN(Number(v))) return v == null ? '' : v; return Number(v).toLocaleString('en-US', { minimumFractionDigits: Number(v) % 1 ? 2 : 0, maximumFractionDigits: 2 }); };
  var linesSum = function (r) { return r2(r.lines.reduce(function (s, l) { return s + (Number(l.amount) || 0); }, 0)); };
  var hasAmt = function (r) { return r.amount !== '' && r.amount != null && !isNaN(Number(r.amount)); };
  /* the budget left on a code + type (budget - committed, as of the budget file) */
  var TYPES_CT = function () { return ((D().S.ref || {}).types || []).filter(function (t) { return t.code && !/do not use/i.test(t.name || ''); }).map(function (t) { return String(t.code).toUpperCase(); }); };
  function budgetLeft(code, ctype) {
    var c = X.budget && X.budget.codes && X.budget.codes.find(function (x) { return x.code === code; }); if (!c) return null;
    var l = c.lines.find(function (x) { return x.ctype === ctype; }) || (!ctype ? c.lines[0] : null); return l ? r2(l.budget - l.committed) : null;
  }
  /* code + type planned on more than one live row, beyond the budget left */
  function overPlanned() {
    var m = {};
    (X.file.rows || []).forEach(function (r) { if (!live(r)) return; r.lines.forEach(function (l) { var k = l.code + '|' + l.ctype; (m[k] = m[k] || { amt: 0, refs: [] }).amt += Number(l.amount) || 0; if (m[k].refs.indexOf(r.ref) < 0) m[k].refs.push(r.ref); }); });
    var out = {}; Object.keys(m).forEach(function (k) { var p = k.split('|'), left = budgetLeft(p[0], p[1]); if (m[k].refs.length > 1 && left != null && m[k].amt > left + 0.5) out[k] = { amt: r2(m[k].amt), refs: m[k].refs, left: left }; });
    return out;
  }
  var X = { pid: null, file: null, budget: null, sel: {}, busy: false, dirty: false, loadedAt: '', saveT: null, open: true };
  var pnKey = function (pn) { return String(pn || '').replace(/[^A-Za-z0-9_-]/g, '_'); };
  var path = function () { return 'hub/setup/' + pnKey(D().S.project.project_number) + '.json'; };
  var who = function () { var a = D().account && D().account(); return (a && (a.name || a.username)) || 'PM'; };

  /* ---------- budget (shared snapshot_lines file) ---------- */
  async function loadBudget() {
    var P = D().S.project, G = D().G, s = await G('/sites/baileyharris.sharepoint.com:/sites/Resources?$select=id');
    var get = async function (n) { var r = await G('/sites/' + s.id + '/drive/root:/' + ['Compliance Dashboard', 'snapshot_lines', n].map(encodeURIComponent).join('/') + ':/content', true).catch(function () { return null; }); return r ? r.json() : null; };
    var f = await get(String(P.project_number || '').trim() + '.json');
    if (!f || String(f.procore_id || '') !== String(P.id)) {   // file name is the job number; fall back to the index by Procore id
      var idx = await get('_index.json'), hit = idx && (idx.projects || []).find(function (p) { return String(p.procore_id || '') === String(P.id); });
      f = hit ? await get(String(hit.job_no) + '.json') : (f && String(f.job_no) === String(P.project_number) ? f : null);
    }
    if (!f || !f.current || !f.current.rows) return { none: true };
    var out = [], cur = f.current, typed = !!cur.types, typeFix = [];
    /* 10 Dec 2026: dumpsters, toilets, handwash and jobsite trailers are bought on POs as O; estimating sometimes types them S */
    if (typed) Object.keys(cur.types).forEach(function (k) {
      var m = k.match(/^(\S+)\s+-\s+(.*)$/), code = m ? m[1] : k, name = m ? m[2] : '';
      if (!SITE_O(name)) return;
      Object.keys(cur.types[k]).forEach(function (t) { var b = Number(cur.types[k][t][0]) || 0; if (t !== 'O' && b > 0) typeFix.push({ code: code, name: name, ctype: t, budget: r2(b) }); });
    });
    Object.keys(cur.rows).forEach(function (k) {
      var m = k.match(/^(\S+)\s+-\s+(.*)$/), code = m ? m[1] : k.split(' ')[0], name = m ? m[2] : '';
      if (SKIP.test(code) || code === 'None') return;
      var row = cur.rows[k], tps = typed && cur.types[k] ? cur.types[k] : null, lines = [];
      if (tps) Object.keys(tps).forEach(function (t) { if (SELF[t]) return; var b = Number(tps[t][0]) || 0, c = Number(tps[t][1]) || 0; if (b > 0 || c > 0) lines.push({ ctype: t, budget: r2(b), committed: r2(c) }); });
      else if ((Number(row[0]) || 0) > 0) lines.push({ ctype: '', budget: r2(row[0]), committed: r2(row[2]) });
      var bud = lines.reduce(function (a, l) { return a + l.budget; }, 0), com = lines.reduce(function (a, l) { return a + l.committed; }, 0);
      if (bud <= 0 && com <= 0) return;
      out.push({ code: code, name: name, lines: lines, budget: r2(bud), committed: r2(com), bought: com > 0 && com >= bud * 0.95 });
    });
    out.sort(function (a, b) { return a.code.localeCompare(b.code, undefined, { numeric: true }); });
    return { asOf: f.generated_at || '', typed: typed, codes: out, label: cur.label || '', typeFix: typeFix };
  }
  function suggestType(lines) {
    var t = lines.map(function (l) { return l.ctype; });
    if (t.indexOf('S') >= 0) return 'LF';
    if (t.length && t.every(function (x) { return x === 'M' || x === 'X'; })) return 'POON';
    return '';
  }
  function rowsFromBudget(codes, startRef) {
    var n = startRef || 1;
    return codes.filter(function (c) { return !c.bought; }).map(function (c) {
      var lines = c.lines.filter(function (l) { return !l.covered && l.budget - l.committed > 0.5; }).map(function (l) { return { code: c.code, name: c.name, ctype: l.ctype, amount: r2(l.budget - l.committed), budget: l.budget }; });
      return lines.length ? { ref: String(n++), status: 'planned', title: c.name, type: suggestType(lines), vendorId: '', lines: lines } : null;
    }).filter(Boolean);
  }
  /* 10 Dec 2026: a code + type is already in Procore when any commitment on the job has a line on it, Drafts included (Drafts
     are not in the budget's committed figure). From the shared ap_commitments.json (no Procore call). Void / terminated, and
     Drafts titled "UNUSED - AVAILABLE" (placeholders), don't count. */
  async function loadInProcore() {
    var S = D().S, P = S.project, map = {}; X.pcJob = [];
    try {
      var A = await HB().apData();
      Object.keys(A.cm || {}).forEach(function (k) {
        var c = A.cm[k];
        if (!(String(c.procore_project_id || '') === String(P.id) || (P.project_number && String(c.project_number || '') === String(P.project_number)))) return;
        if (/void|terminat/i.test(c.status || '')) return;
        X.pcJob.push({ id: c.commitment_id, number: c.number, status: c.status || '', title: c.title || '', codes: c.codes || [], po: /purchase/i.test(c.commitment_type || '') || /^\d{4}-\d{2}3\d\d$/.test(String(c.number || '')), placeholder: /unused|available/i.test(c.title || '') });
        if (/unused|available/i.test(c.title || '')) return;
        (c.codes || []).forEach(function (x) { var key = String(x.code || '').trim() + '|' + String(x.type || '').trim().toUpperCase(); (map[key] = map[key] || []).push({ id: c.commitment_id, number: c.number, status: c.status || '' }); });
      });
      X.pcAsOf = A.cmAsOf || '';
    } catch (e) { X.pcErr = e.message; }
    return map;
  }
  /* the number and status as Procore has them now (the pull can be a day old, e.g. renumbered since); no extra call: the job's commitment list is already loaded */
  function liveNum(x) { var R = D().S.ref || {}, c = x.id && (R.woc || []).concat(R.poc || []).find(function (y) { return String(y.id) === String(x.id); }); return c ? { id: x.id, number: c.number, status: c.status || x.status } : x; }
  /* 10 Dec 2026: commitments on the job that don't line up with a code in this list - on a code the budget doesn't have, on
     left-out codes (00/01/50/90), with no cost codes yet, placeholders, or not in the commitments pull yet (new job, or made
     since the morning pull). From data already loaded; no extra Procore call. */
  function unmatched() {
    var R = D().S.ref || {}, inList = {}, out = [], pulled = {};
    ((X.budget && X.budget.codes) || []).forEach(function (c) { c.lines.forEach(function (l) { inList[c.code + '|' + l.ctype] = 1; }); });
    (X.pcJob || []).forEach(function (c) {
      pulled[String(c.id)] = 1;
      var lv = liveNum({ id: c.id, number: c.number, status: c.status }), why;
      if (c.placeholder) why = 'placeholder (UNUSED - AVAILABLE)' + (c.codes.length ? ' on ' + c.codes.map(function (x) { return x.code + '.' + x.type; }).join(', ') : '');
      else if (!c.codes.length) why = 'no cost codes on it yet';
      else {
        /* 11 Dec 2026: lines on the left-out codes (00/01/50/90: design PSAs, dumpsters, NPDES ...) are normal and not listed,
           unless their cost type is wrong (Tiffany: the list was too busy) */
        var wrongT = function (x) { var t = String(x.type || '').toUpperCase(); return (SITE_O((x.name || '') + ' ' + c.title) && t !== 'O') || (c.po && 'OMX'.indexOf(t) < 0); };
        var off = c.codes.filter(function (x) { return !inList[String(x.code).trim() + '|' + String(x.type || '').trim().toUpperCase()] && (!SKIP.test(x.code) || wrongT(x)); });
        if (!off.length) return;
        why = off.map(function (x) { return x.code + '.' + x.type + (SKIP.test(x.code) ? '' : ' (not in the budget)') + (wrongT(x) ? ' - wrong cost type, should be ' + x.code + '.O' : ''); }).join(', ');
      }
      out.push({ number: lv.number, status: lv.status, title: c.title, why: why });
    });
    if (X.pcJob) (R.woc || []).concat(R.poc || []).forEach(function (c) {
      if (pulled[String(c.id)] || /void|terminat/i.test(c.status || '')) return;
      out.push({ number: c.number, status: c.status || '', title: c.title || '', why: 'not in the commitments pull yet, so its cost codes aren\'t known here; it matches after the next pull', late: true });
    });
    return out;
  }
  function markCovered() {
    if (!X.budget || !X.budget.codes) return;
    X.budget.codes.forEach(function (c) {
      c.lines.forEach(function (l) { l.pc = (X.inPc || {})[c.code + '|' + l.ctype] || null; l.covered = !!l.pc || (l.committed > 0 && l.committed >= l.budget * 0.95); });
      c.bought = c.bought || (c.lines.length > 0 && c.lines.every(function (l) { return l.covered; }));
    });
  }
  /* rows planned here whose codes have all since become commitments in Procore (made outside the hub) */
  function autoDrafted() {
    var n = 0;
    (X.file.rows || []).forEach(function (r) {
      if (!live(r) || !r.lines.length) return;
      var pcs = r.lines.map(function (l) { return (X.inPc || {})[l.code + '|' + l.ctype]; });
      if (pcs.every(Boolean)) { r.status = 'created'; r.auto = true; r.number = pcs.reduce(function (a, p) { return a.concat(p.map(function (x) { return liveNum(x).number; })); }, []).filter(function (v, i, a) { return a.indexOf(v) === i; }).join(', '); n++; }
    });
    return n;
  }
  var nextRef = function () { return 1 + (X.file.rows || []).reduce(function (m, r) { return Math.max(m, parseInt(r.ref, 10) || 0); }, 0); };
  var usedCodes = function () { var u = {}; (X.file.rows || []).forEach(function (r) { r.lines.forEach(function (l) { u[l.code + '|' + l.ctype] = 1; }); }); return u; };

  /* ---------- load / save ---------- */
  async function load() {
    var S = D().S; if (!S.project) return;
    var pid = S.project.id; X.pid = pid; X.file = null; X.budget = null; X.sel = {}; draw();
    try {
      await D().loadRef();   // vendors and cost codes for the pickers
      var b = await loadBudget(), f = await HB().readJson(path(), null), pcm = await loadInProcore();
      if (X.pid !== pid) return;
      X.budget = b; X.inPc = pcm; markCovered(); X.userOpen = false;
      if (!f) { f = { job: S.project.project_number, procore_id: pid, rows: b.none ? [] : rowsFromBudget(b.codes), budget_as_of: b.asOf || '', created_by: who(), updated_at: '' }; X.dirty = false; }
      X.file = f; X.loadedAt = f.updated_at || '';
      if (f.updated_at && autoDrafted()) { X.dirty = true; setTimeout(save, 500); }
    } catch (e) { X.file = { rows: [], error: e.message }; }
    draw();
  }
  function changed() { X.dirty = true; clearTimeout(X.saveT); X.saveT = setTimeout(save, 1500); draw(); }
  async function save() {
    if (!X.dirty || !X.file || X.busy) return;
    X.busy = true;
    try {
      var cur = await HB().readJson(path(), null);   // someone else saved since this page loaded it: don't overwrite their list
      if (cur && (cur.updated_at || '') !== (X.loadedAt || '')) { X.conflict = (cur.updated_by || 'someone') + ' at ' + new Date(cur.updated_at).toLocaleString('en-US'); X.busy = false; draw(); return; }
      X.file.updated_at = new Date().toISOString(); X.file.updated_by = who();
      await HB().writeJson(path(), X.file);
      X.loadedAt = X.file.updated_at; X.dirty = false; X.conflict = '';
    } catch (e) { X.saveErr = e.message; }
    X.busy = false; draw();
  }

  /* ---------- render ---------- */
  function vendorOpts(sel) { var V = (D().S.ref && D().S.ref.vendors) || []; return '<option value="">Vendor (optional)</option>' + V.map(function (v) { return '<option value="' + v.id + '"' + (String(v.id) === String(sel) ? ' selected' : '') + '>' + esc(v.name) + '</option>'; }).join(''); }
  function rowIssues(r) {
    var o = [];
    if (!String(r.title || '').trim()) o.push('title');
    if (!r.type) o.push('type');
    if (!r.lines.length || r.lines.some(function (l) { return !(Number(l.amount) > 0); })) o.push('amounts');
    if (hasAmt(r) && Math.abs(linesSum(r) - Number(r.amount)) > 0.005) o.push('code lines to add up to the commitment amount');
    /* only Long Forms and Short Forms take S; PSAs are O; POs are O, M or X (Tiffany, 10 Dec 2026) */
    var bt = r.lines.filter(function (l) { var t = String(l.ctype || '').toUpperCase(); return (r.type && t === 'S' && !/^(LF|SF)$/.test(r.type)) || (r.type === 'PSA' && t && t !== 'O') || (/^PO/.test(r.type) && t && 'OMX'.indexOf(t) < 0); });
    if (bt.length) o.push('the cost type fixed on ' + bt.map(function (l) { return l.code + '.' + l.ctype; }).join(', ') + ' (' + (r.type === 'PSA' ? 'a PSA is O' : /^PO/.test(r.type) ? 'a PO is O, M or X' : 'S is only for Long and Short Forms') + '; change the budget\'s type too)');
    return o;
  }
  function draw() {
    var host = $('#setup-list'); if (!host) return;
    var S = D().S;
    if (!S.project) { host.innerHTML = ''; return; }
    if (!X.file) { host.innerHTML = '<div class="su-box"><div class="bh-section-title">Setup list</div><p class="bh-caption">Loading the budget and this job\'s setup list…</p></div>'; return; }
    var F = X.file, B = X.budget || {}, rows = F.rows || [];
    var nPlan = rows.filter(function (r) { return r.status === 'planned'; }).length, nReady = rows.filter(function (r) { return r.status === 'ready'; }).length, nMade = rows.filter(function (r) { return r.status === 'created'; }).length;
    var toBuy = rows.filter(live).reduce(function (a, r) { return a + (hasAmt(r) ? Number(r.amount) : linesSum(r)); }, 0), nb = rows.filter(function (r) { return r.status === 'notbuying'; });
    var used = usedCodes(), fresh = B.codes ? B.codes.filter(function (c) { return !c.bought && c.lines.some(function (l) { return !l.covered && !used[c.code + '|' + l.ctype] && l.budget - l.committed > 0.5; }); }).length : 0;
    var made = rows.filter(function (r) { return r.status === 'created'; }), onMade = {};
    made.forEach(function (r) { r.lines.forEach(function (l) { onMade[l.code + '|' + l.ctype] = 1; }); });
    var bought = B.codes ? B.codes.filter(function (c) { return c.bought && !c.lines.every(function (l) { return onMade[c.code + '|' + l.ctype]; }); }) : [];
    var liveN = nPlan + nReady, collapsed = !liveN && (rows.length || bought.length) && !X.userOpen;
    var nSel = Object.keys(X.sel).filter(function (k) { return X.sel[k]; }).length;
    var head = '<div class="su-head"><div><div class="bh-section-title">Setup list</div><p class="bh-caption">' +
      (B.none ? 'No budget file for this job yet (Compliance Dashboard/snapshot_lines). Add rows from a workbook, or wait for the next budget import.' :
        'Planned commitments from the budget' + (B.asOf ? ' (budget as of ' + esc(new Date(B.asOf).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })) + ')' : '') + '. 00, 01, 50 and 90 are left out' + (B.typed ? ', and so are self-perform L, T and P.' : '. This job\'s budget file has no cost types yet, so self-perform is still included.') +
        ' Combine codes into one commitment, pick the type and vendor, mark rows Ready, then send them to New commitments.') + '</p></div>' +
      '<div class="cd-actions su-acts"><button class="bh-btn-outline" data-su="combine"' + (nSel > 1 ? '' : ' disabled') + '>Combine selected</button><button class="bh-btn-outline" data-su="ready"' + (nSel ? '' : ' disabled') + '>Mark selected Ready</button>' +
      (fresh ? '<button class="bh-btn-outline" data-su="addcodes">Add ' + fresh + ' new budget code' + (fresh > 1 ? 's' : '') + '</button>' : '') +
      '<button class="bh-btn-outline" data-su="export"' + (rows.length ? '' : ' disabled') + '>Export to bulk template</button><button class="bh-btn-outline" data-su="import">Fill from workbook</button><input type="file" id="su-xlsx" accept=".xlsx" hidden>' +
      '<button class="bh-btn" data-su="send"' + (nReady ? '' : ' disabled') + '>Send ' + (nReady || '') + ' Ready to New commitments</button></div></div>';
    var sum = '<div class="su-sum"><span><b>' + nPlan + '</b> planned</span><span><b>' + nReady + '</b> ready</span><span><b>' + nMade + '</b> created</span><span>To buy <b>' + money(toBuy) + '</b></span>' + (nb.length ? '<span>' + nb.length + ' need no commitment</span>' : '') + (bought.length + made.length ? '<span>' + (bought.length + made.length) + ' already in Procore</span>' : '') +
      '<span class="su-save">' + (X.conflict ? '<b class="bad">Not saved: ' + esc(X.conflict) + ' changed this list. <a href="#" data-su="reload">Reload it</a></b>' : X.saveErr ? '<b class="bad">Not saved: ' + esc(X.saveErr) + '</b>' : X.busy ? 'Saving…' : X.dirty ? 'Unsaved changes' : F.updated_at ? 'Saved ' + esc(new Date(F.updated_at).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })) + (F.updated_by ? ' by ' + esc(F.updated_by) : '') : 'Not saved yet') + '</span>' +
      '<button class="bh-btn-outline small" data-su="fold">' + (X.open && !collapsed ? 'Hide list' : 'Show list') + '</button></div>';
    if (collapsed) { host.innerHTML = '<div class="su-box su-done"><b>Setup list</b> · Everything in this job\'s budget is in Procore or needs no commitment (' + made.length + ' row' + (made.length === 1 ? '' : 's') + ' drafted here, ' + bought.length + ' code' + (bought.length === 1 ? '' : 's') + ' already in Procore, ' + nb.length + ' with no commitment). <button class="su-link" data-su="showall">Show list</button></div>'; return; }
    if (F.error) { host.innerHTML = '<div class="su-box">' + head + '<div class="cd-msg is-bad">' + esc(F.error) + '</div></div>'; return; }
    var over = overPlanned(), R = D().S.ref || {}, shown = rows.map(function (r, i) { return { r: r, i: i }; }).filter(function (x) { return live(x.r); });
    var lineHtml = function (r, l, j, made) {
      var k = l.code + '|' + l.ctype, ov = over[k], left = budgetLeft(l.code, l.ctype);
      return '<div class="su-line" data-j="' + j + '"><div class="su-lh"><span class="su-code">' + esc(l.code) + '.</span>' + (made ? '<span class="su-code">' + esc(l.ctype || '') + '</span>' : '<select class="su-ct" data-l="ctype" aria-label="Cost type for ' + esc(l.code) + '" title="Cost type. Only Long and Short Forms take S; PSAs are O; POs are O, M or X.">' + TYPES_CT().map(function (t) { return '<option' + (t === l.ctype ? ' selected' : '') + '>' + esc(t) + '</option>'; }).join('') + (TYPES_CT().indexOf(l.ctype) < 0 ? '<option selected>' + esc(l.ctype || '') + '</option>' : '') + '</select>') + ' <span class="su-nm">' + esc(l.name || '') + '</span>' +
        (made ? '' : '<button class="su-x" data-su="' + (r.lines.length < 2 ? 'dropline' : 'split') + '" title="' + (r.lines.length < 2 ? 'Remove this code' : 'Move this code to its own row') + '" aria-label="' + (r.lines.length < 2 ? 'Remove ' : 'Move ') + esc(l.code) + '">' + (r.lines.length < 2 ? '×' : '↗') + '</button>' + (r.lines.length > 1 ? '<button class="su-x" data-su="dropline" title="Remove this code from the row" aria-label="Remove ' + esc(l.code) + '">×</button>' : '')) + '</div><div class="su-la">' +
        '<input class="su-amt" data-l="amount" value="' + esc(fmtN(l.amount)) + '"' + (made ? ' disabled' : '') + ' aria-label="Amount for ' + esc(l.code) + '">' +
        (left != null ? '<span class="su-bud" title="Budget left on this code and type (budget less what is already committed)">of ' + money(left) + '</span>' : '<span class="su-flag warn" title="This code and type have no budget in the budget file">not in budget</span>') + '</div>' +
        (ov ? '<div class="su-flag warn">' + esc(l.code + (l.ctype ? '.' + l.ctype : '')) + ' is planned at ' + money(ov.amt) + ' across Refs ' + esc(ov.refs.join(', ')) + '; budget left ' + money(ov.left) + '</div>' : '') + '</div>';
    };
    var addForm = function (r) {
      var cc = (R.costCodes || []).slice().sort(function (a, b) { return String(a.full_code || a.code).localeCompare(String(b.full_code || b.code), undefined, { numeric: true }); });
      var tp = (R.types || []).filter(function (t) { return !/do not use/i.test(t.name || ''); });
      return '<div class="su-add"><select class="su-in" id="su-add-code"><option value="">Cost code…</option>' + cc.map(function (c) { return '<option value="' + esc(c.full_code || c.code) + '">' + esc((c.full_code || c.code) + ' ' + (c.name || '')) + '</option>'; }).join('') + '</select>' +
        '<select class="su-in" id="su-add-type"><option value="">Type…</option>' + tp.map(function (t) { return '<option value="' + esc(t.code || '') + '">' + esc((t.code ? t.code + ' ' : '') + t.name) + '</option>'; }).join('') + '</select>' +
        '<button class="bh-btn-outline small" data-su="addline">Add</button><button class="bh-btn-outline small" data-su="canceladd">Cancel</button></div>';
    };
    var amtCell = function (r, made) {
      var sumL = linesSum(r), bud = r.lines.reduce(function (s, l) { var x = budgetLeft(l.code, l.ctype); return s + (x || 0); }, 0);
      if (made) return '<td class="num">' + money(hasAmt(r) ? r.amount : sumL) + '</td>';
      var h = '<td class="num"><input class="su-amt su-camt" data-f="amount" value="' + (hasAmt(r) ? esc(fmtN(r.amount)) : '') + '" placeholder="Price" aria-label="Commitment amount (the trade partner\'s price)" title="The trade partner\'s price. Leave blank until you have it; the code lines then must add up to it.">';
      if (hasAmt(r)) {
        var d = r2(Number(r.amount) - sumL);
        if (Math.abs(d) > 0.005) h += '<div class="su-flag bad">Lines ' + money(sumL) + (d > 0 ? '; ' + money(d) + ' not on a cost code' : '; ' + money(-d) + ' more than the amount') + '</div>' + (r.lines.length > 1 && bud > 0 ? '<button class="su-link" data-su="spread">Split by budget</button>' : r.lines.length === 1 ? '<button class="su-link" data-su="fill">Put it on the code</button>' : '');
        if (bud > 0) { var v = r2(bud - Number(r.amount)); h += '<div class="su-bud">Budget ' + money(bud) + (Math.abs(v) < 0.5 ? '' : v > 0 ? ' · ' + money(v) + ' under' : ' · <span class="su-flag warn">' + money(-v) + ' over</span>') + '</div>'; }
      } else h += '<div class="su-bud">Lines ' + money(sumL) + '</div>' + (bud > 0 ? '<button class="su-link" data-su="usebudget" title="Set the commitment amount to the budget left on these codes (e.g. a dumpster PO that changes by CO)">Use budget</button>' : '');
      return h + '</td>';
    };
    var body = !X.open ? '' : !rows.length ? '<p class="bh-caption">No rows yet.</p>' : '<div class="bh-table-wrap"><table class="bh-table su-table"><thead><tr><th style="width:28px"></th><th style="width:36px">Ref</th><th style="width:18%">Commitment (title)</th><th style="width:118px">Type</th><th style="width:16%">Vendor</th><th>Cost codes</th><th class="num" style="width:150px">Commitment amount</th><th style="width:150px">Status</th></tr></thead><tbody>' +
      shown.map(function (x) {
        var r = x.r, i = x.i, made = r.status === 'created', iss = rowIssues(r), nbPick = r.status === 'pickingnb';
        return '<tr data-r="' + i + '" class="' + (made ? 'is-made' : '') + '"><td>' + (made ? '' : '<input type="checkbox" data-sel' + (X.sel[r.ref] ? ' checked' : '') + ' aria-label="Select row ' + esc(r.ref) + '">') + '</td><td>' + esc(r.ref) + '</td>' +
          '<td><input class="su-in" data-f="title" value="' + esc(r.title) + '"' + (made ? ' disabled' : '') + '></td>' +
          '<td><select class="su-in" data-f="type"' + (made ? ' disabled' : '') + (r.type ? '' : ' data-missing') + '>' + TYPE_OPTS.map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === (r.type || '') ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></td>' +
          '<td><select class="su-in" data-f="vendorId"' + (made ? ' disabled' : '') + '>' + vendorOpts(r.vendorId) + '</select></td>' +
          '<td>' + r.lines.map(function (l, j) { return lineHtml(r, l, j, made); }).join('') + (made ? '' : X.adding === r.ref ? addForm(r) : '<button class="su-link" data-su="addform">+ Add cost code</button>') + '</td>' +
          amtCell(r, made) +
          '<td>' + (made ? '<span class="hub-pill ok">Created</span>' + (r.number ? '<div class="small">' + esc(r.number) + '</div>' : '') :
            '<select class="su-in" data-f="status">' + STATUS.slice(0, 3).map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === r.status ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select>' +
            (X.nb === r.ref ? '<div class="su-nb"><select class="su-in" id="su-nb-reason">' + REASONS.map(function (o) { return '<option value="' + o[0] + '">' + o[1] + '</option>'; }).join('') + '</select>' +
              '<select class="su-in" id="su-nb-in" hidden><option value="">Which row?</option>' + rows.filter(function (o) { return o !== r && o.status !== 'notbuying'; }).map(function (o) { return '<option value="' + esc(o.ref) + '">Ref ' + esc(o.ref) + ' ' + esc(o.title) + '</option>'; }).join('') + '</select>' +
              '<input class="su-in" id="su-nb-note" placeholder="Note" title="A note is required when the reason is Other"><div class="su-nb-acts"><button class="su-link" data-su="nbok">OK</button><button class="su-link" data-su="nbcancel">Cancel</button></div></div>' : '') +
            (iss.some(function (x) { return /cost type/.test(x); }) && r.status !== 'ready' ? '<div class="small bad">Needs ' + iss.filter(function (x) { return /cost type/.test(x); }).join(', ') + '</div>' : '') + (r.status === 'ready' && iss.length ? '<div class="small bad">Needs ' + iss.join(', ') + '</div>' : r.status === 'planned' && hasAmt(r) && iss.indexOf('code lines to add up to the commitment amount') >= 0 ? '<div class="small bad">Lines don\'t match the amount</div>' : '') + (r.sent ? '<div class="small">On New commitments</div>' : '')) + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      (nb.length ? '<details class="su-bought"' + (X.nbOpen ? ' open' : '') + '><summary>No commitments (' + nb.length + ')</summary><ul>' + rows.map(function (r, i) { return r.status !== 'notbuying' ? '' : '<li data-r="' + i + '">Ref ' + esc(r.ref) + ' ' + esc(r.title) + ' · ' + esc(r.lines.map(function (l) { return l.code + (l.ctype ? '.' + l.ctype : ''); }).join(', ')) + ' · ' + money(linesSum(r)) + ' · <i>' + esc(reasonText(r)) + '</i> <button class="su-link" data-su="unnb">Back to Planned</button></li>'; }).join('') + '</ul></details>' : '') +
      (bought.length + made.length ? '<details class="su-bought"><summary>Already in Procore (' + (bought.length + made.length) + ')</summary><ul>' +
        made.map(function (r) { return '<li>Ref ' + esc(r.ref) + ' ' + esc(r.title) + ' · ' + esc(r.lines.map(function (l) { return l.code + (l.ctype ? '.' + l.ctype : ''); }).join(', ')) + ' · <b>' + esc(r.number || 'created') + '</b>' + (r.auto ? ' (made in Procore)' : '') + '</li>'; }).join('') +
        bought.map(function (c) { var pcs = c.lines.reduce(function (a, l) { return a.concat(l.pc || []); }, []).map(liveNum).filter(function (v, i, a) { return a.findIndex(function (w) { return w.number === v.number; }) === i; });
          return '<li>' + esc(c.code + ' ' + c.name) + ' · ' + (pcs.length ? 'on ' + pcs.map(function (x) { return '<b>' + esc(x.number) + '</b> ' + esc(x.status); }).join(', ') : 'committed ' + money(c.committed) + ' of ' + money(c.budget)) + '</li>'; }).join('') +
        '</ul>' + (X.pcAsOf ? '<p class="bh-caption">Drafts and other commitments from the commitments pull, ' + esc(new Date(X.pcAsOf).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })) + '.</p>' : X.pcErr ? '<p class="bh-caption">Drafts could not be checked (' + esc(X.pcErr) + '); only committed amounts from the budget are used.</p>' : '') + '</details>' : '');
    var tf = (B.typeFix || []);
    if (X.open && tf.length) body += '<details class="su-bought su-unmatched" open><summary>Budget cost types to fix (' + tf.length + ')</summary><ul>' + tf.map(function (x) { return '<li><b>' + esc(x.code + '.' + x.ctype) + '</b> ' + esc(x.name) + ' · ' + money(x.budget) + ' · should be <b>' + esc(x.code) + '.O</b></li>'; }).join('') + '</ul><p class="bh-caption">Dumpsters, portable toilets, handwash stations and jobsite trailers are bought on POs (3xx) as O. Ask estimating to move these in the budget.</p></details>';
    var um = X.open ? unmatched() : [];
    if (um.length) body += '<details class="su-bought su-unmatched"><summary>In Procore, not matched to the budget (' + um.length + ')</summary><ul>' + um.map(function (u) { return '<li><b>' + esc(u.number) + '</b> ' + esc(u.status) + ' · ' + esc(u.title) + ' · <i>' + esc(u.why) + '</i></li>'; }).join('') + '</ul><p class="bh-caption">Check these by hand: the commitment may be on a different code from the budget line it buys out' + (um.some(function (u) { return u.late; }) ? ', and new commitments only get their cost codes here after the next commitments pull' : '') + '.</p></details>';
    host.innerHTML = '<div class="su-box">' + head + sum + body + '</div>';
  }

  /* ---------- actions ---------- */
  function combine() {
    var rows = X.file.rows, pick = rows.filter(function (r) { return X.sel[r.ref] && live(r); });
    if (pick.length < 2) return;
    var keep = pick[0];
    pick.slice(1).forEach(function (r) { keep.lines = keep.lines.concat(r.lines); if (!keep.vendorId && r.vendorId) keep.vendorId = r.vendorId; if (hasAmt(r)) keep.amount = r2((hasAmt(keep) ? Number(keep.amount) : linesSum(keep) - linesSum(r)) + Number(r.amount)); });
    keep.type = keep.type || suggestType(keep.lines);
    X.file.rows = rows.filter(function (r) { return r === keep || pick.indexOf(r) < 0; });
    X.sel = {}; changed();
  }
  function split(i, j) {
    var r = X.file.rows[i], l = r.lines.splice(j, 1)[0];
    X.file.rows.splice(i + 1, 0, { ref: String(nextRef()), status: 'planned', title: l.name || r.title, type: suggestType([l]) || r.type, vendorId: '', lines: [l] });
    changed();
  }
  function addCodes() {
    var used = usedCodes(), add = [];
    X.budget.codes.forEach(function (c) {
      if (c.bought) return;
      var ls = c.lines.filter(function (l) { return !l.covered && !used[c.code + '|' + l.ctype] && l.budget - l.committed > 0.5; });
      if (ls.length) add.push({ code: c.code, name: c.name, lines: ls, bought: false });
    });
    X.file.rows = X.file.rows.concat(rowsFromBudget(add, nextRef()));
    changed();
  }
  function send() {
    var ready = X.file.rows.filter(function (r) { return r.status === 'ready' && !rowIssues(r).length; }), skipped = X.file.rows.filter(function (r) { return r.status === 'ready' && rowIssues(r).length; }).length;
    if (!ready.length) { D().msg('No Ready rows are complete. Each needs a title, a type and an amount on every code.', true); return; }
    var probs = D().addRows(ready.map(function (r) { return { setupRef: r.ref, type: r.type, vendorId: r.vendorId || '', title: r.title, lines: r.lines.map(function (l) { return { code: l.code, ctype: l.ctype, desc: l.name || r.title, amount: l.amount }; }) }; }));
    ready.forEach(function (r) { r.sent = true; });
    changed();
    D().msg(ready.length + ' row(s) sent to New commitments below. Finish each card (vendor, signatories, Attachment B) and create as usual.' + (skipped ? ' ' + skipped + ' Ready row(s) were not sent: they need a title, type or amounts.' : '') + (probs.length ? ' ' + probs.join('; ') + '.' : ''), !!(skipped || probs.length));
    var nc = $('#cm-rows'); if (nc && nc.scrollIntoView) nc.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  function created(ref, number, id) {
    if (!X.file) return;
    var r = X.file.rows.find(function (x) { return String(x.ref) === String(ref); }); if (!r) return;
    r.status = 'created'; r.number = number; r.commitmentId = id; delete r.sent; changed();
  }

  /* ---------- Excel: export to the bulk template / fill from a workbook ---------- */
  var xe = function (s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
  var colL = function (n) { var s = ''; n++; while (n) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  async function exportXlsx() {
    var r = await fetch('bulk-template.xlsx?v=' + Date.now()); if (!r.ok) throw new Error('could not load the bulk template (' + r.status + ')');
    var zip = await JSZip.loadAsync(await r.arrayBuffer());
    var wbx = await zip.file('xl/workbook.xml').async('string'), rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    var sm = wbx.match(/<sheet [^>]*name="Commitments"[^>]*r:id="([^"]+)"/) || wbx.match(/<sheet [^>]*r:id="([^"]+)"[^>]*name="Commitments"/);
    if (!sm) throw new Error('the template has no Commitments sheet');
    var tm = rels.match(new RegExp('<Relationship [^>]*Id="' + sm[1] + '"[^>]*Target="([^"]+)"')) || rels.match(new RegExp('<Relationship [^>]*Target="([^"]+)"[^>]*Id="' + sm[1] + '"'));
    var sp = 'xl/' + tm[1].replace(/^\/?xl\//, ''), sx = await zip.file(sp).async('string');
    // header names from row 1 (shared strings or inline)
    var ss = zip.file('xl/sharedStrings.xml') ? (await zip.file('xl/sharedStrings.xml').async('string')).match(/<si>[\s\S]*?<\/si>/g) || [] : [];
    var sst = function (i) { var m = ss[i] || ''; return (m.match(/<t[^>]*>([^<]*)<\/t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ''); }).join(''); };
    var row1 = (sx.match(/<row [^>]*r="1"[\s\S]*?<\/row>/) || [''])[0], hdr = {};
    (row1.match(/<c [^>]*>[\s\S]*?<\/c>|<c [^>]*\/>/g) || []).forEach(function (c) {
      var ref = (c.match(/r="([A-Z]+)1"/) || [])[1], v = (c.match(/<v>([^<]*)<\/v>/) || [])[1], t = (c.match(/t="([^"]+)"/) || [])[1], is = (c.match(/<t[^>]*>([^<]*)<\/t>/) || [])[1];
      var name = t === 's' ? sst(Number(v)) : is || v || ''; if (ref && name) hdr[name.trim().toLowerCase()] = ref;
    });
    var cell = function (name, ri, val) { var c = hdr[name]; if (!c || val === '' || val == null) return ''; return typeof val === 'number' ? '<c r="' + c + ri + '"><v>' + val + '</v></c>' : '<c r="' + c + ri + '" t="inlineStr"><is><t xml:space="preserve">' + xe(val) + '</t></is></c>'; };
    var R = D().S.ref || {}, vname = function (id) { var v = (R.vendors || []).find(function (x) { return String(x.id) === String(id); }); return v ? v.name : ''; };
    var now = new Date().toISOString().replace('T', ' ').slice(0, 19) + 'Z', out = [], ri = 2;
    X.file.rows.forEach(function (r) {
      if (r.status === 'notbuying') return;
      r.lines.forEach(function (l, j) {
        var cs = cell('ref', ri, String(r.ref)) + cell('cost code', ri, l.code) + cell('cost type', ri, l.ctype) + cell('amount', ri, Number(l.amount) || 0) + cell('line description', ri, l.name || r.title);
        if (!j) cs = cell('ref', ri, String(r.ref)) + cell('vendor', ri, vname(r.vendorId)) + cell('type', ri, TYPE_LABEL[r.type] || '') + cell('title', ri, r.title) + cell('cost code', ri, l.code) + cell('cost type', ri, l.ctype) + cell('amount', ri, Number(l.amount) || 0) + cell('line description', ri, l.name || r.title) +
          (r.status === 'created' && r.number ? cell('commitment #', ri, r.number) + cell('exported', ri, now) : '');
        // cells must be in column order
        var cells = cs.match(/<c [\s\S]*?<\/c>/g) || []; cells.sort(function (a, b) { var A = a.match(/r="([A-Z]+)/)[1], B = b.match(/r="([A-Z]+)/)[1]; return A.length - B.length || (A < B ? -1 : A > B ? 1 : 0); });
        out.push('<row r="' + ri + '">' + cells.join('') + '</row>'); ri++;
      });
    });
    sx = sx.replace(/<sheetData>[\s\S]*<\/sheetData>|<sheetData\/>/, '<sheetData>' + row1 + out.join('') + '</sheetData>').replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:' + colL(40) + Math.max(ri - 1, 1) + '"/>');
    zip.file(sp, sx);
    var blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'Setup list - ' + (D().S.project.project_number || 'job') + '.xlsx'; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }
  var typeOf = function (s) { s = String(s || '').toLowerCase(); return /long/.test(s) ? 'LF' : /short/.test(s) ? 'SF' : /psa|professional/.test(s) ? 'PSA' : /off/.test(s) ? 'POOFF' : /po|purchase/.test(s) ? 'POON' : ''; };
  async function importXlsx(file) {
    var wb = await BHDocs.readXlsx(new Uint8Array(await file.arrayBuffer()));
    var k = Object.keys(wb).find(function (x) { return x.trim().toLowerCase() === 'commitments'; }); if (!k) throw new Error('it needs a Commitments sheet (the bulk template).');
    var C = wb[k], h = (C[0] || []).map(function (x) { return String(x || '').trim().toLowerCase(); }), g = function (r, n) { var i = h.indexOf(n); return i < 0 || !r ? '' : String(r[i] == null ? '' : r[i]).trim(); };
    var R = D().S.ref || {}, norm = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, ''); };
    var byRef = {}, groups = [], updated = 0, added = 0, unknown = [];
    C.slice(1).forEach(function (r) {
      var ref = g(r, 'ref'), code = g(r, 'cost code').replace(/\s/g, ''); if (!ref && !code && !g(r, 'title')) return;
      var gr = ref && byRef[ref];
      if (!gr) { gr = { ref: ref, num: g(r, 'commitment #'), vendor: g(r, 'vendor'), type: typeOf(g(r, 'type')), title: g(r, 'title'), lines: [] }; if (ref) byRef[ref] = gr; groups.push(gr); }
      if (code || g(r, 'amount')) {
        var cc = (R.costCodes || []).find(function (x) { return String(x.full_code || x.code || '').replace(/\s/g, '') === code; });
        gr.lines.push({ code: code, name: g(r, 'line description') || (cc ? cc.name : '') || gr.title, ctype: g(r, 'cost type').toUpperCase(), amount: Number(String(g(r, 'amount')).replace(/[$,]/g, '')) || 0 });
      }
    });
    groups.forEach(function (gr) {
      var v = gr.vendor && (R.vendors || []).find(function (x) { return norm(x.name) === norm(gr.vendor); }); if (gr.vendor && !v) unknown.push(gr.vendor);
      var row = (gr.ref && X.file.rows.find(function (x) { return String(x.ref) === String(gr.ref); })) || (gr.num && X.file.rows.find(function (x) { return x.number && String(x.number) === String(gr.num); }));
      if (row && row.status === 'created') return;   // created rows are Procore's now: change them with a Commitment # upload on New commitments
      if (row) { updated++; row.title = gr.title || row.title; row.type = gr.type || row.type; if (v) row.vendorId = String(v.id); if (gr.lines.length) row.lines = gr.lines; }
      else { added++; X.file.rows.push({ ref: String(nextRef()), status: gr.num ? 'created' : 'planned', number: gr.num || undefined, title: gr.title, type: gr.type, vendorId: v ? String(v.id) : '', lines: gr.lines }); }
    });
    changed();
    D().msg('Setup list: ' + updated + ' row(s) updated and ' + added + ' added from ' + file.name + '.' + (unknown.length ? ' Not in the project directory: ' + unknown.join(', ') + '.' : ''), !!unknown.length);
  }

  /* ---------- wiring ---------- */
  document.addEventListener('change', function (e) {
    var t = e.target; if (!t.closest || !t.closest('#setup-list')) return;
    if (t.id === 'su-xlsx') { var f = t.files && t.files[0]; t.value = ''; if (f) importXlsx(f).catch(function (er) { D().msg('Could not read the workbook: ' + er.message, true); }); return; }
    var tr = t.closest('tr[data-r]'); if (!tr) return;
    var r = X.file.rows[+tr.dataset.r];
    if (t.hasAttribute('data-sel')) { X.sel[r.ref] = t.checked; draw(); return; }
    if (t.id === 'su-nb-reason') { var inSel = $('#su-nb-in'); if (inSel) inSel.hidden = t.value !== 'included'; return; }
    if (t.id === 'su-nb-in' || t.id === 'su-nb-note' || t.id === 'su-add-code' || t.id === 'su-add-type') return;
    if (t.dataset.f === 'status' && t.value === 'notbuying') { X.nb = r.ref; t.value = r.status; draw(); return; }
    if (t.dataset.f === 'amount') { var av = String(t.value).replace(/[$,\s]/g, ''); r.amount = av === '' ? '' : r2(av); delete r.sent; changed(); return; }
    if (t.dataset.f) { r[t.dataset.f] = t.value; if (t.dataset.f !== 'status') delete r.sent; }
    if (t.dataset.l === 'ctype') { var jc = +t.closest('.su-line').dataset.j; r.lines[jc].ctype = t.value; r.lines[jc].budget = budgetLeft(r.lines[jc].code, t.value); delete r.sent; }
    else if (t.dataset.l) { var j = +t.closest('.su-line').dataset.j; r.lines[j].amount = r2(String(t.value).replace(/[$,]/g, '')); delete r.sent; }
    changed();
  });
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('#setup-list [data-su]'); if (!b) return;
    e.preventDefault();
    var a = b.dataset.su, tr = b.closest('tr[data-r]');
    if (a === 'combine') combine();
    else if (a === 'ready') { X.file.rows.forEach(function (r) { if (X.sel[r.ref] && live(r)) r.status = 'ready'; }); X.sel = {}; changed(); }
    else if (a === 'split') split(+tr.dataset.r, +b.closest('.su-line').dataset.j);
    else if (a === 'dropline') { var rd = X.file.rows[+tr.dataset.r]; rd.lines.splice(+b.closest('.su-line').dataset.j, 1); delete rd.sent; changed(); }
    else if (a === 'addform') { X.adding = X.file.rows[+tr.dataset.r].ref; draw(); }
    else if (a === 'canceladd') { X.adding = null; draw(); }
    else if (a === 'addline') {
      var ra = X.file.rows[+tr.dataset.r], code = ($('#su-add-code') || {}).value, ct = ($('#su-add-type') || {}).value;
      if (!code || !ct) { D().msg('Pick the cost code and the cost type to add.', true); return; }
      if (ra.lines.some(function (l) { return l.code === code && l.ctype === ct; })) { D().msg(code + '.' + ct + ' is already on this row.', true); return; }
      var cc = ((D().S.ref || {}).costCodes || []).find(function (c) { return (c.full_code || c.code) === code; }), left = budgetLeft(code, ct);
      ra.lines.push({ code: code, name: cc ? cc.name : '', ctype: ct, amount: left != null && left > 0 && !hasAmt(ra) ? left : 0, budget: left });
      X.adding = null; delete ra.sent; changed();
    }
    else if (a === 'usebudget') { var ru = X.file.rows[+tr.dataset.r]; ru.amount = r2(ru.lines.reduce(function (s, l) { var x = budgetLeft(l.code, l.ctype); return s + (x != null ? x : Number(l.amount) || 0); }, 0)); ru.lines.forEach(function (l) { var x = budgetLeft(l.code, l.ctype); if (x != null) l.amount = x; }); changed(); }
    else if (a === 'fill') { var rf = X.file.rows[+tr.dataset.r]; rf.lines[0].amount = r2(rf.amount); changed(); }
    else if (a === 'spread') {   // share the commitment amount across the codes in proportion to their budget left; the last code takes the cents
      var rs = X.file.rows[+tr.dataset.r], w = rs.lines.map(function (l) { return Math.max(budgetLeft(l.code, l.ctype) || 0, 0); }), tw = w.reduce(function (s, x) { return s + x; }, 0), acc = 0;
      rs.lines.forEach(function (l, j) { if (j < rs.lines.length - 1) { l.amount = r2(Number(rs.amount) * (tw ? w[j] / tw : 1 / rs.lines.length)); acc += l.amount; } else l.amount = r2(Number(rs.amount) - acc); });
      changed();
    }
    else if (a === 'nbcancel') { X.nb = null; draw(); }
    else if (a === 'nbok') {
      var rn = X.file.rows[+tr.dataset.r], why = ($('#su-nb-reason') || {}).value, inRef = ($('#su-nb-in') || {}).value, note = String(($('#su-nb-note') || {}).value || '').trim();
      if (!why) { D().msg('Pick why this needs no commitment.', true); return; }
      if (why === 'included' && !inRef) { D().msg('Pick the row whose commitment includes this scope.', true); return; }
      if (why === 'other' && !note) { D().msg('Add a short note for Other.', true); return; }
      rn.status = 'notbuying'; rn.notBuying = { reason: why, inRef: why === 'included' ? inRef : undefined, note: note || undefined, by: who(), at: new Date().toISOString() };
      delete rn.sent; X.sel[rn.ref] = false; X.nb = null; changed();
    }
    else if (a === 'unnb') { var rb = X.file.rows[+b.closest('li[data-r]').dataset.r]; rb.status = 'planned'; delete rb.notBuying; X.nbOpen = true; changed(); }
    else if (a === 'addcodes') addCodes();
    else if (a === 'send') send();
    else if (a === 'fold') { X.open = !X.open; if (X.open) X.userOpen = true; draw(); }
    else if (a === 'showall') { X.open = true; X.userOpen = true; draw(); }
    else if (a === 'reload') { X.conflict = ''; X.dirty = false; load(); }
    else if (a === 'import') $('#su-xlsx').click();
    else if (a === 'export') exportXlsx().catch(function (er) { D().msg('Could not export: ' + er.message, true); });
  });
  function ensure() { var S = D().S; if (S.project && X.pid !== S.project.id) load(); else draw(); }
  window.BHSetup = { load: load, ensure: ensure, created: created, _t: { unmatched: unmatched, autoDrafted: autoDrafted, rowIssues: rowIssues, overPlanned: overPlanned, budgetLeft: budgetLeft, draw: draw, rowsFromBudget: rowsFromBudget, suggestType: suggestType, X: X, combine: combine, split: split, send: send, changed: changed, exportXlsx: exportXlsx, importXlsx: importXlsx } };
})();
