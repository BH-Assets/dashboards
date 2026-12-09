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
  var SKIP = /^(00|01|50|90)-/, SELF = { L: 1, T: 1, P: 1 };
  var TYPE_OPTS = [['', 'Pick…'], ['LF', 'Long Form'], ['SF', 'Short Form'], ['PSA', 'PSA'], ['POON', 'PO on site'], ['POOFF', 'PO off site']];
  var TYPE_LABEL = { LF: 'Long Form', SF: 'Short Form', PSA: 'PSA', POON: 'PO on site', POOFF: 'PO off site' };
  var STATUS = [['planned', 'Planned'], ['ready', 'Ready'], ['created', 'Created']];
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
    var out = [], cur = f.current, typed = !!cur.types;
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
    return { asOf: f.generated_at || '', typed: typed, codes: out, label: cur.label || '' };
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
      var lines = c.lines.filter(function (l) { return l.budget - l.committed > 0.5; }).map(function (l) { return { code: c.code, name: c.name, ctype: l.ctype, amount: r2(l.budget - l.committed), budget: l.budget }; });
      return lines.length ? { ref: String(n++), status: 'planned', title: c.name, type: suggestType(lines), vendorId: '', lines: lines } : null;
    }).filter(Boolean);
  }
  var nextRef = function () { return 1 + (X.file.rows || []).reduce(function (m, r) { return Math.max(m, parseInt(r.ref, 10) || 0); }, 0); };
  var usedCodes = function () { var u = {}; (X.file.rows || []).forEach(function (r) { r.lines.forEach(function (l) { u[l.code + '|' + l.ctype] = 1; }); }); return u; };

  /* ---------- load / save ---------- */
  async function load() {
    var S = D().S; if (!S.project) return;
    var pid = S.project.id; X.pid = pid; X.file = null; X.budget = null; X.sel = {}; draw();
    try {
      await D().loadRef();   // vendors and cost codes for the pickers
      var b = await loadBudget(), f = await HB().readJson(path(), null);
      if (X.pid !== pid) return;
      X.budget = b;
      if (!f) { f = { job: S.project.project_number, procore_id: pid, rows: b.none ? [] : rowsFromBudget(b.codes), budget_as_of: b.asOf || '', created_by: who(), updated_at: '' }; X.dirty = false; }
      X.file = f; X.loadedAt = f.updated_at || '';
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
    return o;
  }
  function draw() {
    var host = $('#setup-list'); if (!host) return;
    var S = D().S;
    if (!S.project) { host.innerHTML = ''; return; }
    if (!X.file) { host.innerHTML = '<div class="su-box"><div class="bh-section-title">Setup list</div><p class="bh-caption">Loading the budget and this job\'s setup list…</p></div>'; return; }
    var F = X.file, B = X.budget || {}, rows = F.rows || [];
    var nPlan = rows.filter(function (r) { return r.status === 'planned'; }).length, nReady = rows.filter(function (r) { return r.status === 'ready'; }).length, nMade = rows.filter(function (r) { return r.status === 'created'; }).length;
    var toBuy = rows.filter(function (r) { return r.status !== 'created'; }).reduce(function (a, r) { return a + r.lines.reduce(function (s, l) { return s + (Number(l.amount) || 0); }, 0); }, 0);
    var used = usedCodes(), fresh = B.codes ? B.codes.filter(function (c) { return !c.bought && c.lines.some(function (l) { return !used[c.code + '|' + l.ctype] && l.budget - l.committed > 0.5; }); }).length : 0;
    var bought = B.codes ? B.codes.filter(function (c) { return c.bought; }) : [];
    var nSel = Object.keys(X.sel).filter(function (k) { return X.sel[k]; }).length;
    var head = '<div class="su-head"><div><div class="bh-section-title">Setup list</div><p class="bh-caption">' +
      (B.none ? 'No budget file for this job yet (Compliance Dashboard/snapshot_lines). Add rows from a workbook, or wait for the next budget import.' :
        'Planned commitments from the budget' + (B.asOf ? ' (budget as of ' + esc(new Date(B.asOf).toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })) + ')' : '') + '. 00, 01, 50 and 90 are left out' + (B.typed ? ', and so are self-perform L, T and P.' : '. This job\'s budget file has no cost types yet, so self-perform is still included.') +
        ' Combine codes into one commitment, pick the type and vendor, mark rows Ready, then send them to New commitments.') + '</p></div>' +
      '<div class="cd-actions su-acts"><button class="bh-btn-outline" data-su="combine"' + (nSel > 1 ? '' : ' disabled') + '>Combine selected</button><button class="bh-btn-outline" data-su="ready"' + (nSel ? '' : ' disabled') + '>Mark selected Ready</button>' +
      (fresh ? '<button class="bh-btn-outline" data-su="addcodes">Add ' + fresh + ' new budget code' + (fresh > 1 ? 's' : '') + '</button>' : '') +
      '<button class="bh-btn-outline" data-su="export"' + (rows.length ? '' : ' disabled') + '>Export to bulk template</button><button class="bh-btn-outline" data-su="import">Fill from workbook</button><input type="file" id="su-xlsx" accept=".xlsx" hidden>' +
      '<button class="bh-btn" data-su="send"' + (nReady ? '' : ' disabled') + '>Send ' + (nReady || '') + ' Ready to New commitments</button></div></div>';
    var sum = '<div class="su-sum"><span><b>' + nPlan + '</b> planned</span><span><b>' + nReady + '</b> ready</span><span><b>' + nMade + '</b> created</span><span>To buy <b>' + money(toBuy) + '</b></span>' + (bought.length ? '<span>' + bought.length + ' code' + (bought.length > 1 ? 's' : '') + ' already bought out</span>' : '') +
      '<span class="su-save">' + (X.conflict ? '<b class="bad">Not saved: ' + esc(X.conflict) + ' changed this list. <a href="#" data-su="reload">Reload it</a></b>' : X.saveErr ? '<b class="bad">Not saved: ' + esc(X.saveErr) + '</b>' : X.busy ? 'Saving…' : X.dirty ? 'Unsaved changes' : F.updated_at ? 'Saved ' + esc(new Date(F.updated_at).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })) + (F.updated_by ? ' by ' + esc(F.updated_by) : '') : 'Not saved yet') + '</span>' +
      '<button class="bh-btn-outline small" data-su="fold">' + (X.open ? 'Hide list' : 'Show list') + '</button></div>';
    if (F.error) { host.innerHTML = '<div class="su-box">' + head + '<div class="cd-msg is-bad">' + esc(F.error) + '</div></div>'; return; }
    var body = !X.open ? '' : !rows.length ? '<p class="bh-caption">No rows yet.</p>' : '<div class="bh-table-wrap"><table class="bh-table su-table"><thead><tr><th style="width:28px"></th><th style="width:36px">Ref</th><th style="width:20%">Commitment (title)</th><th style="width:120px">Type</th><th style="width:18%">Vendor</th><th>Cost codes</th><th class="num" style="width:110px">Total</th><th style="width:110px">Status</th></tr></thead><tbody>' +
      rows.map(function (r, i) {
        var made = r.status === 'created', tot = r.lines.reduce(function (s, l) { return s + (Number(l.amount) || 0); }, 0), iss = rowIssues(r);
        return '<tr data-r="' + i + '" class="' + (made ? 'is-made' : '') + '"><td>' + (made ? '' : '<input type="checkbox" data-sel' + (X.sel[r.ref] ? ' checked' : '') + ' aria-label="Select row ' + esc(r.ref) + '">') + '</td><td>' + esc(r.ref) + '</td>' +
          '<td><input class="su-in" data-f="title" value="' + esc(r.title) + '"' + (made ? ' disabled' : '') + '></td>' +
          '<td><select class="su-in" data-f="type"' + (made ? ' disabled' : '') + (r.type ? '' : ' data-missing') + '>' + TYPE_OPTS.map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === (r.type || '') ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></td>' +
          '<td><select class="su-in" data-f="vendorId"' + (made ? ' disabled' : '') + '>' + vendorOpts(r.vendorId) + '</select></td>' +
          '<td>' + r.lines.map(function (l, j) {
            return '<div class="su-line" data-j="' + j + '"><span class="su-code">' + esc(l.code + (l.ctype ? '.' + l.ctype : '')) + '</span> <span class="su-nm">' + esc(l.name || '') + '</span>' +
              '<input class="su-amt" data-l="amount" value="' + esc(l.amount) + '"' + (made ? ' disabled' : '') + ' aria-label="Amount for ' + esc(l.code) + '">' + (l.budget != null ? '<span class="su-bud" title="Budget for this code and type, less what is already committed">of ' + money(l.budget) + '</span>' : '') +
              (made || r.lines.length < 2 ? '' : '<button class="su-x" data-su="split" title="Move this code to its own row" aria-label="Move ' + esc(l.code) + ' to its own row">↗</button>') + '</div>';
          }).join('') + '</td>' +
          '<td class="num">' + money(tot) + '</td>' +
          '<td>' + (made ? '<span class="hub-pill ok">Created</span>' + (r.number ? '<div class="small">' + esc(r.number) + '</div>' : '') :
            '<select class="su-in" data-f="status">' + STATUS.slice(0, 2).map(function (o) { return '<option value="' + o[0] + '"' + (o[0] === r.status ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select>' +
            (r.status === 'ready' && iss.length ? '<div class="small bad">Needs ' + iss.join(', ') + '</div>' : '') + (r.sent ? '<div class="small">On New commitments</div>' : '')) + '</td></tr>';
      }).join('') + '</tbody></table></div>' +
      (bought.length ? '<details class="su-bought"><summary>Already bought out (' + bought.length + ')</summary><ul>' + bought.map(function (c) { return '<li>' + esc(c.code + ' ' + c.name) + ' · committed ' + money(c.committed) + ' of ' + money(c.budget) + '</li>'; }).join('') + '</ul></details>' : '');
    host.innerHTML = '<div class="su-box">' + head + sum + body + '</div>';
  }

  /* ---------- actions ---------- */
  function combine() {
    var rows = X.file.rows, pick = rows.filter(function (r) { return X.sel[r.ref] && r.status !== 'created'; });
    if (pick.length < 2) return;
    var keep = pick[0];
    pick.slice(1).forEach(function (r) { keep.lines = keep.lines.concat(r.lines); if (!keep.vendorId && r.vendorId) keep.vendorId = r.vendorId; });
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
      var ls = c.lines.filter(function (l) { return !used[c.code + '|' + l.ctype] && l.budget - l.committed > 0.5; });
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
    if (t.dataset.f) { r[t.dataset.f] = t.value; if (t.dataset.f !== 'status') delete r.sent; }
    if (t.dataset.l) { var j = +t.closest('.su-line').dataset.j; r.lines[j].amount = r2(String(t.value).replace(/[$,]/g, '')); delete r.sent; }
    changed();
  });
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('#setup-list [data-su]'); if (!b) return;
    e.preventDefault();
    var a = b.dataset.su, tr = b.closest('tr[data-r]');
    if (a === 'combine') combine();
    else if (a === 'ready') { X.file.rows.forEach(function (r) { if (X.sel[r.ref] && r.status !== 'created') r.status = 'ready'; }); X.sel = {}; changed(); }
    else if (a === 'split') split(+tr.dataset.r, +b.closest('.su-line').dataset.j);
    else if (a === 'addcodes') addCodes();
    else if (a === 'send') send();
    else if (a === 'fold') { X.open = !X.open; draw(); }
    else if (a === 'reload') { X.conflict = ''; X.dirty = false; load(); }
    else if (a === 'import') $('#su-xlsx').click();
    else if (a === 'export') exportXlsx().catch(function (er) { D().msg('Could not export: ' + er.message, true); });
  });
  function ensure() { var S = D().S; if (S.project && X.pid !== S.project.id) load(); else draw(); }
  window.BHSetup = { load: load, ensure: ensure, created: created, _t: { rowsFromBudget: rowsFromBudget, suggestType: suggestType, X: X, combine: combine, split: split, send: send, changed: changed, exportXlsx: exportXlsx, importXlsx: importXlsx } };
})();
