/* Job history review - dashboard.baileyharris.com/precon/review/ (14 Dec 2026)
 *
 * One page, two views:
 *   ?job=24HV003  the review of one job. The PM confirms the figures pulled from
 *                 CE and Procore (fixing anything wrong), then the VP/PD approves.
 *   (no job)      the queue: every job sent for review, its state, a link to send
 *                 each reviewer, and "Move into Project history" once both signed.
 *
 * Reads   PreconData/precon_reconcile.json   (precon_pull.js; never written here)
 * Writes  HistoryReviews list                one item per job: Title = job number,
 *                                            Payload = the review (edits, sign-offs, log)
 *         ProjectEdits list                  only on "Move into Project history": the
 *                                            same record the desk's "Add or fix a job"
 *                                            saves (Title = slug(job), Payload = record)
 * All on /sites/Dashboard. SharePoint enforces access with the viewer's own token.
 * No Procore calls.
 */
(function () {
  'use strict';
  var CLIENT_ID = '1825a1c0-1ce3-4078-aeb7-a4714562c422';
  var TENANT_ID = '848aa890-7982-4028-befa-3323d82583ce';
  var SCOPES = ['User.Read', 'Sites.Selected'];
  var SP_HOST = 'baileyharris.sharepoint.com', SP_PATH = '/sites/Dashboard';
  var LIBRARY = 'PreconData', RECON = 'precon_reconcile.json';
  var REVIEW_LIST = 'HistoryReviews', EDITS_LIST = 'ProjectEdits';
  var CONTACT = 'itadmin@baileyharris.com';
  var PAGE = location.origin + '/precon/review/';
  var GRAPH = 'https://graph.microsoft.com/v1.0';

  /* the desk's record, field by field (same keys as the Precon Desk's "Add or fix a job") */
  var FIELDS = [
    ['name', 'Job name', 'text', 'job'], ['client', 'Owner', 'text', 'job'], ['arch', 'Architect', 'text', 'job'],
    ['div', 'Office', 'sel', 'job'], ['sector', 'Sector', 'sel', 'job'], ['sector2', 'Secondary sector', 'text', 'job'],
    ['ctype', 'Construction type', 'sel', 'job'], ['delMethod', 'Delivery method', 'sel', 'job'],
    ['bidType', 'Bid type', 'sel', 'job'], ['contractType', 'Contract type', 'sel', 'job'],
    ['sf', 'Square footage', 'num', 'job'], ['descr', 'Project description', 'area', 'job'],
    ['origContract', 'Original contract', 'num', 'money'], ['finalContract', 'Final contract', 'num', 'money'],
    ['finFeePct', 'Final fee %', 'num', 'money'],
    ['startC', 'Contractual start', 'date', 'dates'], ['startA', 'Actual start', 'date', 'dates'],
    ['endCon', 'Contractual completion', 'date', 'dates'], ['endP', 'Projected completion', 'date', 'dates'],
    ['endA', 'Actual completion', 'date', 'dates']
  ];
  var NUMERIC = { sf: 1, origContract: 1, finalContract: 1, finFeePct: 1 };
  var HINT = {
    startA: 'The day work actually began on site. Procore fills its Actual Start Date from the Start Date, so check it.',
    endA: 'The day the job actually finished. Procore keeps this only on the prime contract.',
    finalContract: 'What was billed on the finished job (CE).',
    finFeePct: 'Billed less actual cost, as a % of billed (CE).',
    sf: 'Gross square footage. Without it the job gives no $/SF.'
  };

  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function esc(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function money(v) { if (v == null || v === '' || isNaN(v)) return '—'; var n = Math.round(Number(v)); return (n < 0 ? '-$' : '$') + Math.abs(n).toLocaleString('en-US'); }
  function pct(v) { return v == null || v === '' || isNaN(v) ? '—' : Number(v).toFixed(2) + '%'; }
  function dt(v) { if (!v) return '—'; var d = new Date(String(v).slice(0, 10) + 'T12:00:00'); return isNaN(d) ? esc(v) : d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' }); }
  function stamp(iso) { if (!iso) return ''; var d = new Date(iso); return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' }) + ' · ' + d.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit' }); }
  function today() { var d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }
  function normJob(s) { return String(s || '').trim().toUpperCase().replace(/\s+/g, ''); }
  // must match the Precon Desk's slug() exactly - it is the ProjectEdits key
  function slug(s) { return String(s || '').normalize('NFKD').replace(/[^A-Za-z0-9]+/g, '-').replace(/^-|-$/g, '').toLowerCase().slice(0, 60) || 'x'; }
  function msg(text, kind) { var m = $('#msg'); if (!text) { m.hidden = true; return; } m.hidden = false; m.className = 'hr-msg' + (kind ? ' is-' + kind : ''); m.textContent = text; window.scrollTo(0, 0); }

  /* ---------------- sign-in ---------------- */
  var app, acct, me = { name: '', email: '' };
  async function signIn() {
    if (typeof msal === 'undefined') { fatal('The sign-in library did not load', 'Reload the page. If it keeps happening, tell IT.'); return false; }
    app = new msal.PublicClientApplication({ auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/' + TENANT_ID, redirectUri: PAGE, navigateToLoginRequestUrl: false }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize();
    try { await app.handleRedirectPromise(); } catch (e) { fatal('Sign-in was rejected', (e && (e.errorMessage || e.message)) || String(e)); return false; }
    // the redirect comes back to /precon/review/ with no query: put the job back
    var saved = sessionStorage.getItem('hr-search');
    if (saved && !location.search) { sessionStorage.removeItem('hr-search'); history.replaceState(null, '', PAGE + saved); }
    acct = app.getAllAccounts()[0];
    if (!acct) { sessionStorage.setItem('hr-search', location.search); await app.loginRedirect({ scopes: SCOPES }); return false; }
    app.setActiveAccount(acct);
    me = { name: acct.name || acct.username || '', email: String(acct.username || '').toLowerCase() };
    var n = me.name.split(/\s+/); $('#avatar').textContent = ((n[0] || '')[0] || '') + ((n[1] || '')[0] || '');
    $('#avatar').title = me.name;
    return true;
  }
  async function token() {
    try { return (await app.acquireTokenSilent({ scopes: SCOPES, account: acct })).accessToken; }
    catch (e) { sessionStorage.setItem('hr-search', location.search); await app.acquireTokenRedirect({ scopes: SCOPES, account: acct }); throw e; }
  }
  async function g(method, path, body, extra) {
    var h = { Authorization: 'Bearer ' + await token() };
    if (body !== undefined) h['Content-Type'] = 'application/json';
    if (extra) Object.keys(extra).forEach(function (k) { h[k] = extra[k]; });
    var r = await fetch(path.indexOf('http') === 0 ? path : GRAPH + path, { method: method, headers: h, body: body === undefined ? undefined : JSON.stringify(body) });
    var text = await r.text(), json = null; try { json = text ? JSON.parse(text) : null; } catch (_) {}
    return { ok: r.ok, status: r.status, json: json, text: text };
  }

  /* ---------------- data ---------------- */
  var S = { recon: null, jobs: {}, siteId: null, lists: {}, reviews: {} };
  async function load() {
    var site = await g('GET', '/sites/' + SP_HOST + ':' + SP_PATH);
    if (!site.ok) return noAccess('SharePoint returned HTTP ' + site.status + ' for ' + SP_PATH + '.');
    S.siteId = site.json.id;
    var dr = await g('GET', '/sites/' + S.siteId + '/drives?$select=id,name');
    var drive = ((dr.json && dr.json.value) || []).filter(function (d) { return d.name === LIBRARY; })[0];
    if (!drive) return noAccess('The ' + LIBRARY + ' library is not visible to your account.');
    var f = await g('GET', '/drives/' + drive.id + '/root:/' + RECON + ':/content');
    if (!f.ok || !f.json) return noAccess(f.status === 404 ? RECON + ' has not been written yet.' : 'Reading ' + RECON + ' returned HTTP ' + f.status + '.');
    S.recon = f.json;
    (S.recon.jobs || []).forEach(function (j) { S.jobs[normJob(j.job)] = j; });
    var ls = await g('GET', '/sites/' + S.siteId + '/lists?$select=id,name,displayName&$top=200');
    ((ls.json && ls.json.value) || []).forEach(function (l) { S.lists[l.displayName] = l.id; if (!S.lists[l.name]) S.lists[l.name] = l.id; });
    if (!S.lists[REVIEW_LIST]) return noAccess('There is no ' + REVIEW_LIST + ' list on ' + SP_PATH + ', or your account cannot see it.');
    await loadReviews();
    if (S.recon.generated_at) { $('#asof').hidden = false; $('#asof-v').textContent = stamp(S.recon.generated_at); }
    return true;
  }
  async function loadReviews() {
    S.reviews = {};
    var url = '/sites/' + S.siteId + '/lists/' + S.lists[REVIEW_LIST] + '/items?$expand=fields($select=Title,Payload)&$top=500';
    while (url) {
      var r = await g('GET', url);
      if (!r.ok) throw new Error('Could not read ' + REVIEW_LIST + ' (HTTP ' + r.status + ')');
      (r.json.value || []).forEach(function (it) {
        var t = it.fields && it.fields.Title; if (!t) return;
        var data = {}; try { data = JSON.parse(it.fields.Payload || '{}'); } catch (_) {}
        S.reviews[normJob(t)] = { itemId: it.id, data: data };
      });
      url = r.json['@odata.nextLink'] || null;
    }
  }
  // Re-read one review item just before writing, so two people saving close
  // together do not overwrite each other's sign-off.
  async function freshReview(job) {
    var q = "/sites/" + S.siteId + "/lists/" + S.lists[REVIEW_LIST] + "/items?$expand=fields($select=Title,Payload)&$filter=fields/Title eq '" + job.replace(/'/g, "''") + "'&$top=1";
    var r = await g('GET', q, undefined, { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
    var it = r.ok && r.json.value && r.json.value[0];
    if (!it) return S.reviews[normJob(job)] || null;
    var data = {}; try { data = JSON.parse(it.fields.Payload || '{}'); } catch (_) {}
    return (S.reviews[normJob(job)] = { itemId: it.id, data: data });
  }
  async function saveReview(job, data) {
    var cur = S.reviews[normJob(job)];
    var fields = { Title: job, Payload: JSON.stringify(data) };
    var r = cur && cur.itemId
      ? await g('PATCH', '/sites/' + S.siteId + '/lists/' + S.lists[REVIEW_LIST] + '/items/' + cur.itemId + '/fields', fields)
      : await g('POST', '/sites/' + S.siteId + '/lists/' + S.lists[REVIEW_LIST] + '/items', { fields: fields });
    if (!r.ok) throw new Error(r.status === 403 ? 'Your account cannot save reviews (HTTP 403).' : 'Save failed (HTTP ' + r.status + ').');
    S.reviews[normJob(job)] = { itemId: cur && cur.itemId ? cur.itemId : r.json.id, data: data };
  }

  function fatal(title, detail) { $('#view').innerHTML = '<section class="hr-sec"><h2>' + esc(title) + '</h2><p class="bh-caption">' + esc(detail) + '</p></section>'; }
  function noAccess(detail) {
    $('#view').innerHTML = '<section class="hr-sec"><h2>You cannot open this review yet</h2><p class="bh-caption">' + esc(detail) + '</p>' +
      '<p class="bh-caption">Signed in as ' + esc(me.name) + ' (' + esc(me.email) + ').</p>' +
      '<a class="bh-btn-outline" href="mailto:' + CONTACT + '?subject=' + encodeURIComponent('Access request: job history review') + '">Ask IT for access</a></section>';
    return false;
  }

  /* ---------------- shared helpers ---------------- */
  function proposed(j) { return (j && j.proposed) || {}; }
  // the value on the review: a reviewer's edit wins over the pulled value
  function valueOf(j, rv, k) {
    var e = rv && rv.edits || {};
    if (Object.prototype.hasOwnProperty.call(e, k)) return e[k];
    var p = proposed(j)[k]; return p ? p.v : null;
  }
  function blank(v) { return v === null || v === undefined || v === ''; }
  function missingOf(j, rv) { return ((j && j.missing) || []).filter(function (m) { return blank(valueOf(j, rv, m.key)); }); }
  function stateOf(rv) {
    var d = (rv && rv.data) || {};
    if (d.moved) return { key: 'moved', label: 'In Project history' };
    if (d.pm && d.pm.status === 'flagged') return { key: 'flagged', label: 'PM flagged a problem' };
    if (d.vp && d.vp.status === 'returned') return { key: 'flagged', label: 'VP/PD sent it back' };
    if (d.pm && d.pm.status === 'confirmed' && d.vp && d.vp.status === 'approved') return { key: 'ready', label: 'Ready to move' };
    if (d.pm && d.pm.status === 'confirmed') return { key: 'vp', label: 'Waiting on VP/PD' };
    return { key: 'pm', label: 'Waiting on PM' };
  }
  function people(list) { return (list || []).map(function (p) { return p.name; }).join(', '); }
  function cleanFlags(j) {
    return (j.flags || []).filter(function (f) { return !/^not in (sheet|desk)$/.test(f) && !/^CE figures from the WIP report/.test(f); });
  }
  function link(job) { return PAGE + '?job=' + encodeURIComponent(job); }

  /* ================= REVIEW OF ONE JOB ================= */
  function renderJob(jobParam) {
    var key = normJob(jobParam), j = S.jobs[key], rvw = S.reviews[key], rv = (rvw && rvw.data) || {};
    $('#to-queue').hidden = false;
    if (!j) {
      $('#view').innerHTML = '<section class="hr-sec"><h2>' + esc(jobParam) + ' has not been pulled yet</h2><p class="bh-caption">' +
        (rvw ? 'It is on the review list. Its figures appear after the next Precon pull (weekdays, late afternoon).' : 'It is not on the review list and the last Precon pull did not include it.') + '</p></section>';
      return;
    }
    var info = j.info || {}, st = stateOf(rvw), fin = j.final || {};
    var isPm = (info.pm || []).some(function (p) { return p.email && p.email.toLowerCase() === me.email; });
    var miss = missingOf(j, rv);
    var steps = [['sent', 'Sent for review'], ['pm', done0(rv.pm, 'confirmed', 'PM confirmed', 'PM confirms')], ['vp', done0(rv.vp, 'approved', 'VP/PD approved', 'VP/PD approves')], ['moved', rv.moved ? 'In Project history' : 'Moves into history']];
    var done = { sent: true, pm: rv.pm && rv.pm.status === 'confirmed', vp: rv.vp && rv.vp.status === 'approved', moved: !!rv.moved };
    var on = (st.key === 'pm' || (st.key === 'flagged' && !done.pm)) ? 'pm' : st.key === 'vp' ? 'vp' : st.key === 'ready' ? 'moved' : '';
    var h = '';
    h += '<div class="hr-title">' + esc(j.job) + ' · ' + esc(valueOf(j, rv, 'name') || j.name || '') + '</div>';
    h += '<p class="hr-meta">' +
      (info.stage ? 'Procore stage <b>' + esc(info.stage) + '</b> · ' : (info.in && !info.in.procore ? '<b>Not in Procore</b> · ' : '')) +
      'PM <b>' + esc(people(info.pm) || 'not set in Procore') + '</b>' +
      (info.superintendent && info.superintendent.length ? ' · Superintendent ' + esc(people(info.superintendent)) : '') +
      (info.project_director ? ' · VP/PD ' + esc(info.project_director) : '') +
      (j.fiscal_year ? ' · ' + esc(j.fiscal_year) : '') +
      (info.procore_url ? ' · <a href="' + esc(info.procore_url) + '" target="_blank" rel="noopener">Open in Procore</a>' : '') + '</p>';
    h += '<div class="hr-steps">' + steps.map(function (s) {
      var cls = done[s[0]] ? 'done' : (s[0] === on ? 'on' : '');
      if (st.key === 'flagged' && ((s[0] === 'pm' && !done.pm) || (s[0] === 'vp' && done.pm))) cls = 'bad';
      return '<span class="' + cls + '">' + esc(s[1]) + '</span>';
    }).join('') + '</div>';

    // headline figures
    h += '<div class="bh-kpis">' +
      kpi('Final contract', money(valueOf(j, rv, 'finalContract'))) +
      kpi('Actual cost', money(fin.actual_cost)) +
      kpi('Final margin', fin.margin == null ? '—' : money(fin.margin) + ' · ' + pct(fin.margin_pct)) +
      kpi('Actual completion', dt(valueOf(j, rv, 'endA'))) + '</div>';

    // what to look at
    var issues = [];
    (j.history && j.history.reasons || []).forEach(function (r) { issues.push(r); });
    cleanFlags(j).forEach(function (f) { if (!issues.some(function (i) { return f.indexOf(i) === 0; })) issues.push(f); });
    h += '<section class="hr-sec"><h2>Check before you confirm</h2>';
    if (!issues.length && !miss.length) h += '<p class="bh-caption">CE and Procore agree on this job and nothing is missing.</p>';
    else {
      h += '<p class="bh-caption">What the pull found. Fix the figure below if it is wrong, or explain in the note.</p><ul class="hr-issues">';
      issues.forEach(function (t) { h += '<li>' + esc(tidy(t)) + '</li>'; });
      if (miss.length) h += '<li>Not in CE, Procore or the desk: <b>' + esc(miss.map(function (m) { return m.label; }).join(', ')) + '</b></li>';
      h += '</ul>';
    }
    h += '</section>';

    // the record
    var groups = [['job', 'The job'], ['money', 'Money'], ['dates', 'Dates']];
    h += '<form id="rec" autocomplete="off">';
    groups.forEach(function (gp) {
      h += '<section class="hr-sec"><h2>' + gp[1] + '</h2>' +
        (gp[0] === 'money' ? '<p class="bh-caption">Procore revised contract ' + money(j.fields && j.fields.contract && j.fields.contract.values.procore) +
          ' · CE contract ' + money(j.fields && j.fields.contract && j.fields.contract.values.ce) +
          ' · CE billed ' + money(fin.contract_billed) + ' · CE actual cost ' + money(fin.actual_cost) + '</p>' : '') +
        '<div class="hr-grid">';
      FIELDS.filter(function (f) { return f[3] === gp[0]; }).forEach(function (f) { h += fieldHtml(j, rv, f); });
      h += '</div></section>';
    });
    h += '</form>';

    // sign-off
    h += '<section class="hr-sec"><h2>Sign-off</h2><div class="hr-sign">' +
      signBox('PM', rv.pm, { confirmed: 'Confirmed', flagged: 'Flagged a problem' }) +
      signBox('VP/PD', rv.vp, { approved: 'Approved', returned: 'Sent back' }) + '</div>';
    if (!rv.moved) {
      h += '<p class="bh-caption" style="margin:14px 0 6px">Note (optional for confirming, needed when you flag or send back)</p><textarea class="hr-note" id="note"></textarea>';
      h += '<div class="hr-actions"><span class="grow bh-caption" id="who">' + esc(whoLine(isPm, rv)) + '</span>' +
        '<button type="button" class="bh-btn-outline" id="b-save">Save changes</button>' + actionButtons(rv) + '</div>';
    } else {
      h += '<p class="bh-caption" style="margin-top:12px">Moved into Project history by ' + esc(rv.moved.name) + ' on ' + esc(stamp(rv.moved.at)) + '. To change it now, use "Add or fix a job" on the Precon Desk.</p>';
    }
    h += '</section>';

    if (rv.log && rv.log.length) {
      h += '<section class="hr-sec"><h2>History</h2><ul class="hr-log">' + rv.log.slice().reverse().map(function (l) {
        return '<li>' + esc(stamp(l.at)) + ' · <b>' + esc(l.name) + '</b> ' + esc(l.action) + (l.note ? ': ' + esc(l.note) : '') + '</li>';
      }).join('') + '</ul></section>';
    }
    $('#view').innerHTML = h;
    wireJob(j);
  }
  function done0(s, ok, yes, no) { return s && s.status === ok ? yes : no; }
  // dollar figures inside the pull's messages
  function tidy(t) { return String(t).replace(/-?\d{4,}(\.\d+)?/g, function (n) { return money(n); }); }
  function kpi(l, v) { return '<div class="bh-kpi"><div class="bh-label">' + esc(l) + '</div><div class="bh-kpi-value">' + v + '</div></div>'; }
  function vocab(k) { return (S.recon.vocab && S.recon.vocab[k]) || []; }
  function fieldHtml(j, rv, f) {
    var k = f[0], p = proposed(j)[k], v = valueOf(j, rv, k);
    var edited = rv.edits && Object.prototype.hasOwnProperty.call(rv.edits, k);
    var need = ((j.missing || []).some(function (m) { return m.key === k; })) && blank(v);
    var input, vs = blank(v) ? '' : String(v);
    if (f[2] === 'area') input = '<textarea data-k="' + k + '">' + esc(vs) + '</textarea>';
    else if (f[2] === 'date') input = '<input data-k="' + k + '" type="date" value="' + esc(vs.slice(0, 10)) + '">';
    else if (f[2] === 'num') input = '<input data-k="' + k + '" inputmode="decimal" value="' + esc(vs) + '">';
    else if (f[2] === 'sel') input = '<input data-k="' + k + '" list="dl-' + k + '" value="' + esc(vs) + '"><datalist id="dl-' + k + '">' +
      vocab(k).map(function (x) { return '<option value="' + esc(x) + '"></option>'; }).join('') + '</datalist>';
    else input = '<input data-k="' + k + '" value="' + esc(vs) + '">';
    var src = edited ? 'Changed on this review' + (p ? ' (pulled: ' + show(f, p.v) + ' from ' + p.src + ')' : '')
      : (p ? 'From ' + p.src : 'Nothing in CE, Procore or the desk');
    var was = p && p.desk != null && !edited ? '<small class="was">Precon Desk has ' + esc(show(f, p.desk)) + '</small>' : '';
    return '<div class="hr-f' + (f[2] === 'area' ? ' wide' : '') + (need ? ' is-missing' : '') + (edited ? ' is-changed' : '') + '">' +
      '<label>' + esc(f[1]) + (need ? '<span class="hr-need">Needed</span>' : '') + '</label>' + input +
      '<small>' + esc(src) + (HINT[k] ? '. ' + esc(HINT[k]) : '') + '</small>' + was + '</div>';
  }
  function show(f, v) { if (blank(v)) return 'blank'; if (f[2] === 'date') return dt(v); if (f[0] === 'finFeePct') return pct(v); if (f[0] === 'sf') return Number(v).toLocaleString('en-US') + ' SF'; if (f[2] === 'num') return money(v); return String(v); }
  function signBox(role, s, words) {
    return '<div><b>' + role + '</b>' + (s ? esc(words[s.status] || s.status) + ' by ' + esc(s.name) + ', ' + esc(stamp(s.at)) + (s.note ? '<br>“' + esc(s.note) + '”' : '') : 'Not yet') + '</div>';
  }
  function whoLine(isPm, rv) {
    var pmDone = rv.pm && rv.pm.status === 'confirmed';
    if (!pmDone) return isPm ? 'You are the PM on this job in Procore.' : 'Signing as ' + me.name + '. The PM confirms first.';
    if (!(rv.vp && rv.vp.status === 'approved')) return 'Signing as ' + me.name + '.';
    return 'Both signed. A Precon Desk editor moves it into Project history.';
  }
  function actionButtons(rv) {
    var pmDone = rv.pm && rv.pm.status === 'confirmed', vpDone = rv.vp && rv.vp.status === 'approved';
    if (!pmDone) return '<button type="button" class="bh-btn-outline" data-act="pm-flag">Flag a problem</button><button type="button" class="bh-btn" data-act="pm-confirm">Confirm as PM</button>';
    if (!vpDone) return '<button type="button" class="bh-btn-outline" data-act="vp-return">Send back to PM</button><button type="button" class="bh-btn" data-act="vp-approve">Approve as VP/PD</button>';
    return '<button type="button" class="bh-btn" data-act="move">Move into Project history</button>';
  }

  // edits = every field whose value differs from what was pulled
  function collectEdits(j) {
    var out = {};
    $$('#rec [data-k]').forEach(function (el) {
      var k = el.dataset.k, raw = el.value.trim(), p = proposed(j)[k], pv = p ? p.v : null, v = raw;
      if (NUMERIC[k] && raw !== '') { v = Number(raw.replace(/[$,%\s]/g, '')); if (isNaN(v)) throw new Error(fieldLabel(k) + ' is not a number.'); }
      if (raw === '') v = null;
      var same;
      if (blank(v) || blank(pv)) same = blank(v) && blank(pv);
      else if (NUMERIC[k]) same = Math.abs(Number(v) - Number(pv)) < 0.005;
      else if (el.type === 'date') same = v === String(pv).slice(0, 10);
      else same = String(v) === String(pv).trim();
      if (!same) out[k] = v;
    });
    return out;
  }
  function fieldLabel(k) { var f = FIELDS.filter(function (x) { return x[0] === k; })[0]; return f ? f[1] : k; }

  function wireJob(j) {
    var job = j.job;
    var save = $('#b-save'); if (save) save.onclick = function () { act(j, 'save'); };
    $$('[data-act]').forEach(function (b) { b.onclick = function () { act(j, b.dataset.act); }; });
  }

  async function act(j, what) {
    var job = j.job, note = ($('#note') && $('#note').value.trim()) || '';
    var edits;
    try { edits = what === 'move' ? null : collectEdits(j); } catch (e) { msg(e.message, 'bad'); return; }
    if ((what === 'pm-flag' || what === 'vp-return') && !note) { msg('Add a note saying what is wrong, then try again.', 'bad'); $('#note').focus(); return; }
    $$('button').forEach(function (b) { b.disabled = true; });
    msg('Saving…');
    try {
      var cur = await freshReview(job);
      var d = JSON.parse(JSON.stringify((cur && cur.data) || {}));
      d.job = d.job || job; d.log = d.log || [];
      var who = { name: me.name, email: me.email, at: new Date().toISOString() };
      if (edits) {
        var before = JSON.stringify(d.edits || {}), after = JSON.stringify(edits);
        if (before !== after) {
          var changed = Object.keys(edits).filter(function (k) { return JSON.stringify((d.edits || {})[k]) !== JSON.stringify(edits[k]); })
            .concat(Object.keys(d.edits || {}).filter(function (k) { return !(k in edits); }));
          d.edits = edits;
          var hadSign = d.pm || d.vp;
          if (hadSign && what !== 'pm-confirm') { d.pm = null; d.vp = null; }
          else if (hadSign && what === 'pm-confirm') { d.vp = null; }
          d.log.push({ at: who.at, name: who.name, action: 'changed ' + changed.map(fieldLabel).join(', ') + (hadSign ? ' (earlier sign-offs cleared)' : '') });
        }
      }
      if (what === 'pm-confirm') { d.pm = Object.assign({ status: 'confirmed', note: note }, who); if (d.vp && d.vp.status === 'returned') d.vp = null; d.log.push({ at: who.at, name: who.name, action: 'confirmed as PM', note: note }); }
      if (what === 'pm-flag') { d.pm = Object.assign({ status: 'flagged', note: note }, who); d.vp = null; d.log.push({ at: who.at, name: who.name, action: 'flagged a problem', note: note }); }
      if (what === 'vp-approve') { d.vp = Object.assign({ status: 'approved', note: note }, who); d.log.push({ at: who.at, name: who.name, action: 'approved as VP/PD', note: note }); }
      if (what === 'vp-return') { d.vp = Object.assign({ status: 'returned', note: note }, who); d.pm = null; d.log.push({ at: who.at, name: who.name, action: 'sent it back to the PM', note: note }); }
      if (what === 'move') { await moveToHistory(j, d, who); }
      else await saveReview(job, d);
      msg({ save: 'Saved.', 'pm-confirm': 'Confirmed. The VP/PD can approve it now.', 'pm-flag': 'Flagged. Tiffany will follow up.', 'vp-approve': 'Approved.', 'vp-return': 'Sent back to the PM.', move: 'Moved into Project history. It shows on the Precon Desk now.' }[what], 'ok');
    } catch (e) { msg((e && e.message) || String(e), 'bad'); }
    renderJob(job);
  }

  /* the record the Precon Desk gets: pulled values with the reviewers' edits on top */
  function recordFor(j, d) {
    var rec = {};
    FIELDS.forEach(function (f) { var v = valueOf(j, d, f[0]); if (!blank(v)) rec[f[0]] = NUMERIC[f[0]] ? Number(v) : (f[2] === 'date' ? String(v).slice(0, 10) : v); });
    rec.num_ = (proposed(j).num_ && proposed(j).num_.v) || j.job;
    rec.src = 'history review'; rec.edited = true; rec.updated = today();
    rec.reviewed = { pm: d.pm ? { name: d.pm.name, at: d.pm.at } : null, vp: d.vp ? { name: d.vp.name, at: d.vp.at } : null };
    return rec;
  }
  async function moveToHistory(j, d, who) {
    if (!(d.pm && d.pm.status === 'confirmed' && d.vp && d.vp.status === 'approved')) throw new Error('Both the PM and the VP/PD have to sign first.');
    if (!S.lists[EDITS_LIST]) throw new Error('Your account cannot see the ' + EDITS_LIST + ' list, so it cannot move jobs into history.');
    var rec = recordFor(j, d), key = slug(rec.num_), base = '/sites/' + S.siteId + '/lists/' + S.lists[EDITS_LIST] + '/items';
    var ex = await g('GET', base + "?$expand=fields($select=Title,Payload)&$filter=fields/Title eq '" + key + "'&$top=1", undefined, { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
    if (!ex.ok) throw new Error('Could not read ' + EDITS_LIST + ' (HTTP ' + ex.status + ').');
    var it = ex.json.value && ex.json.value[0], old = {};
    if (it) { try { old = JSON.parse(it.fields.Payload || '{}'); } catch (_) {} }
    // Keep any hand edit this review does not cover. precon_pull reads the desk's
    // 10 Sep import, not its hand edits, so where a value merely came from the desk
    // and nobody changed it here, a hand edit already on the desk wins.
    var p = proposed(j), e = d.edits || {};
    Object.keys(rec).forEach(function (k) {
      if (p[k] && p[k].src === 'Precon desk' && !(k in e) && !blank(old[k])) rec[k] = old[k];
    });
    var merged = Object.assign({}, old, rec);
    var fields = { Title: key, Payload: JSON.stringify(merged) };
    var w = it ? await g('PATCH', base + '/' + it.id + '/fields', fields) : await g('POST', base, { fields: fields });
    if (!w.ok) throw new Error(w.status === 403 ? 'Your account cannot write to the Precon Desk (HTTP 403). Only desk editors can move jobs into history.' : 'Writing to ' + EDITS_LIST + ' failed (HTTP ' + w.status + ').');
    d.moved = { name: who.name, at: who.at, record: merged };
    d.log.push({ at: who.at, name: who.name, action: 'moved it into Project history' });
    await saveReview(j.job, d);
  }

  /* ================= THE REVIEW LIST ================= */
  var showOthers = false;
  function renderQueue() {
    var queued = Object.keys(S.reviews).sort();
    var rows = queued.map(function (k) { return { key: k, j: S.jobs[k], rv: S.reviews[k] }; });
    var counts = { all: rows.length, pm: 0, vp: 0, ready: 0, moved: 0, flagged: 0 };
    rows.forEach(function (r) { counts[stateOf(r.rv).key]++; });
    var h = '<div class="bh-kpis">' + kpi('Waiting on PM', counts.pm) + kpi('Waiting on VP/PD', counts.vp) +
      kpi('Ready to move', counts.ready) + kpi('Flagged', counts.flagged) + kpi('In Project history', counts.moved) + '</div>';
    h += '<section class="hr-sec"><h2>Send jobs for review</h2><p class="bh-caption">Paste one or more job numbers (a column from Excel works). Jobs the last pull did not include get their figures on the next Precon pull.</p>' +
      '<div class="hr-add"><textarea id="add-jobs" placeholder="24HV003&#10;25AU015"></textarea><button type="button" class="bh-btn" id="b-add">Send for review</button></div></section>';
    h += '<section class="hr-sec"><h2>Jobs in review</h2>';
    if (!rows.length) h += '<p class="bh-caption">Nothing has been sent for review yet.</p>';
    else h += table(rows, true);
    h += '</section>';
    var others = (S.recon.jobs || []).filter(function (j) { return !S.reviews[normJob(j.job)]; });
    h += '<section class="hr-sec"><h2>Other finished jobs the pull found</h2><p class="bh-caption">' + others.length +
      ' jobs in Post-Construction, Warranty or Post-Warranty, or with an actual completion, that have not been sent for review.</p>' +
      '<button type="button" class="bh-btn-outline hr-small" id="b-others">' + (showOthers ? 'Hide them' : 'Show them') + '</button>' +
      (showOthers ? table(others.map(function (j) { return { key: normJob(j.job), j: j, rv: null }; }), false) : '') + '</section>';
    $('#view').innerHTML = h;
    $('#b-add').onclick = addJobs;
    $('#b-others').onclick = function () { showOthers = !showOthers; renderQueue(); };
    $$('[data-copy]').forEach(function (b) { b.onclick = function () { copy(link(b.dataset.copy), b); }; });
    $$('[data-send]').forEach(function (b) { b.onclick = function () { $('#add-jobs').value = b.dataset.send; addJobs(); }; });
  }
  function table(rows, inReview) {
    var h = '<div class="bh-table-wrap"><table class="bh-table hr-table"><thead><tr><th>Job</th><th>Name</th><th>PM</th><th>The pull says</th><th>To fill</th>' +
      (inReview ? '<th>Status</th>' : '') + '<th></th></tr></thead><tbody>';
    rows.forEach(function (r) {
      var j = r.j, rv = r.rv && r.rv.data, st = stateOf(r.rv), job = j ? j.job : (rv && rv.job) || r.key;
      var miss = j ? missingOf(j, rv || {}) : [];
      var pm = j && j.info ? j.info.pm || [] : [];
      var pull = !j ? '<span class="bh-chip">Not pulled yet</span>' : j.history && j.history.ready ? '<span class="bh-chip is-ok">CE and Procore agree</span>'
        : '<span class="bh-chip is-warn" title="' + esc((j.history && j.history.reasons || []).join('; ')) + '">' + esc((j.history && j.history.reasons || [])[0] || 'Check') + '</span>';
      var chip = st.key === 'flagged' ? 'is-bad' : st.key === 'moved' ? 'is-ok' : '';
      var mail = pm[0] && pm[0].email ? '<a class="bh-btn-outline hr-small" href="mailto:' + esc(pm[0].email) + '?subject=' + encodeURIComponent('Please confirm the history figures for ' + job) +
        '&body=' + encodeURIComponent('The final figures for ' + job + ' were pulled from CE and Procore. Please check them, fix anything wrong and confirm:\n\n' + link(job) + '\n') + '">Email PM</a>' : '';
      h += '<tr><td><b>' + (inReview && j ? '<a href="' + esc(link(job)) + '">' + esc(job) + '</a>' : esc(job)) + '</b></td><td>' + esc(j ? (valueOf(j, rv || {}, 'name') || j.name) : '') + '</td><td>' + esc(people(pm)) + '</td><td>' + pull + '</td>' +
        '<td class="fill">' + (miss.length ? esc(miss.map(function (m) { return m.label; }).join(', ')) : (j ? '—' : '')) + '</td>' +
        (inReview ? '<td><span class="bh-chip ' + chip + '">' + esc(st.label) + '</span></td>' : '') +
        '<td class="acts">' + (inReview
          ? (j ? mail + '<button type="button" class="bh-btn-outline hr-small" data-copy="' + esc(job) + '">Copy link</button>' : '')
          : '<button type="button" class="bh-btn-outline hr-small" data-send="' + esc(job) + '">Send for review</button>') + '</td></tr>';
    });
    return h + '</tbody></table></div>';
  }
  async function addJobs() {
    var raw = $('#add-jobs').value.split(/[\s,;]+/).map(function (s) { return s.trim(); }).filter(Boolean);
    var add = raw.filter(function (j, i) { return raw.indexOf(j) === i && !S.reviews[normJob(j)]; });
    if (!add.length) { msg(raw.length ? 'Those jobs are already in review.' : 'Paste at least one job number.', raw.length ? '' : 'bad'); return; }
    $('#b-add').disabled = true; msg('Sending ' + add.length + ' job(s) for review…');
    var ok = 0, fail = [];
    for (var i = 0; i < add.length; i++) {
      var job = (S.jobs[normJob(add[i])] || {}).job || add[i].toUpperCase();
      var at = new Date().toISOString();
      try { await saveReview(job, { job: job, sent: { name: me.name, at: at }, edits: {}, pm: null, vp: null, log: [{ at: at, name: me.name, action: 'sent it for review' }] }); ok++; }
      catch (e) { fail.push(job + ': ' + e.message); }
    }
    msg(ok + ' job(s) sent for review.' + (fail.length ? ' Not sent: ' + fail.join('; ') : ''), fail.length ? 'bad' : 'ok');
    renderQueue();
  }
  function copy(text, btn) {
    var done = function () { var t = btn.textContent; btn.textContent = 'Copied'; setTimeout(function () { btn.textContent = t; }, 1500); };
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, function () { window.prompt('Copy this link', text); });
    else window.prompt('Copy this link', text);
  }

  /* ---------------- start ---------------- */
  (async function () {
    try {
      if (!(await signIn())) return;
      if (!(await load())) return;
      var job = new URLSearchParams(location.search).get('job');
      if (job) renderJob(job); else renderQueue();
    } catch (e) { fatal('Something went wrong', (e && e.message) || String(e)); }
  })();
})();
