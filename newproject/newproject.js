/* New Project Request (dashboard.baileyharris.com/newproject/), 2 Dec 2026. Replaces the Microsoft Forms
   "New Project Number Request Form" (the old form's 33 responses stay in Forms).
   1. A PD submits a request. It is saved by the bh-contracts Worker and emailed to Accounting (Regina) and Tiffany.
   2. Accounting opens the link, types the CE number (e.g. 2601-00) and saves. The page checks the fiscal year and
      that the GL code matches the Program. Tiffany, the PM, the PD and Ben Sims are emailed.
   3. Tiffany opens the link: Check, then Create in Procore (Standard Project Template, fields, custom fields, team
      roles), copy the Template Job Folder to the year's Projects site, then review and send the two emails.
   Requests live in the Worker's KV. Procore calls go through the Worker as the signed-in creator (about 11 per
   project, plus the list refresh, which is run by hand). Emails are sent as the signed-in person (Mail.Send). */
(function () {
  'use strict';
  /* ---------------- config ---------------- */
  var API = 'https://contracts-api.baileyharris.com';
  var CID = '15326';
  var CLIENT_ID = '1825a1c0-1ce3-4078-aeb7-a4714562c422', TENANT_ID = '848aa890-7982-4028-befa-3323d82583ce';
  var SCOPES = ['User.Read', 'Sites.Selected', 'Mail.Send'];
  var SP_HOST = 'baileyharris.sharepoint.com', GRAPH = 'https://graph.microsoft.com/v1.0';
  var TEMPLATE_SITE = '/sites/Operations', TEMPLATE_PATH = '03 Forms and Templates/Template Job Folder';
  var PAGE = location.origin + '/newproject/';
  var TEMPLATE_NAME = 'Standard Project Template';
  var TIME_ZONE = 'Central Time (US & Canada)';   // Procore's name for Central (not verified against a live project)

  /* used until Tiffany refreshes the lists from Procore (read from the Create Project screen, 2 Dec 2026) */
  var FALLBACK = {
    stages: ['Bidding', 'Construction', 'Course of Construction', 'Post-Construction', 'Post-Warranty', 'Pre-Construction', 'Warranty'],
    work_scopes: ['New Construction', 'Renovation/Alteration', 'Maintenance/Service'],
    sectors: ['Assembly', 'Civil & Infrastructure', 'Commercial', 'Industrial', 'Institutional', 'Mixed-Use', 'Recreation', 'Residential'],
    delivery_methods: ['Construction Management at Risk (CMaR)', 'Construction Manager as Agent (Owners Rep)', 'Design-Bid-Build (DBB)', 'Design-Build (DB)', 'Indefinite Delivery, Indefinite Quantity (IDIQ)', 'Integrated Project Delivery', 'Multi-Prime', 'Public-Private-Partnership (P3)'],
    programs: ['00 Institutional', '01 Industrial', '02 Healthcare', '03 Commercial', '05 Self-Perform'],
    labor_burden: ['32', '35', '36'],
    labor_rates: ['Hard Bid', 'Negotiated']
  };
  /* GL code (last two digits of the job number) -> Program, from the Initial Project Setup procedure */
  var GL = { '00': 'institutional', '01': 'industrial', '02': 'healthcare', '03': 'commercial', '05': 'self' };

  /* ---------------- helpers ---------------- */
  var $ = function (s, el) { return (el || document).querySelector(s); };
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  var norm = function (s) { return String(s || '').toLowerCase().replace(/&/g, 'and').replace(/[^a-z0-9]/g, ''); };
  var money = function (v) { var n = Number(String(v || '').replace(/[$,\s]/g, '')); return isFinite(n) && String(v).trim() !== '' ? n : null; };
  var fmtMoney = function (v) { var n = money(v); return n == null ? '' : '$' + n.toLocaleString('en-US', { maximumFractionDigits: 2 }); };
  var fmtDate = function (d) { return d ? new Date(d + 'T12:00').toLocaleDateString('en-US', { month: 'numeric', day: 'numeric', year: 'numeric' }) : ''; };
  var sleep = function (ms) { return new Promise(function (ok) { setTimeout(ok, ms); }); };
  var view = $('#view');
  function msg(t, kind) { var m = $('#msg'); m.hidden = !t; m.className = 'np-msg' + (kind ? ' is-' + kind : ''); m.textContent = t || ''; if (t) window.scrollTo(0, 0); }
  function curFY() { var d = new Date(); return (d.getMonth() >= 9 ? d.getFullYear() : d.getFullYear() - 1) % 100; }   // FY named by its starting year (Oct 1)
  var pad2 = function (n) { return (n < 10 ? '0' : '') + n; };

  /* ---------------- Microsoft sign-in ---------------- */
  var app, acct;
  async function signIn() {
    app = new msal.PublicClientApplication({ auth: { clientId: CLIENT_ID, authority: 'https://login.microsoftonline.com/' + TENANT_ID, redirectUri: PAGE, navigateToLoginRequestUrl: false }, cache: { cacheLocation: 'localStorage' } });
    await app.initialize();
    var back = await app.handleRedirectPromise();
    acct = (back && back.account) || app.getAllAccounts()[0];
    if (!acct) { sessionStorage.setItem('np-hash', location.hash); await app.loginRedirect({ scopes: SCOPES }); return false; }
    app.setActiveAccount(acct);
    var keep = sessionStorage.getItem('np-hash'); if (keep) { sessionStorage.removeItem('np-hash'); if (!location.hash) history.replaceState(null, '', keep); }
    var n = (acct.name || acct.username || '').split(/\s+/); $('#avatar').textContent = ((n[0] || '')[0] || '') + ((n[1] || '')[0] || '');
    return true;
  }
  async function tokens(force) {
    try {
      var t = await app.acquireTokenSilent({ scopes: SCOPES, account: acct, forceRefresh: !!force });
      var exp = t.idTokenClaims && t.idTokenClaims.exp;
      if (!force && exp && exp * 1000 < Date.now() + 5 * 60e3) t = await app.acquireTokenSilent({ scopes: SCOPES, account: acct, forceRefresh: true });
      return t;
    } catch (e) { await app.acquireTokenRedirect({ scopes: SCOPES, account: acct }); throw e; }
  }

  /* ---------------- Worker ---------------- */
  async function api(path, opt) {
    var t = await tokens(); opt = opt || {};
    for (var attempt = 0; ; attempt++) {
      var h = Object.assign({ Authorization: 'Bearer ' + t.idToken }, opt.headers || {});
      var body = opt.body;
      if (opt.json !== undefined) { h['Content-Type'] = 'application/json'; body = JSON.stringify(opt.json); }
      var r = await fetch(API + path, { method: opt.method || (body ? 'POST' : 'GET'), headers: h, body: body });
      if (r.status === 401 && attempt === 0) { t = await tokens(true); continue; }
      if (r.status === 429 && attempt < 4) { var wait = Number(r.headers.get('Retry-After')) || (5 + attempt * 10); msg('Procore is busy (rate limit). Retrying in ' + wait + ' seconds…'); await sleep(wait * 1000); continue; }
      var txt = await r.text(), j = null; try { j = txt ? JSON.parse(txt) : null; } catch (_) { j = { raw: txt }; }
      if (!r.ok) {
        var er = j && (j.error || j.errors), text = typeof er === 'string' ? er : er && er.message ? er.message : er ? JSON.stringify(er).slice(0, 300) : 'HTTP ' + r.status;
        var e = new Error(text); e.status = r.status; e.body = j; throw e;
      }
      return j;
    }
  }
  function pc(method, path, body) {
    var h = { 'X-Procore-Method': method, 'X-Procore-Path': path };
    if (body) h['Content-Type'] = 'application/json';
    return api('/procore', { method: 'POST', headers: h, body: body ? JSON.stringify(body) : undefined });
  }

  /* ---------------- Graph ---------------- */
  async function gcall(method, path, body) {
    var t = await tokens(), h = { Authorization: 'Bearer ' + t.accessToken };
    if (body) h['Content-Type'] = 'application/json';
    var r = await fetch(path.indexOf('http') === 0 ? path : GRAPH + path, { method: method, headers: h, body: body ? JSON.stringify(body) : undefined });
    var txt = await r.text(), j = null; try { j = txt ? JSON.parse(txt) : null; } catch (_) { j = null; }
    return { ok: r.ok, status: r.status, body: j };
  }
  async function sendMail(to, subject, html, cc, req) {
    if (req && req.test) {   // TEST: never email anyone but the person testing
      html = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:13px;background:#ffeb9c;color:#9c6500;padding:8px 12px;margin-bottom:12px"><b>TEST</b> - would have gone to: ' + esc((to || []).concat(cc || []).filter(Boolean).join(', ')) + '</div>' + html;
      to = [acct.username]; cc = []; subject = '[TEST] ' + subject;
    }
    var rc = function (a) { return (a || []).filter(Boolean).map(function (x) { return { emailAddress: { address: x } }; }); };
    var r = await gcall('POST', '/me/sendMail', { message: { subject: subject, body: { contentType: 'HTML', content: html }, toRecipients: rc(to), ccRecipients: rc(cc) }, saveToSentItems: true });
    if (!r.ok) throw new Error('Email not sent: ' + ((r.body && r.body.error && r.body.error.message) || 'HTTP ' + r.status) + (r.status === 403 ? ' (Mail.Send not granted)' : ''));
  }
  var uniq = function (a) { var s = {}; return a.filter(function (x) { x = String(x || '').toLowerCase().trim(); if (!x || s[x]) return false; s[x] = 1; return true; }); };
  function mailShell(intro, req, btnText, extraRows) {
    var rows = [['Project', req.number ? req.number + ' ' + req.form.name : req.form.name], ['Program', req.form.program], ['Stage', req.form.stage], ['Location', addr(req.form)],
      ['Contract amount', fmtMoney(req.form.total_value)], ['Projected dates', fmtDate(req.form.start_date) + ' to ' + fmtDate(req.form.end_date)],
      ['Owner', req.form.owner_name], ['PM/APM/PE', personName(req.form.pm)], ['Superintendent', personName(req.form.super)], ['Requested by', req.by.name]].concat(extraRows || []);
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#211e1e"><p>' + intro + '</p><table style="border-collapse:collapse;font-size:14px">' +
      rows.filter(function (r) { return r[1]; }).map(function (r) { return '<tr><td style="padding:3px 14px 3px 0;color:#484b4d">' + esc(r[0]) + '</td><td style="padding:3px 0"><b>' + esc(r[1]) + '</b></td></tr>'; }).join('') +
      '</table><p style="margin:18px 0"><a href="' + PAGE + '#r=' + encodeURIComponent(req.id) + '" style="background:#ed2b30;color:#fff;padding:9px 16px;text-decoration:none;font-weight:700">' + esc(btnText) + '</a></p><p>Bailey-Harris Construction</p></div>';
  }

  /* ---------------- data from the Worker ---------------- */
  var ME = null, LISTS = {}, TEMPLATES = {};
  var TESTMODE = function () { return !!(ME && ME.creator) && sessionStorage.getItem('np-test') === '1'; };
  var names = function (arr) { return (arr || []).map(function (x) { return typeof x === 'string' ? x : x.name; }); };
  function opts(key) { var l = LISTS[key]; return l && l.length ? names(l) : (FALLBACK[key] || []); }
  function cfOpts(key) { var c = LISTS.cf && LISTS.cf[key]; return c && c.options && c.options.length ? c.options.map(function (o) { return o.label; }) : (FALLBACK[key] || []); }
  function people() { return LISTS.people || []; }
  function personLabel(p) { return p ? p.name + (p.email ? ' <' + p.email + '>' : '') : ''; }
  function personName(p) { return p ? (typeof p === 'string' ? p : p.name) : ''; }
  function findPerson(text) {
    var t = String(text || '').trim(); if (!t) return null;
    var m = t.match(/<([^>]+)>/), email = (m ? m[1] : /@/.test(t) ? t : '').toLowerCase().trim();
    var list = people(), hit = list.filter(function (p) { return email ? (p.email || '').toLowerCase() === email : norm(p.name) === norm(t); });
    return hit.length === 1 ? hit[0] : null;
  }
  function addr(f) { return [f.street, f.city, [f.state, f.zip].filter(Boolean).join(' ')].filter(Boolean).join(', '); }

  /* ---------------- the form ---------------- */
  var FIELDS = [
    { sec: 'General project information' },
    { k: 'stage', l: 'Stage', t: 'select', req: 1, o: function () { return opts('stages'); } },
    { k: 'name', l: 'Requested project name', t: 'text', req: 1, max: 80, hint: 'How it will appear in Procore and on the SharePoint folder. Accounting may shorten it in CE; the project number ties them together.' },
    { k: 'description', l: 'Project description', t: 'area', req: 1, full: 1, hint: 'e.g. "Three floors are being added to the West Pavilion at East Alabama Medical Center…"' },
    { k: 'work_scope', l: 'Work scope', t: 'select', req: 1, o: function () { return opts('work_scopes'); } },
    { k: 'sector', l: 'Sector', t: 'select', req: 1, o: function () { return opts('sectors'); } },
    { k: 'delivery_method', l: 'Delivery method', t: 'select', req: 1, o: function () { return opts('delivery_methods'); } },
    { k: 'square_feet', l: 'Square footage', t: 'num', req: 1, hint: 'An estimate is fine.' },
    { k: 'total_value', l: 'Contract amount (total value)', t: 'money', req: 1 },
    { k: 'bid_type', l: 'Bid type', t: 'select', req: 1, o: function () { return opts('bid_types'); } },
    { k: 'program', l: 'Program', t: 'select', req: 1, o: function () { return opts('programs'); }, hint: 'Sets the GL code at the end of the project number.' },
    { sec: 'Project location and dates' },
    { k: 'street', l: 'Street address', t: 'text', full: 1 },
    { k: 'city', l: 'City', t: 'text', req: 1 },
    { k: 'state', l: 'State', t: 'text', req: 1, def: 'AL', max: 2 },
    { k: 'zip', l: 'ZIP', t: 'text', max: 10 },
    { k: 'start_date', l: 'Projected start date', t: 'date', req: 1 },
    { k: 'end_date', l: 'Projected completion date', t: 'date', req: 1 },
    { sec: 'Additional information' },
    { k: 'contract_type', l: 'Contract type', t: 'select', req: 1, o: function () { return cfOpts('contract_type'); } },
    { k: 'labor_burden', l: 'Labor burden %', t: 'select', req: 1, other: 1, num: 1, o: function () { return cfOpts('labor_burden'); }, hint: 'Pick Other to type a different rate, e.g. 33.' },
    { k: 'labor_rates', l: 'Labor rates', t: 'select', req: 1, o: function () { return cfOpts('labor_rates'); } },
    { k: 'tax_exempt', l: 'Tax exempt project?', t: 'select', req: 1, o: function () { return ['Yes', 'No']; } },
    { k: 'retainage_pct', l: 'Retainage percentage', t: 'text', req: 1, hint: 'e.g. 5%' },
    { k: 'retainage_duration', l: 'Retainage duration', t: 'select', req: 1, o: function () { return ['Throughout', 'Thru 50%']; } },
    { k: 'bim', l: 'Is BIM needed?', t: 'select', req: 1, o: function () { return ['Yes', 'No']; } },
    { sec: 'Project team' },
    { k: 'owner_name', l: 'Owner name', t: 'text', req: 1, list: 'np-vendors', hint: 'Name of the business. Pick from the Procore directory if it is there.' },
    { k: 'owner_address', l: 'Owner address', t: 'text', hint: 'Only if the owner is not already in Procore.' },
    { k: 'owner_contact', l: 'Owner primary contact', t: 'area', hint: 'Name, email, phone.' },
    { k: 'architect', l: 'Architect name', t: 'text', list: 'np-vendors' },
    { k: 'pm', l: 'PM / APM / PE', t: 'person', req: 1 },
    { k: 'super', l: 'Superintendent / Asst. Super / FE', t: 'person' },
    { k: 'comments', l: 'Additional information / comments', t: 'area', full: 1 }
  ];
  function fieldHtml(f, val) {
    var id = 'f-' + f.k, v = val == null ? (f.def || '') : val, inp;
    var o0 = f.t === 'select' ? f.o() : null;
    if (f.t === 'select' && !o0.length) inp = '<input id="' + id + '" type="text" value="' + esc(v) + '" placeholder="Type it (the Procore list has not been loaded yet)">';
    else if (f.t === 'select') {
      var o = o0, has = o.indexOf(v) >= 0 || !v;
      if (f.other) { var isOther = !!v && o.indexOf(v) < 0;
        inp = '<select id="' + id + '" data-other="1"><option value="">Select…</option>' + o.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '<option value="__other"' + (isOther ? ' selected' : '') + '>Other…</option></select>' +
          '<input id="' + id + '-other" type="text" inputmode="decimal" placeholder="Type the rate" style="margin-top:6px" value="' + esc(isOther ? v : '') + '"' + (isOther ? '' : ' hidden') + '>'; }
      else inp = '<select id="' + id + '"><option value="">Select…</option>' + o.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + (has ? '' : '<option selected>' + esc(v) + '</option>') + '</select>';
    } else if (f.t === 'area') inp = '<textarea id="' + id + '">' + esc(v) + '</textarea>';
    else if (f.t === 'person') inp = '<input id="' + id + '" list="np-people" autocomplete="off" value="' + esc(typeof v === 'object' ? personLabel(v) : v) + '" placeholder="Start typing a name">';
    else inp = '<input id="' + id + '" type="' + (f.t === 'date' ? 'date' : 'text') + '"' + (f.t === 'num' || f.t === 'money' ? ' inputmode="decimal"' : '') + (f.max ? ' maxlength="' + f.max + '"' : '') + (f.list ? ' list="' + f.list + '" autocomplete="off"' : '') + ' value="' + esc(v) + '">';
    return '<div class="np-f' + (f.full ? ' full' : '') + '" data-k="' + f.k + '"><label for="' + id + '">' + esc(f.l) + (f.req ? ' <span class="req">*</span>' : '') + '</label>' + inp + (f.hint ? '<small>' + esc(f.hint) + '</small>' : '') + '<div class="err" hidden></div></div>';
  }
  function formView(prev) {
    var html = '', open = false;
    FIELDS.forEach(function (f) {
      if (f.sec) { html += (open ? '</div></section>' : '') + '<section class="np-sec"><h2>' + esc(f.sec) + '</h2><div class="np-grid">'; open = true; return; }
      html += fieldHtml(f, prev && prev[f.k]);
    });
    html += '</div></section>';
    html += '<datalist id="np-people">' + people().map(function (p) { return '<option value="' + esc(personLabel(p)) + '">' + esc(p.title || '') + '</option>'; }).join('') + '</datalist>';
    html += '<datalist id="np-vendors">' + (LISTS.vendors || []).map(function (v) { return '<option value="' + esc(v.name) + '">'; }).join('') + '</datalist>';
    view.innerHTML = (TESTMODE() ? '<div class="np-msg" style="background:var(--bh-warn-bg);color:var(--bh-warn-ink);border-left-color:var(--bh-warn-ink)"><b>Test mode.</b> This request is marked TEST: only you can see it, every email goes to you only, and Create in Procore and the folder copy are switched off.</div>' : '') + '<p class="bh-caption">Submit this form to request a project name and number. Accounting assigns the number, then the Process Manager creates the job in Procore and SharePoint and sends the New Project email. Fields marked <span style="color:var(--bh-red)">*</span> are required.</p>' + html +
      '<div class="np-actions"><a class="bh-btn-outline" href="#">Cancel</a><button class="bh-btn" id="np-submit">Submit request</button></div>';
    Array.prototype.forEach.call(document.querySelectorAll('select[data-other]'), function (sel) { sel.onchange = function () { var o = $('#' + sel.id + '-other'); o.hidden = sel.value !== '__other'; if (!o.hidden) o.focus(); }; });
    $('#np-submit').onclick = submit;
  }
  function readForm() {
    var out = {}, bad = 0;
    FIELDS.forEach(function (f) {
      if (f.sec) return;
      var box = $('.np-f[data-k="' + f.k + '"]'), el = $('#f-' + f.k), v = el.value.trim(), err = '';
      if (f.other && v === '__other') { v = $('#f-' + f.k + '-other').value.trim().replace(/%$/, ''); if (!v) err = 'Type the rate, or pick one from the list.'; }
      if (!err && f.num && v && !/^\d{1,2}(\.\d{1,2})?$/.test(v)) err = 'A percentage, e.g. 33 or 33.5.';
      if (f.req && !v) err = 'Required.';
      else if (f.t === 'num' && v && !isFinite(Number(v.replace(/[,\s]/g, '')))) err = 'Numbers only.';
      else if (f.t === 'money' && v && money(v) == null) err = 'Enter an amount, e.g. 4,250,000.';
      else if (f.k === 'end_date' && v && out.start_date && v <= out.start_date) err = 'Must be after the start date.';
      else if (f.k === 'state' && v && !/^[A-Za-z]{2}$/.test(v)) err = 'Two-letter state code.';
      if (f.t === 'person' && v) { var p = findPerson(v); if (p) v = { id: p.id, name: p.name, email: p.email }; else if (people().length) err = 'Pick a name from the list so Procore gets the right person.'; else v = { name: v }; }
      if (f.t === 'num' && v) v = String(v).replace(/[,\s]/g, '');
      if (f.k === 'state') v = v.toUpperCase();
      box.classList.toggle('is-bad', !!err); var e = $('.err', box); e.hidden = !err; e.textContent = err; if (err) bad++;
      out[f.k] = v;
    });
    return bad ? null : out;
  }
  async function submit() {
    var f = readForm(); if (!f) { msg('Some answers need attention (marked in red).', 'bad'); var b = $('.np-f.is-bad'); if (b) b.scrollIntoView({ block: 'center' }); return; }
    var btn = $('#np-submit'); btn.disabled = true; btn.textContent = 'Submitting…';
    try {
      var r = await api('/np/submit', { json: { form: f, test: TESTMODE() } });
      var req = r.request, mailNote = '';
      try { await sendMail(ME.notify.submit, 'New Project Number Request - ' + f.name, mailShell('A new project number has been requested. Accounting: create the job in CE, then open the request to enter the project number.', req, 'Open the request'), null, req); }
      catch (e) { mailNote = ' ' + e.message + ' Let Accounting know by email.'; }
      location.hash = '#r=' + encodeURIComponent(req.id);
      setTimeout(function () { msg((req.test ? 'TEST request submitted. The email went to you only.' : 'Request submitted. Accounting and the Process Manager have been notified.') + mailNote, mailNote ? 'bad' : 'ok'); }, 50);
    } catch (e) { msg(e.message, 'bad'); btn.disabled = false; btn.textContent = 'Submit request'; }
  }

  /* ---------------- list ---------------- */
  async function listView() {
    view.innerHTML = '<p class="bh-caption">Loading requests…</p>';
    var rows = (await api('/np/list')).requests || [];
    view.innerHTML = '<section class="np-sec"><h2>Requests</h2><p class="bh-caption">' + (ME.accounting || ME.creator ? 'All requests.' : 'Requests you submitted or are named on.') + '</p>' +
      (rows.length ? '<div class="bh-table-wrap"><table class="bh-table"><thead><tr><th>Project</th><th>Number</th><th>Status</th><th>Requested by</th><th>Submitted</th></tr></thead><tbody>' +
        rows.map(function (r) { return '<tr><td><a href="#r=' + encodeURIComponent(r.id) + '">' + esc(r.name) + '</a>' + (r.test ? ' <span class="np-status submitted">TEST</span>' : '') + '</td><td>' + esc(r.number || '') + '</td><td><span class="np-status ' + r.status + '">' + esc(statusText(r.status)) + '</span></td><td>' + esc(r.by) + '</td><td>' + esc(new Date(r.created).toLocaleDateString('en-US')) + '</td></tr>'; }).join('') +
        '</tbody></table></div>' : '<p>No requests yet. <a href="#new">Submit a new request</a>.</p>') + '</section>' +
      (ME.creator ? '<section class="np-sec"><h2>Procore lists</h2><p class="bh-caption">The form\'s dropdowns (stages, bid types, programs, contract type, labor burden and rates), the people picker and the owner list come from Procore. Refresh when Procore\'s lists change: about 30-50 Procore calls, not in the hour after the Project data pull.</p>' +
        '<p class="bh-caption"><label><input type="checkbox" id="np-testmode"' + (TESTMODE() ? ' checked' : '') + '> <b>Test mode</b> for new requests: emails go to you only, marked TEST; Create in Procore and the folder copy are off; only you see them.</label></p>' +
        '<p class="bh-caption" id="np-conn">Checking your Procore connection...</p><p class="bh-caption">Last refreshed: <b id="np-listsat">' + esc(LISTS.at ? new Date(LISTS.at).toLocaleString('en-US') : 'never (the form is using the defaults)') + '</b> <button class="bh-btn-outline" id="np-refresh">Refresh lists</button></p></section>' : '');
    if (ME.creator) { connStatus(); wireRefresh(); $('#np-testmode').onchange = function () { sessionStorage.setItem('np-test', this.checked ? '1' : '0'); msg(this.checked ? 'Test mode on. New requests you submit are TEST requests.' : 'Test mode off.', 'ok'); }; }
  }
  var statusText = function (s) { return { submitted: 'Waiting for number', numbered: 'Number assigned', created: 'Set up' }[s] || s; };

  /* ---------------- one request ---------------- */
  var REQ = null;
  async function requestView(id) {
    view.innerHTML = '<p class="bh-caption">Loading…</p>';
    REQ = (await api('/np/get?id=' + encodeURIComponent(id))).request;
    var r = REQ, f = r.form, st = r.status;
    var steps = '<div class="np-steps"><span class="done">1 · Submitted ' + esc(new Date(r.created).toLocaleDateString('en-US')) + '</span><span class="' + (st === 'submitted' ? 'on' : 'done') + '">2 · Number' + (r.number ? ' ' + esc(r.number) : '') + '</span><span class="' + (st === 'created' ? 'done' : st === 'numbered' ? 'on' : '') + '">3 · Procore and SharePoint</span></div>';
    var sum = '<section class="np-sec"><h2>' + esc((r.number ? r.number + ' ' : '') + f.name) + ' <span class="np-status ' + st + '">' + esc(statusText(st)) + '</span>' + (r.test ? ' <span class="np-status submitted">TEST</span>' : '') + '</h2><p class="bh-caption">Requested by ' + esc(r.by.name) + ' (' + esc(r.by.email) + ')</p><table class="np-kv">' +
      FIELDS.filter(function (x) { return !x.sec; }).map(function (x) { var v = f[x.k]; if (x.t === 'person') v = personLabel(typeof v === 'object' ? v : v ? { name: v } : null); if (x.t === 'money') v = fmtMoney(v); if (x.t === 'date') v = fmtDate(v); return v ? '<tr><th>' + esc(x.l) + '</th><td>' + esc(v) + '</td></tr>' : ''; }).join('') + '</table></section>';
    var testbar = r.test ? '<div class="np-msg" style="background:var(--bh-warn-bg);color:var(--bh-warn-ink);border-left-color:var(--bh-warn-ink)"><b>TEST request.</b> Emails go to you only. Check works (read-only); Create in Procore and the folder copy are off. <button class="bh-btn-outline" id="np-del">Delete this test request</button></div>' : '';
    view.innerHTML = testbar + steps + (ME.accounting && st === 'submitted' ? numberBox() : '') + (ME.creator && st !== 'submitted' ? createBox() : '') + sum;
    if (ME.accounting && st === 'submitted') wireNumber();
    if (ME.creator && st !== 'submitted') wireCreate();
    if (r.test) {
      ['#np-create', '#np-sp'].forEach(function (q) { var b = $(q); if (b) { b.disabled = true; b.title = 'Off for test requests'; b.textContent += ' (off in test)'; } });
      var del = $('#np-del'); if (del) del.onclick = async function () { if (!confirm('Delete this TEST request?')) return; try { await api('/np/delete', { json: { id: r.id } }); location.hash = '#'; setTimeout(function () { msg('Test request deleted.', 'ok'); }, 50); } catch (e) { msg(e.message, 'bad'); } };
    }
  }

  /* ---- step 2: Accounting enters the number ---- */
  function numberBox() {
    return '<section class="np-sec"><h2>Enter the project number</h2><p class="bh-caption">Create the job in CE first, then enter its number exactly as it is in CE: fiscal year + job number + GL code, e.g. 2601-00.</p>' +
      '<div class="np-f"><label for="np-number">Project number</label><input id="np-number" class="np-num" placeholder="' + pad2(curFY()) + '01-00" maxlength="7"></div><ul class="np-check" id="np-numcheck"></ul>' +
      '<div class="np-actions"><button class="bh-btn" id="np-numsave" disabled>Save number and notify</button></div></section>';
  }
  function checkNumber(n) {
    var out = [], m = String(n || '').trim().match(/^(\d{2})(\d{2})-(\d{2})$/);
    if (!m) return [{ bad: 1, t: 'Format must be FYJJ-GG, e.g. ' + pad2(curFY()) + '01-00.' }];
    out.push(+m[1] === curFY() ? { t: 'Fiscal year ' + m[1] + ' (FY 20' + m[1] + ').' } : { warn: 1, t: 'Fiscal year ' + m[1] + ' is not the current FY (' + pad2(curFY()) + '). Check before saving.' });
    var want = GL[m[3]], prog = norm(REQ.form.program);
    if (!want) out.push({ bad: 1, t: 'GL code ' + m[3] + ' is not a Program (00, 01, 02, 03 or 05).' });
    else out.push(prog.indexOf(want) >= 0 ? { t: 'GL code ' + m[3] + ' matches the Program (' + REQ.form.program + ').' } : { bad: 1, t: 'GL code ' + m[3] + ' does not match the Program on the request (' + REQ.form.program + ').' });
    return out;
  }
  function wireNumber() {
    var inp = $('#np-number'), btn = $('#np-numsave');
    inp.oninput = function () {
      var c = checkNumber(inp.value);
      $('#np-numcheck').innerHTML = inp.value.trim() ? c.map(function (x) { return '<li class="' + (x.bad ? 'bad' : x.warn ? 'warn' : 'ok') + '">' + esc(x.t) + '</li>'; }).join('') : '';
      btn.disabled = c.some(function (x) { return x.bad; });
    };
    btn.onclick = async function () {
      btn.disabled = true; btn.textContent = 'Saving…';
      try {
        var r = (await api('/np/number', { json: { id: REQ.id, number: inp.value.trim() } })).request, note = '';
        var to = uniq(ME.notify.number.concat([r.by.email, r.form.pm && r.form.pm.email]));
        try { await sendMail(to, 'Project Number Assigned - ' + r.number + ' ' + r.form.name, mailShell('Accounting has assigned project number <b>' + esc(r.number) + '</b>. The Process Manager will now set the job up in Procore and SharePoint.', r, 'Open the request'), null, r); }
        catch (e) { note = ' ' + e.message; }
        await requestView(REQ.id);
        msg('Number saved' + (note ? '.' + note : r.test ? '. TEST: the email went to you only.' : ' and the team has been emailed.'), note ? 'bad' : 'ok');
      } catch (e) { msg(e.message, 'bad'); btn.disabled = false; btn.textContent = 'Save number and notify'; }
    };
  }

  /* ---- step 3: Procore, SharePoint, emails (creator only) ---- */
  function createBox() {
    var r = REQ, pcDone = r.procore && r.procore.id, spDone = r.sp && r.sp.url;
    return '<section class="np-sec"><h2>Procore</h2><p class="bh-caption">' + (pcDone ? 'Created: <a href="' + esc(r.procore.url) + '" target="_blank" rel="noopener">open in Procore</a>. Re-run finishes any step that did not complete; it never creates a second project.' : 'Check first: it shows exactly what will be sent and stops on anything missing. Create runs about 11 Procore calls.') + '</p>' +
      '<p class="bh-caption" id="np-conn">Checking your Procore connection…</p>' +
      '<p class="bh-caption">Lists from Procore: <b id="np-listsat">' + esc(LISTS.at ? new Date(LISTS.at).toLocaleString('en-US') : 'never refreshed (using the defaults)') + '</b> <button class="bh-btn-outline" id="np-refresh">Refresh lists</button></p>' +
      '<div id="np-plan"></div><div class="np-actions"><button class="bh-btn-outline" id="np-check">Check</button><button class="bh-btn" id="np-create" disabled>' + (pcDone ? 'Re-run remaining steps' : 'Create in Procore') + '</button></div><div class="np-log" id="np-log" hidden></div></section>' +
      '<section class="np-sec"><h2>SharePoint</h2><p class="bh-caption">' + (spDone ? 'Folder: <a href="' + esc(r.sp.url) + '" target="_blank" rel="noopener">' + esc(r.sp.name) + '</a>' : 'Copies Operations › ' + esc(TEMPLATE_PATH) + ' to ' + esc(spSite()) + ' › Documents as <b>' + esc(spName()) + '</b>.') + '</p>' +
      '<div class="np-actions"><button class="bh-btn" id="np-sp"' + (spDone ? ' disabled' : '') + '>Copy Template Job Folder</button></div></section>' +
      mailBox('announce', 'New Project email') + mailBox('startup', 'Start Up email');
  }
  var spSite = function () { return '/sites/20' + String(REQ.number || '').slice(0, 2) + 'Projects'; };
  var spName = function () { return (REQ.number + ' ' + REQ.form.name).replace(/["*:<>?/\\|#%]/g, '').trim(); };

  function log(t) { var l = $('#np-log'); l.hidden = false; l.textContent += t + '\n'; l.scrollTop = l.scrollHeight; }
  async function connStatus() {
    var el = $('#np-conn');
    try {
      var s = await api('/procore/status');
      el.innerHTML = s.connected ? 'Procore: connected as ' + esc(s.you) + '.' : 'Procore: not connected. <button class="bh-btn-outline" id="np-connect">Connect your Procore login</button>';
      var b = $('#np-connect'); if (b) b.onclick = async function () { var u = await api('/procore/start', { json: { back: 'newproject', hash: location.hash } }); location.href = u.url; };
      return s.connected;
    } catch (e) { el.textContent = 'Procore connection check failed: ' + e.message; return false; }
  }
  function wireRefresh() {
    if (!$('#np-refresh')) return;
    $('#np-refresh').onclick = async function () {
      var b = this; b.disabled = true; b.textContent = 'Refreshing (about 30–50 Procore calls)…';
      try { var r = await api('/np/lists/refresh', { method: 'POST' }); LISTS = r.lists || {}; $('#np-listsat').textContent = new Date(LISTS.at).toLocaleString('en-US'); msg('Lists refreshed: ' + r.report.join(' · '), r.report.some(function (x) { return /failed/i.test(x); }) ? 'bad' : 'ok'); }
      catch (e) { msg(e.message, 'bad'); }
      b.disabled = false; b.textContent = 'Refresh lists';
    };
  }
  function wireCreate() {
    connStatus();
    wireRefresh();
    $('#np-check').onclick = function () { plan().catch(function (e) { msg(e.message, 'bad'); }); };
    $('#np-create').onclick = function () { create().catch(function (e) { log('STOPPED: ' + e.message); msg(e.message, 'bad'); }); };
    $('#np-sp').onclick = function () { copyFolder().catch(function (e) { msg(e.message, 'bad'); $('#np-sp').disabled = false; }); };
    ['announce', 'startup'].forEach(wireMail);
  }

  /* map the request to Procore */
  function idOf(listKey, label) { var l = LISTS[listKey] || [], n = norm(label); var h = l.filter(function (x) { return norm(x.name) === n; }); return h.length === 1 ? h[0].id : null; }
  function programId(label) {
    var id = idOf('programs', label); if (id) return id;
    var key = GL[String(REQ.number || '').slice(-2)], l = (LISTS.programs || []).filter(function (x) { return key && norm(x.name).indexOf(key) >= 0; });
    return l.length === 1 ? l[0].id : null;
  }
  function cfValue(key, label) {
    var c = LISTS.cf && LISTS.cf[key]; if (!c) return null;
    if (c.options && c.options.length) { var o = c.options.filter(function (x) { return norm(x.label) === norm(label); }); return o.length === 1 ? { id: c.id, value: o[0].id, show: o[0].label } : null; }
    return { id: c.id, value: label, show: label };
  }
  var PLAN = null;
  async function plan() {
    var r = REQ, f = r.form, checks = [], P = { project: {}, later: {}, cf: {}, roles: [] };
    var need = function (ok, good, bad, warnOnly) { checks.push(ok ? { t: good } : warnOnly ? { warn: 1, t: bad } : { bad: 1, t: bad }); return ok; };
    $('#np-plan').innerHTML = '<p class="bh-caption">Checking…</p>';
    var tpl = LISTS.template && LISTS.template.id;
    need(tpl, 'Template: ' + TEMPLATE_NAME + ' (' + tpl + ').', 'Template id unknown: refresh the lists. If Procore does not list templates through the API, type the id from the template\'s URL in Company Admin below.');
    P.project = { name: f.name, project_number: r.number, description: f.description, square_feet: Number(f.square_feet) || null, total_value: money(f.total_value),
      address: f.street || '', city: f.city, state_code: f.state, zip: f.zip || '', country_code: 'US', time_zone: TIME_ZONE, start_date: f.start_date, completion_date: f.end_date, active: true };
    var stage = idOf('stages', f.stage), bid = idOf('bid_types', f.bid_type), prog = programId(f.program);
    if (need(stage, 'Stage: ' + f.stage + '.', 'Stage "' + f.stage + '" not found in Procore\'s list (refresh the lists).')) P.project.project_stage_id = stage;
    if (need(bid, 'Bid type: ' + f.bid_type + '.', 'Bid type "' + f.bid_type + '" not found in Procore\'s list (refresh the lists).')) P.project.project_bid_type_id = bid;
    if (need(prog, 'Program: ' + f.program + ' (GL ' + String(r.number).slice(-2) + ').', 'Program "' + f.program + '" not found in Procore\'s list (refresh the lists).')) P.project.program_id = prog;
    need(f.city && P.project.total_value != null && f.start_date && f.end_date, 'City, total value and dates present.', 'City, total value or a date is missing.');
    P.later = { work_scope: f.work_scope, sector: f.sector, delivery_method: f.delivery_method };   // field names not verified: sent after create so a rejection can't block it
    [['contract_type', f.contract_type], ['labor_burden', f.labor_burden], ['labor_rates', f.labor_rates]].forEach(function (x) {
      var v = cfValue(x[0], x[1]); if (need(v, 'Custom field ' + x[0].replace('_', ' ') + ': ' + x[1] + '.', 'Custom field ' + x[0].replace('_', ' ') + ' not matched ("' + x[1] + '") - it will be skipped; set it by hand.', true)) P.cf[x[0]] = v;
    });
    var pd = findPerson(r.by.email), pdf = LISTS.cf && LISTS.cf.project_director;
    if (need(pd && pdf, 'Project Director: ' + r.by.name + '.', 'Project Director (' + r.by.name + ') not matched to a Procore user or field - set it by hand.', true)) P.cf.project_director = { id: pdf.id, value: pd.id, show: pd.name };
    [['pm', /^project manager$/i, 'Project Manager'], ['super', /^superintendent$/i, 'Superintendent']].forEach(function (x) {
      var p = f[x[0]]; if (!p) return;
      need(p.id, x[2] + ': ' + p.name + '.', x[2] + ' "' + personName(p) + '" has no Procore user - add them to the project by hand.', true);
      if (p.id) P.roles.push({ re: x[1], label: x[2], user: p });
    });
    checks.push({ warn: 1, t: 'Owner (' + f.owner_name + ')' + (f.architect ? ' and architect (' + f.architect + ')' : '') + ': assign in the Home tool by hand for now.' });
    if (!(r.procore && r.procore.id)) {
      try {
        var all = [], page = 1;
        while (page < 6) { var b = await pc('GET', '/rest/v1.0/projects?company_id=' + CID + '&filters[by_status]=All&page=' + page + '&per_page=300'); all = all.concat(b || []); if (!b || b.length < 300) break; page++; }
        var dup = all.filter(function (p) { return String(p.project_number || '').trim().toUpperCase() === String(r.number).toUpperCase(); });
        need(!dup.length, 'Number ' + r.number + ' is not used by any of ' + all.length + ' Procore projects.', 'Number ' + r.number + ' is already used in Procore: ' + dup.map(function (p) { return p.name; }).join(', ') + '.');
      } catch (e) { need(false, '', 'Could not check Procore for a duplicate number: ' + e.message); }
    }
    PLAN = P;
    var bad = checks.some(function (c) { return c.bad; });
    $('#np-plan').innerHTML = '<ul class="np-check">' + checks.map(function (c) { return '<li class="' + (c.bad ? 'bad' : c.warn ? 'warn' : 'ok') + '">' + esc(c.t) + '</li>'; }).join('') + '</ul>' +
      (tpl ? '' : '<div class="np-f" style="max-width:260px;margin-top:10px"><label for="np-tpl">Template id (from Company Admin)</label><input id="np-tpl" inputmode="numeric"></div>') +
      '<details style="margin-top:10px"><summary class="bh-caption">What will be sent</summary><div class="np-log">' + esc(JSON.stringify({ project: P.project, after_create: P.later, custom_fields: P.cf, roles: P.roles.map(function (x) { return x.label + ': ' + x.user.name; }) }, null, 2)) + '</div></details>';
    var tin = $('#np-tpl'); if (tin) tin.oninput = function () { $('#np-create').disabled = bad || !!REQ.test || !/^\d+$/.test(tin.value.trim()); };
    $('#np-create').disabled = bad || !tpl || !!REQ.test;
  }
  function kept(res, key, want) {
    if (!res) return false;
    var v = res[key]; if (v == null && /_id$/.test(key)) { var o = res[key.replace(/_id$/, '')]; v = o && o.id; }
    if (v && typeof v === 'object' && 'id' in v) v = v.id;
    return String(v == null ? '' : v).toLowerCase() === String(want == null ? '' : want).toLowerCase() || (typeof want === 'number' && Number(v) === want);
  }
  async function saveState(patch) { REQ = (await api('/np/update', { json: Object.assign({ id: REQ.id }, patch) })).request; }
  async function create() {
    if (REQ.test) throw new Error('Create in Procore is off for test requests.');
    if (!PLAN) throw new Error('Run Check first.');
    var btn = $('#np-create'); btn.disabled = true; $('#np-log').textContent = '';
    var pid = REQ.procore && REQ.procore.id, P = PLAN, base = '?company_id=' + CID;
    if (!pid) {
      var tpl = (LISTS.template && LISTS.template.id) || Number(($('#np-tpl') || {}).value);
      log('Creating ' + REQ.number + ' ' + REQ.form.name + ' from ' + TEMPLATE_NAME + '…');
      var made = await pc('POST', '/rest/v1.0/projects' + base, { company_id: Number(CID), project: Object.assign({ project_template_id: tpl }, P.project) });
      pid = made && made.id; if (!pid) throw new Error('Procore did not return a project id.');
      await saveState({ procore: { id: pid, url: 'https://app.procore.com/' + pid + '/project/home' }, log: 'Created Procore project ' + pid, status: 'created' });
      log('Created: project ' + pid + '.');
    } else log('Project ' + pid + ' already exists: finishing the remaining steps.');
    var res = await pc('GET', '/rest/v1.0/projects/' + pid + base), miss = Object.keys(P.project).filter(function (k) { return !kept(res, k, P.project[k]); });
    log(miss.length ? 'Check these in Procore (not read back as sent): ' + miss.join(', ') : 'All project fields read back as sent.');
    try {
      await pc('PATCH', '/rest/v1.0/projects/' + pid + base, { project: P.later });
      res = await pc('GET', '/rest/v1.0/projects/' + pid + base);
      var lm = Object.keys(P.later).filter(function (k) { return !kept(res, k, P.later[k]); });
      log(lm.length ? 'Set by hand (Procore did not keep them): ' + lm.map(function (k) { return k + ' = ' + P.later[k]; }).join('; ') : 'Work scope, sector and delivery method saved.');
    } catch (e) { log('Work scope / sector / delivery method not saved (' + e.message + '): set them by hand.'); }
    var cf = {}; Object.keys(P.cf).forEach(function (k) { cf['custom_field_' + P.cf[k].id] = P.cf[k].value; });
    if (Object.keys(cf).length) {
      try { await pc('PATCH', '/rest/v1.0/projects/' + pid + base, { project: cf }); log('Custom fields sent: ' + Object.keys(P.cf).map(function (k) { return k + ' = ' + P.cf[k].show; }).join('; ') + '. Check them on the project.'); }
      catch (e) { log('Custom fields not saved (' + e.message + '): set them by hand.'); }
    }
    if (P.roles.length) {
      try {
        var roles = await pc('GET', '/rest/v1.0/project_roles?project_id=' + pid);
        for (var i = 0; i < P.roles.length; i++) {
          var x = P.roles[i], role = (roles || []).filter(function (r) { return x.re.test(String(r.role || r.name || '').trim()); })[0];
          if (!role) { log('No "' + x.label + '" role on the project: assign ' + x.user.name + ' by hand.'); continue; }
          try { await pc('POST', '/rest/v1.0/projects/' + pid + '/users/' + x.user.id + '/actions/add'); } catch (e) { if (!/already/i.test(e.message)) log('Adding ' + x.user.name + ' to the project: ' + e.message); }
          await pc('PATCH', '/rest/v1.0/project_roles/' + role.id + '?project_id=' + pid, { project_role: { user_id: x.user.id } });
          log(x.label + ': ' + x.user.name + ' assigned.');
        }
      } catch (e) { log('Roles not assigned (' + e.message + '): assign them in the Home tool.'); }
    }
    log('Owner and architect: assign them in the Home tool.');
    await saveState({ log: $('#np-log').textContent });
    msg('Procore step finished. Read the log for anything to set by hand.', 'ok');
    btn.disabled = false; btn.textContent = 'Re-run remaining steps';
  }

  /* SharePoint: copy the Template Job Folder to the year's Projects site (Graph, as the signed-in creator) */
  async function siteDrive(site) {
    var s = await gcall('GET', '/sites/' + SP_HOST + ':' + site + '?$select=id');
    if (!s.ok) throw new Error('Cannot reach ' + site + ' (' + s.status + '). The dashboards app needs a Sites.Selected grant on it.');
    var d = await gcall('GET', '/sites/' + s.body.id + '/drives?$select=id,name');
    var lib = ((d.body && d.body.value) || []).filter(function (x) { return x.name === 'Documents' || x.name === 'Shared Documents'; })[0];
    if (!lib) throw new Error('No Documents library on ' + site + '.');
    return lib.id;
  }
  async function copyFolder() {
    if (REQ.test) throw new Error('The folder copy is off for test requests.');
    var b = $('#np-sp'); b.disabled = true; b.textContent = 'Copying…';
    var src = await siteDrive(TEMPLATE_SITE), dst = await siteDrive(spSite()), name = spName();
    var item = await gcall('GET', '/drives/' + src + '/root:/' + encodeURI(TEMPLATE_PATH) + '?$select=id,name');
    if (!item.ok) throw new Error('Template Job Folder not found on Operations (' + item.status + ').');
    var exists = await gcall('GET', '/drives/' + dst + '/root:/' + encodeURIComponent(name) + '?$select=id,webUrl');
    if (exists.ok) { await saveState({ sp: { name: name, url: exists.body.webUrl }, log: 'SharePoint folder already existed' }); throw new Error('A folder named "' + name + '" already exists on ' + spSite() + '. Nothing was copied; it is linked to this request.'); }
    var root = await gcall('GET', '/drives/' + dst + '/root?$select=id');
    var c = await gcall('POST', '/drives/' + src + '/items/' + item.body.id + '/copy?@microsoft.graph.conflictBehavior=fail', { parentReference: { driveId: dst, id: root.body.id }, name: name });
    if (c.status !== 202 && !c.ok) throw new Error('Copy not started (' + c.status + (c.body && c.body.error ? ': ' + c.body.error.message : '') + ').');
    for (var i = 0; i < 40; i++) {   // the copy runs in SharePoint; wait for the folder to appear
      await sleep(3000);
      var got = await gcall('GET', '/drives/' + dst + '/root:/' + encodeURIComponent(name) + '?$select=id,webUrl,folder');
      if (got.ok) { await saveState({ sp: { name: name, url: got.body.webUrl }, log: 'SharePoint folder copied' }); await requestView(REQ.id); msg('Folder copied: ' + name + '. Large templates can take another minute to finish filling in.', 'ok'); return; }
    }
    throw new Error('The copy started but the folder has not appeared after 2 minutes. Check ' + spSite() + ' before trying again.');
  }

  /* emails: editable, saved templates, sent as the creator */
  var DEFAULT_TPL = {
    announce: { to: '{pm_email}; {super_email}; {pd_email}; ' , subject: 'New Project: {number} {name}', body: 'Team,\n\nA new project has been set up.\n\nProject: {number} {name}\nDescription: {description}\nLocation: {address}\nProgram: {program}\nOwner: {owner}\nArchitect: {architect}\nContract amount: {total_value}\nProjected dates: {start} to {end}\nProject Director: {pd}\nPM/APM/PE: {pm}\nSuperintendent: {super}\n\nProcore: {procore_url}\nSharePoint: {sharepoint_url}\n\nThank you,\n{me}' },
    startup: { to: '{pm_email}; {super_email}', subject: 'Project Start Up: {number} {name}', body: 'Hi {pm_first},\n\n{number} {name} is set up in Procore and SharePoint.\n\nProcore: {procore_url}\nSharePoint: {sharepoint_url}\n\nStart-up reminders:\n- Verify the prime contract in the Project Hub (Start-up tab) before any commitments are created.\n- Save the executed prime contract in 02 PM > 03 Prime Contract > 01 Prime Contract.\n\nThank you,\n{me}' }
  };
  function vars() {
    var r = REQ, f = r.form, pd = findPerson(r.by.email) || r.by;
    return { number: r.number || '', name: f.name, description: f.description, address: addr(f), program: f.program, owner: f.owner_name, architect: f.architect || '', total_value: fmtMoney(f.total_value),
      start: fmtDate(f.start_date), end: fmtDate(f.end_date), pd: r.by.name, pd_email: r.by.email, pm: personName(f.pm), pm_email: (f.pm && f.pm.email) || '', pm_first: personName(f.pm).split(' ')[0],
      super: personName(f.super), super_email: (f.super && f.super.email) || '', procore_url: (r.procore && r.procore.url) || '(not created yet)', sharepoint_url: (r.sp && r.sp.url) || '(not copied yet)', me: acct.name || '' };
  }
  var fill = function (s, v) { return String(s || '').replace(/\{(\w+)\}/g, function (m, k) { return k in v ? v[k] : m; }); };
  function mailBox(key, title) {
    var t = Object.assign({}, DEFAULT_TPL[key], TEMPLATES[key] || {}), v = vars(), sent = REQ.emails && REQ.emails[key];
    if (key === 'announce' && !(TEMPLATES[key] && TEMPLATES[key].to)) t.to += ME.notify.announce.join('; ');
    return '<section class="np-sec np-mail" data-mail="' + key + '"><h2>' + esc(title) + '</h2><p class="bh-caption">' + (sent ? 'Sent ' + esc(new Date(sent).toLocaleString('en-US')) + '. ' : '') + 'Edit before sending. "Save as template" keeps your wording (with the {placeholders}) for the next project.</p>' +
      '<div class="np-grid"><div class="np-f full"><label>To (separate with ;)</label><input class="m-to" value="' + esc(fill(t.to, v)) + '"></div><div class="np-f full"><label>Subject</label><input class="m-subj" value="' + esc(fill(t.subject, v)) + '"></div><div class="np-f full"><label>Message</label><textarea class="m-body">' + esc(fill(t.body, v)) + '</textarea></div></div>' +
      '<div class="np-actions"><button class="bh-btn-outline m-save">Save as template</button><button class="bh-btn m-send">Send</button></div></section>';
  }
  function textToHtml(t) {
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#211e1e">' + String(t).split(/\n{2,}/).map(function (p) {
      return '<p>' + esc(p).replace(/(https:\/\/[^\s<]+)/g, '<a href="$1">$1</a>').replace(/\n/g, '<br>') + '</p>'; }).join('') + '</div>';
  }
  function wireMail(key) {
    var box = $('[data-mail="' + key + '"]'); if (!box) return;
    $('.m-send', box).onclick = async function () {
      var b = this, to = $('.m-to', box).value.split(/[;,]/).map(function (x) { return x.trim(); }).filter(function (x) { return /@/.test(x); });
      if (!to.length) return msg('Add at least one recipient.', 'bad');
      if (/\(not (created|copied) yet\)/.test($('.m-body', box).value) && !confirm('The message still says "(not created yet)" or "(not copied yet)". Send anyway?')) return;
      b.disabled = true; b.textContent = 'Sending…';
      try { await sendMail(uniq(to), $('.m-subj', box).value, textToHtml($('.m-body', box).value), null, REQ); var em = Object.assign({}, REQ.emails || {}); em[key] = new Date().toISOString(); await saveState({ emails: em, log: key + ' email sent' }); msg(REQ.test ? 'TEST email sent to you only (would have gone to ' + uniq(to).join(', ') + ').' : 'Email sent to ' + uniq(to).join(', ') + '.', 'ok'); b.textContent = 'Sent'; }
      catch (e) { msg(e.message, 'bad'); b.disabled = false; b.textContent = 'Send'; }
    };
    $('.m-save', box).onclick = async function () {
      var v = vars(), unfill = function (s) { Object.keys(v).sort(function (a, b) { return String(v[b]).length - String(v[a]).length; }).forEach(function (k) { if (String(v[k]).length > 2) s = s.split(String(v[k])).join('{' + k + '}'); }); return s; };
      TEMPLATES[key] = { to: unfill($('.m-to', box).value), subject: unfill($('.m-subj', box).value), body: unfill($('.m-body', box).value) };
      try { await api('/np/templates', { json: { templates: TEMPLATES } }); msg('Template saved. Check the {placeholders} it picked out the next time you open it.', 'ok'); } catch (e) { msg(e.message, 'bad'); }
    };
  }

  /* ---------------- router ---------------- */
  async function route() {
    msg('');
    var h = location.hash, m = h.match(/^#r=(.+)$/);
    try {
      if (/^#procore=/.test(h)) { msg(/connected/.test(h) ? 'Procore connected.' : 'Procore connection failed: ' + decodeURIComponent((h.split('why=')[1] || h)), /connected/.test(h) ? 'ok' : 'bad'); var back = sessionStorage.getItem('np-back'); history.replaceState(null, '', back || '#'); if (back) return route(); }
      if (h === '#new') formView();
      else if (m) await requestView(decodeURIComponent(m[1]));
      else await listView();
    } catch (e) { view.innerHTML = ''; msg(e.message, 'bad'); }
  }
  async function start() {
    if (!(await signIn())) return;
    try { ME = await api('/np/me'); LISTS = ME.lists || {}; TEMPLATES = ME.templates || {}; }
    catch (e) { view.innerHTML = ''; return msg('Could not load: ' + e.message, 'bad'); }
    document.addEventListener('click', function (e) { if (e.target.id === 'np-connect') sessionStorage.setItem('np-back', location.hash); }, true);
    window.addEventListener('hashchange', route);
    route();
  }
  start();
})();
