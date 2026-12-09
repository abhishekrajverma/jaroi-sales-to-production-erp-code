/* Sites.gs - site lifecycle, snags, site visits and site expenses (one module: Sites).
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time.
   Everything is linked by IDs:  Site (SITE-) <- Snag (SNG-) <- Visit (VIS-, can fix several snags) <- Expense (EXP-, can point at a snag and/or a visit)
   so for every snag we know: its department + responsible person, how many days it stayed open, how many times a team went, and what it cost.
   All numbers are worked out in memory from cached copies of the 4 sheets - no sheet formulas. */

const SITE_STAGES = ['Measurement', 'Design', 'Production', 'Dispatch', 'Installation', 'Snagging', 'Handover', 'Closed'];
const SNAG_DEPTS = ['Design', 'Sales', 'BOM', 'Production', 'Store', 'Installation', 'Contractor', 'Material / vendor', 'Transit damage', 'Client change'];   // same list as Production planning
/** Old rows said 'Client / other' (or nothing): Production reads them as Client change - so do we. */
function snagDept_(v) { const x = String(v || '').trim(); return !x || /^client\s*\/\s*other$/i.test(x) ? 'Client change' : x; }
const SNAG_STATUS = ['Open', 'Assigned', 'In progress', 'Fixed - to verify', 'Closed', 'Reopened'];
const SNAG_SEV = ['Critical', 'Major', 'Minor'];
const SNAG_CAT = ['Damage', 'Wrong size / measurement', 'Missing item', 'Finish / colour', 'Hardware / fitting', 'Alignment / gap', 'Electrical / lighting', 'Design change', 'Other'];
const VIS_TEAMS = ['Jaroi installation', 'Jaroi service', 'Contractor'];
const VIS_PURPOSE = ['Measurement', 'Installation', 'Snag fixing', 'Service', 'Inspection', 'Handover', 'Other'];
const EXP_HEADS = ['Material', 'Labour', 'Contractor payment', 'Transport', 'Travel & food', 'Rework', 'Damage / replacement', 'Other'];
const EXP_REWORK = ['Rework', 'Damage / replacement'];

const SITE_HEADS = {
  sites: ['Site ID', 'Site name', 'WO No', 'Project No', 'Client', 'Site address', 'Site incharge', 'Start date', 'Planned completion', 'Actual completion', 'Planned budget', 'Stage', 'Remarks', 'Photos', 'Created by', 'Created on', 'History'],
  snags: ['Snag ID', 'Site ID', 'Reported on', 'Reported by', 'Area / location', 'Description', 'Category', 'Severity', 'Department', 'Responsible person', 'Assigned to', 'Root cause', 'Due date', 'Status', 'Closed on', 'Verified by', 'Remarks', 'Photos', 'Log', 'Factory work', 'Product', 'Qty', 'Production sync', 'Documents'],
  svisits: ['Visit ID', 'Site ID', 'Visit date', 'Team', 'Team / contractor name', 'Members', 'Purpose', 'Snag IDs', 'Hours', 'Work done', 'Remarks', 'Photos', 'Entered by'],
  sexp: ['Expense ID', 'Site ID', 'Exp date', 'Head', 'Amount', 'Snag ID', 'Visit ID', 'Paid to', 'Bill / ref no', 'Remarks', 'Entered by']
};
const SITE_TITLE = { sites: 'Sites - lifecycle from start to handover (made in the web app)', snags: 'Snags - every defect with its department, person, days, visits and cost (web app)', svisits: 'Site visits - Jaroi teams and contractors (web app)', sexp: 'Site expenses (web app)' };
/** [field, type, required, options]  type: t text, d date, n number, o option, site, snags (list of Snag IDs), snag, visit */
const SITE_F = {
  sites: [['Site name', 't', 1], ['Client', 't', 1], ['WO No', 't'], ['Project No', 't'], ['Site address', 't'], ['Site incharge', 't'], ['Start date', 'd', 1], ['Planned completion', 'd'], ['Actual completion', 'd'], ['Planned budget', 'n'], ['Stage', 'o', 1, SITE_STAGES], ['Remarks', 't']],
  snags: [['Site ID', 'site', 1], ['Reported on', 'd', 1], ['Reported by', 't'], ['Area / location', 't'], ['Description', 't', 1], ['Category', 'o', 1, SNAG_CAT], ['Severity', 'o', 1, SNAG_SEV], ['Department', 'o', 1, SNAG_DEPTS], ['Responsible person', 't', 1], ['Assigned to', 't'], ['Root cause', 't'], ['Due date', 'd'], ['Status', 'o', 1, SNAG_STATUS], ['Closed on', 'd'], ['Verified by', 't'], ['Remarks', 't'], ['Factory work', 'o', 0, ['Yes', 'No']], ['Product', 't'], ['Qty', 'n']],
  svisits: [['Site ID', 'site', 1], ['Visit date', 'd', 1], ['Team', 'o', 1, VIS_TEAMS], ['Team / contractor name', 't', 1], ['Members', 't'], ['Purpose', 'o', 1, VIS_PURPOSE], ['Snag IDs', 'snags'], ['Hours', 'n'], ['Work done', 't'], ['Remarks', 't']],
  sexp: [['Site ID', 'site', 1], ['Exp date', 'd', 1], ['Head', 'o', 1, EXP_HEADS], ['Amount', 'n', 1], ['Snag ID', 'snag'], ['Visit ID', 'visit'], ['Paid to', 't'], ['Bill / ref no', 't'], ['Remarks', 't']]
};
const SITE_KEYS = ['sites', 'snags', 'svisits', 'sexp'];

function siteSheet_(key) {
  const ss = SpreadsheetApp.getActive(), H = SITE_HEADS[key]; let sh = ss.getSheetByName(SH[key].s);
  if (!sh) {
    sh = ss.insertSheet(SH[key].s);
    sh.getRange(1, 1, 1, H.length).setValues([H.map(() => SITE_TITLE[key])]);
    sh.getRange(INV_CFG.headerRow, 1, 1, H.length).setValues([H]).setFontWeight('bold');
    sh.setFrozenRows(INV_CFG.headerRow); HDR_ = {};
  }
  ensureCols_(sh, H);
  return sh;
}
function sJson_(v, def) { try { const o = JSON.parse(String(v || '')); return o == null ? def : o; } catch (e) { return def; } }
/** yyyymmdd key -> day number (for day differences) */
function sDay_(k) { k = Number(k); if (!(k > 19000000)) return NaN; return Math.round(Date.UTC(Math.floor(k / 10000), Math.floor(k / 100) % 100 - 1, k % 100) / 864e5); }
function sDiff_(a, b) { const x = sDay_(dk_(a)), y = sDay_(typeof b === 'number' ? b : dk_(b)); return isNaN(x) || isNaN(y) ? '' : y - x; }

/* ---------- one pass over the 4 sheets: every link and every number ---------- */
function siteIdx_() {
  if (MEMO_.siteIdx) return MEMO_.siteIdx;
  const S = raw_('sites'), N = raw_('snags'), V = raw_('svisits'), E = raw_('sexp');
  const gs = ix_(S), gn = ix_(N), gv = ix_(V), ge = ix_(E), tk = todayKey_();
  const site = {}, snag = {}, visit = {};
  S.d.forEach(r => { const id = String(gs(r, 'Site ID')).trim(); if (!id) return;
    site[mk_(id)] = { id: id, row: r[0], name: String(gs(r, 'Site name')), client: String(gs(r, 'Client')), wo: String(gs(r, 'WO No')), project: String(gs(r, 'Project No')), addr: String(gs(r, 'Site address')), inch: String(gs(r, 'Site incharge')),
      start: String(gs(r, 'Start date')), plan: String(gs(r, 'Planned completion')), done: String(gs(r, 'Actual completion')), budget: nv_(gs(r, 'Planned budget')), stage: String(gs(r, 'Stage')), remarks: String(gs(r, 'Remarks')),
      photos: sJson_(gs(r, 'Photos'), []), by: String(gs(r, 'Created by')), on: String(gs(r, 'Created on')), hist: sJson_(gs(r, 'History'), []),
      snags: [], visits: [], exps: [], dept: {}, open: 0, jaroi: 0, contr: 0, cost: 0, rework: 0, heads: {} }; });
  N.d.forEach(r => { const id = String(gn(r, 'Snag ID')).trim(); if (!id) return;
    const st = String(gn(r, 'Status')).trim() || 'Open', closed = /^closed$/i.test(st), rep = String(gn(r, 'Reported on')), cl = String(gn(r, 'Closed on')), due = String(gn(r, 'Due date'));
    const log = sJson_(gn(r, 'Log'), []);
    const o = { id: id, row: r[0], site: String(gn(r, 'Site ID')).trim(), rep: rep, repBy: String(gn(r, 'Reported by')), area: String(gn(r, 'Area / location')), desc: String(gn(r, 'Description')), cat: String(gn(r, 'Category')),
      sev: String(gn(r, 'Severity')), dept: snagDept_(gn(r, 'Department')), person: String(gn(r, 'Responsible person')).trim(), to: String(gn(r, 'Assigned to')).trim(), cause: String(gn(r, 'Root cause')),
      due: due, status: st, closed: closed, clOn: cl, ver: String(gn(r, 'Verified by')), remarks: String(gn(r, 'Remarks')), photos: sJson_(gn(r, 'Photos'), []), log: log,
      fw: lc_(gn(r, 'Factory work')) === 'yes', prod: String(gn(r, 'Product')).trim(), qty: nv_(gn(r, 'Qty')), sync: String(gn(r, 'Production sync')).trim(), docs: sJson_(gn(r, 'Documents'), []),
      days: sDiff_(rep, closed && cl ? dk_(cl) : tk), late: (!closed && due && dk_(due) < tk) ? sDiff_(due, tk) : (closed && due && cl && dk_(cl) > dk_(due) ? sDiff_(due, cl) : 0),
      reopen: log.filter(x => /^reopened$/i.test(x.s)).length, visits: 0, vids: [], cost: 0 };
    snag[mk_(id)] = o; const s = site[mk_(o.site)]; if (s) { s.snags.push(o); s.dept[o.dept] = (s.dept[o.dept] || 0) + 1; if (!closed) s.open++; } });
  V.d.forEach(r => { const id = String(gv(r, 'Visit ID')).trim(); if (!id) return;
    const team = String(gv(r, 'Team')).trim(), ids = String(gv(r, 'Snag IDs')).split(/[,\s]+/).map(x => x.trim()).filter(Boolean);
    const o = { id: id, row: r[0], site: String(gv(r, 'Site ID')).trim(), dt: String(gv(r, 'Visit date')), team: team, who: String(gv(r, 'Team / contractor name')).trim(), members: String(gv(r, 'Members')), purpose: String(gv(r, 'Purpose')),
      snags: ids, hours: nv_(gv(r, 'Hours')), work: String(gv(r, 'Work done')), remarks: String(gv(r, 'Remarks')), photos: sJson_(gv(r, 'Photos'), []), by: String(gv(r, 'Entered by')), cost: 0, contractor: /contractor/i.test(team) };
    visit[mk_(id)] = o; ids.forEach(x => { const n = snag[mk_(x)]; if (n) { n.visits++; n.vids.push(id); } });
    const s = site[mk_(o.site)]; if (s) { s.visits.push(o); if (o.contractor) s.contr++; else s.jaroi++; } });
  E.d.forEach(r => { const id = String(ge(r, 'Expense ID')).trim(); if (!id) return;
    const o = { id: id, row: r[0], site: String(ge(r, 'Site ID')).trim(), dt: String(ge(r, 'Exp date')), head: String(ge(r, 'Head')).trim() || 'Other', amt: nv_(ge(r, 'Amount')), snag: String(ge(r, 'Snag ID')).trim(), visit: String(ge(r, 'Visit ID')).trim(),
      to: String(ge(r, 'Paid to')), bill: String(ge(r, 'Bill / ref no')), remarks: String(ge(r, 'Remarks')), by: String(ge(r, 'Entered by')) };
    o.rework = EXP_REWORK.indexOf(o.head) >= 0 || !!o.snag;
    const n = snag[mk_(o.snag)]; if (n) n.cost = r2_(n.cost + o.amt);
    const v = visit[mk_(o.visit)]; if (v) v.cost = r2_(v.cost + o.amt);
    const s = site[mk_(o.site)]; if (s) { s.exps.push(o); s.cost = r2_(s.cost + o.amt); if (o.rework) s.rework = r2_(s.rework + o.amt); s.heads[o.head] = r2_((s.heads[o.head] || 0) + o.amt); } });
  Object.keys(site).forEach(k => { const s = site[k], end = s.done ? dk_(s.done) : tk;
    s.dur = s.start ? sDiff_(s.start, end) : ''; s.delay = s.plan ? Math.max(0, sDiff_(s.plan, end) || 0) : '';
    s.repeat = s.snags.reduce((a, n) => a + Math.max(0, n.visits - 1), 0); s.snagCost = r2_(s.snags.reduce((a, n) => a + n.cost, 0)); });
  return (MEMO_.siteIdx = { site: site, snag: snag, visit: visit, tk: tk });
}

/* ---------- the 4 screens (computed columns are added after the sheet columns) ---------- */
function sitesView_() {
  const X = siteIdx_(), h = ['Site ID', 'Site name', 'Client', 'WO No', 'Project No', 'Stage', 'Start date', 'Planned completion', 'Actual completion', 'Duration (days)', 'Delay (days)', 'Snags', 'Open snags']
    .concat(SNAG_DEPTS.map(d => d + ' snags')).concat(['Jaroi visits', 'Contractor visits', 'Repeat visits', 'Planned budget', 'Total expense', 'Rework / damage', 'Budget used %', 'Site incharge', 'Site address', 'Remarks']);
  const d = Object.keys(X.site).map(k => { const s = X.site[k];
    return [s.row, s.id, s.name, s.client, s.wo, s.project, s.stage, s.start, s.plan, s.done, NUM_(s.dur), NUM_(s.delay), NUM_(s.snags.length), NUM_(s.open)]
      .concat(SNAG_DEPTS.map(x => NUM_(s.dept[x] || 0))).concat([NUM_(s.jaroi), NUM_(s.contr), NUM_(s.repeat), s.budget ? NUM_(s.budget) : '', NUM_(s.cost), NUM_(s.rework), s.budget ? NUM_(Math.round(s.cost / s.budget * 100)) : '', s.inch, s.addr, s.remarks]); });
  d.sort((a, b) => (dk_(b[7]) || 0) - (dk_(a[7]) || 0) || b[0] - a[0]);
  return { h: h, d: d };
}
function snagsView_() {
  const X = siteIdx_(), h = ['Snag ID', 'Production', 'Production sync', 'Documents', 'Site ID', 'Site name', 'Reported on', 'Area / location', 'Description', 'Category', 'Severity', 'Department', 'Responsible person', 'Assigned to', 'Status', 'Due date', 'Closed on', 'Days pending', 'Late (days)', 'Team visits', 'Repeat visits', 'Snag cost', 'Reopened', 'Root cause', 'Verified by', 'Photos', 'Remarks', 'Factory work', 'Product', 'Qty'];
  const d = Object.keys(X.snag).map(k => { const n = X.snag[k], s = X.site[mk_(n.site)];
    return [n.row, n.id, n.fw || /cancel/i.test(n.sync) ? n.id : '', n.sync, n.docs.length ? NUM_(n.docs.length) : '', n.site, s ? s.name : '', n.rep, n.area, n.desc, n.cat, n.sev, n.dept, n.person, n.to, n.status, n.due, n.clOn, NUM_(n.days), NUM_(n.late), NUM_(n.visits), NUM_(Math.max(0, n.visits - 1)), NUM_(n.cost), NUM_(n.reopen), n.cause, n.ver, NUM_(n.photos.length), n.remarks,
      n.fw ? 'Yes' : '', n.fw ? n.prod : '', n.fw && n.qty ? NUM_(n.qty) : '']; });
  d.sort((a, b) => b[0] - a[0]);
  return { h: h, d: d };
}
function svisitsView_() {
  const X = siteIdx_(), h = ['Visit ID', 'Site ID', 'Site name', 'Visit date', 'Team', 'Team / contractor name', 'Members', 'Purpose', 'Snag IDs', 'Hours', 'Visit cost', 'Work done', 'Photos', 'Remarks', 'Entered by'];
  const d = Object.keys(X.visit).map(k => { const v = X.visit[k], s = X.site[mk_(v.site)];
    return [v.row, v.id, v.site, s ? s.name : '', v.dt, v.team, v.who, v.members, v.purpose, v.snags.join(', '), v.hours ? NUM_(v.hours) : '', NUM_(v.cost), v.work, NUM_(v.photos.length), v.remarks, v.by]; });
  d.sort((a, b) => (dk_(b[4]) || 0) - (dk_(a[4]) || 0) || b[0] - a[0]);
  return { h: h, d: d };
}
function sexpView_() {
  const X = siteIdx_(), h = ['Expense ID', 'Site ID', 'Site name', 'Exp date', 'Head', 'Amount', 'Rework / damage', 'Snag ID', 'Department', 'Visit ID', 'Paid to', 'Bill / ref no', 'Remarks', 'Entered by'];
  const d = [];
  Object.keys(X.site).forEach(k => X.site[k].exps.forEach(e => { const n = X.snag[mk_(e.snag)];
    d.push([e.row, e.id, e.site, X.site[k].name, e.dt, e.head, NUM_(e.amt), e.rework ? 'Yes' : '', e.snag, n ? n.dept : '', e.visit, e.to, e.bill, e.remarks, e.by]); }));
  // expenses of a site that was deleted still show
  const E = raw_('sexp'), ge = ix_(E); E.d.forEach(r => { if (!X.site[mk_(ge(r, 'Site ID'))] && String(ge(r, 'Expense ID')).trim()) d.push([r[0], String(ge(r, 'Expense ID')), String(ge(r, 'Site ID')), '(site not found)', String(ge(r, 'Exp date')), String(ge(r, 'Head')), NUM_(nv_(ge(r, 'Amount'))), '', String(ge(r, 'Snag ID')), '', String(ge(r, 'Visit ID')), String(ge(r, 'Paid to')), String(ge(r, 'Bill / ref no')), String(ge(r, 'Remarks')), String(ge(r, 'Entered by'))]); });
  d.sort((a, b) => (dk_(b[4]) || 0) - (dk_(a[4]) || 0) || b[0] - a[0]);
  return { h: h, d: d };
}

/* ---------- pickers for the forms ---------- */
function api_siteLists(t) {
  access_(t, 'sites');
  const X = siteIdx_();
  return { stages: SITE_STAGES, depts: SNAG_DEPTS, status: SNAG_STATUS, sev: SNAG_SEV, cat: SNAG_CAT, teams: VIS_TEAMS, purpose: VIS_PURPOSE, heads: EXP_HEADS, rework: EXP_REWORK,
    sites: Object.keys(X.site).map(k => { const s = X.site[k]; return { id: s.id, name: s.name, client: s.client, stage: s.stage, wo: s.wo }; }).sort((a, b) => String(b.id).localeCompare(String(a.id), undefined, { numeric: true })),
    snags: Object.keys(X.snag).map(k => { const n = X.snag[k]; return { id: n.id, site: n.site, desc: String(n.desc).slice(0, 70), dept: n.dept, status: n.status }; }),
    visits: Object.keys(X.visit).map(k => { const v = X.visit[k]; return { id: v.id, site: v.site, dt: v.dt, who: v.who }; }),
    people: Array.from(new Set(Object.keys(X.snag).map(k => X.snag[k].person).concat(Object.keys(X.snag).map(k => X.snag[k].to)).filter(Boolean))).sort(),
    teamsUsed: Array.from(new Set(Object.keys(X.visit).map(k => X.visit[k].who).filter(Boolean))).sort() };
}
/** One row with everything for its form: {row, v:{field: value}, photos} */
function api_siteGet(t, key, row) {
  if (SITE_KEYS.indexOf(key) < 0) throw new Error('Unknown screen.'); access_(t, key);
  const T = raw_(key), g = ix_(T), r = T.d.find(x => x[0] === Number(row)); if (!r) throw new Error('CHANGED: this row is no longer there - reload.');
  const v = {}; SITE_HEADS[key].forEach(h => v[h] = String(g(r, h)));
  return { row: r[0], v: v, photos: sJson_(v['Photos'], []) };
}

/* ---------- save (new or edit) ---------- */
function api_siteSave(t, key, row, o, rid) { return timed_(rid, () => api_siteSave_x_(t, key, row, o)); }
function api_siteSave_x_(t, key, row, o) {
  if (SITE_KEYS.indexOf(key) < 0) throw new Error('Unknown screen.');
  const d = access_(t, key), s = ses_(t); o = o || {};
  if (row && !d.edit) throw new Error('You cannot edit ' + SH[key].t + '.'); needNE_(t, key, !!row);
  return locked_(function () {
    const sh = siteSheet_(key), X = siteIdx_(), v = {};
    SITE_F[key].forEach(f => {
      const [k, ty, rq, opt] = f; let x = o[k]; x = x == null ? '' : typeof x === 'string' ? x.trim() : x;
      if (x === '' || (Array.isArray(x) && !x.length)) { if (rq) throw new Error(k + ' is required.'); v[k] = ''; return; }
      if (ty === 'd') v[k] = date_(String(x));
      else if (ty === 'n') { const n = Number(String(x).replace(/,/g, '')); if (!isFinite(n) || n < 0) throw new Error(k + ' must be a number, 0 or more.'); v[k] = r2_(n); }
      else if (ty === 'o') { if (k === 'Department') x = snagDept_(x); const m = opt.find(z => lc_(z) === lc_(x)); if (!m) throw new Error(k + ' must be one of: ' + opt.join(', ')); v[k] = m; }
      else if (ty === 'site') { const st = X.site[mk_(x)]; if (!st) throw new Error('Site ' + x + ' was not found.'); v[k] = st.id; }
      else if (ty === 'snags' || ty === 'snag') { const ids = (Array.isArray(x) ? x : String(x).split(/[,\s]+/)).map(z => String(z).trim()).filter(Boolean), out = [];
        ids.forEach(z => { const n = X.snag[mk_(z)]; if (!n) throw new Error('Snag ' + z + ' was not found.'); if (mk_(n.site) !== mk_(o['Site ID'])) throw new Error('Snag ' + n.id + ' belongs to site ' + n.site + ', not ' + o['Site ID'] + '.'); if (out.indexOf(n.id) < 0) out.push(n.id); });
        if (ty === 'snag' && out.length > 1) throw new Error('Pick one snag.'); v[k] = out.join(', '); }
      else if (ty === 'visit') { const w = X.visit[mk_(x)]; if (!w) throw new Error('Visit ' + x + ' was not found.'); if (mk_(w.site) !== mk_(o['Site ID'])) throw new Error('Visit ' + w.id + ' is on site ' + w.site + '.'); v[k] = w.id; }
      else v[k] = txt_(x, k === 'Description' || k === 'Work done' || k === 'Remarks' ? 1000 : 200);
    });
    if (key === 'sexp' && !(v['Amount'] > 0)) throw new Error('Amount must be more than 0.');
    if (key === 'sites') { if (v['Planned completion'] && v['Start date'] && v['Planned completion'] < v['Start date']) throw new Error('Planned completion is before the start date.');
      if (v['Actual completion'] && v['Start date'] && v['Actual completion'] < v['Start date']) throw new Error('Actual completion is before the start date.');
      if (v['Actual completion'] && /^(Measurement|Design|Production|Dispatch|Installation|Snagging)$/.test(v['Stage'])) v['Stage'] = 'Handover'; }
    if (Array.isArray(o.photos)) v['Photos'] = JSON.stringify(o.photos.filter(p => p && p.id).slice(0, 30).map(p => ({ id: String(p.id).slice(0, 80), name: String(p.name || 'photo.jpg').slice(0, 120), dt: String(p.dt || '').slice(0, 20), by: String(p.by || s.u).slice(0, 60) })));
    if (key === 'snags' && Array.isArray(o.docs)) v['Documents'] = JSON.stringify(o.docs.filter(x => x && x.id).slice(0, 15).map(x => ({ id: String(x.id).slice(0, 80), name: String(x.name || 'document').slice(0, 120), mime: String(x.mime || '').slice(0, 80), dt: String(x.dt || '').slice(0, 20), by: String(x.by || s.u).slice(0, 60), url: String(x.url || '').slice(0, 200) })));
    let old = null;
    if (row) { const T = raw_(key), r = T.d.find(x => x[0] === Number(row)); if (!r) throw new Error('CHANGED: this row is no longer there - reload.'); const g = ix_(T); old = {}; SITE_HEADS[key].forEach(h => old[h] = String(g(r, h))); }
    const now = Utilities.formatDate(new Date(), sheetTz_(), 'dd-MMM-yyyy HH:mm');
    if (key === 'snags') {
      if (v['Status'] === 'Closed') { if (!v['Closed on']) v['Closed on'] = date_(fmtDateIso_()); if (!v['Verified by']) throw new Error('Who checked the fix? Fill Verified by to close the snag.'); }
      else v['Closed on'] = '';
      if (v['Closed on'] && v['Reported on'] && v['Closed on'] < v['Reported on']) throw new Error('Closed on is before Reported on.');
      if (old && /^closed$/i.test(old['Status']) && v['Status'] !== 'Closed' && v['Status'] !== 'Reopened') v['Status'] = 'Reopened';
      const log = old ? sJson_(old['Log'], []) : [];
      if (!old || lc_(old['Status']) !== lc_(v['Status'])) log.push({ d: now, by: String(s.u), s: v['Status'] });
      v['Log'] = JSON.stringify(log.slice(-60));
      /* factory work: Product (from the Production product list) + Qty; the site gives the WO No */
      const fw = v['Factory work'] === 'Yes', wasFw = !!old && lc_(old['Factory work']) === 'yes';
      if (fw) {
        const st = X.site[mk_(v['Site ID'])];
        if (!st || !String(st.wo).trim()) throw new Error('Site ' + v['Site ID'] + ' has no WO No - add the WO No on the site first, then tick Needs factory work.');
        if (!v['Product']) throw new Error('Needs factory work: pick the Product.');
        if (!(v['Qty'] > 0)) throw new Error('Needs factory work: Qty must be more than 0.');
        const P = snagProducts_(); if (P.length) { const m = P.find(z => lc_(z) === lc_(v['Product'])); if (!m) throw new Error('Product "' + v['Product'] + '" is not in the Production product list.'); v['Product'] = m; }
      } else v['Factory work'] = '';
      if (fw || wasFw) v['Production sync'] = 'Pending';
      o.__sync = fw || wasFw;
    }
    if (key === 'sites') {
      const hist = old ? sJson_(old['History'], []) : [];
      if (!old) hist.push({ d: now, by: String(s.u), s: v['Stage'], n: 'Site created' });
      else if (lc_(old['Stage']) !== lc_(v['Stage'])) hist.push({ d: now, by: String(s.u), s: v['Stage'], n: 'Stage changed from ' + (old['Stage'] || '-') });
      if (old && !old['Actual completion'] && v['Actual completion']) hist.push({ d: now, by: String(s.u), s: v['Stage'], n: 'Handed over' });
      v['History'] = JSON.stringify(hist.slice(-80));
    }
    let r = row, id;
    if (!row) {
      id = nextIds_(key, 1)[0]; v[IDS[key][0]] = id;
      if (key === 'sites') { v['Created by'] = String(s.u); v['Created on'] = now; } else if (key !== 'snags') v['Entered by'] = String(s.u);
      r = nextEmptyRow_(sh, SH[key].k);
    } else id = old[IDS[key][0]];
    fastWrite_(sh, r, v);
    bust_([key]);
    return { id: id, row: r, sync: !!o.__sync };
  });
}
function fmtDateIso_() { return Utilities.formatDate(new Date(), sheetTz_(), 'yyyy-MM-dd'); }

/* ---------- site snag -> Production planning (Production spreadsheet, tab 'Snag Master') ----------
   Only snags with "Needs factory work" go there. Sites owns: WO No, Product, Qty, Snag Details, Mistake By (+ the first
   Site Snag ID, Site ID, Raised By, Raised On, Status Open, Priority, Source). Snag No, Stages, Dispatch Date, Priority,
   Status and Notes belong to Production and are never overwritten. Unticked -> Status Cancelled (the row is never deleted).
   The save itself never waits for the other spreadsheet: the form sends it in a second, background call (api_snagSync). */
const SNAG_PROD_COLS = ['WO No', 'Product', 'Qty', 'Snag Details', 'Mistake By', 'Site Snag ID', 'Site ID', 'Raised By', 'Raised On', 'Status', 'Priority', 'Source', 'Documents'];
const SNAG_PRI = { critical: 'Urgent', high: 'High', major: 'High' };
function snagProducts_() { try { const o = typeof woLink_ === 'function' ? woLink_(false) : null; return o && o.products ? o.products : []; } catch (e) { return []; } }
/** Products for the snag form (the Production product list, cached with the WO link). */
function api_snagProducts(t) { access_(t, 'snags'); return snagProducts_(); }
function snagTab_(ss) {
  const sh = ss.getSheetByName('Snag Master'); if (!sh) throw new Error('The Production sheet has no "Snag Master" tab.');
  const lr = Math.max(1, sh.getLastRow()), lc = Math.max(1, sh.getLastColumn()), top = sh.getRange(1, 1, Math.min(3, lr), lc).getDisplayValues();
  let hr = top.findIndex(r => r.some(x => /^(snag no|site snag id|wo no)$/i.test(String(x).trim()))); hr = hr < 0 ? 1 : hr + 1;
  return { sh: sh, hr: hr, hd: top[hr - 1] ? top[hr - 1].map(x => String(x).trim()) : [] };
}
function snagPush_(n, site) {
  const ss = SpreadsheetApp.openById(prodLinkId_()), T = snagTab_(ss), sh = T.sh, hr = T.hr, hd = T.hd.slice();
  const miss = SNAG_PROD_COLS.filter(c => !hd.some(x => lc_(x) === lc_(c)));            // new columns go at the end
  if (miss.length) { const at0 = hd.length; if (at0 + miss.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), at0 + miss.length - sh.getMaxColumns());
    sh.getRange(hr, at0 + 1, 1, miss.length).setValues([miss]).setFontWeight('bold'); miss.forEach(c => hd.push(c)); }
  const at = c => hd.findIndex(x => lc_(x) === lc_(c)), nr = Math.max(0, sh.getLastRow() - hr), cS = at('Site Snag ID');
  const ids = nr ? sh.getRange(hr + 1, cS + 1, nr, 1).getDisplayValues() : [], i = ids.findIndex(r => mk_(r[0]) === mk_(n.id)), r = i >= 0 ? hr + 1 + i : 0;
  const tz = ss.getSpreadsheetTimeZone() || BIZ_TZ, k = dk_(n.rep), rep = isNaN(k) || !k ? '' : Utilities.parseDate(String(k).replace(/^(\d{4})(\d\d)(\d\d)$/, '$1-$2-$3'), tz, 'yyyy-MM-dd');
  const mine = { 'WO No': String(site.wo).trim(), 'Product': n.prod, 'Qty': n.qty, 'Snag Details': n.desc, 'Mistake By': n.dept, 'Documents': snagDocLines_(n.docs) };
  const stamp = Utilities.formatDate(new Date(), BIZ_TZ, 'dd-MMM HH:mm');
  if (n.fw && !r) {
    const row = hd.map(() => ''), set = (c, v) => { const j = at(c); if (j >= 0) row[j] = v; };
    Object.keys(mine).forEach(c => set(c, mine[c]));
    set('Site Snag ID', n.id); set('Site ID', n.site); set('Raised By', n.repBy || ''); set('Raised On', rep); set('Status', 'Open');
    set('Priority', SNAG_PRI[lc_(n.sev)] || 'Normal'); set('Source', 'Sites');                     // Snag No stays empty: Production numbers it
    const nx = hr + 1 + nr; if (nx > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 20);
    sh.getRange(nx, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush(); return 'Sent ' + stamp;
  }
  if (n.fw && r) {
    Object.keys(mine).forEach(c => sh.getRange(r, at(c) + 1).setValue(mine[c]));
    const cs = at('Status'), cur = cs >= 0 ? String(sh.getRange(r, cs + 1).getDisplayValue()).trim() : '';
    if (/^cancelled$/i.test(cur)) sh.getRange(r, cs + 1).setValue('Open');                      // ticked again after we cancelled it
    SpreadsheetApp.flush(); return 'Updated ' + stamp;
  }
  if (!n.fw && r) {
    const cs = at('Status'); if (cs >= 0 && !/^cancelled$/i.test(String(sh.getRange(r, cs + 1).getDisplayValue()).trim())) sh.getRange(r, cs + 1).setValue('Cancelled');
    SpreadsheetApp.flush(); return 'Cancelled ' + stamp;
  }
  return '';
}
/** Documents column of Snag Master: one 'name | link' line per file (same style as the Final drawing column). */
function snagDocLines_(docs) { return (docs || []).map(d => String(d.name || 'Document').replace(/\|/g, '/') + ' | ' + (d.url || snagDocUrl_(d.id))).join('\n'); }
function snagDocUrl_(id) { return 'https://drive.google.com/file/d/' + String(id) + '/view'; }
/** Site supervisor's documents on a snag (PDF, photo, Excel, Word, CAD) - JaroiFiles store, 'Snag Documents' folder. */
const SNAG_DOC_MIME = /^(application\/pdf|image\/(jpeg|png|webp)|application\/vnd\.openxmlformats-officedocument\.(spreadsheetml\.sheet|wordprocessingml\.document)|application\/(msword|vnd\.ms-excel)|application\/(acad|dxf|x-dwg|x-autocad)|image\/vnd\.dwg)$/;
function api_snagDocAdd(t, f, rid) {
  return timed_(rid, () => {
    access_(t, 'snags'); const s = ses_(t); f = f || {};
    const C = CacheService.getScriptCache(), ck = rid ? 'sdoc_' + String(rid).slice(0, 60) : ''; if (ck) { const was = C.get(ck); if (was) return JSON.parse(was); }
    if (typeof jfSave !== 'function') throw new Error('JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).');
    const name = String(f.name || 'document').replace(/[\\/:*?"<>|]/g, '_').trim().slice(0, 120), b64 = String(f.data || '');
    let mime = String(f.mime || ''); if (/\.(dwg|dxf)$/i.test(name) && !SNAG_DOC_MIME.test(mime)) mime = 'application/acad';
    if (!SNAG_DOC_MIME.test(mime)) throw new Error(name + ': add a PDF, photo, Excel, Word or CAD (DWG / DXF) file.');
    if (b64.length * 0.75 > 15 * 1024 * 1024) throw new Error(name + ' is too large (max 15 MB).');
    const r = jfSave('Snag Documents', Utilities.newBlob(Utilities.base64Decode(b64), mime, name), s.u);
    C.put('sdocf_' + r.id, s.u, 21600);
    const out = { id: r.id, name: r.name || name, mime: mime, dt: fmtDateIso_(), by: String(s.u), url: String(r.url || snagDocUrl_(r.id)) };
    if (ck) C.put(ck, JSON.stringify(out), 3600); return out;
  });
}
function api_snagDocGet(t, id) {
  access_(t, 'snags'); const s = ses_(t); id = String(id || '');
  let ok = !!CacheService.getScriptCache().get('sdocf_' + id);
  if (!ok) { const T = raw_('snags'), i = T.h.indexOf('Documents') + 1; ok = !!i && T.d.some(r => String(r[i] || '').indexOf('"' + id + '"') >= 0); }
  if (!ok) throw new Error('This document is not on any snag.');
  if (typeof jfGet !== 'function') throw new Error('JaroiFiles.gs is not in this Apps Script project.');
  return jfGet(id, s.u);
}
/** Sends one site snag to Production (called right after the save, in the background; also the retry badge). */
function api_snagSync(t, id, rid) {
  return timed_(rid, () => { access_(t, 'snags');
    return locked_(function () {
      MEMO_.siteIdx = null; const X = siteIdx_(), n = X.snag[mk_(id)]; if (!n) throw new Error('Snag ' + id + ' was not found.');
      const site = X.site[mk_(n.site)] || { wo: '' }; let msg;
      try { msg = snagPush_(n, site); } catch (e) { msg = 'Failed: ' + String(e.message || e).slice(0, 180); }
      if (msg !== n.sync) { fastWrite_(siteSheet_('snags'), n.row, { 'Production sync': msg }); bust_(['snags']); }
      if (!/^Failed/.test(msg)) cput_('snl', null, 1);                                     // next read of Snag Master is fresh
      return { id: n.id, ok: !/^Failed/.test(msg), msg: msg };
    }); });
}
/** A site snag was deleted in Sites: its Snag Master row(s) are deleted too (found by Site Snag ID; bottom-up so row numbers stay right).
 *  Only snags that had been sent to Production are passed here (api_delete returns them). */
function api_snagProdDel(t, ids, rid) {
  return timed_(rid, () => { access_(t, 'snags'); const s = ses_(t);
    if (s.m.indexOf('Admin') < 0 && s.m.indexOf(SH.snags.g + '.snags.delete') < 0) throw new Error('You cannot delete snags.');
    ids = (Array.isArray(ids) ? ids : [ids]).map(x => String(x || '').trim()).filter(Boolean).slice(0, 500); if (!ids.length) return { deleted: 0, ids: [] };
    const live = siteIdx_().snag; ids = ids.filter(x => !live[mk_(x)]);                       // never remove a snag that still exists in Sites
    if (!ids.length) return { deleted: 0, ids: [] };
    return locked_(function () {
      const ss = SpreadsheetApp.openById(prodLinkId_()), T = snagTab_(ss), sh = T.sh, cS = T.hd.findIndex(x => lc_(x) === 'site snag id'); if (cS < 0) return { deleted: 0, ids: [] };
      const nr = Math.max(0, sh.getLastRow() - T.hr), want = {}; ids.forEach(x => want[mk_(x)] = 1);
      const vals = nr ? sh.getRange(T.hr + 1, cS + 1, nr, 1).getDisplayValues() : [], hit = [];
      vals.forEach((r, i) => { if (want[mk_(r[0])]) hit.push(T.hr + 1 + i); });
      hit.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
      SpreadsheetApp.flush(); cput_('snl', null, 1);
      return { deleted: hit.length, ids: ids };
    }); });
}
/** Snag Master, keyed by Site Snag ID: { no: Snag No, st: Status, stg: Stages, wo }. Cached 60 s (the Snag No comes ~20 s after a send). */
function snagLink_(fresh) {
  let o = fresh ? null : cget_('snl');
  if (!o) {
    const ss = SpreadsheetApp.openById(prodLinkId_()), T = snagTab_(ss), sh = T.sh, hd = T.hd, at = c => hd.findIndex(x => lc_(x) === lc_(c)), n = Math.max(0, sh.getLastRow() - T.hr), m = {};
    const cS = at('Site Snag ID');
    if (cS >= 0 && n) sh.getRange(T.hr + 1, 1, n, hd.length).getDisplayValues().forEach(r => { const id = String(r[cS]).trim(); if (!id) return;
      const g = c => { const j = at(c); return j >= 0 ? String(r[j]).trim() : ''; }; m[mk_(id)] = { no: g('Snag No'), st: g('Status'), stg: g('Stages'), wo: g('WO No'), dd: g('Dispatch Date') }; });
    o = { at: Utilities.formatDate(new Date(), BIZ_TZ, 'dd-MMM HH:mm:ss'), t: Date.now(), m: m }; cput_('snl', o, 60);
  }
  return o;
}
/** For the Snags screen / Site 360: the production number and status of every site snag sent to Production. */
function api_snagProd(t, fresh) {
  access_(t, 'snags');
  try { const c = fresh ? cget_('snl') : null; return snagLink_(!!fresh && !(c && c.t && Date.now() - c.t < 10000)); }
  catch (e) { return { err: String(e.message || e), m: {} }; }
}

/* ---------- photos (JaroiFiles store, 'Site Photos' folder) ---------- */
function api_sitePhotoAdd(t, f, rid) {
  return timed_(rid, () => {
    access_(t, 'sites'); const s = ses_(t); f = f || {};
    const C = CacheService.getScriptCache(), ck = rid ? 'sph_' + String(rid).slice(0, 60) : ''; if (ck) { const was = C.get(ck); if (was) return JSON.parse(was); }
    if (typeof jfSave !== 'function') throw new Error('JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).');
    const name = String(f.name || 'photo.jpg').replace(/[\\/:*?"<>|]/g, '_').trim().slice(0, 120), b64 = String(f.data || '');
    if (String(f.mime || '').indexOf('image') !== 0) throw new Error('Only photos (JPG / PNG) can be added.');
    if (b64.length * 0.75 > 6 * 1024 * 1024) throw new Error(name + ' is too large (max 6 MB).');
    const r = jfSave('Site Photos', Utilities.newBlob(Utilities.base64Decode(b64), String(f.mime), name), s.u);
    C.put('sphoto_' + r.id, s.u, 21600);
    const out = { id: r.id, name: r.name, dt: fmtDateIso_(), by: String(s.u) }; if (ck) C.put(ck, JSON.stringify(out), 3600); return out;
  });
}
function api_sitePhotoGet(t, id) {
  access_(t, 'sites'); const s = ses_(t); id = String(id || '');
  let ok = !!CacheService.getScriptCache().get('sphoto_' + id);
  if (!ok) ok = ['sites', 'snags', 'svisits'].some(k => { const T = raw_(k), i = T.h.indexOf('Photos') + 1; return i && T.d.some(r => String(r[i] || '').indexOf('"' + id + '"') >= 0); });
  if (!ok) throw new Error('This photo is not part of any site.');
  if (typeof jfGet !== 'function') throw new Error('JaroiFiles.gs is not in this Apps Script project.');
  return jfGet(id, s.u);
}

/* ---------- Site 360: everything about one site, linked ---------- */
function api_site360(t, id) {
  access_(t, 'sites');
  const X = siteIdx_(), s = X.site[mk_(id)]; if (!s) throw new Error('Site ' + id + ' was not found.');
  const sn = s.snags.map(n => ({ id: n.id, row: n.row, rep: n.rep, area: n.area, desc: n.desc, cat: n.cat, sev: n.sev, dept: n.dept, person: n.person, to: n.to, status: n.status, due: n.due, clOn: n.clOn, days: n.days, late: n.late,
    visits: n.visits, vids: n.vids, cost: n.cost, reopen: n.reopen, cause: n.cause, ver: n.ver, photos: n.photos, remarks: n.remarks, log: n.log, fw: n.fw, prod: n.prod, qty: n.qty, sync: n.sync, docs: n.docs }));
  const vi = s.visits.map(v => ({ id: v.id, row: v.row, dt: v.dt, team: v.team, who: v.who, members: v.members, purpose: v.purpose, snags: v.snags, hours: v.hours, cost: v.cost, work: v.work, remarks: v.remarks, photos: v.photos, contractor: v.contractor }));
  const ex = s.exps.map(e => ({ id: e.id, row: e.row, dt: e.dt, head: e.head, amt: e.amt, snag: e.snag, visit: e.visit, to: e.to, bill: e.bill, remarks: e.remarks, rework: e.rework }));
  // history: every event of the site in date order
  const H = [];
  const k2 = d => { const m = String(d || '').match(/^(\d{1,2})-([A-Za-z]{3})-(\d{4})(?: (\d\d):(\d\d))?/); return m ? dk_(m[1] + '-' + m[2] + '-' + m[3]) * 10000 + (m[4] ? +m[4] * 100 + +m[5] : 0) : (dk_(d) || 0) * 10000; };
  s.hist.forEach(h => H.push({ k: k2(h.d), d: h.d, type: 'stage', title: h.n + (h.s ? ' - ' + h.s : ''), by: h.by }));
  (s.photos || []).forEach(p => H.push({ k: (dk_(p.dt) || 0) * 10000, d: p.dt, type: 'photo', title: 'Site photo', by: p.by, photos: [p] }));
  sn.forEach(n => { H.push({ k: (dk_(n.rep) || 0) * 10000 + 1, d: n.rep, type: 'snag', ref: n.id, title: n.id + ' reported - ' + n.desc, sub: n.dept + ' / ' + n.person + ' - ' + n.sev, photos: n.photos, note: n.remarks });
    n.log.forEach(l => { if (!/^open$/i.test(l.s)) H.push({ k: k2(l.d), d: l.d, type: /closed/i.test(l.s) ? 'closed' : /reopen/i.test(l.s) ? 'reopen' : 'status', ref: n.id, title: n.id + ' - ' + l.s, by: l.by }); }); });
  vi.forEach(v => H.push({ k: (dk_(v.dt) || 0) * 10000 + 2, d: v.dt, type: 'visit', ref: v.id, title: v.id + ' - ' + v.team + ': ' + v.who + ' (' + v.purpose + ')', sub: (v.snags.length ? 'Snags: ' + v.snags.join(', ') : '') + (v.work ? (v.snags.length ? ' - ' : '') + v.work : ''), photos: v.photos, note: v.remarks }));
  ex.forEach(e => H.push({ k: (dk_(e.dt) || 0) * 10000 + 3, d: e.dt, type: e.rework ? 'rework' : 'expense', ref: e.id, title: e.id + ' - ' + e.head + ' ' + e.amt, sub: [e.snag && 'Snag ' + e.snag, e.visit && 'Visit ' + e.visit, e.to && 'Paid to ' + e.to].filter(Boolean).join(' - '), note: e.remarks, amt: e.amt }));
  H.sort((a, b) => b.k - a.k);
  return { site: { id: s.id, row: s.row, name: s.name, client: s.client, wo: s.wo, project: s.project, addr: s.addr, inch: s.inch, start: s.start, plan: s.plan, done: s.done, budget: s.budget, stage: s.stage, remarks: s.remarks, photos: s.photos },
    k: { dur: s.dur, delay: s.delay, snags: sn.length, open: s.open, jaroi: s.jaroi, contr: s.contr, repeat: s.repeat, cost: s.cost, rework: s.rework, snagCost: s.snagCost, budget: s.budget },
    dept: SNAG_DEPTS.map(d => ({ d: d, n: s.dept[d] || 0, open: sn.filter(n => n.dept === d && !/^closed$/i.test(n.status)).length, cost: r2_(sn.filter(n => n.dept === d).reduce((a, n) => a + n.cost, 0)) })),
    heads: EXP_HEADS.map(h => ({ h: h, a: s.heads[h] || 0 })).filter(x => x.a), snags: sn, visits: vi, exps: ex, hist: H.slice(0, 600), stages: SITE_STAGES };
}

/* ---------- performance reports: site-wise, department-wise, person-wise, contractor / team-wise ---------- */
function api_siteReport(t, from, to) {
  access_(t, 'sites');
  const X = siteIdx_(), f = from ? dk_(from) : 0, tt = to ? dk_(to) : 99999999, inR = d => { const k = dk_(d); return !(k >= 0) ? !from && !to : k >= f && k <= tt; };
  const sites = Object.keys(X.site).map(k => X.site[k]).filter(s => inR(s.start) || s.snags.some(n => inR(n.rep)) || s.visits.some(v => inR(v.dt)) || s.exps.some(e => inR(e.dt)));
  const snags = Object.keys(X.snag).map(k => X.snag[k]).filter(n => inR(n.rep));
  const visits = Object.keys(X.visit).map(k => X.visit[k]).filter(v => inR(v.dt));
  const avg = a => a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length * 10) / 10 : '';
  const grp = (key) => { const m = {}; snags.forEach(n => { const k = key(n) || '(not set)'; const o = m[k] || (m[k] = { k: k, n: 0, open: 0, crit: 0, closedDays: [], openDays: [], late: 0, visits: 0, repeat: 0, cost: 0, reopen: 0, sites: {} });
    o.n++; if (n.closed) o.closedDays.push(Number(n.days) || 0); else { o.open++; o.openDays.push(Number(n.days) || 0); } if (/critical/i.test(n.sev)) o.crit++; if (n.late > 0) o.late++; o.visits += n.visits; o.repeat += Math.max(0, n.visits - 1); o.cost = r2_(o.cost + n.cost); o.reopen += n.reopen; o.sites[n.site] = 1; });
    return Object.keys(m).map(k => { const o = m[k]; return { k: o.k, n: o.n, open: o.open, closed: o.n - o.open, crit: o.crit, avgClose: avg(o.closedDays), avgOpen: avg(o.openDays), late: o.late, visits: o.visits, repeat: o.repeat, cost: o.cost, reopen: o.reopen, sites: Object.keys(o.sites).length }; }).sort((a, b) => b.n - a.n || b.cost - a.cost); };
  const team = {}; visits.forEach(v => { const k = v.who || '(not set)'; const o = team[k] || (team[k] = { k: k, team: v.team, visits: 0, snagVisits: 0, fixed: 0, hours: 0, cost: 0, sites: {}, snagIds: {} });
    o.visits++; if (v.snags.length) o.snagVisits++; o.hours += v.hours; o.cost = r2_(o.cost + v.cost); o.sites[v.site] = 1; v.snags.forEach(x => o.snagIds[mk_(x)] = 1); });
  const teams = Object.keys(team).map(k => { const o = team[k], ids = Object.keys(o.snagIds).map(x => X.snag[x]).filter(Boolean), closed = ids.filter(n => n.closed);
    const assigned = snags.filter(n => lc_(n.to) === lc_(o.k) || lc_(n.person) === lc_(o.k));
    return { k: o.k, team: o.team, visits: o.visits, snagVisits: o.snagVisits, snagsWorked: ids.length, fixed: closed.length, repeat: ids.reduce((a, n) => a + Math.max(0, n.visits - 1), 0), hours: r2_(o.hours), cost: o.cost, sites: Object.keys(o.sites).length,
      assigned: assigned.length, avgClose: avg(closed.map(n => Number(n.days) || 0)), reopen: ids.reduce((a, n) => a + n.reopen, 0) }; }).sort((a, b) => b.visits - a.visits);
  return {
    from: from || '', to: to || '',
    sites: sites.map(s => ({ id: s.id, name: s.name, client: s.client, stage: s.stage, start: s.start, plan: s.plan, done: s.done, dur: s.dur, delay: s.delay, snags: s.snags.length, open: s.open, jaroi: s.jaroi, contr: s.contr, repeat: s.repeat, budget: s.budget, cost: s.cost, rework: s.rework, used: s.budget ? Math.round(s.cost / s.budget * 100) : '', dept: SNAG_DEPTS.map(d => s.dept[d] || 0) })),
    depts: grp(n => n.dept), people: grp(n => n.person), teams: teams, deptNames: SNAG_DEPTS,
    tot: { sites: sites.length, snags: snags.length, open: snags.filter(n => !n.closed).length, visits: visits.length, contr: visits.filter(v => v.contractor).length, cost: r2_(sites.reduce((a, s) => a + s.cost, 0)), rework: r2_(sites.reduce((a, s) => a + s.rework, 0)), delayed: sites.filter(s => s.delay > 0).length, avgClose: avg(snags.filter(n => n.closed).map(n => Number(n.days) || 0)) }
  };
}