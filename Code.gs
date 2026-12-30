// Vibes Team Schedule 2027 - data service (Google Apps Script)
// Owner: Samir Haidar (Samir@vibes.ae). Stores the app's data in this spreadsheet.
// PINs are kept only as hashes in Script Properties. Version 4: departments (Projects, Finance, CPT, Admin), one Super Admin, HR view only.
const SS = SpreadsheetApp.getActive();
const DH = ['Key', 'Person', 'Month', 'Data (do not edit)', 'Updated'];
const LH = ['Date & time', 'Changed by', 'Calendar of', 'Day', 'From', 'To', 'Pending', 'Note'];
// Starting staff list (used until the admin saves the list in Settings)
const SEED = [
  ['samir', 'Samir Haidar', 'VE 002', 'Director', 'Director, Project Delivery', 'Full time', 'B'],
  ['sarah', 'Sarah Saleem', 'VET 042', 'HO', 'Project Assistant', 'Temporary', 'S'],
  ['joanna', 'Joanna Tirones', 'VE 024', 'HO', 'Project Coordinator', 'Full time', 'A'],
  ['elena', 'Elena Nechushkina', 'VE 006', 'HO', 'Manager, Hostess & Models', 'Full time', 'B'],
  ['nasreen', 'Nasreen Nazeem Abdul Raheem', 'VET 045', 'HO', 'Project Assistant', 'Temporary', 'S'],
  ['kate', 'Katrina Ramos', 'VE 008', 'FOH AUH', 'Project Lead', 'Full time', 'B'],
  ['abeer', 'Abeer Alam', 'VE 050', 'FOH AUH', 'Project Assistant', 'Full time', 'A'],
  ['faisal', 'Faisal Khurshid Ali', 'VE 029', 'FOH AUH', 'Manager, Event Staffing', 'Full time', 'A'],
  ['hassan', 'Hassan Khawar', 'VET 014', 'FOH AUH', 'Project Assistant', 'Temporary', 'B'],
  ['sami', 'Sami Abdelaal', 'VE 021', 'FOH AUH', 'Project Specialist', 'Full time', 'B'],
  ['maryam', 'Maryam Qasim', 'VE 016', 'FOH AUH', 'Project Specialist', 'Full time', 'A'],
  ['mohab', 'Mohab Hemada', 'VET 048', 'FOH AUH', 'Project Assistant', 'Temporary', 'S'],
  ['sarahidries', 'Sarah Idries', 'VET 046', 'FOH AUH', 'Project Assistant', 'Temporary', 'S'],
  ['alaa', 'Alaa Abdulkhalik', 'VE 013', 'FOH DXB', 'Project Lead', 'Full time', 'A'],
  ['julie', 'Julie Ann Turalde', 'VE 025', 'FOH DXB', 'Project Coordinator', 'Full time', 'B'],
  ['zaid', 'Zaid Almatloob', 'VE 017', 'FOH DXB', 'Manager, Event Staffing', 'Full time', 'B'],
  ['ahmad', 'Ahmad Saaydoun', 'VE 010', 'Hospitality', 'Project Specialist', 'Full time', 'A'],
  ['fabian', 'Fabian Cotter', 'VE 048', 'Hospitality', 'Project Specialist', 'Full time', 'B'],
  ['ali', 'Ali Zaghir', 'VET 037', 'Hospitality', 'Project Coordinator', 'Temporary', 'S'],
  ['fady', 'Fady Ghaly', 'VE 051', 'TA', 'TA Assistant', 'Full time', 'A'],
  ['usman', 'Usman', '', 'Finance', '', 'Full time', 'A'],
  ['sayed', 'Sayed', '', 'Finance', '', 'Full time', 'B']
].map(r => ({ id: r[0], name: r[1], sid: r[2], div: r[3], pos: r[4], type: r[5], g: r[6], on: true, from: '2027-01-01', to: '' }));

function sheet_(name, head) {
  let s = SS.getSheetByName(name);
  if (!s) { s = SS.insertSheet(name); s.appendRow(head); s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0b0b0b').setFontColor('#ffffff'); }
  return s;
}
function hash_(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'vibes-2027:' + String(p))); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function setupSheets() {
  sheet_('Days', DH); sheet_('Settings', ['Name', 'Value (do not edit)']); sheet_('Change log', LH);
  const d = SS.getSheetByName('Sheet1'); if (d && SS.getSheets().length > 3) SS.deleteSheet(d);
}
function doGet() { return out_({ ok: true, app: 'vibes-schedule-2027' }); }
function readDays_() {
  const v = sheet_('Days', DH).getDataRange().getValues(); const res = {};
  for (let i = 1; i < v.length; i++) { if (v[i][0]) { try { res[v[i][0]] = { d: JSON.parse(v[i][3] || '{}') }; } catch (e) {} } }
  return res;
}
// ===== Departments (version 4) =====
// One app for several departments. The PIN decides the department. Projects keeps its existing PINs (TEAM, TMP)
// and the admin PIN (ADMIN) is the Super Admin for every department. HR PIN = view only, all departments.
// Other departments: Script Properties D_<id>_T (full time), D_<id>_P (temporary), D_<id>_A (department admin).
const DEPTS0 = [
  { id: 'projects', name: 'Projects', divs: ['Director', 'HO', 'FOH AUH', 'FOH DXB', 'Hospitality', 'TA'] },
  { id: 'finance', name: 'Finance', divs: ['Finance'] },
  { id: 'cpt', name: 'CPT', divs: ['CPT'], admins: ['khater'] },
  { id: 'admin', name: 'Admin', divs: ['Admin'], admins: ['jackie'] }
];
// People added once when the departments are switched on (department admins can complete or change the details)
const DSEED = [
  ['khater', 'Mohammed Khater', 'CPT', 'Special Projects and Client Relationship Manager', 'B'],
  ['rebecca', 'Rebecca Joy Espiritu', 'CPT', 'Account Executive', 'A'],
  ['zunair', 'Zunair Siddiqui', 'CPT', 'Senior Account Manager - Team Leader', 'A'],
  ['leo', 'Leo Sabido', 'CPT', 'Account Manager', 'B'],
  ['imran', 'Muhammad Imran', 'CPT', 'Senior Account Manager - Team Leader', 'B'],
  ['mary', 'Mary Grace Lat', 'CPT', 'Account Manager', 'A'],
  ['shabeeb', 'Muhammed Shabeeb', 'CPT', 'Commercial Partnership Coordinator', 'A'],
  ['jackie', 'Jakieline Theresa', 'Admin', 'Executive Secretary to Chief Operations Officer (COO), Admin', 'A'],
  ['afsheen', 'Afsheen Hashique', 'Admin', 'Front Desk and Admin Executive', 'B'],
  ['sakeer', 'Sakeer', 'Admin', '', 'S'], ['jabed', 'Jabed', 'Admin', '', 'S'], ['rona', 'Rona', 'Admin', '', 'S'], ['alya', 'Alya', 'Admin', '', '5']
].map(r => ({ id: r[0], name: r[1], sid: '', div: r[2], pos: r[3], type: 'Full time', g: r[4], on: true, from: '2027-01-01', to: '' }));
function readCfgRaw_() {
  const v = sheet_('Settings', ['Name', 'Value (do not edit)']).getDataRange().getValues(); const c = {};
  for (let i = 1; i < v.length; i++) { try { c[v[i][0]] = JSON.parse(v[i][1]); } catch (e) {} }
  return c;
}
function readCfg_() {
  let c = readCfgRaw_();
  if (!c.deptSeeded) {
    const base = Array.isArray(c.staff) && c.staff.length ? c.staff : SEED, have = {};
    base.forEach(x => have[x.id] = 1);
    writeCfg_('depts', c.depts || DEPTS0);
    const FIN = { usman: ['Usman', 'Usman Ajmal', 'Senior Accountant'], sayed: ['Sayed', 'Sayed Hamed', 'Auditor'] };
    const base2 = base.map(x => FIN[x.id] && x.name === FIN[x.id][0] ? Object.assign({}, x, { name: FIN[x.id][1], pos: x.pos || FIN[x.id][2] }) : x);
    writeCfg_('staff', cleanStaff_(base2.concat(DSEED.filter(x => !have[x.id]))));
    writeCfg_('deptSeeded', true);
    c = readCfgRaw_();
  }
  if (!c.adminSeeded && Array.isArray(c.depts)) {
    const def = { cpt: ['khater'], admin: ['jackie'] };
    writeCfg_('depts', c.depts.map(d => d.admins ? d : Object.assign({}, d, { admins: def[d.id] || [] })));
    writeCfg_('adminSeeded', true);
    c = readCfgRaw_();
  }
  return { open: c.open || {}, hol: c.hol || null, staff: Array.isArray(c.staff) && c.staff.length ? c.staff : SEED, depts: Array.isArray(c.depts) && c.depts.length ? c.depts : DEPTS0 };
}
function deptOfDiv_(depts, div) { const d = depts.find(x => (x.divs || []).indexOf(div) >= 0); return d ? d.id : 'projects'; }
function deptName_(depts, id) { const d = depts.find(x => x.id === id); return d ? d.name : id; }
function forDept_(cfg, dept) {
  const staff = cfg.staff.filter(x => deptOfDiv_(cfg.depts, x.div) === dept), ids = staff.map(x => x.id), open = {};
  ids.forEach(i => { if (i in cfg.open) open[i] = cfg.open[i]; });
  return { staff, ids, open };
}
function daysFor_(ids) { const all = readDays_(), out = {}; Object.keys(all).forEach(k => { if (ids.indexOf(k.split('-')[0]) >= 0) out[k] = all[k]; }); return out; }
// Which role and department does this PIN open?
function whoIs_(P, pin, depts) {
  const h = hash_(pin || ''), g = k => P.getProperty(k);
  if (g('ADMIN') && h === g('ADMIN')) return { role: 'admin', dept: '' };
  if (g('HR') && h === g('HR')) return { role: 'hr', dept: '' };
  if (g('TEAM') && h === g('TEAM')) return { role: 'team', dept: 'projects' };
  if (g('TMP') && h === g('TMP')) return { role: 'temp', dept: 'projects' };
  for (const d of depts) {
    if (d.id === 'projects') continue;
    if (g('D_' + d.id + '_A') && h === g('D_' + d.id + '_A')) return { role: 'dadmin', dept: d.id };
    if (g('D_' + d.id + '_T') && h === g('D_' + d.id + '_T')) return { role: 'team', dept: d.id };
    if (g('D_' + d.id + '_P') && h === g('D_' + d.id + '_P')) return { role: 'temp', dept: d.id };
  }
  return null;
}
function pinKeys_(depts) {
  const k = ['ADMIN', 'TEAM', 'TMP', 'HR'];
  depts.forEach(d => { if (d.id !== 'projects') ['T', 'P', 'A'].forEach(x => k.push('D_' + d.id + '_' + x)); });
  return k;
}
function pinLabel_(depts, k) {
  const base = { ADMIN: 'Super Admin PIN', TEAM: 'Projects full time PIN', TMP: 'Projects temporary PIN', HR: 'HR PIN' };
  if (base[k]) return base[k];
  const m = /^D_([a-z]+)_([TPA])$/.exec(k); if (!m) return k;
  return deptName_(depts, m[1]) + ' ' + { T: 'full time', P: 'temporary', A: 'department admin' }[m[2]] + ' PIN';
}
function writeCfg_(k, val) {
  const s = sheet_('Settings', ['Name', 'Value (do not edit)']); const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) { if (v[i][0] === k) { s.getRange(i + 1, 2).setValue(JSON.stringify(val)); return; } }
  s.appendRow([k, JSON.stringify(val)]);
}
function today_() { return Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd'); }
function current_(p) { const t = today_(); return p.on !== false && !(p.to && p.to < t); }
function cleanStaff_(list) {
  const seen = {}; const out = [];
  (list || []).slice(0, 200).forEach(x => {
    const id = String(x.id || '').toLowerCase().replace(/[^a-z]/g, '').slice(0, 30); const name = String(x.name || '').trim().slice(0, 80);
    if (!id || !name || seen[id]) return; seen[id] = 1;
    const d = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
    out.push({ id, name, sid: String(x.sid || '').slice(0, 20), div: String(x.div || '').slice(0, 30), pos: String(x.pos || '').slice(0, 60),
      type: x.type === 'Temporary' ? 'Temporary' : 'Full time', g: ['A', 'B', 'S', '5'].indexOf(x.g) >= 0 ? x.g : 'A', on: x.on !== false, from: d(x.from), to: d(x.to) });
  });
  return out;
}
function seen_(r, role, P) {
  const by = String(r.by || '').slice(0, 60); if (!by) return;
  const c = CacheService.getScriptCache(), now = Date.now();
  c.put('p_' + by, JSON.stringify({ t: now, tab: String(r.tab || '').slice(0, 20), away: !!r.away, role: role }), 180);
  if (!c.get('l_' + by)) { P.setProperty('ls_' + by, String(now)); c.put('l_' + by, '1', 300); }
}
function online_(P) {
  const all = P.getProperties(), names = Object.keys(all).filter(k => k.indexOf('ls_') === 0).map(k => k.slice(3));
  const got = names.length ? CacheService.getScriptCache().getAll(names.map(n => 'p_' + n)) : {};
  const now = Date.now(), on = [], seen = {};
  names.forEach(n => { seen[n] = Number(all['ls_' + n]) || 0; const v = got['p_' + n]; if (v) { try { const o = JSON.parse(v); if (now - o.t < 70000) { o.name = n; on.push(o); } seen[n] = Math.max(seen[n], o.t); } catch (e) {} } });
  return { online: on, seen: seen, now: now };
}
function doPost0_(e) {
  let r; try { r = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad' }); }
  const P = PropertiesService.getScriptProperties();
  const team = P.getProperty('TEAM'), admin = P.getProperty('ADMIN');
  if (r.action === 'status') return out_({ ok: true, setup: !team || !admin });
  if (r.action === 'report') return rkReport_(r, P, () => ({ cfg: readCfg_(), days: readDays_() }));
  if (r.action === 'setup') {
    if (team && admin) return out_({ ok: false, err: 'done' });
    if (!r.team || !r.admin || String(r.team).length < 4 || String(r.admin).length < 4 || r.team === r.admin) return out_({ ok: false, err: 'pin' });
    P.setProperty('TEAM', hash_(r.team)); P.setProperty('ADMIN', hash_(r.admin)); P.setProperty('PV_TEAM', String(r.team)); P.setProperty('PV_ADMIN', String(r.admin)); setupSheets();
    return out_({ ok: true, role: 'admin' });
  }
  // Test copy only: load a copy of data before any PIN exists (blocked once PINs are set)
  if (r.action === 'seed') {
    if (team || admin) return out_({ ok: false, err: 'done' });
    setupSheets(); const s = sheet_('Days', DH);
    Object.keys(r.days || {}).forEach(k => { if (/^[a-z]+-\d{2}$/.test(k)) s.appendRow([k, k.split('-')[0], k.split('-')[1], JSON.stringify(r.days[k].d || {}), new Date()]); });
    if (r.cfg) ['open', 'hol', 'staff'].forEach(k => { if (r.cfg[k]) writeCfg_(k, k === 'staff' ? cleanStaff_(r.cfg[k]) : r.cfg[k]); });
    return out_({ ok: true });
  }
  const cfg = readCfg_(), depts = cfg.depts;
  const w = whoIs_(P, r.pin, depts);
  if (!w) { Utilities.sleep(800); return out_({ ok: false, err: 'pin' }); }
  const role = w.role, dept = w.dept, all = role === 'admin' || role === 'hr';
  const info = { role, dept, deptName: dept ? deptName_(depts, dept) : '' };
  const mine = dept ? forDept_(cfg, dept) : null;
  let me = null;
  if (role === 'dadmin') {
    // The department admin PIN works only for the people Samir ticked as that department's admins
    const ids = (depts.find(x => x.id === dept) || {}).admins || [];
    const names = mine.staff.filter(x => ids.indexOf(x.id) >= 0 && current_(x)).map(x => x.name);
    if (!names.length) { Utilities.sleep(800); return out_({ ok: false, err: 'noadmin' }); }
    if (r.action === 'login' || (r.action === 'load' && !r.by)) return out_(Object.assign({ ok: true, needName: true, temps: names }, info));
    if (names.indexOf(String(r.by || '')) < 0) return out_({ ok: false, err: 'noaccess' });
  }
  if (role === 'temp') {
    const temps = mine.staff.filter(x => x.type === 'Temporary' && current_(x));
    if (r.action === 'login' || (r.action === 'load' && !r.by)) return out_(Object.assign({ ok: true, needName: true, temps: temps.map(x => x.name) }, info));
    me = temps.find(x => x.name === String(r.by || ''));
    if (!me) return out_({ ok: false, err: 'noaccess' });
    if (r.action === 'load' || r.action === 'ping') seen_(r, role, P);
    if (r.action === 'ping') return out_({ ok: true });
    if (r.action === 'load') {
      const st = mine.staff.filter(x => x.div === me.div), ids = st.map(x => x.id), open = {};
      ids.forEach(i => { if (i in cfg.open) open[i] = cfg.open[i]; });
      return out_(Object.assign({ ok: true, me: me.id, div: me.div, days: daysFor_(ids), cfg: { open, hol: cfg.hol, staff: st, depts } }, info));
    }
    if (r.action !== 'saveDay') return out_({ ok: false, err: 'admin' });
  }
  if (r.action === 'login') return out_(Object.assign({ ok: true }, info));
  if (r.action === 'load' || r.action === 'ping') seen_(r, role, P);
  const pres = role === 'admin' && (r.action === 'load' || r.action === 'ping') ? { pres: online_(P) } : {};
  if (r.action === 'ping') return out_(Object.assign({ ok: true }, pres));
  if (r.action === 'load') {
    if (all) return out_(Object.assign({ ok: true, days: readDays_(), cfg }, info, pres));
    return out_(Object.assign({ ok: true, days: daysFor_(mine.ids), cfg: { open: mine.open, hol: cfg.hol, staff: mine.staff, depts } }, info));
  }
  if (r.action === 'reportKey' || r.action === 'reportKeyInfo') return rkAdmin_(r, role, P);
  if (role === 'hr') return out_({ ok: false, err: 'readonly' });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (r.action === 'saveDay') {
      const key = String(r.key), dd = String(r.dd);
      if (!/^[a-z]+-\d{2}$/.test(key) || !/^\d{2}$/.test(dd)) return out_({ ok: false, err: 'bad' });
      if (me && key.split('-')[0] !== me.id) return out_({ ok: false, err: 'own' });
      if (mine && mine.ids.indexOf(key.split('-')[0]) < 0) return out_({ ok: false, err: 'own' });
      const s = sheet_('Days', DH); const v = s.getDataRange().getValues(); let row = -1, data = {};
      for (let i = 1; i < v.length; i++) { if (v[i][0] === key) { row = i + 1; try { data = JSON.parse(v[i][3] || '{}'); } catch (x) {} break; } }
      const patch = r.patch || {}; const clean = {};
      ['s', 'v', 'n'].forEach(k => { if (k in patch) clean[k] = k === 'n' ? String(patch[k]).slice(0, 300) : patch[k]; });
      data[dd] = Object.assign({}, data[dd] || {}, clean, { b: String(r.by || '').slice(0, 60) });
      const now = new Date();
      if (row > 0) s.getRange(row, 4, 1, 2).setValues([[JSON.stringify(data), now]]);
      else s.appendRow([key, r.personName || key.split('-')[0], key.split('-')[1], JSON.stringify(data), now]);
      sheet_('Change log', LH).appendRow([now, r.by || '', r.personName || '', r.dayLabel || '', r.from || '', r.to || '', r.pending || '', clean.n !== undefined ? clean.n : (data[dd].n || '')]);
      return out_({ ok: true });
    }
    if (r.action === 'saveCfg') {
      if (role === 'admin') { if (r.open) writeCfg_('open', r.open); if (r.hol) writeCfg_('hol', r.hol); return out_({ ok: true }); }
      if (role !== 'dadmin') return out_({ ok: false, err: 'admin' });
      // Department admin: only the brought-forward balances of their own people; public holidays stay with the Super Admin
      const open = Object.assign({}, cfg.open);
      mine.ids.forEach(i => { delete open[i]; if (r.open && i in r.open) open[i] = r.open[i]; });
      writeCfg_('open', open); return out_({ ok: true });
    }
    if (r.action === 'saveStaff') {
      if (role !== 'admin' && role !== 'dadmin') return out_({ ok: false, err: 'admin' });
      let list = cleanStaff_(r.staff); if (!list.length) return out_({ ok: false, err: 'bad' });
      if (role === 'dadmin') {
        // Keep everyone outside this department exactly as saved; only this department's people can change
        list = list.filter(x => deptOfDiv_(depts, x.div) === dept);
        // Only the Super Admin can remove a person completely; department admins use Access off or Last working day
        if (mine.ids.some(id => !list.some(x => x.id === id))) return out_({ ok: false, err: 'remove' });
        const others = cfg.staff.filter(x => deptOfDiv_(depts, x.div) !== dept), taken = {};
        others.forEach(x => taken[x.id] = 1);
        if (list.some(x => taken[x.id])) return out_({ ok: false, err: 'id' });
        list = cleanStaff_(others.concat(list));
      }
      writeCfg_('staff', list);
      sheet_('Change log', LH).appendRow([new Date(), r.by || '', 'Staff list' + (dept ? ' (' + deptName_(depts, dept) + ')' : ''), '', '', '', '', String(r.what || 'Staff list updated').slice(0, 500)]);
      return out_({ ok: true, staff: role === 'dadmin' ? list.filter(x => deptOfDiv_(depts, x.div) === dept) : list });
    }
    if (r.action === 'changePins') {
      // Super Admin: any PIN. Department admin: only the 3 PINs of their own department.
      if (role !== 'admin' && role !== 'dadmin') return out_({ ok: false, err: 'admin' });
      const nw = {};
      if (role === 'admin') { nw.TEAM = r.team; nw.ADMIN = r.admin; nw.HR = r.hr; nw.TMP = r.temp; }
      Object.keys(r.dpins || {}).forEach(id => {
        if (!depts.some(d => d.id === id && id !== 'projects')) return;
        if (role === 'dadmin' && id !== dept) return;
        const x = r.dpins[id] || {}; nw['D_' + id + '_T'] = x.t; nw['D_' + id + '_P'] = x.p; nw['D_' + id + '_A'] = x.a;
      });
      const cur = {}; pinKeys_(depts).forEach(k => cur[k] = P.getProperty(k));
      const changed = [];
      for (const k in nw) { if (nw[k]) { if (String(nw[k]).length < 4) return out_({ ok: false, err: 'pin' }); cur[k] = hash_(nw[k]); changed.push(k); } }
      if (!changed.length) return out_({ ok: false, err: 'none' });
      const vals = Object.values(cur).filter(Boolean); if (new Set(vals).size !== vals.length) { if (role !== 'admin') Utilities.sleep(1500); return out_({ ok: false, err: 'same' }); }
      changed.forEach(k => { P.setProperty(k, cur[k]); P.setProperty('PV_' + k, String(nw[k])); });
      return out_({ ok: true, changed: changed.map(k => pinLabel_(depts, k)) });
    }
    if (r.action === 'pinInfo') {
      if (role !== 'admin' && role !== 'dadmin') return out_({ ok: false, err: 'admin' });
      const keys = role === 'admin' ? pinKeys_(depts) : ['T', 'P', 'A'].map(x => 'D_' + dept + '_' + x);
      const set = {}, val = {}; keys.forEach(k => { set[k] = !!P.getProperty(k); const v = P.getProperty('PV_' + k); if (v && set[k]) val[k] = v; });
      return out_({ ok: true, set, val });
    }
    if (r.action === 'setDeptAdmins') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const d = depts.find(x => x.id === String(r.id || ''));
      if (!d || d.id === 'projects') return out_({ ok: false, err: 'bad' });
      const ok = forDept_(cfg, d.id).ids, list = (Array.isArray(r.admins) ? r.admins : []).map(String).filter((x, i, a) => ok.indexOf(x) >= 0 && a.indexOf(x) === i);
      const nd = depts.map(x => x.id === d.id ? Object.assign({}, x, { admins: list }) : x); writeCfg_('depts', nd);
      const nm = cfg.staff.filter(x => list.indexOf(x.id) >= 0).map(x => x.name);
      sheet_('Change log', LH).appendRow([new Date(), r.by || '', 'Departments', '', '', '', '', d.name + ' admins: ' + (nm.join(', ') || 'none')]);
      return out_({ ok: true, depts: nd, names: nm });
    }
    if (r.action === 'addDept') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const name = String(r.name || '').trim().slice(0, 30), id = name.toLowerCase().replace(/[^a-z]/g, '').slice(0, 20);
      if (!name || !id || depts.some(d => d.id === id || d.name.toLowerCase() === name.toLowerCase() || (d.divs || []).some(v => v.toLowerCase() === name.toLowerCase()))) return out_({ ok: false, err: 'name' });
      const nd = depts.concat([{ id, name, divs: [name] }]); writeCfg_('depts', nd);
      sheet_('Change log', LH).appendRow([new Date(), r.by || '', 'Departments', '', '', '', '', 'Added department: ' + name]);
      return out_({ ok: true, depts: nd });
    }
    if (r.action === 'delDept') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const d = depts.find(x => x.id === String(r.id || ''));
      if (!d || d.id === 'projects') return out_({ ok: false, err: 'bad' });
      // Safety rule: only an empty department can be deleted (nobody's days or balances can be lost)
      const n = cfg.staff.filter(x => (d.divs || []).indexOf(x.div) >= 0).length;
      if (n) return out_({ ok: false, err: 'staff', n: n });
      const nd = depts.filter(x => x.id !== d.id); writeCfg_('depts', nd);
      ['T', 'P', 'A'].forEach(k => { P.deleteProperty('D_' + d.id + '_' + k); P.deleteProperty('PV_D_' + d.id + '_' + k); });
      sheet_('Change log', LH).appendRow([new Date(), r.by || '', 'Departments', '', '', '', '', 'Deleted department: ' + d.name]);
      return out_({ ok: true, depts: nd });
    }
    if (r.action === 'import') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const s = sheet_('Days', DH); const v = s.getDataRange().getValues(); const idx = {}; for (let i = 1; i < v.length; i++) idx[v[i][0]] = i + 1;
      Object.keys(r.days || {}).forEach(k => { const j = JSON.stringify(r.days[k].d || {}); if (idx[k]) s.getRange(idx[k], 4, 1, 2).setValues([[j, new Date()]]); else s.appendRow([k, k.split('-')[0], k.split('-')[1], j, new Date()]); });
      if (r.cfg) { if (r.cfg.open) writeCfg_('open', r.cfg.open); if (r.cfg.hol) writeCfg_('hol', r.cfg.hol); }
      return out_({ ok: true });
    }
    return out_({ ok: false, err: 'action' });
  } finally { lock.releaseLock(); }
}

const ACT_SKIP_ = ['status', 'setup', 'login', 'report', 'seed'];
const ACT_READ_ = ['load', 'ping', 'reportKeyInfo', 'pinInfo'];
const ACT_TAB_ = r => String(r.tab || '').slice(0, 20);
function actDesc_(r, j) {
  if (r.action === 'saveDay') {
    const p = r.patch || {}, parts = [];
    if (r.from !== undefined || r.to !== undefined) parts.push((r.from || '–') + ' → ' + (r.to || '–'));
    if (p.n !== undefined && String(p.n)) parts.push('note: ' + String(p.n).slice(0, 80));
    return 'Changed day – ' + (r.personName || '') + ' ' + (r.dayLabel || '') + (parts.length ? ' (' + parts.join(', ') + ')' : '');
  }
  if (r.action === 'saveCfg') return r.hol ? 'Changed public holidays' : 'Changed settings';
  if (r.action === 'saveStaff') return 'Staff list: ' + String(r.what || 'updated').slice(0, 200);
  if (r.action === 'changePins') return 'Changed PINs' + (j && j.changed ? ': ' + j.changed.join(', ') : '');
  if (r.action === 'import') return 'Imported schedule data';
  if (r.action === 'addDept') return 'Added department: ' + String(r.name || '').slice(0, 30);
  if (r.action === 'delDept') return 'Deleted department: ' + String(r.id || '').slice(0, 30);
  if (r.action === 'setDeptAdmins') return 'Department admins of ' + String(r.id || '') + ': ' + (j && j.names ? j.names.join(', ') || 'none' : '');
  if (r.action === 'reportKey') return r.off ? 'Turned off the report key' : 'Created a new report key';
  return r.action;
}

// ===== Activity history (same in all Vibes apps) =====
// One row per visit: who opened the app, when, how long, device, tabs used and what they changed.
// Only the admin can read it (action 'activity').
const AH_ = ['Visit ID', 'Name', 'Role', 'Date', 'Opened at', 'Last active', 'Minutes', 'Device', 'Tabs used', 'Changes', 'What changed'];
function doPost(e) {
  let r = null; try { r = JSON.parse(e.postData.contents); } catch (x) {}
  if (r && r.action === 'activity') {
    const P = PropertiesService.getScriptProperties(), a = P.getProperty('ADMIN');
    if (!a || hash_(r.pin || '') !== a) { Utilities.sleep(800); return out_({ ok: false, err: 'admin' }); }
    return out_({ ok: true, rows: actRead_(r) });
  }
  const res = doPost0_(e);
  try { if (r) act_(r, JSON.parse(res.getContent())); } catch (x) {}
  return res;
}
function actFind_(s, sid) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const k = Math.min(n - 1, 400), v = s.getRange(n - k + 1, 1, k, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === sid) return n - k + 1 + i;
  return -1;
}
function act_(r, j) {
  if (!j || !j.ok) return;
  const by = String(r.by || '').slice(0, 60), sid = String(r.sid || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 40);
  if (!by || !sid || ACT_SKIP_.indexOf(r.action) >= 0) return;
  const change = ACT_READ_.indexOf(r.action) >= 0 ? '' : actDesc_(r, j);
  const c = CacheService.getScriptCache(), key = 'a_' + sid, tz = 'Asia/Dubai', now = new Date(), t = now.getTime();
  const s = sheet_('Activity log', AH_);
  let st = null; try { st = JSON.parse(c.get(key) || 'null'); } catch (x) {}
  if (st && String(s.getRange(st.row, 1).getValue()) !== sid) st = null;
  if (!st) {
    const row = actFind_(s, sid);
    if (row > 0) {
      const v = s.getRange(row, 1, 1, AH_.length).getValues()[0];
      st = { row: row, t0: t - (Number(v[6]) || 0) * 60000, la: t, w: 0, role: String(v[2]), tabs: String(v[8] || '').split(', ').filter(String), ch: Number(v[9]) || 0, what: String(v[10] || '') };
    } else {
      const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), hm = Utilities.formatDate(now, tz, 'HH:mm');
      s.appendRow([sid, by, '', "'" + day, "'" + hm, "'" + hm, 0, String(r.dvt || r.dev || '').slice(0, 30), '', 0, '']);
      const row2 = actFind_(s, sid);
      st = { row: row2 > 0 ? row2 : s.getLastRow(), t0: t, la: t, w: 0, role: '', tabs: [], ch: 0, what: '' };
    }
  }
  let dirty = !st.w;
  if (j.role && st.role !== j.role) { st.role = j.role; dirty = true; }
  const tab = ACT_TAB_(r);
  if (tab && st.tabs.indexOf(tab) < 0) { st.tabs.push(tab); dirty = true; }
  if (!r.away) st.la = t;
  if (change) {
    st.ch++; const line = Utilities.formatDate(now, tz, 'HH:mm') + ' ' + change;
    st.what = (st.what ? st.what + '\n' : '') + line; if (st.what.length > 45000) st.what = st.what.slice(-45000);
    dirty = true;
  }
  if (dirty || t - st.w > 120000) {
    s.getRange(st.row, 3).setValue(st.role);
    s.getRange(st.row, 6, 1, 1).setValue("'" + Utilities.formatDate(new Date(st.la), tz, 'HH:mm'));
    s.getRange(st.row, 7).setValue(Math.max(0, Math.round((st.la - st.t0) / 60000)));
    s.getRange(st.row, 9, 1, 3).setValues([[st.tabs.join(', '), st.ch, st.what]]);
    st.w = t;
  }
  c.put(key, JSON.stringify(st), 21600);
}
function actRead_(r) {
  const s = SS.getSheetByName('Activity log'); if (!s || s.getLastRow() < 2) return [];
  const n = s.getLastRow(), k = Math.min(n - 1, 30000);
  const v = s.getRange(n - k + 1, 1, k, AH_.length).getValues();
  const from = String(r.from || ''), to = String(r.to || '9999'), who = String(r.name || '');
  const out = [];
  for (let i = v.length - 1; i >= 0; i--) {
    const x = v[i], d = x[3] instanceof Date ? Utilities.formatDate(x[3], 'Asia/Dubai', 'yyyy-MM-dd') : String(x[3]);
    if (d < from || d > to || (who && String(x[1]) !== who) || !x[0]) continue;
    const hm = y => y instanceof Date ? Utilities.formatDate(y, 'Asia/Dubai', 'HH:mm') : String(y);
    out.push({ name: String(x[1]), role: String(x[2]), date: d, open: hm(x[4]), last: hm(x[5]), min: Number(x[6]) || 0, dev: String(x[7]), tabs: String(x[8]), ch: Number(x[9]) || 0, what: String(x[10]) });
    if (out.length >= 3000) break;
  }
  return out;
}
// ===== end Activity history =====
// ===== Read-only report key (same in all Vibes apps) =====
// rkReport_(r, P, dataFn): returns data only with a valid key; rkAdmin_(r, role, P): admin creates / turns off the key.
function rkReport_(r, P, dataFn) {
  const rk = P.getProperty('REPORTKEY');
  if (!rk || !r.key || hash_('report:' + String(r.key)) !== rk) { Utilities.sleep(800); return out_({ ok: false, err: 'key' }); }
  P.setProperty('REPORTLAST', Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
  return out_(Object.assign({ ok: true, at: Utilities.formatDate(new Date(), 'Asia/Dubai', "yyyy-MM-dd'T'HH:mm") }, dataFn()));
}
function rkAdmin_(r, role, P) {
  if (role !== 'admin') return out_({ ok: false, err: 'admin' });
  if (r.action === 'reportKeyInfo') return out_({ ok: true, on: !!P.getProperty('REPORTKEY'), at: P.getProperty('REPORTKEYAT') || '', last: P.getProperty('REPORTLAST') || '' });
  if (r.off) { P.deleteProperty('REPORTKEY'); return out_({ ok: true, off: true }); }
  const key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
  P.setProperty('REPORTKEY', hash_('report:' + key)); P.setProperty('REPORTKEYAT', Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
  return out_({ ok: true, key: key });
}
// ===== end report key =====
