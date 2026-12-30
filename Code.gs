// Vibes Team Schedule 2027 - data service (Google Apps Script)
// Owner: Samir Haidar (Samir@vibes.ae). Stores the app's data in this spreadsheet.
// PINs are kept only as hashes in Script Properties. Version 3: staff list + temporary staff PIN.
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
function readCfg_() {
  const v = sheet_('Settings', ['Name', 'Value (do not edit)']).getDataRange().getValues(); const c = {};
  for (let i = 1; i < v.length; i++) { try { c[v[i][0]] = JSON.parse(v[i][1]); } catch (e) {} }
  return { open: c.open || {}, hol: c.hol || null, staff: Array.isArray(c.staff) && c.staff.length ? c.staff : SEED };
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
  const team = P.getProperty('TEAM'), admin = P.getProperty('ADMIN'), hr = P.getProperty('HR'), tmp = P.getProperty('TMP');
  if (r.action === 'status') return out_({ ok: true, setup: !team || !admin });
  if (r.action === 'report') return rkReport_(r, P, () => ({ cfg: readCfg_(), days: readDays_() }));
  if (r.action === 'setup') {
    if (team && admin) return out_({ ok: false, err: 'done' });
    if (!r.team || !r.admin || String(r.team).length < 4 || String(r.admin).length < 4 || r.team === r.admin) return out_({ ok: false, err: 'pin' });
    P.setProperty('TEAM', hash_(r.team)); P.setProperty('ADMIN', hash_(r.admin)); setupSheets();
    return out_({ ok: true, role: 'admin' });
  }
  const h = hash_(r.pin || '');
  const role = (admin && h === admin) ? 'admin' : (team && h === team) ? 'team' : (hr && h === hr) ? 'hr' : (tmp && h === tmp) ? 'temp' : null;
  if (!role) { Utilities.sleep(800); return out_({ ok: false, err: 'pin' }); }
  let me = null;
  if (role === 'temp') {
    const cfg = readCfg_(); const temps = cfg.staff.filter(x => x.type === 'Temporary' && current_(x));
    if (r.action === 'login' || (r.action === 'load' && !r.by)) return out_({ ok: true, role, needName: true, temps: temps.map(x => x.name) });
    me = temps.find(x => x.name === String(r.by || ''));
    if (!me) return out_({ ok: false, err: 'noaccess' });
    if (r.action === 'load' || r.action === 'ping') seen_(r, role, P);
    if (r.action === 'ping') return out_({ ok: true });
    if (r.action === 'load') {
      const ids = cfg.staff.filter(x => x.div === me.div).map(x => x.id); const all = readDays_(); const days = {};
      Object.keys(all).forEach(k => { if (ids.indexOf(k.split('-')[0]) >= 0) days[k] = all[k]; });
      const open = {}; ids.forEach(i => { if (i in cfg.open) open[i] = cfg.open[i]; });
      return out_({ ok: true, role, me: me.id, div: me.div, days, cfg: { open, hol: cfg.hol, staff: cfg.staff.filter(x => x.div === me.div) } });
    }
    if (r.action !== 'saveDay') return out_({ ok: false, err: 'admin' });
  }
  if (r.action === 'login') return out_({ ok: true, role });
  if (r.action === 'load' || r.action === 'ping') seen_(r, role, P);
  const pres = role === 'admin' && (r.action === 'load' || r.action === 'ping') ? { pres: online_(P) } : {};
  if (r.action === 'ping') return out_(Object.assign({ ok: true }, pres));
  if (r.action === 'load') return out_(Object.assign({ ok: true, role, days: readDays_(), cfg: readCfg_() }, pres));
  if (r.action === 'reportKey' || r.action === 'reportKeyInfo') return rkAdmin_(r, role, P);
  if (role === 'hr') return out_({ ok: false, err: 'readonly' });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (r.action === 'saveDay') {
      const key = String(r.key), dd = String(r.dd);
      if (!/^[a-z]+-\d{2}$/.test(key) || !/^\d{2}$/.test(dd)) return out_({ ok: false, err: 'bad' });
      if (me && key.split('-')[0] !== me.id) return out_({ ok: false, err: 'own' });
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
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      if (r.open) writeCfg_('open', r.open);
      if (r.hol) writeCfg_('hol', r.hol);
      return out_({ ok: true });
    }
    if (r.action === 'saveStaff') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const list = cleanStaff_(r.staff); if (!list.length) return out_({ ok: false, err: 'bad' });
      writeCfg_('staff', list);
      sheet_('Change log', LH).appendRow([new Date(), r.by || '', 'Staff list', '', '', '', '', String(r.what || 'Staff list updated').slice(0, 500)]);
      return out_({ ok: true, staff: list });
    }
    if (r.action === 'changePins') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const nw = { TEAM: r.team, ADMIN: r.admin, HR: r.hr, TMP: r.temp }; const cur = { TEAM: team, ADMIN: admin, HR: hr, TMP: tmp };
      for (const k in nw) { if (nw[k]) { if (String(nw[k]).length < 4) return out_({ ok: false, err: 'pin' }); cur[k] = hash_(nw[k]); } }
      const vals = Object.values(cur).filter(Boolean); if (new Set(vals).size !== vals.length) return out_({ ok: false, err: 'same' });
      for (const k in cur) if (cur[k]) P.setProperty(k, cur[k]);
      return out_({ ok: true });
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

const ACT_SKIP_ = ['status', 'setup', 'login', 'report'];
const ACT_READ_ = ['load', 'ping', 'reportKeyInfo'];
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
  if (r.action === 'changePins') return 'Changed PINs';
  if (r.action === 'import') return 'Imported schedule data';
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
