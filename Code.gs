/**
 * Plant Route Navigator — live service (Google Apps Script, bound to a Google Sheet)
 *
 * What it does
 *  - Keeps the published map (all plants) in a JSON file in your Google Drive, so every phone gets the admin's latest map.
 *  - Keeps temporary road restrictions (blockages) reported by departments in the "Restrictions" sheet.
 *    Each row is an audit record: who, which department, why, from/until, and who removed it.
 *  - Keeps department names and their PINs (stored only as SHA-256 hashes) in the "Departments" sheet.
 *  - Logs anonymous route usage in the "Usage" sheet (plant, from, to, vehicle, language — no names or phone data).
 *  - Collects visitors' "Report a problem on a road" messages in the "Feedback" sheet.
 *  - Records safety induction completions and skips in the "Induction" sheet (name and vehicle number only if the visitor gives them).
 *  - Emergency declaration: the admin or a department declares an emergency / mock drill; every open app shows a
 *    mandatory alert. Visitors' "moving" / "safe at assembly point" replies form the roll call in the "Emergency log" sheet.
 *
 * Setup (once)
 *  1. Create a new Google Sheet, e.g. "Plant Route Navigator – Live".
 *  2. Extensions → Apps Script. Delete the sample code, paste this whole file, Save.
 *  3. Deploy → New deployment → type "Web app".
 *       Execute as: Me      Who has access: Anyone
 *     Deploy, allow the permissions, and copy the Web app URL (ends with /exec).
 *  4. In the app: Admin → "🚧 Live & departments" → paste the URL → Connect.
 *     The first time, the app asks you to set the live admin PIN.
 *  After changing this code later: Deploy → Manage deployments → Edit → Version: New version → Deploy
 *  (the URL stays the same).
 */

const PROPS = PropertiesService.getScriptProperties();
const R_HEAD = ['ID','Plant','Department','Reported by','Type','Reason','Road','Point','From','Until','Created','Status','Removed by','Removed at'];
const D_HEAD = ['Department','PIN hash','Added'];
const U_HEAD = ['Time','Plant','Event','From','To','Mode','Vehicle','GPS','Language','Distance m'];
const F_HEAD = ['ID','Time','Plant','Category','Note','Point','Name','Phone','Status','Closed by','Closed at'];
const I_HEAD = ['Time','Plant','Result','Name','Vehicle number','Language'];
const E_HEAD = ['Time','Emergency ID','Plant','Status','Name','Place / assembly point','Device'];
const CACHE = CacheService.getScriptCache();
function emg_() { try { return JSON.parse(PROPS.getProperty('EMG') || 'null'); } catch (e) { return null; } }
const isCtl_ = b => isAdmin_(b) || (!!b.dept && isDept_(b));

function sha_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold'); }
  return sh;
}
function mapFile_() {
  const id = PROPS.getProperty('MAP_FILE');
  if (id) { try { return DriveApp.getFileById(id); } catch (e) {} }
  const f = DriveApp.createFile('plant_route_map.json', '{}', MimeType.PLAIN_TEXT);
  PROPS.setProperty('MAP_FILE', f.getId());
  return f;
}
function depts_() {
  return sheet_('Departments', D_HEAD).getDataRange().getValues().slice(1)
    .filter(r => r[0]).map(r => ({ name: String(r[0]), hash: String(r[1]) }));
}
function active_() {
  const now = Date.now();
  return sheet_('Restrictions', R_HEAD).getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[11] === 'Active' && new Date(r[9]).getTime() > now)
    .map(r => ({ id: String(r[0]), plant: String(r[1]), dept: String(r[2]), by: String(r[3]), kind: String(r[4]), reason: String(r[5]),
                 road: String(r[6]), pt: JSON.parse(r[7] || 'null'), from: new Date(r[8]).getTime(), until: new Date(r[9]).getTime() }));
}
const isAdmin_ = b => { const h = PROPS.getProperty('ADMIN'); return !!h && sha_('prn-admin:' + b.pin) === h; };
const isDept_ = b => depts_().some(d => d.name === b.dept && d.hash === sha_('prn-dept:' + b.dept + ':' + b.pin));

function doGet(e) {
  const a = (e && e.parameter && e.parameter.a) || 'state';
  const ver = Number(PROPS.getProperty('MAP_VER') || 0);
  if (a === 'map') {
    let db = null; try { db = JSON.parse(mapFile_().getBlob().getDataAsString() || 'null'); } catch (x) {}
    return out_({ ok: true, ver, db });
  }
  const hit = CACHE.get('state'); if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const st = JSON.stringify({ ok: true, ver, restr: active_(), depts: depts_().map(d => d.name), setup: !PROPS.getProperty('ADMIN'), emg: emg_(), now: Date.now() });
  CACHE.put('state', st, 5); return ContentService.createTextOutput(st).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'Bad request' }); }
  const cut = (v, n) => String(v == null ? '' : v).slice(0, n);
  if (b.a === 'ev') {   // anonymous usage event — no lock needed
    if (!/^(start|arrive)$/.test(b.ev)) return out_({ ok: false });
    sheet_('Usage', U_HEAD).appendRow([new Date(), cut(b.plant, 12), b.ev, cut(b.from, 60), cut(b.to, 60), cut(b.mode, 8), cut(b.veh, 8), b.gps ? 'GPS' : 'Demo', cut(b.lang, 4), Number(b.dist) || '']);
    return out_({ ok: true });
  }
  if (b.a === 'safe') {  // visitor roll-call reply during an emergency
    const e = emg_(); if (!e || !e.active) return out_({ ok: false, err: 'No active emergency' });
    sheet_('Emergency log', E_HEAD).appendRow([new Date(), e.id, cut(b.plant, 12), b.status === 'safe' ? 'Safe' : 'Moving', cut(b.name, 40), cut(b.place, 60), cut(b.dev, 16)]);
    return out_({ ok: true });
  }
  if (b.a === 'ind') {  // safety induction completed or skipped
    sheet_('Induction', I_HEAD).appendRow([new Date(), cut(b.plant, 12), b.skipped ? 'Skipped' : 'Completed', cut(b.name, 40), cut(b.veh, 15).toUpperCase(), cut(b.lang, 4)]);
    return out_({ ok: true });
  }
  if (b.a === 'fb') {   // visitor problem report — no PIN needed
    if (!b.cat || !Array.isArray(b.pt)) return out_({ ok: false, err: 'Missing details' });
    sheet_('Feedback', F_HEAD).appendRow(['F' + Date.now().toString(36), new Date(), cut(b.plant, 12), cut(b.cat, 40), cut(b.note, 300), JSON.stringify(b.pt.slice(0, 2).map(Number)), cut(b.name, 40), cut(b.phone, 20), 'Open', '', '']);
    return out_({ ok: true });
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    switch (b.a) {
      case 'setup':
        if (PROPS.getProperty('ADMIN')) return out_({ ok: false, err: 'The live admin PIN is already set' });
        if (!/^\d{4,8}$/.test(String(b.pin || ''))) return out_({ ok: false, err: 'Use 4 to 8 digits' });
        PROPS.setProperty('ADMIN', sha_('prn-admin:' + b.pin)); return out_({ ok: true });
      case 'check':
        return out_({ ok: isAdmin_(b) });
      case 'chpin':
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        if (!/^\d{4,8}$/.test(String(b.newpin || ''))) return out_({ ok: false, err: 'Use 4 to 8 digits' });
        PROPS.setProperty('ADMIN', sha_('prn-admin:' + b.newpin)); return out_({ ok: true });
      case 'publish': {
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        mapFile_().setContent(JSON.stringify(b.db));
        const v = Date.now(); PROPS.setProperty('MAP_VER', String(v)); return out_({ ok: true, ver: v });
      }
      case 'adddept': {
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        const name = String(b.dept || '').trim();
        if (!name || !/^\d{4,8}$/.test(String(b.deptpin || ''))) return out_({ ok: false, err: 'Give a department name and a 4–8 digit PIN' });
        const sh = sheet_('Departments', D_HEAD), rows = sh.getDataRange().getValues();
        const hash = sha_('prn-dept:' + name + ':' + b.deptpin);
        for (let i = 1; i < rows.length; i++) if (rows[i][0] === name) { sh.getRange(i + 1, 2).setValue(hash); return out_({ ok: true, updated: true }); }
        sh.appendRow([name, hash, new Date()]); return out_({ ok: true });
      }
      case 'deldept': {
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        const sh = sheet_('Departments', D_HEAD), rows = sh.getDataRange().getValues();
        for (let i = rows.length - 1; i >= 1; i--) if (rows[i][0] === b.dept) sh.deleteRow(i + 1);
        return out_({ ok: true });
      }
      case 'addR': {
        const admin = isAdmin_(b);
        if (!admin && !isDept_(b)) return out_({ ok: false, err: 'Wrong department PIN' });
        const until = Number(b.until), from = Number(b.from) || Date.now();
        if (!(until > Date.now())) return out_({ ok: false, err: 'The end time must be in the future' });
        const id = 'R' + Date.now().toString(36);
        sheet_('Restrictions', R_HEAD).appendRow([id, String(b.plant), admin && !b.dept ? 'Admin' : String(b.dept), String(b.by || ''), String(b.kind),
          String(b.reason || '').slice(0, 200), String(b.road || ''), JSON.stringify(b.pt || null), new Date(from), new Date(until), new Date(), 'Active', '', '']);
        return out_({ ok: true, id });
      }
      case 'report': {
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        const since = Date.now() - (Number(b.days) || 30) * 864e5, tz = Session.getScriptTimeZone();
        const add = (o, k) => { if (k) o[k] = (o[k] || 0) + 1; };
        const r = { ok: true, starts: 0, arrivals: 0, gps: 0, byDay: {}, byDest: {}, byPlant: {}, byVeh: {}, byLang: {}, fb: [] };
        sheet_('Usage', U_HEAD).getDataRange().getValues().slice(1).forEach(x => {
          const t = new Date(x[0]).getTime(); if (!(t >= since)) return;
          if (x[2] === 'arrive') { r.arrivals++; return; }
          if (x[2] !== 'start') return;
          r.starts++; if (x[7] === 'GPS') r.gps++;
          add(r.byDay, Utilities.formatDate(new Date(t), tz, 'dd MMM')); add(r.byDest, x[4]); add(r.byPlant, x[1]); add(r.byVeh, x[6]); add(r.byLang, x[8]);
        });
        r.ind = { done: 0, skipped: 0 };
        sheet_('Induction', I_HEAD).getDataRange().getValues().slice(1).forEach(x => { if (new Date(x[0]).getTime() >= since) x[2] === 'Skipped' ? r.ind.skipped++ : r.ind.done++; });
        r.fb = sheet_('Feedback', F_HEAD).getDataRange().getValues().slice(1).filter(x => x[0])
          .map(x => ({ id: String(x[0]), time: new Date(x[1]).getTime(), plant: String(x[2]), cat: String(x[3]), note: String(x[4]), pt: JSON.parse(x[5] || 'null'), name: String(x[6]), phone: String(x[7]), status: String(x[8]) }))
          .filter(f => f.status === 'Open' || f.time >= since).sort((a, c) => (a.status === 'Open' ? 0 : 1) - (c.status === 'Open' ? 0 : 1) || c.time - a.time).slice(0, 60);
        return out_(r);
      }
      case 'fbclose': {
        if (!isAdmin_(b)) return out_({ ok: false, err: 'Wrong admin PIN' });
        const sh = sheet_('Feedback', F_HEAD), rows = sh.getDataRange().getValues();
        for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === b.id) { sh.getRange(i + 1, 9, 1, 3).setValues([['Closed', 'Admin', new Date()]]); return out_({ ok: true }); }
        return out_({ ok: false, err: 'Not found' });
      }
      case 'emg': {
        if (!isCtl_(b)) return out_({ ok: false, err: 'Wrong PIN' });
        const e = { id: 'E' + Date.now().toString(36), active: true, type: cut(b.type, 12), plants: b.plants === 'all' ? 'all' : (b.plants || []).map(x => cut(x, 12)),
          msg: cut(b.msg, 160), zone: b.zone || null, ap: (b.ap || []).map(x => cut(x, 40)), by: isAdmin_(b) && !b.dept ? 'Admin' : cut(b.dept, 30) + (b.by ? ' · ' + cut(b.by, 40) : ''), at: Date.now(), upd: [] };
        PROPS.setProperty('EMG', JSON.stringify(e)); CACHE.remove('state');
        sheet_('Emergency log', E_HEAD).appendRow([new Date(), e.id, e.plants === 'all' ? 'ALL' : e.plants.join(','), 'DECLARED: ' + e.type, e.by, e.msg, '']);
        return out_({ ok: true, id: e.id });
      }
      case 'emgupd': {
        if (!isCtl_(b)) return out_({ ok: false, err: 'Wrong PIN' });
        const e = emg_(); if (!e || !e.active) return out_({ ok: false, err: 'No active emergency' });
        e.upd.push({ t: Date.now(), m: cut(b.msg, 160) }); PROPS.setProperty('EMG', JSON.stringify(e)); CACHE.remove('state');
        sheet_('Emergency log', E_HEAD).appendRow([new Date(), e.id, '', 'UPDATE', cut(b.by || b.dept || 'Admin', 40), cut(b.msg, 160), '']);
        return out_({ ok: true });
      }
      case 'emgend': {
        if (!isCtl_(b)) return out_({ ok: false, err: 'Wrong PIN' });
        const e = emg_(); if (!e || !e.active) return out_({ ok: false, err: 'No active emergency' });
        e.active = false; e.endAt = Date.now(); PROPS.setProperty('EMG', JSON.stringify(e)); CACHE.remove('state');
        sheet_('Emergency log', E_HEAD).appendRow([new Date(), e.id, '', 'ALL CLEAR', cut(b.by || b.dept || 'Admin', 40), '', '']);
        return out_({ ok: true });
      }
      case 'emgroll': {
        if (!isCtl_(b)) return out_({ ok: false, err: 'Wrong PIN' });
        const e = emg_(); if (!e) return out_({ ok: true, list: [] });
        const last = {};
        sheet_('Emergency log', E_HEAD).getDataRange().getValues().slice(1).forEach(x => {
          if (x[1] !== e.id || !/^(Safe|Moving)$/.test(x[3])) return;
          const k = x[6] || x[4]; const t = new Date(x[0]).getTime();
          if (!last[k] || last[k].time <= t) last[k] = { time: t, plant: String(x[2]), status: String(x[3]), name: String(x[4]), place: String(x[5]) };
        });
        return out_({ ok: true, list: Object.values(last).sort((a, c) => (a.status === 'Safe' ? 1 : 0) - (c.status === 'Safe' ? 1 : 0) || c.time - a.time) });
      }
      case 'delR': {
        const sh = sheet_('Restrictions', R_HEAD), rows = sh.getDataRange().getValues(), admin = isAdmin_(b);
        for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === b.id) {
          if (!admin && !(rows[i][2] === b.dept && isDept_(b))) return out_({ ok: false, err: 'Only the same department or the admin can remove this' });
          sh.getRange(i + 1, 12, 1, 3).setValues([['Removed', String(b.by || (admin ? 'Admin' : b.dept)), new Date()]]);
          return out_({ ok: true });
        }
        return out_({ ok: false, err: 'Restriction not found' });
      }
    }
    return out_({ ok: false, err: 'Unknown action' });
  } finally { CACHE.remove('state'); lock.releaseLock(); }
}
