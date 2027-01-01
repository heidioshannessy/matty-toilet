/**
 * Matty – Toilet Diary · Google Sheet receiver (Apps Script) · Version 3 (01/01/2027)
 *
 * This only receives entries from the app and saves them.
 *  - Any new detail the app sends later gets its own column automatically (no more code changes).
 *  - The Dashboard, Daily summary and "Accidents by supporter & place" tabs are live formulas in the
 *    Sheet itself, so they update the moment an entry arrives.
 *  - Accident rows are shaded red, self-initiated rows green. "Today" is Sydney time.
 *
 * After pasting: choose setup → ▶ Run, then Deploy → Manage deployments → Edit → New version → Deploy.
 */

const TEAM_KEY = 'PASTE-THE-EXISTING-TEAM-KEY-HERE';
const TZ = 'Australia/Sydney';
const START_DATE = '2027-01-01';
const TABS = { trip: 'Toilet Diary', daily: 'Osmalax & handover', level: 'Level changes' };

const TITLES = {
  trip: { id:'ID', date:'Date', time:'Time', shift:'Shift', why:'Why he sat', what:'What happened', reward:'Reward',
          level:'Level', initials:'Initials', note:'Notes', check:'Check', streak:'Wees in a row (this level)',
          goal1:'Goal 1: timer wees in a row', received:'Received', device:'Phone', wee:'Wee', poo:'Poo',
          accidentType:'Accident type', stoolType:'Bristol stool type', stoolSize:'Stool size', stoolNotes:'Stool notes',
          place:'Where', wearing:'Wearing', supportBy:'Supported by', wetSoiled:'Wet / soiled',
          finishedOnToilet:'Finished on toilet', position:'Poo position OK', ts:'Timestamp (ms)', tripNo:'Visit no. today' },
  daily: { id:'ID', date:'Date', time:'Time', osmalax:'Osmalax given?', drinks:'Drinks today (L)', level:'Level',
           initials:'Initials', note:'Handover notes', received:'Received', device:'Phone' },
  level: { id:'ID', date:'Date', time:'Time', level:'New level', initials:'Initials', note:'Note', received:'Received', device:'Phone' }
};

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    const saved = [];
    try {
      const seen = existingIds();
      (body.entries || []).forEach(r => {
        if (!r || !r.id) return;
        if (seen.has(String(r.id))) { saved.push(r.id); return; }
        const kind = r.kind === 'daily' ? 'daily' : r.kind === 'level' ? 'level' : 'trip';
        appendRow(kind, r); saved.push(r.id); seen.add(String(r.id));
      });
    } finally { lock.releaseLock(); }
    return out({ ok: true, saved: saved });
  } catch (err) { return out({ ok: false, error: String(err) }); }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'status') {
    if (p.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    const st = status(); delete st.all;
    return out(Object.assign({ ok: true }, st));
  }
  return out({ ok: true, app: "Matty's Toilet Diary", version: 3 });
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sheet(name) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(name) || ss.insertSheet(name); }

function headerMap(sh) {
  const w = Math.max(sh.getLastColumn(), 1);
  const h = sh.getRange(1, 1, 1, w).getValues()[0].map(String);
  const m = {}; h.forEach((v, i) => { if (v && !(v in m)) m[v] = i; });
  return { width: h.length, map: m, blank: h.every(x => !x) };
}

function ensureColumns(sh, titles) {
  let hm = headerMap(sh);
  const missing = titles.filter(t => !(t in hm.map));
  if (!missing.length) return hm;
  const start = hm.blank ? 1 : hm.width + 1, need = start + missing.length - 1;
  if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  sh.getRange(1, start, 1, missing.length).setValues([missing])
    .setFontWeight('bold').setBackground('#8655C6').setFontColor('#FFFFFF').setWrap(true);
  sh.setFrozenRows(1);
  return headerMap(sh);
}

function appendRow(kind, r) {
  const sh = sheet(TABS[kind]);
  r.received = Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm:ss');
  if (kind === 'trip') { r.streak = ''; r.goal1 = ''; }
  const keys = Object.keys(r).filter(k => k !== 'kind' && k !== 'key');
  const title = k => (TITLES[kind] && TITLES[kind][k]) || k;
  const hm = ensureColumns(sh, keys.map(title));
  const row = new Array(hm.width).fill('');
  keys.forEach(k => { const v = r[k]; row[hm.map[title(k)]] = Array.isArray(v) ? v.join(', ') : (v == null ? '' : v); });
  const n = Math.max(sh.getLastRow(), 1) + 1;
  ['Date', 'Time'].forEach(h => { if (h in hm.map) sh.getRange(n, hm.map[h] + 1).setNumberFormat('@'); });
  sh.getRange(n, 1, 1, hm.width).setValues([row]);
  if (kind === 'trip') {
    const st = status();
    if ('Wees in a row (this level)' in hm.map) sh.getRange(n, hm.map['Wees in a row (this level)'] + 1).setValue(st.streak);
    if ('Goal 1: timer wees in a row' in hm.map) sh.getRange(n, hm.map['Goal 1: timer wees in a row'] + 1).setValue(st.goal1);
    const txt = [r.wee, r.poo, r.what, r.why].join(' ');
    if (/accident/i.test(txt)) sh.getRange(n, 1, 1, hm.width).setBackground('#FCE6E4');
    else if (/Self-initiated|asked/i.test(txt)) sh.getRange(n, 1, 1, hm.width).setBackground('#E4F5E8');
  }
}

function existingIds() {
  const ids = new Set();
  Object.keys(TABS).forEach(k => {
    const sh = SpreadsheetApp.getActive().getSheetByName(TABS[k]);
    if (!sh || sh.getLastRow() < 2) return;
    const c = headerMap(sh).map['ID']; if (c === undefined) return;
    sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).getValues().forEach(v => { if (v[0]) ids.add(String(v[0])); });
  });
  return ids;
}

function rows(kind) {
  const sh = SpreadsheetApp.getActive().getSheetByName(TABS[kind]);
  if (!sh || sh.getLastRow() < 2) return [];
  const hm = headerMap(sh);
  return sh.getRange(2, 1, sh.getLastRow() - 1, hm.width).getValues().map(v => {
    const o = {}; Object.keys(hm.map).forEach(h => o[h] = v[hm.map[h]]); return o;
  });
}

function fmtDate(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d || ''); }
function fmtTime(t) { return t instanceof Date ? Utilities.formatDate(t, TZ, 'HH:mm') : String(t || ''); }
function tsOf(r) {
  const ms = +r['Timestamp (ms)']; if (ms) return ms;
  try { return Utilities.parseDate(fmtDate(r['Date']) + ' ' + (fmtTime(r['Time']) || '00:00'), TZ, 'yyyy-MM-dd HH:mm').getTime(); } catch (e) { return 0; }
}
function trip(r) {
  const why = String(r['Why he sat'] || ''), what = String(r['What happened'] || '');
  const acc = /accident/i.test(what), nothing = /Nothing/.test(what);
  return { ts: tsOf(r), date: fmtDate(r['Date']), level: +r['Level'] || 0, acc, nothing,
           weeOK: /wee/i.test(what) && !acc, pooOK: /poo/i.test(what) && !acc,
           asked: /asked|Self-initiated/i.test(why), wake: /wake/i.test(why), timer: /Timer|Prompted \(timer/i.test(why) };
}
function status() {
  const T = rows('trip').map(trip).filter(x => x.date >= START_DATE);
  const startTs = Utilities.parseDate(START_DATE + ' 00:00', TZ, 'yyyy-MM-dd HH:mm').getTime();
  const L = rows('level').map(r => ({ lvl: true, ts: tsOf(r), level: +r['New level'] || 0 })).filter(x => x.ts >= startTs);
  const all = T.concat(L).sort((a, b) => a.ts - b.ts);
  let level = 1, streak = 0, goal1 = 0, prevL = null, lastWeeTs = null, lastRetryTs = null;
  all.forEach(x => {
    if (x.lvl) { level = x.level || level; streak = 0; prevL = level; return; }
    const lv = x.level || level, chg = prevL != null && lv !== prevL;
    if (x.weeOK) streak = chg ? 1 : streak + 1; else if (x.acc || (x.nothing && !x.wake) || chg) streak = 0;
    if (x.timer && x.weeOK) goal1++; else if (x.acc || (x.timer && x.nothing)) goal1 = 0;
    if (x.weeOK || x.acc) lastWeeTs = x.ts; if (x.nothing && !x.wake) lastRetryTs = x.ts;
    prevL = lv; level = lv;
  });
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), t = T.filter(x => x.date === today);
  return { level, streak, goal1, lastWeeTs, lastRetryTs, tripsToday: t.length,
           accidentsToday: t.filter(x => x.acc).length, askedToday: t.filter(x => x.asked).length, all: T };
}

function setup() {
  SpreadsheetApp.getActive().setSpreadsheetTimeZone(TZ);
  Object.keys(TABS).forEach(k => ensureColumns(sheet(TABS[k]), Object.values(TITLES[k])));
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'refresh').forEach(t => ScriptApp.deleteTrigger(t));
}
