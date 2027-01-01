/**
 * Matty – Toilet Diary · Google Sheet script (Apps Script) · Version 2.3 (01/01/2027)
 * Works with the existing tabs: Dashboard, Daily summary, Toilet Diary, Osmalax & handover, Level changes.
 *
 * NEW IN VERSION 2
 *  - 2.3: no "level" wording on the Dashboard (shows the toilet timer instead).
 *  - 2.2: counts start fresh from START_DATE (1 January 2027). Older rows are ignored.
 *  - 2.1: adds "Visit no. today" (which toilet visit of the day it was).
 *  - Toilet Diary gets new columns on the right: Wee, Poo (✅ Prompted / 🙋 Self-initiated / ⚠️ Accident),
 *    Accident type, Bristol stool type, Stool size, Stool notes, Where, Wearing, Supported by,
 *    Wet / soiled, Finished on toilet, Poo position OK. Existing columns and rows are not touched.
 *  - Daily summary gets prompted / self-initiated / accident counts for wee and poo, and underwear use.
 *  - New "Accidents by supporter & place" tab (shows how many happened with CDNI, family, school, etc.).
 *  - Accident rows are shaded red, self-initiated rows green.
 *  - "Today" is always Sydney time (resets at midnight AEST/AEDT).
 *
 * HOW TO UPDATE (the web app link stays the same, so phones keep working)
 *  1. Open the Sheet → Extensions → Apps Script.
 *  2. In the OLD code, find the team key (the text the phones use as "Team key") and copy it.
 *  3. Select all the old code, delete it, and paste this file in. Put the key in TEAM_KEY below.
 *  4. Save. Run setup() once (choose setup in the toolbar, click Run, allow access).
 *  5. Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy.
 */

const TEAM_KEY = 'PASTE-THE-EXISTING-TEAM-KEY-HERE';
const TZ = 'Australia/Sydney';
const START_DATE = '2027-01-01';   // counts, Daily summary and Accidents tab start from this date (yyyy-MM-dd)
const RENEE = '0422 457 363';
const TABS = { trip: 'Toilet Diary', daily: 'Osmalax & handover', level: 'Level changes',
               dash: 'Dashboard', summary: 'Daily summary', who: 'Accidents by supporter & place' };

// [field sent by the app, column header in the Sheet]
const HEADERS = {
  trip: [
    ['id','ID'],['date','Date'],['time','Time'],['shift','Shift'],['why','Why he sat'],['what','What happened'],
    ['reward','Reward'],['level','Level'],['initials','Initials'],['note','Notes'],['check','Check'],
    ['streak','Wees in a row (this level)'],['goal1','Goal 1: timer wees in a row'],['received','Received'],['device','Phone'],
    // new in version 2
    ['tripNo','Visit no. today'],['wee','Wee'],['poo','Poo'],['accidentType','Accident type'],['stoolType','Bristol stool type'],
    ['stoolSize','Stool size'],['stoolNotes','Stool notes'],['place','Where'],['wearing','Wearing'],
    ['supportBy','Supported by'],['wetSoiled','Wet / soiled'],['finishedOnToilet','Finished on toilet'],
    ['position','Poo position OK'],['ts','Timestamp (ms)']
  ],
  daily: [['id','ID'],['date','Date'],['time','Time'],['osmalax','Osmalax given?'],['drinks','Drinks today (L)'],
          ['level','Level'],['initials','Initials'],['note','Handover notes'],['received','Received'],['device','Phone']],
  level: [['id','ID'],['date','Date'],['time','Time'],['level','New level'],['initials','Initials'],['note','Note'],
          ['received','Received'],['device','Phone']]
};

/* ================= web app ================= */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    const saved = [];
    try {
      const seen = existingIds();
      (body.entries || []).forEach(r => {
        const kind = r.kind === 'daily' ? 'daily' : r.kind === 'level' ? 'level' : 'trip';
        if (!r.id) return;
        if (seen.has(r.id)) { saved.push(r.id); return; }          // already saved earlier
        appendRow(kind, r); saved.push(r.id); seen.add(r.id);
      });
      if (saved.length) refresh();
    } finally { lock.releaseLock(); }
    return out({ ok: true, saved: saved });
  } catch (err) { return out({ ok: false, error: String(err) }); }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'status') {
    if (p.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    return out(Object.assign({ ok: true }, status()));
  }
  return out({ ok: true, app: "Matty's Toilet Diary", version: 2 });
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ================= writing rows ================= */
function sheet(name) { const ss = SpreadsheetApp.getActive(); return ss.getSheetByName(name) || ss.insertSheet(name); }

function ensureHeaders(sh, defs) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const want = defs.map(d => d[1]);
  if (have.every(h => !h)) { sh.getRange(1, 1, 1, want.length).setValues([want]); }
  else {
    const missing = want.filter(h => have.indexOf(h) < 0);
    if (missing.length) {
      sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing])
        .setFontWeight('bold').setBackground('#8655C6').setFontColor('#FFFFFF').setWrap(true);
    }
  }
  sh.setFrozenRows(1);
}

function headerMap(sh) {
  const w = Math.max(sh.getLastColumn(), 1);
  const h = sh.getRange(1, 1, 1, w).getValues()[0].map(String);
  const m = {}; h.forEach((v, i) => { if (v && !(v in m)) m[v] = i; });
  return { width: h.length, map: m };
}

function appendRow(kind, r) {
  const sh = sheet(TABS[kind]); ensureHeaders(sh, HEADERS[kind]);
  const hm = headerMap(sh), row = new Array(hm.width).fill('');
  r.received = Utilities.formatDate(new Date(), TZ, 'MM/dd/yyyy HH:mm:ss');
  HEADERS[kind].forEach(([key, title]) => {
    if (title in hm.map && r[key] !== undefined && r[key] !== null) row[hm.map[title]] = r[key];
  });
  const n = sh.getLastRow() + 1;
  ['Date', 'Time'].forEach(h => { if (h in hm.map) sh.getRange(n, hm.map[h] + 1).setNumberFormat('@'); });  // keep date/time as text
  sh.getRange(n, 1, 1, hm.width).setValues([row]);
  if (kind === 'trip') {
    const st = status();
    if ('Wees in a row (this level)' in hm.map) sh.getRange(n, hm.map['Wees in a row (this level)'] + 1).setValue(st.streak);
    if ('Goal 1: timer wees in a row' in hm.map) sh.getRange(n, hm.map['Goal 1: timer wees in a row'] + 1).setValue(st.goal1);
    const both = String(r.wee || '') + String(r.poo || '') + String(r.what || '');
    if (/Accident|accident/.test(both)) sh.getRange(n, 1, 1, hm.width).setBackground('#FCE6E4');
    else if (/Self-initiated|asked/.test(String(r.wee || '') + String(r.poo || '') + String(r.why || ''))) sh.getRange(n, 1, 1, hm.width).setBackground('#E4F5E8');
  }
}

function existingIds() {
  const ids = new Set();
  ['trip', 'daily', 'level'].forEach(k => {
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

/* ================= reading entries (old and new rows) ================= */
function fmtDate(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d || ''); }
function fmtTime(t) { return t instanceof Date ? Utilities.formatDate(t, TZ, 'HH:mm') : String(t || ''); }
function tsOf(r) {
  const ms = +r['Timestamp (ms)']; if (ms) return ms;
  const d = fmtDate(r['Date']), t = fmtTime(r['Time']) || '00:00';
  try { return Utilities.parseDate(d + ' ' + t, TZ, 'yyyy-MM-dd HH:mm').getTime(); } catch (e) { return 0; }
}
function trip(r) {
  const why = String(r['Why he sat'] || ''), what = String(r['What happened'] || '');
  const acc = /accident/i.test(what), nothing = /Nothing/.test(what);
  const weeOK = /wee/i.test(what) && !acc, pooOK = /poo/i.test(what) && !acc;
  const asked = /asked|Self-initiated/i.test(why), wake = /wake/i.test(why), timer = /Timer|Prompted \(timer/i.test(why);
  // Wee / Poo outcome: use the new columns when present, otherwise work it out from older rows
  let wee = String(r['Wee'] || ''), poo = String(r['Poo'] || '');
  if (!wee && weeOK) wee = asked ? '🙋 Self-initiated' : '✅ Prompted';
  if (!poo && pooOK) poo = asked ? '🙋 Self-initiated' : '✅ Prompted';
  if (acc && !wee && !poo && !r['Accident type']) wee = '⚠️ Accident';            // old accident rows: type unknown
  return { ts: tsOf(r), date: fmtDate(r['Date']), level: +r['Level'] || 0, why, what, acc, nothing, weeOK, pooOK,
           asked, wake, timer, wee, poo, small: /Small/.test(what), big: /Big/.test(what),
           wearing: String(r['Wearing'] || ''), place: String(r['Where'] || ''), sup: String(r['Supported by'] || ''),
           check: String(r['Check'] || '') };
}

/* ================= status (same rules as the app) ================= */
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
  return { level, streak, goal1, lastWeeTs, lastRetryTs,
    tripsToday: t.length, accidentsToday: t.filter(x => x.acc).length, askedToday: t.filter(x => x.asked).length,
    askedAll: T.filter(x => x.asked && !x.nothing).length, poosAll: T.filter(x => x.pooOK).length,
    toCheck: T.filter(x => x.check && x.check !== '✓').length, all: T };
}

/* ================= Dashboard, Daily summary, Accidents tab ================= */
function refresh() {
  const st = status();
  // Dashboard (same layout as before): labels row 4, values row 5, notes row 6; labels row 8, values row 9, notes row 10;
  // move-up message row 12, Goal 1 bar row 13
  const d = sheet(TABS.dash);
  try {
    const mins = ({1: 90, 2: 100, 3: 120})[st.level] || 120;
    d.getRange('A4').setValue('⏰ TOILET TIMER'); d.getRange('A6').setValue('after his last wee'); d.getRange('C6').setValue('on the toilet');
    d.getRange('A5:H5').setValues([[mins + ' min', '', st.streak, '', st.goal1, '', st.accidentsToday, '']]);
    d.getRange('A9:H9').setValues([[st.tripsToday, '', st.askedAll, '', st.poosAll, '', st.toCheck, '']]);
    d.getRange('G6').setValue(st.accidentsToday > 5 ? '🚩 more than 5 — call Renee ' + RENEE : 'more than 5 = call Renee ' + RENEE);
    d.getRange('A12').setValue('');
    const g = Math.min(st.goal1, 10);
    d.getRange('A13').setValue('●'.repeat(g) + '○'.repeat(10 - g) + '   ' + g + ' / 10 timer wees in a row (Goal 1)');
  } catch (e) {}

  // Daily summary: every day from START_DATE to today (newest first), Sydney time
  const s = sheet(TABS.summary);
  const head = ['Date','Trips','💧 Wees in toilet','💩 Poos in toilet','❌ Nothing','⚠️ Small accidents','🚨 Big accidents','🙋 Matty asked','Success','Alert',
                '💧 Wee prompted','💧 Wee self-initiated','💧 Wee accidents','💩 Poo prompted','💩 Poo self-initiated','💩 Poo accidents','🩲 Times wearing his undies','🧷 Times in pull-up nappy'];
  const out = [head], now = new Date();
  for (let i = 0; i < 400; i++) {
    const day = new Date(now.getTime() - i * 864e5), key = Utilities.formatDate(day, TZ, 'yyyy-MM-dd');
    if (key < START_DATE) break;
    const t = st.all.filter(x => x.date === key);
    const c = f => t.filter(f).length;
    const weeIn = c(x => x.weeOK), weeAcc = c(x => /Accident/.test(x.wee)), acc = c(x => x.acc);
    out.push([Utilities.formatDate(day, TZ, 'EEE dd MMM yyyy'), t.length, weeIn, c(x => x.pooOK), c(x => x.nothing),
      c(x => x.small), c(x => x.big), c(x => x.asked && !x.nothing),
      (weeIn + weeAcc) ? Math.round(100 * weeIn / (weeIn + weeAcc)) + '% wees in toilet' : '',
      acc > 5 ? '🚩 ' + acc + ' accidents — call Renee' : '',
      c(x => /Prompted/.test(x.wee)), c(x => /Self-initiated/.test(x.wee)), weeAcc,
      c(x => /Prompted/.test(x.poo)), c(x => /Self-initiated/.test(x.poo)), c(x => /Accident/.test(x.poo)),
      c(x => /Underwear/i.test(x.wearing)), c(x => /Pull-up/i.test(x.wearing))]);
  }
  s.getRange(1, 1, Math.max(s.getMaxRows(), 31), Math.max(s.getMaxColumns(), head.length)).clearContent();
  s.getRange(1, 1, out.length, head.length).setValues(out);
  s.getRange(1, 1, 1, head.length).setFontWeight('bold').setWrap(true);
  s.setFrozenRows(1);

  // Accidents by supporter & place (all time)
  const w = sheet(TABS.who); w.clear();
  const accs = st.all.filter(x => x.acc);
  const tbl = [['Accidents by who was supporting Matty', 'Wee', 'Poo', 'Total']];
  ['Family (Maria/George)','Heidi','Kirk','CDNI staff','School staff','Other','Not recorded'].forEach(p => {
    const a = accs.filter(x => (x.sup || 'Not recorded') === p);
    tbl.push([p, a.filter(x => /Accident/.test(x.wee)).length, a.filter(x => /Accident/.test(x.poo)).length, a.length]);
  });
  tbl.push(['', '', '', '']); tbl.push(['Accidents by place', 'Wee', 'Poo', 'Total']);
  ['Home – Connells Point','Vincentia','In the car','School','CDNI house','Community','Other','Not recorded'].forEach(p => {
    const a = accs.filter(x => (x.place || 'Not recorded') === p);
    tbl.push([p, a.filter(x => /Accident/.test(x.wee)).length, a.filter(x => /Accident/.test(x.poo)).length, a.length]);
  });
  tbl.push(['', '', '', '']); tbl.push(['All entries', 'Prompted', 'Self-initiated', 'Accident']);
  tbl.push(['💧 Wee', st.all.filter(x => /Prompted/.test(x.wee)).length, st.all.filter(x => /Self-initiated/.test(x.wee)).length, st.all.filter(x => /Accident/.test(x.wee)).length]);
  tbl.push(['💩 Poo', st.all.filter(x => /Prompted/.test(x.poo)).length, st.all.filter(x => /Self-initiated/.test(x.poo)).length, st.all.filter(x => /Accident/.test(x.poo)).length]);
  w.getRange(1, 1, tbl.length, 4).setValues(tbl);
  [1, 10, 20].forEach(r => w.getRange(r, 1, 1, 4).setFontWeight('bold').setBackground('#8655C6').setFontColor('#FFFFFF'));
  w.setColumnWidth(1, 280);
  w.getRange(tbl.length + 2, 1).setValue('Counting from ' + START_DATE.split('-').reverse().join('/') + '. Updated ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') + ' (Sydney time).');
}

/* ================= run once after pasting ================= */
function setup() {
  ensureHeaders(sheet(TABS.trip), HEADERS.trip);
  ensureHeaders(sheet(TABS.daily), HEADERS.daily);
  ensureHeaders(sheet(TABS.level), HEADERS.level);
  refresh();
  // refresh the Dashboard and Daily summary just after midnight Sydney time, so "today" starts at 0
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'refresh').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refresh').timeBased().atHour(0).nearMinute(5).everyDays(1).inTimezone(TZ).create();
}
