/**
 * Matty's Toilet Diary — Google Sheet receiver (Apps Script)
 * Version 2 (30/12/2026): adds Wee / Poo columns (Prompted, Self-initiated, Accident),
 * accident type, Bristol stool type, size, place, what he was wearing, who was supporting him,
 * and what got wet or soiled.
 *
 * HOW TO UPDATE (keeps the same web app link, so phones keep working):
 *  1. Open the Google Sheet → Extensions → Apps Script.
 *  2. Replace everything in Code.gs with this file. Check TEAM_KEY and the tab names below.
 *  3. Save → Deploy → Manage deployments → ✏️ Edit → Version: "New version" → Deploy.
 *  4. Run setup() once from the editor to add the new columns and the Summary tab.
 *
 * Columns are matched by their header name, so existing columns and data are kept and the
 * new columns are added on the right of each tab.
 */

const TEAM_KEY = 'PUT-THE-SAME-TEAM-KEY-AS-BEFORE-HERE';
const TZ = 'Australia/Sydney';
const TABS = { trip: 'Toilet log', daily: 'Daily check', level: 'Level changes' };

const HEADERS = {
  trip: [
    ['id','Entry ID'],['date','Date'],['time','Time'],['shift','Shift'],
    ['why','How it started'],['what','Result'],
    ['wee','Wee'],['poo','Poo'],['accidentType','Accident type'],
    ['stoolType','Bristol stool type'],['stoolSize','Stool size'],['stoolNotes','Stool notes'],
    ['place','Where'],['wearing','Wearing'],['supportBy','Supported by'],['wetSoiled','Wet / soiled'],
    ['finishedOnToilet','Finished on toilet'],['position','Poo position OK'],
    ['reward','Reward'],['level','Level'],['check','Plan check'],
    ['initials','Recorded by'],['note','Note'],['device','Phone'],['ts','Timestamp (ms)'],['received','Received']
  ],
  daily: [['id','Entry ID'],['date','Date'],['time','Time'],['osmalax','Osmalax given'],['drinks','Drinks (L)'],
          ['level','Level'],['initials','Recorded by'],['note','Note'],['device','Phone'],['received','Received']],
  level: [['id','Entry ID'],['date','Date'],['time','Time'],['level','New level'],['initials','Recorded by'],
          ['note','Note'],['device','Phone'],['received','Received']]
};

/* ---------------- web app ---------------- */
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    const saved = [];
    try {
      const seen = existingIds();
      (body.entries || []).forEach(r => {
        const kind = r.kind === 'daily' ? 'daily' : r.kind === 'level' ? 'level' : 'trip';
        if (!r.id || seen.has(r.id)) { if (r.id) saved.push(r.id); return; }  // already in the Sheet
        appendRow(kind, r); saved.push(r.id); seen.add(r.id);
      });
    } finally { lock.releaseLock(); }
    return out({ ok: true, saved: saved });
  } catch (err) { return out({ ok: false, error: String(err) }); }
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'status') {
    if (p.key !== TEAM_KEY) return out({ ok: false, error: 'Wrong team key' });
    return out(Object.assign({ ok: true }, status()));
  }
  return out({ ok: true, app: "Matty's Toilet Diary", version: 2 });
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------------- sheet helpers ---------------- */
function tab(kind) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(TABS[kind]);
  if (!sh) sh = ss.insertSheet(TABS[kind]);
  ensureHeaders(sh, HEADERS[kind]);
  return sh;
}

// add any missing header on the right; never moves or deletes existing columns
function ensureHeaders(sh, defs) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const empty = have.every(h => !h);
  const want = defs.map(d => d[1]);
  const missing = want.filter(h => have.indexOf(h) < 0);
  if (empty) {
    sh.getRange(1, 1, 1, want.length).setValues([want]);
  } else if (missing.length) {
    sh.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]);
  }
  const hdr = sh.getRange(1, 1, 1, sh.getLastColumn());
  hdr.setFontWeight('bold').setBackground('#8655C6').setFontColor('#FFFFFF').setWrap(true);
  sh.setFrozenRows(1);
}

function headerMap(sh) {
  const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const m = {}; h.forEach((v, i) => { if (v) m[v] = i; });
  return { width: h.length, map: m };
}

function appendRow(kind, r) {
  const sh = tab(kind), hm = headerMap(sh);
  const row = new Array(hm.width).fill('');
  r.received = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  HEADERS[kind].forEach(([key, title]) => {
    if (title in hm.map && r[key] !== undefined && r[key] !== null) row[hm.map[title]] = r[key];
  });
  sh.appendRow(row);
  colourRow(sh, sh.getLastRow(), hm, kind);
}

function colourRow(sh, rowNum, hm, kind) {
  if (kind !== 'trip') return;
  const vals = sh.getRange(rowNum, 1, 1, hm.width).getValues()[0];
  const wee = String(vals[hm.map['Wee']] || ''), poo = String(vals[hm.map['Poo']] || '');
  let bg = null;
  if (/Accident/.test(wee + poo)) bg = '#FCE6E4';
  else if (/Self-initiated/.test(wee + poo)) bg = '#E4F5E8';
  if (bg) sh.getRange(rowNum, 1, 1, hm.width).setBackground(bg);
}

function existingIds() {
  const ids = new Set();
  Object.keys(TABS).forEach(k => {
    const sh = SpreadsheetApp.getActive().getSheetByName(TABS[k]);
    if (!sh || sh.getLastRow() < 2) return;
    const hm = headerMap(sh), c = hm.map['Entry ID'];
    if (c === undefined) return;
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

/* ---------------- status for the phones (same rules as the app) ---------------- */
function status() {
  const trips = rows('trip').map(r => ({ type: 'trip', ts: +r['Timestamp (ms)'] || 0, r: r }));
  const lv = rows('level').map(r => ({ type: 'level', ts: tsOf(r['Date'], r['Time']), level: +r['New level'] }));
  const all = trips.concat(lv).sort((a, b) => a.ts - b.ts);
  let level = 1, streak = 0, goal1 = 0, prevL = null, lastWeeTs = null, lastRetryTs = null;
  all.forEach(x => {
    if (x.type === 'level') { level = x.level || level; streak = 0; prevL = level; return; }
    const r = x.r, L = +r['Level'] || level, why = String(r['How it started']), res = String(r['Result']);
    const wee = /Wee/.test(res) && !/accident/i.test(res), acc = /accident/i.test(res);
    const nothing = /Nothing/.test(res), wake = /wake/i.test(why), timer = /Prompted \(timer|Timer/.test(why);
    const lvlChg = prevL != null && L !== prevL;
    if (wee) streak = lvlChg ? 1 : streak + 1; else if (acc || (nothing && !wake) || lvlChg) streak = 0;
    if (timer && wee) goal1++; else if (acc || (timer && nothing)) goal1 = 0;
    if (wee || acc) lastWeeTs = x.ts; if (nothing && !wake) lastRetryTs = x.ts;
    prevL = L; level = L;
  });
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const t = trips.filter(x => fmtDate(x.r['Date']) === today).map(x => x.r);
  return {
    level: level, streak: streak, goal1: goal1,
    tripsToday: t.length,
    accidentsToday: t.filter(r => /accident/i.test(String(r['Result']))).length,
    askedToday: t.filter(r => /Self-initiated|asked/i.test(String(r['How it started']))).length,
    lastWeeTs: lastWeeTs, lastRetryTs: lastRetryTs
  };
}
function fmtDate(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d); }
function tsOf(d, t) { try { return new Date(fmtDate(d) + 'T' + (t instanceof Date ? Utilities.formatDate(t, TZ, 'HH:mm') : String(t)) + ':00').getTime(); } catch (e) { return 0; } }

/* ---------------- one-off setup: new columns + Summary tab ---------------- */
function setup() {
  Object.keys(TABS).forEach(k => tab(k));
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Summary'); if (!s) s = ss.insertSheet('Summary'); s.clear();
  const T = "'" + TABS.trip + "'!";
  const col = name => {               // A1 column letter of a header in the trip tab
    const hm = headerMap(ss.getSheetByName(TABS.trip)); const n = hm.map[name] + 1;
    let c = '', x = n; while (x > 0) { const m = (x - 1) % 26; c = String.fromCharCode(65 + m) + c; x = Math.floor((x - 1) / 26); } return c;
  };
  const W = T + col('Wee') + ':' + col('Wee'), P = T + col('Poo') + ':' + col('Poo');
  const PL = T + col('Where') + ':' + col('Where'), WR = T + col('Wearing') + ':' + col('Wearing'), SB = T + col('Supported by') + ':' + col('Supported by');
  const data = [
    ['Matty – toileting summary (all entries)', '', ''],
    ['', 'Wee', 'Poo'],
    ['✅ Prompted', '=COUNTIF(' + W + ',"*Prompted*")', '=COUNTIF(' + P + ',"*Prompted*")'],
    ['🙋 Self-initiated', '=COUNTIF(' + W + ',"*Self-initiated*")', '=COUNTIF(' + P + ',"*Self-initiated*")'],
    ['⚠️ Accident', '=COUNTIF(' + W + ',"*Accident*")', '=COUNTIF(' + P + ',"*Accident*")'],
    ['Accident rate', '=IFERROR(B5/SUM(B3:B5),0)', '=IFERROR(C5/SUM(C3:C5),0)'],
    ['', '', ''],
    ['Accidents by supporter', 'Accidents', ''],
  ];
  s.getRange(1, 1, data.length, 3).setFormulas(data.map(r => r.map(v => String(v))));
  let r = data.length + 1;
  ['Family (Maria/George)', 'Heidi', 'Kirk', 'CDNI staff', 'School staff', 'Other'].forEach(x => {
    s.getRange(r, 1, 1, 2).setFormulas([[x, '=COUNTIFS(' + SB + ',"' + x + '",' + T + col('Result') + ':' + col('Result') + ',"*accident*")']]); r++;
  });
  r++; s.getRange(r, 1, 1, 2).setValues([['Accidents by place', 'Accidents']]); r++;
  ['Home – Connells Point', 'Vincentia', 'In the car', 'School', 'CDNI house', 'Community', 'Other'].forEach(x => {
    s.getRange(r, 1, 1, 2).setFormulas([[x, '=COUNTIFS(' + PL + ',"' + x + '",' + T + col('Result') + ':' + col('Result') + ',"*accident*")']]); r++;
  });
  r++; s.getRange(r, 1, 1, 2).setValues([['Wearing (all entries)', 'Entries']]); r++;
  ['🩲 Underwear', '🧷 Pull-up', 'Nappy / pad'].forEach(x => {
    s.getRange(r, 1, 1, 2).setFormulas([[x, '=COUNTIF(' + WR + ',"' + x + '")']]); r++;
  });
  s.getRange('A1').setFontWeight('bold').setFontSize(14);
  s.getRange('B6:C6').setNumberFormat('0%');
  s.setColumnWidth(1, 240);
}
