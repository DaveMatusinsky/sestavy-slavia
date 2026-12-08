/**
 * Sestavy TJ Slavia – úložiště v Google tabulce.
 * Samostatný projekt Apps Scriptu napojený na tabulku podle ID.
 * Spusť jednou funkci setup() a pak Nasadit → Nové nasazení → Webová aplikace (přístup: Kdokoli).
 */
const SPREADSHEET_ID = '1YwUvfy9kHcgUZ1DZwZdMxAT8B3FEJmdBFnmDlBOCsu0';
const SHEET = 'hraci';
const COLS = ['id', 'name', 'nick', 'str', 'el', 'a'];
const LSHEET = 'sestavy';

const SEED = [
  ['s37960', 'Brázdil Jiří', '', 1808, 'A'],
  ['s31753', 'Dohnal Matěj', 'Dohny', 1776, 'A'],
  ['s67998', 'Majtner Jan', 'Majty', 1709, 'A'],
  ['s75440', 'Váňa Štěpán', 'Štěpa', 1663, 'A,B'],
  ['s37952', 'Matula Jaroslav', 'Jaryn', 1661, 'A,B'],
  ['s62352', 'Konečný Vojtěch', '', 1621, 'A'],
  ['s72838', 'Daněk Filip', '', 1589, 'A,B'],
  ['s54868', 'Surýnek Tomáš', 'Surda', 1549, 'A,B'],
  ['s6334', 'Zuzaňák Jiří', '', 1489, 'A,B'],
  ['s74214', 'Matušínský David', 'Matuš', 1447, 'A,B'],
  ['s52025', 'Fojtík Vojtěch', 'Fojt', 1437, 'A,B'],
  ['s62785', 'Štěpán Radim', 'Radim', 1411, 'A,B'],
  ['s81623', 'Mazánek Jakub', '', 1120, 'B'],
  ['s72841', 'Kozelský David', '', 1098, 'B']
];

/** Spusť jednou ručně: založí list a nahraje soupisku. */
function setup() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() > 1) return;
  sh.clear();
  sh.appendRow(COLS);
  SEED.forEach(r => sh.appendRow([r[0], r[1], r[2], r[3], r[4], '{}']));
  sh.setFrozenRows(1);
}

/** Spusť jednou ručně: doplní tým C (soupiska OP1 ze STISu). */
function addTeamC() {
  const sh = sheet_();
  const v = sh.getDataRange().getValues();
  const C = ['s54868', 's52025', 's74214', 's62785', 's81623', 's72841'];
  for (let i = 1; i < v.length; i++) {
    if (C.indexOf(String(v[i][0])) >= 0) {
      const el = String(v[i][4] || '').split(',').filter(Boolean);
      if (el.indexOf('C') < 0) { el.push('C'); sh.getRange(i + 1, 5).setValue(el.sort().join(',')); }
    }
  }
  const ids = v.map(r => String(r[0]));
  [
    ['s72839', 'Gabrhelík Lukáš', 1122], ['s82201', 'Mazánková Karolína', 988],
    ['s91454', 'Krejčířová Vanesa', 901], ['s89593', 'Havela Josef', 873],
    ['s82400', 'Malý Petr', 871], ['s89758', 'Zlámal Martin', 729],
    ['s91767', 'Stašok Vladimír', 716], ['s91468', 'Orságová Ema', 627],
    ['s91768', 'Navrátil Tobiáš', 604]
  ].forEach(r => { if (ids.indexOf(r[0]) < 0) sh.appendRow([r[0], r[1], '', r[2], 'C', '{}']); });
  lsheet_();
}

function lsheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(LSHEET);
  if (!sh) { sh = ss.insertSheet(LSHEET); sh.appendRow(['zapas', 'sestava', 'zmeneno']); sh.setFrozenRows(1); }
  return sh;
}

function readLineups_() {
  const v = lsheet_().getDataRange().getValues();
  const o = {};
  v.slice(1).forEach(r => { if (r[0]) o[String(r[0])] = parseJson_(r[1]); });
  return o;
}

function sheet_() { return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET); }

function readAll_() {
  const v = sheet_().getDataRange().getValues();
  return v.slice(1).filter(r => r[0]).map(r => ({
    id: String(r[0]), name: String(r[1]), nick: String(r[2] || ''),
    str: Number(r[3]) || 0,
    el: String(r[4] || '').split(',').map(s => s.trim()).filter(Boolean),
    a: parseJson_(r[5])
  }));
}

function parseJson_(s) { try { return JSON.parse(s || '{}') || {}; } catch (e) { return {}; } }

function rowOf_(id) {
  const ids = sheet_().getRange(1, 1, sheet_().getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return -1;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function state_() { return { ok: true, players: readAll_(), lineups: readLineups_() }; }

function doGet() { return json_(state_()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    const sh = sheet_();
    const clean = s => String(s == null ? '' : s).slice(0, 40);

    if (b.op === 'avail') {
      // jen jeden den jednoho hráče – souběžné odpovědi se nepřepisují
      const r = rowOf_(b.id); if (r < 0) throw new Error('Hráč nenalezen');
      if (!/^(\d{4}-\d{2}-\d{2}|[ABC]-\d{4}-\d{2}-\d{2}-\d{2}:\d{2})$/.test(b.date)) throw new Error('Špatný zápas');
      const a = parseJson_(sh.getRange(r, 6).getValue());
      if (b.v === 'y' || b.v === 'n' || b.v === 'u') a[b.date] = b.v; else delete a[b.date];
      sh.getRange(r, 6).setValue(JSON.stringify(a));
    } else if (b.op === 'edit') {
      const r = rowOf_(b.id); if (r < 0) throw new Error('Hráč nenalezen');
      if ('nick' in b) sh.getRange(r, 3).setValue(clean(b.nick));
      if ('str' in b) sh.getRange(r, 4).setValue(Math.max(0, Math.min(4000, Number(b.str) || 0)));
      if ('el' in b) sh.getRange(r, 5).setValue((b.el || []).filter(x => x === 'A' || x === 'B' || x === 'C').join(','));
    } else if (b.op === 'add') {
      const id = 'p' + Date.now().toString(36);
      sh.appendRow([id, clean(b.name), '', Math.max(0, Math.min(4000, Number(b.str) || 1000)), 'C', '{}']);
    } else if (b.op === 'lineup') {
      if (!/^[ABC]-\d{4}-\d{2}-\d{2}-\d{2}:\d{2}$/.test(b.mid)) throw new Error('Špatný zápas');
      const ls = lsheet_();
      const mids = ls.getDataRange().getValues().map(r => String(r[0]));
      const row = mids.indexOf(b.mid) + 1;
      if (b.clear) { if (row > 1) ls.deleteRow(row); }
      else {
        const ok = a => (a || []).map(String).filter(x => /^[\w-]{1,20}$/.test(x)).slice(0, 6);
        const val = JSON.stringify({ main: ok(b.main).slice(0, 4), subs: ok(b.subs).slice(0, 2) });
        if (row > 1) ls.getRange(row, 2, 1, 2).setValues([[val, new Date()]]);
        else ls.appendRow([b.mid, val, new Date()]);
      }
    } else if (b.op === 'del') {
      const r = rowOf_(b.id); if (r > 0) sh.deleteRow(r);
    }
    return json_(state_());
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}
