/**
 * Sestavy TJ Slavia – úložiště v Google tabulce.
 * Samostatný projekt Apps Scriptu napojený na tabulku podle ID.
 * Spusť jednou funkci setup() a pak Nasadit → Nové nasazení → Webová aplikace (přístup: Kdokoli).
 * Týmový PIN je uložený ve vlastnostech skriptu (Nastavení projektu → Vlastnosti skriptu → pin), ne v kódu.
 */
const SPREADSHEET_ID = '1YwUvfy9kHcgUZ1DZwZdMxAT8B3FEJmdBFnmDlBOCsu0';
const SHEET = 'hraci';
const COLS = ['id', 'name', 'nick', 'str', 'el', 'a'];
const LSHEET = 'sestavy';
const CSHEET = 'auta';
const TEAMS = { 'Divize': 'A', 'KS I.tř.': 'B', 'OP1': 'C' };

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

function lsheet_(name) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  name = name || LSHEET;
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(['zapas', name === CSHEET ? 'ridici' : 'sestava', 'zmeneno']); sh.setFrozenRows(1); }
  return sh;
}

function readLineups_(name) {
  const v = lsheet_(name).getDataRange().getValues();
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
    a: parseJson_(r[5]),
    born: Number(r[6]) || 0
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

function state_() {
  const P = PropertiesService.getScriptProperties();
  let matches = [];
  try { matches = JSON.parse(P.getProperty('matches') || '[]'); } catch (e) {}
  return { ok: true, players: readAll_(), lineups: readLineups_(), cars: readLineups_(CSHEET), matches: matches, strAt: P.getProperty('strAt') || '' };
}

/** Sezóna na STISu: od července nový ročník (2026 = 2026/27). */
function season_() { const d = new Date(); return d.getMonth() >= 6 ? d.getFullYear() : d.getFullYear() - 1; }

/** Stáhne aktuální STR všech hráčů ze STISu a zapíše změny do tabulky. */
function updateSTR() {
  const sh = sheet_();
  if (sh.getRange(1, 7).getValue() !== 'born') sh.getRange(1, 7).setValue('born');
  const v = sh.getDataRange().getValues();
  let changed = 0;
  for (let i = 1; i < v.length; i++) {
    const m = String(v[i][0]).match(/^s(\d+)$/);
    if (!m) continue;
    try {
      const url = 'https://stis.ping-pong.cz/hrac-' + m[1] + '/svaz-420707/rocnik-' + season_();
      const html = UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();
      const s = html.match(/STR:\s*(?:<[^>]*>\s*)*(\d{3,4})/);
      if (s && Number(s[1]) !== Number(v[i][3])) { sh.getRange(i + 1, 4).setValue(Number(s[1])); changed++; }
      const b = html.match(/Rok narození:\s*(?:<[^>]*>\s*)*(\d{4})/);
      if (b && Number(b[1]) !== Number(v[i][6])) sh.getRange(i + 1, 7).setValue(Number(b[1]));
    } catch (e) { console.log('STR ' + v[i][1] + ': ' + e); }
    Utilities.sleep(250);
  }
  PropertiesService.getScriptProperties().setProperty('strAt', new Date().toISOString());
  console.log('Změněno STR: ' + changed);
  updateSchedule();
  return changed;
}

/** Stáhne ze STISu rozpis zápasů družstev A, B a C a uloží ho pro stránku. */
function updateSchedule() {
  const url = 'https://stis.ping-pong.cz/los-vse/svaz-420707/rocnik-' + season_() + '/oddil-420707002';
  const html = UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();
  const strip = s => s.replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim();
  const out = [];
  html.split(/<tr[ >]/).forEach(row => {
    const td = (row.match(/<td[^>]*>[\s\S]*?<\/td>/g) || []).map(strip);
    if (td.length < 5) return;
    const team = TEAMS[td[2]];
    const d = td[1].match(/(\d{2})\.(\d{2})\.(\d{4})\s+(\d{1,2}):(\d{2})/);
    if (!team || !d) return;
    const home = /SLAVIA Krom/i.test(td[3]);
    const opp = home ? td[4] : td[3];
    out.push([team, d[3] + '-' + d[2] + '-' + d[1], ('0' + d[4]).slice(-2) + ':' + d[5], opp, home ? 1 : 0]);
  });
  if (out.length) {
    const P = PropertiesService.getScriptProperties();
    P.setProperty('matches', JSON.stringify(out));
    P.setProperty('schedAt', new Date().toISOString());
  }
  console.log('Zápasů v rozpisu: ' + out.length);
  return out.length;
}

/** Spusť jednou ručně: nastaví každodenní aktualizaci STR (ráno 5–6 h) a hned ji provede. */
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'updateSTR') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('updateSTR').timeBased().everyDays(1).atHour(5).create();
  updateSTR();
}

function doGet() { return json_(state_()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents);
    const pin = PropertiesService.getScriptProperties().getProperty('pin') || '';
    if (pin && String(b.pin || '') !== pin) { Utilities.sleep(1500); return json_({ ok: false, pinErr: true, error: 'Špatný PIN' }); }
    if (b.op === 'check') return json_(state_());
    const sh = sheet_();
    const clean = s => String(s == null ? '' : s).slice(0, 40);

    if (b.op === 'avail') {
      // jen jeden den jednoho hráče – souběžné odpovědi se nepřepisují
      const r = rowOf_(b.id); if (r < 0) throw new Error('Hráč nenalezen');
      if (!/^(\d{4}-\d{2}-\d{2}|[ABC]-\d{4}-\d{2}-\d{2}-\d{2}:\d{2})$/.test(b.date)) throw new Error('Špatný zápas');
      const a = parseJson_(sh.getRange(r, 6).getValue());
      if (['y', 'n', 'u', 'm'].indexOf(b.v) >= 0) a[b.date] = b.v; else delete a[b.date];
      sh.getRange(r, 6).setValue(JSON.stringify(a));
    } else if (b.op === 'edit') {
      const r = rowOf_(b.id); if (r < 0) throw new Error('Hráč nenalezen');
      if ('nick' in b) sh.getRange(r, 3).setValue(clean(b.nick));
      if ('str' in b) sh.getRange(r, 4).setValue(Math.max(0, Math.min(4000, Number(b.str) || 0)));
      if ('el' in b) sh.getRange(r, 5).setValue((b.el || []).filter(x => x === 'A' || x === 'B' || x === 'C').join(','));
      if ('born' in b) { if (sh.getRange(1, 7).getValue() !== 'born') sh.getRange(1, 7).setValue('born'); sh.getRange(r, 7).setValue(Math.max(0, Math.min(2100, Number(b.born) || 0))); }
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
    } else if (b.op === 'setMatches') {
      const ok = (b.matches || []).filter(m => Array.isArray(m) && /^[ABC]$/.test(m[0]) && /^\d{4}-\d{2}-\d{2}$/.test(m[1]) && /^\d{2}:\d{2}$/.test(m[2])).map(m => [m[0], m[1], m[2], String(m[3] || '').slice(0, 60), m[4] ? 1 : 0]);
      if (!ok.length) throw new Error('Prázdný rozpis');
      const P = PropertiesService.getScriptProperties();
      P.setProperty('matches', JSON.stringify(ok));
      P.setProperty('strAt', new Date().toISOString());
    } else if (b.op === 'car') {
      if (!/^[ABC]-\d{4}-\d{2}-\d{2}-\d{2}:\d{2}$/.test(b.mid)) throw new Error('Špatný zápas');
      const cs = lsheet_(CSHEET);
      const mids = cs.getDataRange().getValues().map(r => String(r[0]));
      const row = mids.indexOf(b.mid) + 1;
      const ids = (b.drivers || []).map(String).filter(x => /^[\w-]{1,20}$/.test(x)).slice(0, 3);
      if (!ids.length) { if (row > 1) cs.deleteRow(row); }
      else if (row > 1) cs.getRange(row, 2, 1, 2).setValues([[JSON.stringify({ drivers: ids }), new Date()]]);
      else cs.appendRow([b.mid, JSON.stringify({ drivers: ids }), new Date()]);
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
