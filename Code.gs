/**
 * Sestavy TJ Slavia Kroměříž – backend v Google Apps Scriptu nad Google tabulkou.
 *
 * Přihlášení: společný odkaz a čtyři PINy (hráč, vedoucí, správce, náhled) ve vlastnosti skriptu pins.
 * PIN náhledu jen zobrazí zápasy, sestavy a statistiky bez výběru jména a nic nezmění.
 * Hráč zadá PIN a vybere své jméno; PIN vedoucího platí jen pro vedoucí družstev,
 * PIN správce jen pro správce. Bez platného PINu skript nevrací žádná data.
 * Role: hráč (odpovídá za sebe), vedoucí družstva (sestavy svého družstva, odpovědi za hráče),
 * správce (vedoucí, odkazy, přezdívky, soupisky). Vedoucí a správci jsou ve vlastnostech skriptu
 * (captains, admins). Klíč pro synchronizaci se STISem je ve vlastnosti syncKey, ne v kódu.
 *
 * Nasazení: jednou spusť migrate() (převede stará data a vytvoří odkazy) a installTriggers()
 * (hodinová kontrola uzávěrek a upozornění), pak Implementovat → Spravovat implementace → Nová verze.
 */
const SPREADSHEET_ID = '1YwUvfy9kHcgUZ1DZwZdMxAT8B3FEJmdBFnmDlBOCsu0';
const TZ = 'Europe/Prague';
const DEADLINE_H = 24;          // uzávěrka odpovědí: hodin před začátkem zápasu
const TEAMS = ['A', 'B', 'C'];
const PCOLS = ['id', 'name', 'nick', 'str', 'el', 'a', 'born', 'token', 'email', 'active', 'odp'];
const MCOLS = ['id', 'team', 'date', 'time', 'opp', 'home', 'stis', 'moved', 'gone', 'played'];
const LCOLS = ['mid', 'data', 'at'];
const CCOLS = ['mid', 'drivers', 'at'];
const HCOLS = ['at', 'by', 'typ', 'mid', 'pid', 'z', 'na'];
const S = { P: 'hraci', M: 'zapasy', L: 'sestavy2', C: 'auta2', H: 'historie', R: 'str_historie' };
const RCOLS = ['date', 'id', 'str'];

/* ---------- pomocné ---------- */
const J = (s, d) => { try { const v = JSON.parse(s); return v == null ? d : v; } catch (e) { return d; } };
const props_ = () => PropertiesService.getScriptProperties();
const ss_ = () => SpreadsheetApp.openById(SPREADSHEET_ID);
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean_ = (s, n) => String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, '').trim().slice(0, n || 40);
const newId_ = p => p + Utilities.getUuid().replace(/-/g, '').slice(0, 10);
const newToken_ = () => (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 24);
const normOpp_ = s => String(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]/g, '');
const cellStr_ = (v, fmt) => v instanceof Date ? Utilities.formatDate(v, TZ, fmt) : String(v == null ? '' : v);

function sheet_(name, cols, text) {
  let s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    if (text) s.getRange(1, 1, 1000, cols.length).setNumberFormat('@');
    s.appendRow(cols); s.setFrozenRows(1);
  }
  return s;
}

/** Načte list jako pole objektů; chybějící sloupce doplní do hlavičky. */
function table_(name, cols, text) {
  const s = sheet_(name, cols, text);
  const v = s.getDataRange().getValues();
  const head = (v[0] || []).map(String);
  cols.forEach(c => { if (head.indexOf(c) < 0) { s.getRange(1, head.length + 1).setValue(c); head.push(c); } });
  const rows = [];
  v.slice(1).forEach((r, i) => {
    if (r[0] === '' || r[0] == null) return;
    const o = { _r: i + 2 }; head.forEach((h, j) => o[h] = r[j] === undefined ? '' : r[j]); rows.push(o);
  });
  return {
    s, head, rows,
    set(o, k, val) { s.getRange(o._r, head.indexOf(k) + 1).setValue(val); o[k] = val; },
    add(o) {
      const vals = head.map(h => o[h] == null ? '' : o[h]);
      s.appendRow(vals);
      const n = { _r: s.getLastRow() }; head.forEach((h, j) => n[h] = vals[j]); rows.push(n); return n;
    },
    del(o) {
      s.deleteRow(o._r);
      rows.splice(rows.indexOf(o), 1); rows.forEach(x => { if (x._r > o._r) x._r--; });
    }
  };
}

function cfg_() {
  const P = props_();
  return { captains: J(P.getProperty('captains'), {}), admins: J(P.getProperty('admins'), []) };
}
function season_() { const d = new Date(); return Number(props_().getProperty('season')) || (d.getMonth() >= 6 ? d.getFullYear() : d.getFullYear() - 1); }
function start_(m) { return Utilities.parseDate(m.date + ' ' + m.time, TZ, 'yyyy-MM-dd HH:mm').getTime(); }
function deadline_(m) { return start_(m) - DEADLINE_H * 3600000; }
function canDrive_(p) { const b = Number(p.born) || 0; return b > 0 && new Date().getFullYear() - b >= 18; }
function el_(p) { return String(p.el || '').split(',').map(x => x.trim()).filter(Boolean); }

function matchesOf_(T) {
  return T.rows.map(r => ({
    _o: r, id: String(r.id), team: String(r.team), date: cellStr_(r.date, 'yyyy-MM-dd'), time: cellStr_(r.time, 'HH:mm'),
    opp: String(r.opp), home: Number(r.home) ? 1 : 0, stis: String(r.stis || ''), moved: Number(r.moved) || 0,
    gone: String(r.gone) === '1', played: J(r.played, null)
  }));
}

/** Odpovědi zápasu: id hráče → 'y' | 'n'. */
function answersFor_(PT, mid) {
  const o = {};
  PT.rows.forEach(p => { const a = J(p.odp, {})[mid]; if (a && a.v) o[String(p.id)] = a.v; });
  return o;
}

/**
 * Skutečná sestava podle návrhu vedoucího a odpovědí (pravidla 6.1–6.6).
 * Stejná funkce je i v index.html – při změně upravit obě.
 */
function eff_(lu, ans) {
  const main = [0, 1, 2, 3].map(i => (lu.main || [])[i] || '');
  const subs = [0, 1].map(i => (lu.subs || [])[i] || '');
  const used = {};
  const slots = main.map(p => {
    if (p && ans[p] !== 'n') return { p: p, for: '' };
    const s = subs.find(x => x && !used[x] && ans[x] === 'y' && main.indexOf(x) < 0);
    if (s) { used[s] = 1; return { p: s, for: p }; }
    return { p: '', for: p };
  });
  return { slots: slots, bench: subs.filter(x => x && !used[x] && main.indexOf(x) < 0) };
}

function log_(H, by, typ, mid, pid, z, na) {
  H.push([new Date().toISOString(), by || '', typ, mid || '', pid || '', z == null ? '' : String(z), na == null ? '' : String(na)]);
}
function flushLog_(H) {
  if (!H.length) return;
  const s = sheet_(S.H, HCOLS, true);
  s.getRange(s.getLastRow() + 1, 1, H.length, HCOLS.length).setValues(H);
  H.length = 0;
}

/** Přepočítá skutečnou sestavu zápasu a zapíše automatická střídání do historie. */
function refreshEff_(lu, ans, mid, H, quiet) {
  if (lu.frozen || !lu.prop) return;
  const e = eff_(lu.prop, ans).slots, old = lu.eff || [], now = Date.now();
  lu.eff = e.map((x, i) => {
    const o = old[i];
    if (o && o.p === x.p && o.for === x.for) return o;
    if (!quiet && (x.for || (o && o.for))) log_(H, 'auto', 'stridani', mid, x.p, o ? o.p : '', x.for ? x.p + '>' + x.for : x.p);
    return { p: x.p, for: x.for, at: now };
  });
}

function saveLineup_(LT, mid, lu) {
  const row = LT.rows.find(r => String(r.mid) === mid);
  const data = JSON.stringify(lu);
  if (row) { LT.s.getRange(row._r, 2, 1, 2).setValues([[data, new Date()]]); row.data = data; }
  else { LT.add({ mid: mid, data: data, at: new Date() }); }
}

/**
 * Může hráč hrát za družstvo v daném zápase? Soupiska hráče je nejnižší družstvo, za které smí hrát.
 * Za vyšší družstvo, než je jeho soupiska (B za A, C za A nebo B), nastupuje hráč jen doma;
 * venku se mu vyšší družstvo nenabízí ani jako náhradník.
 */
function canPlay_(p, m) {
  if (!p.active || p.el.indexOf(m.team) < 0) return false;
  const roster = p.el.slice().sort().pop();
  return m.home || roster <= m.team;
}
/**
 * Sestavy všech zápasů najednou (stejná funkce je v index.html i Code.gs, při změně upravit obě).
 * Zápasy jdou po dnech a v rámci dne A, B, C. Hráč smí v jednom dni hrát za dvě družstva jen tehdy,
 * když jsou oba zápasy doma; je-li některý venku, automatika ho dá jen do jednoho (dvojkolo téhož
 * družstva hraje stejná sestava).
 * Dva zápasy v jednom dni může hráči dát jen vedoucí ve své sestavě.
 * Hráč z nižší soupisky se do venkovního zápasu vyššího družstva nenabízí (canPlay_).
 * Bez sestavy od vedoucího se sestaví doporučená: 4 nejlepší podle STR, kdo nedal Nemůžu, a další 2 jako N1, N2.
 * Když hráč v základu dá Nemůžu, nastoupí N1/N2 s odpovědí Můžu, jinak nejlepší volný hráč podle STR
 * (napřed ti s odpovědí Můžu, pak ti, kdo ještě neodpověděli).
 * Po uzávěrce platí zmrazená sestava (final) a automatika ji už nemění.
 */
function plan_(matches, players, ansOf, lus, autoFrom, startOf) {
  const PRI = { A: 0, B: 1, C: 2 };
  const mins = t => Number(String(t).slice(0, 2)) * 60 + Number(String(t).slice(3, 5));
  const ms = matches.filter(m => !m.gone).slice().sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : (PRI[a.team] - PRI[b.team]) || (mins(a.time) - mins(b.time)));
  const used = [], out = {};
  ms.forEach(m => {
    const a = ansOf(m.id) || {}, lu = lus[m.id] || {};
    const busy = pid => used.some(u => u.p === pid && u.d === m.date && u.team !== m.team && !(u.home && m.home));
    const el = players.filter(p => canPlay_(p, m)).sort((x, y) => y.str - x.str);
    let res = null;
    if (lu.frozen && lu.final) {
      const f = lu.final;
      res = { src: 'final', frozen: true, slots: [0, 1, 2, 3].map(i => ({ p: (f.main || [])[i] || '', for: (f.for || [])[i] || '' })), bench: (f.subs || []).filter(Boolean), subs: (f.subs || []).filter(Boolean) };
    } else if (lu.prop || startOf(m) >= autoFrom) {
      const pad = (x, n) => { const r = (x || []).slice(0, n).map(v => v || ''); while (r.length < n) r.push(''); return r; };
      let main, subs, src;
      // hráč, který za družstvo v tomto zápase hrát nesmí, se bere jako prázdné místo
      const okId = x => x && el.some(q => q.id === x) ? x : '';
      if (lu.prop) { main = pad(lu.prop.main, 4).map(okId); subs = pad(lu.prop.subs, 2).map(okId).map(x => main.indexOf(x) >= 0 ? '' : x); src = 'captain'; }
      else {
        const av = el.filter(p => a[p.id] !== 'n' && !busy(p.id)).map(p => p.id);
        main = pad(av.slice(0, 4), 4); subs = pad(av.slice(4, 6), 2); src = 'auto';
      }
      const taken = {};
      main.forEach(x => { if (x) taken[x] = 1; });
      const usedSub = {};
      const slots = main.map(p => {
        if (p && a[p] !== 'n') return { p: p, for: '' };
        let s = subs.find(x => x && !usedSub[x] && a[x] === 'y' && !busy(x)), pool = false;
        if (!s) {
          const free = el.filter(q => !taken[q.id] && !usedSub[q.id] && a[q.id] !== 'n' && !busy(q.id));
          const c = free.find(q => a[q.id] === 'y') || free[0];
          if (c) { s = c.id; pool = true; }
        }
        if (s) { usedSub[s] = 1; return { p: s, for: p, fill: !p, pool: pool }; }
        return { p: '', for: p };
      });
      res = { src: src, frozen: false, slots: slots, bench: subs.filter(x => x && !usedSub[x]), subs: subs };
    }
    if (res) { res.slots.forEach(s => { if (s.p) used.push({ p: s.p, d: m.date, t: mins(m.time), team: m.team, home: !!m.home }); }); out[m.id] = res; }
  });
  return out;
}

/** Plán sestav pro aktuální data v tabulce. */
function planCtx_(ctx) {
  const players = ctx.PT.rows.map(p => ({ id: String(p.id), str: Number(p.str) || 0, el: el_(p), active: String(p.active) !== 'ne' }));
  const ans = {};
  ctx.PT.rows.forEach(p => { const o = J(p.odp, {}); Object.keys(o).forEach(mid => { if (o[mid] && o[mid].v) (ans[mid] = ans[mid] || {})[String(p.id)] = o[mid].v; }); });
  const lus = {};
  ctx.LT.rows.forEach(r => { lus[String(r.mid)] = J(r.data, {}); });
  return plan_(ctx.matches, players, mid => ans[mid] || {}, lus, autoFrom_(), start_);
}
/** Od kdy se počítají doporučené sestavy (starší zápasy bez sestavy zůstanou bez ní). */
function autoFrom_() {
  const P = props_();
  let v = Number(P.getProperty('autoFrom'));
  if (!v) { v = Date.now(); P.setProperty('autoFrom', String(v)); }
  return v;
}

/** Po uzávěrce zmrazí sestavy (automatika se zastaví). */
function freezeAll_(ctx) {
  const now = Date.now();
  const todo = ctx.matches.filter(m => {
    if (m.gone || now < deadline_(m)) return false;
    const row = ctx.LT.rows.find(r => String(r.mid) === m.id);
    return !(row && J(row.data, {}).frozen);
  });
  if (!todo.length) return;
  const pl = planCtx_(ctx);
  todo.forEach(m => {
    const e = pl[m.id]; if (!e) return;
    const row = ctx.LT.rows.find(r => String(r.mid) === m.id);
    const lu = row ? J(row.data, {}) : {};
    lu.final = { main: e.slots.map(s => s.p), for: e.slots.map(s => s.for), subs: e.bench, by: 'uzaverka', at: now };
    lu.frozen = true;
    if (!lu.prop) lu.auto = true;
    saveLineup_(ctx.LT, m.id, lu);
    log_(ctx.H, 'auto', 'uzaverka', m.id, '', '', lu.final.main.join(','));
  });
}

function ctx_() {
  const PT = table_(S.P, PCOLS);
  const MT = table_(S.M, MCOLS, true);
  return { PT: PT, MT: MT, matches: matchesOf_(MT), LT: table_(S.L, LCOLS), CT: table_(S.C, CCOLS), H: [], cfg: cfg_() };
}

/* ---------- stav pro stránku ---------- */
function state_(ctx, me, sync, role) {
  const P = props_();
  const admin = sync || role === 'admin';
  const answers = {};
  const players = ctx.PT.rows.map(p => {
    const id = String(p.id);
    const odp = J(p.odp, {});
    Object.keys(odp).forEach(mid => { (answers[mid] = answers[mid] || {})[id] = odp[mid]; });
    const o = { id: id, name: String(p.name), nick: String(p.nick || ''), str: Number(p.str) || 0, el: el_(p), drive: canDrive_(p), active: String(p.active) !== 'ne' };
    if (admin) o.email = String(p.email || '');
    if (sync) o.born = Number(p.born) || 0;
    return o;
  });
  const lineups = {};
  ctx.LT.rows.forEach(r => { lineups[String(r.mid)] = J(r.data, {}); });
  const cars = {};
  ctx.CT.rows.forEach(r => { cars[String(r.mid)] = J(r.drivers, []); });
  const hs = sheet_(S.H, HCOLS, true);
  const n = Math.max(0, hs.getLastRow() - 1);
  const hist = n ? hs.getRange(Math.max(2, hs.getLastRow() - 799), 1, Math.min(n, 800), HCOLS.length).getValues()
    .map(r => ({ at: cellStr_(r[0]), by: String(r[1]), typ: String(r[2]), mid: String(r[3]), pid: String(r[4]), z: String(r[5]), na: String(r[6]) })) : [];
  const caps = ctx.cfg.captains;
  return {
    ok: true,
    me: me ? { id: String(me.id), role: role, admin: !!admin, cap: role === 'player' ? [] : TEAMS.filter(t => caps[t] === String(me.id)) } : { id: '', role: sync ? 'sync' : role, admin: !!admin, cap: [] },
    pins: admin && !sync ? J(P.getProperty('pins'), {}) : undefined,
    players: players, answers: answers, lineups: lineups, cars: cars, history: hist,
    matches: ctx.matches.map(m => ({ id: m.id, team: m.team, date: m.date, time: m.time, opp: m.opp, home: m.home, moved: m.moved, gone: m.gone, played: m.played })),
    captains: caps, admins: ctx.cfg.admins, season: season_(), deadlineH: DEADLINE_H,
    syncAt: P.getProperty('syncAt') || '', syncReq: P.getProperty('syncReq') || '',
    syncErr: admin ? (P.getProperty('syncErr') || '') : '', strHist: strHist_(), autoFrom: autoFrom_(), now: Date.now()
  };
}

/* ---------- HTTP ---------- */
function doGet() { return json_({ ok: false, login: true, error: 'Otevři svůj osobní odkaz.' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Špatný požadavek' }); }
  // čtení (state, who) běží bez zámku, aby se zápisy nezdržovaly ve frontě za čtením
  const write = b.key || (b.op && b.op !== 'state' && b.op !== 'who');
  const lock = LockService.getScriptLock();
  if (write && !lock.tryLock(25000)) return json_({ ok: false, error: 'Server je zrovna vytížený, zkus to za chvíli znovu.' });
  try {
    const ctx = ctx_();
    const key = props_().getProperty('syncKey') || '';
    if (b.key) {
      if (!key || String(b.key) !== key) { Utilities.sleep(1500); return json_({ ok: false, login: true, error: 'Špatný klíč' }); }
      const r = syncOp_(ctx, b);
      flushLog_(ctx.H);
      return json_(Object.assign(state_(ctx, null, true), { result: r }));
    }
    const a = auth_(ctx, b);
    if (a.error) return json_({ ok: false, login: true, error: a.error });
    if (b.op === 'who') return json_({ ok: true, role: a.role, players: a.who });
    if (write && a.role === 'view') throw new Error('Náhled nemůže nic měnit');
    if (write) { freezeAll_(ctx); userOp_(ctx, a.me, b, a.role); }
    flushLog_(ctx.H);
    return json_(state_(ctx, a.me, false, a.role));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    if (write) lock.releaseLock();
  }
}

/**
 * Ověří PIN a vybraného hráče. PIN určuje roli, jméno určuje, kdo změnu dělá.
 * Po 15 špatných PINech za 15 minut se přihlašování na chvíli zastaví.
 */
function auth_(ctx, b) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinfail')) || 0;
  if (fails >= 15) return { error: 'Příliš mnoho špatných pokusů, zkus to za 15 minut.' };
  const pins = J(props_().getProperty('pins'), {});
  const pin = String(b.pin || '');
  const role = !pin ? '' : pin === String(pins.admin || '') ? 'admin' : pin === String(pins.captain || '') ? 'captain' : pin === String(pins.player || '') ? 'player' : pin && pin === String(pins.view || '') ? 'view' : '';
  if (!role) {
    cache.put('pinfail', String(fails + 1), 900); Utilities.sleep(1500);
    return { error: pin ? 'Špatný PIN.' : 'Zadej PIN.' };
  }
  if (role === 'view') return b.op === 'who' ? { role: role, who: [] } : { me: null, role: role };
  const caps = ctx.cfg.captains, admins = ctx.cfg.admins;
  const allowed = p => String(p.active) !== 'ne' && (role === 'player' || (role === 'admin' ? admins.indexOf(String(p.id)) >= 0 : TEAMS.some(t => caps[t] === String(p.id))));
  if (b.op === 'who') {
    return { role: role, who: ctx.PT.rows.filter(allowed).map(p => ({ id: String(p.id), name: String(p.name), nick: String(p.nick || '') })).sort((x, y) => x.name.localeCompare(y.name, 'cs')) };
  }
  const me = ctx.PT.rows.find(p => String(p.id) === String(b.u || ''));
  if (!me || !allowed(me)) return { error: role === 'player' ? 'Vyber své jméno znovu.' : 'Tento PIN patří jiné roli, vyber své jméno znovu.' };
  return { me: me, role: role };
}

function userOp_(ctx, me, b, role) {
  const myId = String(me.id);
  const admin = role === 'admin';
  const canTeam = t => admin || role === 'captain'; // každý vedoucí může sestavovat všechna družstva
  const pRow = id => ctx.PT.rows.find(p => String(p.id) === String(id));
  const match = mid => { const m = ctx.matches.find(x => x.id === String(mid)); if (!m) throw new Error('Zápas nenalezen'); return m; };
  const lineupOf = mid => { const r = ctx.LT.rows.find(x => String(x.mid) === mid); return r ? J(r.data, {}) : {}; };
  const now = Date.now();
  const needAdmin = () => { if (!admin) throw new Error('Jen pro správce'); };

  switch (b.op) {
    case 'answer': {
      const m = match(b.mid);
      if (m.gone) throw new Error('Zápas je zrušený');
      const v = b.v === 'y' || b.v === 'n' ? b.v : '';
      const pid = String(b.pid || myId);
      const p = pRow(pid); if (!p) throw new Error('Hráč nenalezen');
      if (el_(p).indexOf(m.team) < 0) throw new Error('Hráč není na soupisce družstva ' + m.team);
      if (pid !== myId && !canTeam(m.team)) throw new Error('Za ostatní odpovídá jen vedoucí družstva');
      if (now >= start_(m)) throw new Error('Zápas už začal');
      if (now >= deadline_(m) && !canTeam(m.team)) throw new Error('Po uzávěrce mění odpověď jen vedoucí družstva');
      const before = (planCtx_(ctx)[m.id] || { slots: [] }).slots;
      const odp = J(p.odp, {});
      const old = odp[m.id] ? odp[m.id].v : '';
      if (v) odp[m.id] = { v: v, t: now, by: myId }; else delete odp[m.id];
      ctx.PT.set(p, 'odp', JSON.stringify(odp));
      log_(ctx.H, myId, 'odpoved', m.id, pid, old, v);
      // zapíše do historie, koho automatika posadila místo koho
      const after = (planCtx_(ctx)[m.id] || { slots: [] }).slots;
      after.forEach((x, i) => {
        const o = before[i] || {};
        if (o.p === x.p && o.for === x.for) return;
        if (x.for || o.for) log_(ctx.H, 'auto', 'stridani', m.id, x.p, o.p || '', x.for ? x.p + '>' + x.for : x.p);
      });
      return;
    }
    case 'lineup': {
      const m = match(b.mid);
      if (!canTeam(m.team)) throw new Error('Sestavu družstva ' + m.team + ' upravuje jen jeho vedoucí');
      const lu = lineupOf(m.id);
      if (b.clear) {
        const row = ctx.LT.rows.find(x => String(x.mid) === m.id);
        if (row) ctx.LT.del(row);
        log_(ctx.H, myId, 'sestava', m.id, '', 'smazana', '');
        return;
      }
      const ids = a => (Array.isArray(a) ? a : []).map(x => String(x || ''));
      const main = ids(b.main).slice(0, 4), subs = ids(b.subs).slice(0, 2);
      while (main.length < 4) main.push('');
      while (subs.length < 2) subs.push('');
      const all = main.concat(subs).filter(Boolean);
      if (!all.length) throw new Error('Vyber aspoň jednoho hráče');
      if (new Set(all).size !== all.length) throw new Error('Jeden hráč je v sestavě dvakrát');
      all.forEach(id => { const p = pRow(id); if (!p || String(p.active) === 'ne' || el_(p).indexOf(m.team) < 0) throw new Error('Hráč ' + id + ' nesmí hrát za ' + m.team); });
      const rec = { main: main, subs: subs, by: myId, at: now };
      const before = JSON.stringify(lu.frozen ? lu.final : lu.prop || null);
      if (now >= deadline_(m)) { lu.final = rec; lu.frozen = true; if (!lu.prop) lu.prop = rec; }
      else { lu.prop = rec; }
      saveLineup_(ctx.LT, m.id, lu);
      log_(ctx.H, myId, lu.frozen ? 'sestava-po-uzaverce' : 'sestava', m.id, '', before, main.join(',') + '|' + subs.join(','));
      return;
    }
    case 'car': {
      const m = match(b.mid);
      const ids = (Array.isArray(b.drivers) ? b.drivers : []).map(String).filter((x, i, a) => x && a.indexOf(x) === i).slice(0, 3);
      ids.forEach(id => { const p = pRow(id); if (!p || !canDrive_(p)) throw new Error('Řídit může jen hráč od 18 let'); });
      const row = ctx.CT.rows.find(x => String(x.mid) === m.id);
      const old = row ? String(row.drivers) : '';
      if (!ids.length) { if (row) ctx.CT.del(row); }
      else if (row) ctx.CT.s.getRange(row._r, 2, 1, 2).setValues([[JSON.stringify(ids), new Date()]]);
      else ctx.CT.add({ mid: m.id, drivers: JSON.stringify(ids), at: new Date() });
      log_(ctx.H, myId, 'auto-ridic', m.id, '', old, ids.join(','));
      return;
    }
    case 'requestSync': {
      if (!admin && !TEAMS.some(t => canTeam(t))) throw new Error('Jen pro vedoucí');
      props_().setProperty('syncReq', String(now));
      log_(ctx.H, myId, 'pozadavek-aktualizace', '', '', '', '');
      return;
    }
    case 'player': {
      needAdmin();
      const p = pRow(b.id); if (!p) throw new Error('Hráč nenalezen');
      if ('nick' in b) { log_(ctx.H, myId, 'prezdivka', '', p.id, p.nick, clean_(b.nick, 20)); ctx.PT.set(p, 'nick', clean_(b.nick, 20)); }
      if ('email' in b) { const em = clean_(b.email, 80); if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) throw new Error('Neplatný e-mail'); ctx.PT.set(p, 'email', em); }
      if ('el' in b) { const el = (b.el || []).filter(x => TEAMS.indexOf(x) >= 0).sort().join(','); log_(ctx.H, myId, 'soupiska', '', p.id, p.el, el); ctx.PT.set(p, 'el', el); }
      if ('str' in b) ctx.PT.set(p, 'str', Math.max(0, Math.min(4000, Number(b.str) || 0)));
      if ('active' in b) { ctx.PT.set(p, 'active', b.active ? '' : 'ne'); log_(ctx.H, myId, b.active ? 'hrac-vracen' : 'hrac-odebran', '', p.id, '', ''); }
      return;
    }
    case 'addPlayer': {
      needAdmin();
      const name = clean_(b.name, 40); if (!name) throw new Error('Chybí jméno');
      const id = /^s\d{1,8}$/.test(String(b.id || '')) ? String(b.id) : newId_('p');
      if (pRow(id)) throw new Error('Hráč už existuje');
      ctx.PT.add({ id: id, name: name, nick: '', str: Math.max(0, Math.min(4000, Number(b.str) || 1000)), el: (b.el || ['C']).filter(x => TEAMS.indexOf(x) >= 0).join(','), a: '{}', born: Number(b.born) || '', token: '', email: '', active: '', odp: '{}' });
      log_(ctx.H, myId, 'hrac-pridan', '', id, '', name);
      return;
    }
    case 'pins': {
      needAdmin();
      const n = { player: String(b.player || ''), captain: String(b.captain || ''), admin: String(b.admin || ''), view: String(b.view || '') };
      if (!/^\d{4,8}$/.test(n.player) || !/^\d{6,8}$/.test(n.captain) || !/^\d{6,8}$/.test(n.admin)) throw new Error('PIN hráče má 4–8 číslic, PIN vedoucího a správce 6–8 číslic');
      if (n.view && !/^\d{4,8}$/.test(n.view)) throw new Error('PIN náhledu má 4–8 číslic');
      const all = [n.player, n.captain, n.admin, n.view].filter(Boolean);
      if (new Set(all).size !== all.length) throw new Error('Každá role musí mít jiný PIN');
      props_().setProperty('pins', JSON.stringify(n));
      log_(ctx.H, myId, 'piny', '', '', '', 'změněny');
      return;
    }
    case 'captains': {
      needAdmin();
      const c = {};
      TEAMS.forEach(t => { const id = String((b.captains || {})[t] || ''); if (id && pRow(id)) c[t] = id; });
      log_(ctx.H, myId, 'vedouci', '', '', JSON.stringify(ctx.cfg.captains), JSON.stringify(c));
      props_().setProperty('captains', JSON.stringify(c)); ctx.cfg.captains = c;
      return;
    }
    case 'admins': {
      needAdmin();
      const a = (b.admins || []).map(String).filter(id => pRow(id));
      if (a.indexOf(myId) < 0) a.push(myId); // správce nemůže odebrat sám sebe
      props_().setProperty('admins', JSON.stringify(a)); ctx.cfg.admins = a;
      log_(ctx.H, myId, 'spravci', '', '', '', a.join(','));
      return;
    }
    default: throw new Error('Neznámá operace');
  }
}

/* ---------- synchronizace se STISem (plánovaná úloha, klíč syncKey) ---------- */
function syncOp_(ctx, b) {
  const P = props_();
  if (b.op === 'check') return 'ok';
  if (b.op === 'syncFail') {
    P.setProperty('syncErr', new Date().toISOString() + ' ' + clean_(b.error, 300));
    notifyAdmins_(ctx, 'Sestavy Slavia: aktualizace ze STISu selhala', 'Data zůstala z poslední úspěšné aktualizace.\n\n' + clean_(b.error, 300));
    return 'zapsano';
  }
  if (b.op === 'syncPlayers') {
    let n = 0;
    (b.players || []).forEach(x => {
      const p = ctx.PT.rows.find(r => String(r.id) === String(x.id)); if (!p) return;
      if (Number(x.str) > 0 && Number(x.str) !== Number(p.str)) { log_(ctx.H, 'stis', 'str', '', p.id, p.str, x.str); ctx.PT.set(p, 'str', Number(x.str)); n++; }
      if (Number(x.born) > 1900 && Number(x.born) !== Number(p.born)) ctx.PT.set(p, 'born', Number(x.born));
    });
    // snímek STR všech hráčů k dnešku pro graf vývoje
    addStr_((b.players || []).filter(x => Number(x.str) > 0).map(x => [Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), String(x.id), Number(x.str)]));
    P.setProperty('syncAt', new Date().toISOString()); P.deleteProperty('syncErr');
    return n;
  }
  if (b.op === 'strHistory') {
    if (b.replace) { const rs = ss_().getSheetByName(S.R); if (rs && rs.getLastRow() > 1) rs.deleteRows(2, rs.getLastRow() - 1); }
    return addStr_((b.rows || []).filter(r => Array.isArray(r) && /^\d{4}-\d{2}-\d{2}$/.test(r[0]) && r[1] && Number(r[2]) > 0).map(r => [r[0], String(r[1]), Number(r[2])]));
  }
  if (b.op === 'setPlayed') {
    const m = ctx.matches.find(x => x.id === String(b.mid)); if (!m) throw new Error('Zápas nenalezen');
    ctx.MT.set(m._o, 'played', JSON.stringify((b.ids || []).map(String).slice(0, 8)));
    return 'ok';
  }
  if (b.op === 'setMatches') return mergeMatches_(ctx, b.matches || [], Number(b.season) || 0);
  throw new Error('Neznámá operace');
}

/**
 * Sloučí rozpis ze STISu se zápasy v tabulce. Zápas si drží stálé ID: páruje se podle ID utkání
 * ve STISu, jinak podle družstva, soupeře a doma/venku. Přeložený zápas dostane čas přeložení,
 * zápas, který ze STISu zmizel, se označí jako zrušený. Prázdný nebo podezřele krátký rozpis se nezapíše.
 */
function mergeMatches_(ctx, list, season) {
  const P = props_();
  const inc = list.filter(m => Array.isArray(m) && TEAMS.indexOf(m[0]) >= 0 && /^\d{4}-\d{2}-\d{2}$/.test(m[1]) && /^\d{2}:\d{2}$/.test(m[2]) && m[3])
    .map(m => ({ team: m[0], date: m[1], time: m[2], opp: clean_(m[3], 60), home: m[4] ? 1 : 0, stis: clean_(m[5] || '', 30) }));
  if (inc.length < Math.max(10, Math.floor(ctx.matches.filter(m => !m.gone).length * 0.5))) {
    P.setProperty('syncErr', new Date().toISOString() + ' Rozpis ze STISu má jen ' + inc.length + ' zápasů, nezapsal jsem ho.');
    throw new Error('Rozpis je podezřele krátký (' + inc.length + '), data zůstala beze změny');
  }
  const key = m => m.team + '|' + normOpp_(m.opp) + '|' + m.home;
  const used = {};
  const out = { new: 0, moved: 0, gone: 0 };
  inc.forEach(n => {
    let m = n.stis ? ctx.matches.find(x => !used[x.id] && x.stis === n.stis) : null;
    if (!m) m = ctx.matches.find(x => !used[x.id] && key(x) === key(n));
    if (!m) {
      const id = newId_('z');
      ctx.MT.add({ id: id, team: n.team, date: n.date, time: n.time, opp: n.opp, home: n.home, stis: n.stis, moved: '', gone: '', played: '' });
      log_(ctx.H, 'stis', 'zapas-novy', id, '', '', n.date + ' ' + n.time);
      out.new++; return;
    }
    used[m.id] = 1;
    if (m.date !== n.date || m.time !== n.time) {
      log_(ctx.H, 'stis', 'prelozeno', m.id, '', m.date + ' ' + m.time, n.date + ' ' + n.time);
      ctx.MT.set(m._o, 'date', n.date); ctx.MT.set(m._o, 'time', n.time); ctx.MT.set(m._o, 'moved', Date.now());
      out.moved++;
    }
    if (m.opp !== n.opp) ctx.MT.set(m._o, 'opp', n.opp);
    if (n.stis && m.stis !== n.stis) ctx.MT.set(m._o, 'stis', n.stis);
    if (m.gone) ctx.MT.set(m._o, 'gone', '');
  });
  ctx.matches.forEach(m => {
    if (used[m.id] || m.gone) return;
    ctx.MT.set(m._o, 'gone', '1'); log_(ctx.H, 'stis', 'zruseno', m.id, '', m.date + ' ' + m.time, ''); out.gone++;
  });
  if (season) P.setProperty('season', String(season));
  P.setProperty('syncAt', new Date().toISOString()); P.deleteProperty('syncErr');
  ctx.matches = matchesOf_(table_(S.M, MCOLS, true));
  return out;
}

/* ---------- historie STR ---------- */
/** Přidá řádky [datum, id, STR]; pro stejné datum a hráče přepíše hodnotu. */
function addStr_(rows) {
  if (!rows.length) return 0;
  const s = sheet_(S.R, RCOLS, true);
  const v = s.getDataRange().getValues();
  const idx = {};
  v.slice(1).forEach((r, i) => { idx[cellStr_(r[0], 'yyyy-MM-dd') + '|' + r[1]] = i + 2; });
  const add = [];
  rows.forEach(r => {
    const k = r[0] + '|' + r[1];
    if (idx[k] > 0) s.getRange(idx[k], 3).setValue(r[2]);
    else if (idx[k] < 0) add[-idx[k] - 1][2] = r[2];
    else { add.push(r); idx[k] = -add.length; }
  });
  if (add.length) s.getRange(s.getLastRow() + 1, 1, add.length, 3).setValues(add);
  return add.length;
}
function strHist_() {
  const s = ss_().getSheetByName(S.R);
  const out = {};
  if (!s) return out;
  s.getDataRange().getValues().slice(1).forEach(r => {
    if (!r[1]) return;
    (out[String(r[1])] = out[String(r[1])] || []).push([cellStr_(r[0], 'yyyy-MM-dd'), Number(r[2])]);
  });
  Object.keys(out).forEach(k => out[k].sort((a, b) => a[0] < b[0] ? -1 : 1));
  return out;
}

/* ---------- upozornění ---------- */
function notifyAdmins_(ctx, subj, body) {
  ctx.PT.rows.filter(p => ctx.cfg.admins.indexOf(String(p.id)) >= 0 && p.email).forEach(p => {
    try { MailApp.sendEmail(String(p.email), subj, body); } catch (e) { console.log(e); }
  });
}

/** Každou hodinu: uzávěrky a e-mail vedoucímu, když v sestavě zůstalo prázdné místo. */
function hourly() {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ctx = ctx_();
    freezeAll_(ctx);
    const P = props_(), sent = J(P.getProperty('notified'), {}), now = Date.now();
    const pl = planCtx_(ctx);
    ctx.matches.forEach(m => {
      if (m.gone || now >= start_(m) || start_(m) - now > 8 * 86400000) return;
      if (!pl[m.id]) return;
      const slots = pl[m.id].slots;
      const empty = slots.filter(s => !s.p).length;
      const k = m.id + '|' + empty;
      if (!empty || sent[k]) return;
      sent[k] = now;
      const cap = ctx.PT.rows.find(p => String(p.id) === ctx.cfg.captains[m.team]);
      if (cap && cap.email) {
        try {
          MailApp.sendEmail(String(cap.email), 'Sestava ' + m.team + ' ' + m.date + ': chybí ' + empty + ' hráč' + (empty > 1 ? 'i' : ''),
            'Zápas ' + m.team + ' ' + m.date + ' ' + m.time + ' (' + (m.home ? 'doma' : 'venku') + ', ' + m.opp + '):\n' +
            'v sestavě je prázdné místo a nikdo volný nemůže. Doplň hráče v aplikaci:\nhttps://davematusinsky.github.io/sestavy-slavia/');
        } catch (e) { console.log(e); }
      }
    });
    Object.keys(sent).forEach(k => { if (now - sent[k] > 30 * 86400000) delete sent[k]; });
    P.setProperty('notified', JSON.stringify(sent));
    flushLog_(ctx.H);
  } finally { lock.releaseLock(); }
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('hourly').timeBased().everyHours(1).create();
}

/* ---------- jednorázová migrace z verze s PINem ---------- */
function migrate() {
  const P = props_();
  const MT = table_(S.M, MCOLS, true);
  if (MT.rows.length) { console.log('Migrace už proběhla'); return; }
  const old = J(P.getProperty('matches'), []);
  const map = {}, rows = [];
  old.forEach(m => {
    const id = newId_('z');
    map[m[0] + '-' + m[1] + '-' + m[2]] = id;
    rows.push([id, m[0], m[1], m[2], m[3], m[4] ? 1 : 0, '', '', '', '']);
  });
  if (rows.length) MT.s.getRange(2, 1, rows.length, MCOLS.length).setValues(rows);
  const byDate = {};
  old.forEach(m => (byDate[m[1]] = byDate[m[1]] || []).push(m));

  const PT = table_(S.P, PCOLS);
  const now = Date.now();
  PT.rows.forEach(p => {
    const a = J(p.a, {}), odp = {}, el = el_(p);
    Object.keys(a).forEach(k => {
      const v = a[k] === 'm' || a[k] === 'y' ? 'y' : a[k] === 'n' ? 'n' : '';
      if (!v) return;
      if (map[k]) odp[map[k]] = { v: v, t: now, by: String(p.id) };
      else if (byDate[k]) byDate[k].forEach(m => { const id = map[m[0] + '-' + m[1] + '-' + m[2]]; if (el.indexOf(m[0]) >= 0 && !odp[id] && !a[m[0] + '-' + m[1] + '-' + m[2]]) odp[id] = { v: v, t: now, by: String(p.id) }; });
    });
    PT.set(p, 'odp', JSON.stringify(odp));
  });

  const oldL = ss_().getSheetByName('sestavy'), LT = table_(S.L, LCOLS);
  if (oldL) oldL.getDataRange().getValues().slice(1).forEach(r => {
    const id = map[String(r[0])]; if (!id) return;
    const lu = J(r[1], {});
    const main = (lu.main || []).concat(['', '', '', '']).slice(0, 4), subs = (lu.subs || []).concat(['', '']).slice(0, 2);
    LT.add({ mid: id, data: JSON.stringify({ prop: { main: main, subs: subs, by: 'migrace', at: now } }), at: new Date() });
  });
  const oldC = ss_().getSheetByName('auta'), CT = table_(S.C, CCOLS);
  if (oldC) oldC.getDataRange().getValues().slice(1).forEach(r => {
    const id = map[String(r[0])]; if (!id) return;
    CT.add({ mid: id, drivers: JSON.stringify(J(r[1], {}).drivers || []), at: new Date() });
  });
  sheet_(S.H, HCOLS, true);

  if (!P.getProperty('captains')) P.setProperty('captains', JSON.stringify({ A: 's31753', B: 's37952', C: 's62785' }));
  if (!P.getProperty('admins')) P.setProperty('admins', JSON.stringify(['s74214']));
  if (!P.getProperty('syncKey')) P.setProperty('syncKey', newToken_());
  if (P.getProperty('strAt')) P.setProperty('syncAt', P.getProperty('strAt'));
  P.deleteProperty('pin');
  console.log('Migrováno zápasů: ' + rows.length + ', hráčů: ' + PT.rows.length);
}
