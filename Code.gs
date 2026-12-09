/**
 * Marble Cutting Monitor — online store  v2 (user keys)
 * Designed & Developed by Thady Juinio © 2026
 *
 * Office (admin) signs in with the PIN. Everyone else uses a personal KEY
 * that works on ONE device. Keys are made in Marble Cutting List Prep ▸ Monitor ▸ Users
 * and listed in the "Users" tab of this sheet (Active = Yes/No).
 *
 * After changing this code: Deploy ▸ Manage deployments ▸ ✏ ▸ Version: New version ▸ Deploy
 * (the Web app URL stays the same).
 */
const PIN = '1234';                 // ← first office PIN (after a change in the office app, the new PIN is kept in Script properties)
const ENGINE_SECRET = 'CHANGE_ME';  // ← unlock code for the PDF engine (keep private)
const DEV_PIN = 'CHANGE_ME_DEV';     // ← first developer PIN (Thady Juinio only); after a change in the office app the new one is kept in Script properties
const OFFICE_MACHINES = 2;          // ← how many computers/phones may use the office PIN at the same time
const OFFLINE_DAYS = 7;             // pages keep working offline this many days after a key check

/* ===================== web entry points ===================== */
function doGet(e) { return reply_(handle_((e && e.parameter) || {}, sheetStore_())); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return reply_({ ok: false, error: 'Bad request' }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return reply_(handle_(p, sheetStore_())); } finally { lock.releaseLock(); }
}
function reply_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ===================== storage in this Google Sheet ===================== */
const UCOLS = ['Name', 'Role', 'Key', 'Active', 'Device', 'Activated', 'Last seen', 'Notes'];
function sheetStore_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Projects') || ss.insertSheet('Projects');
  const lg = ss.getSheetByName('Log') || ss.insertSheet('Log');
  const us = ss.getSheetByName('Users') || ss.insertSheet('Users');
  if (sh.getLastRow() === 0) sh.appendRow(['Key', 'Project code', 'Project', 'Total', 'Cut', 'Balance', 'Updated', 'Data (do not edit)']);
  if (lg.getLastRow() === 0) lg.appendRow(['Time', 'Project code', 'Action', 'By', 'Pieces', 'Cut', 'Back to balance', 'Balance after']);
  if (us.getLastRow() === 0) us.appendRow(UCOLS);
  const rows = () => sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues() : [];
  const urows = () => us.getLastRow() > 1 ? us.getRange(2, 1, us.getLastRow() - 1, 8).getValues() : [];
  return {
    all() { const o = {}; rows().forEach(r => { try { o[r[0]] = JSON.parse(r[7]); } catch (e) {} }); return o; },
    get(k) { const r = rows().find(r => r[0] === k); return r ? JSON.parse(r[7]) : null; },
    put(k, pj) {
      const st = stats_(pj), line = [k, pj.code, [pj.name, pj.location].filter(String).join(' · '), st.t, st.c, st.b, pj.updated, JSON.stringify(pj)];
      const i = rows().findIndex(r => r[0] === k);
      if (i >= 0) sh.getRange(i + 2, 1, 1, 8).setValues([line]); else sh.appendRow(line);
    },
    del(k) { const i = rows().findIndex(r => r[0] === k); if (i >= 0) sh.deleteRow(i + 2); },
    log(a) { lg.appendRow(a); },
    users() { return urows().map(r => ({ name: String(r[0]), role: String(r[1]), key: String(r[2]), active: /^y/i.test(String(r[3])), device: String(r[4]), activated: String(r[5]), seen: String(r[6]), notes: String(r[7]) })); },
    putUser(u) {
      const line = [u.name, u.role, u.key, u.active ? 'Yes' : 'No', u.device || '', u.activated || '', u.seen || '', u.notes || ''];
      const i = urows().findIndex(r => String(r[2]) === u.key);
      if (i >= 0) us.getRange(i + 2, 1, 1, 8).setValues([line]); else us.appendRow(line);
    },
    pin() { return PropertiesService.getScriptProperties().getProperty('OFFICE_PIN') || ''; },
    prop(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; },
    setProp(k, v) { const P = PropertiesService.getScriptProperties(); if (v === '' || v == null) P.deleteProperty(k); else P.setProperty(k, String(v)); },
    setPin(v) { PropertiesService.getScriptProperties().setProperty('OFFICE_PIN', String(v)); },
    delUser(key) { const i = urows().findIndex(r => String(r[2]) === key); if (i >= 0) us.deleteRow(i + 2); },
    /* saved lists: one row per project code + format; the list text is split over 4 cells (a cell holds 50 000 characters) */
    lists() { const ls = ss.getSheetByName('Saved lists'); if (!ls || ls.getLastRow() < 2) return [];
      return ls.getRange(2, 1, ls.getLastRow() - 1, 10).getValues().map(r => ({ code: String(r[0]), fmt: String(r[1]), name: String(r[2]), pieces: +r[3] || 0, saved: String(r[4]), by: String(r[5]), data: [r[6], r[7], r[8], r[9]].map(String).join('') })); },
    putList(l) { const ls = ss.getSheetByName('Saved lists') || ss.insertSheet('Saved lists');
      if (ls.getLastRow() === 0) ls.appendRow(['Project code', 'Format', 'Name', 'Pieces', 'Saved', 'By', 'Data 1 (do not edit)', 'Data 2', 'Data 3', 'Data 4']);
      const d = l.data, line = [l.code, l.fmt, l.name, l.pieces, l.saved, l.by, d.slice(0, 48000), d.slice(48000, 96000), d.slice(96000, 144000), d.slice(144000, 192000)];
      const n = ls.getLastRow() - 1, rows = n > 0 ? ls.getRange(2, 1, n, 2).getValues() : [], i = rows.findIndex(r => String(r[0]) === l.code && String(r[1]) === l.fmt);
      ls.getRange(i >= 0 ? i + 2 : ls.getLastRow() + 1, 1, 1, 10).setNumberFormat('@').setValues([line]); },
    delList(code, fmt) { const ls = ss.getSheetByName('Saved lists'); if (!ls || ls.getLastRow() < 2) return;
      const rows = ls.getRange(2, 1, ls.getLastRow() - 1, 2).getValues(), i = rows.findIndex(r => String(r[0]) === code && String(r[1]) === fmt); if (i >= 0) ls.deleteRow(i + 2); }
  };
}

/* ===================== logic (pure — no Google services) ===================== */
function nrm_(x) { return String(x || '').toUpperCase().replace(/\s+/g, '').replace(/[‐–—]/g, '-'); }
function nkey_(x) { return String(x || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function stats_(pj) { let t = 0, c = 0; Object.keys(pj.pieces || {}).forEach(k => { const x = pj.pieces[k]; t += x.qty; c += Math.min(x.qty, x.done.length); }); return { t: t, c: c, b: t - c }; }
function now_() { const d = new Date(), z = n => String(n).padStart(2, '0'); return z(d.getDate()) + '/' + z(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + z(d.getHours()) + ':' + z(d.getMinutes()); }
function newKey_(store) {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', have = {};
  store.users().forEach(u => have[nkey_(u.key)] = 1);
  for (let n = 0; n < 200; n++) {
    let k = ''; for (let i = 0; i < 4; i++) k += A.charAt(Math.floor(Math.random() * A.length));
    if (!have[nkey_('RMF' + k)]) return 'RMF-' + k;
  }
  throw new Error('Could not make a new key');
}
/* who is calling: the office PIN (admin) or a personal key bound to one device */
/* ---- developer PIN, approved office devices, company logo ---- */
function devPin_(store) { return String((store && store.prop && store.prop('DEV_PIN')) || DEV_PIN); }
function devOk_(p, store) { const d = devPin_(store); return d && d !== 'CHANGE_ME_DEV' && String(p.devPin || '') === d; }
function officeDevs_(store) { try { return JSON.parse(store.prop('OFFICE_DEVS') || '[]'); } catch (e) { return []; } }
function getLogo_(store) { const n = +store.prop('LOGO_N') || 0; let s = ''; for (let i = 0; i < n; i++) s += store.prop('LOGO_' + i); return s; }
function setLogo_(store, data) { const old = +store.prop('LOGO_N') || 0; for (let i = 0; i < old; i++) store.setProp('LOGO_' + i, '');
  const parts = []; for (let i = 0; i < data.length; i += 8000) parts.push(data.slice(i, i + 8000));
  parts.forEach((c, i) => store.setProp('LOGO_' + i, c)); store.setProp('LOGO_N', parts.length); store.setProp('LOGO_V', data ? String(Date.now()) : ''); }
function officePin_(store) { return String((store.pin && store.pin()) || PIN); }
function who_(p, store) {
  /* master PIN = developer PIN: opens every app on any machine, full office rights */
  if (p.pin !== undefined && p.pin !== '' && devOk_({ devPin: p.pin }, store)) return { ok: true, admin: true, master: true, name: 'developer', role: 'Office' };
  if (p.pin !== undefined && p.pin !== '' && String(p.pin) === officePin_(store)) return { ok: true, admin: true, name: 'office', role: 'Office' };
  if (p.pin !== undefined && p.pin !== '' && !p.key) return { ok: false, error: 'Wrong PIN' };
  const k = nkey_(p.key), dev = String(p.dev || '');
  if (!k) return { ok: false, error: 'Enter your key', code: 'NOKEY' };
  const u = store.users().find(x => nkey_(x.key) === k);
  if (!u) return { ok: false, error: 'This key does not exist. Check it or ask the office.', code: 'BADKEY' };
  if (!u.active) return { ok: false, error: 'This key has been switched off. Ask the office.', code: 'OFF' };
  if (!dev) return { ok: false, error: 'Device missing', code: 'NODEV' };
  if (u.device && u.device !== dev) return { ok: false, error: 'This key is already used on another device. Ask the office to reset it.', code: 'OTHERDEV' };
  const first = !u.device;
  u.seen = now_(); if (first) { u.device = dev; u.activated = u.seen; }
  if (first || p.action === 'activate') store.putUser(u);   // write only when something changed or on a key check
  return { ok: true, admin: false, name: u.name, role: u.role, key: u.key, first: first };
}

/* which app a key may open: the office PIN and "Office" keys open all; others only their own */
const APP_NAMES = { office: 'Marble Cutting List Prep', maker: 'Marble TXT Maker', cutter: 'Cutting Report' };
function roleApp_(role) { const r = String(role || '').toLowerCase(); return /cut/.test(r) ? 'cutter' : /txt|maker/.test(r) ? 'maker' : /office/.test(r) ? '' : 'maker'; }
function appRefused_(me, app) {
  if (me.admin || !app || !APP_NAMES[app]) return '';
  const own = roleApp_(me.role);
  if (!own || own === app) return '';
  return 'This key is for ' + APP_NAMES[own] + ' only. Open ' + APP_NAMES[own] + ' and sign in there.';
}

function handle_(p, store) {
  const a = String(p.action || '');
  const me = who_(p, store);
  if (!me.ok) return me;
  const by = me.admin ? String(p.by || 'office') : me.name;   // keys always log the person's own name
  const unlock = { secret: ENGINE_SECRET, days: OFFLINE_DAYS };

  if (a === 'ping') return Object.assign({ ok: true, time: now_(), name: me.name, role: me.role, admin: me.admin }, unlock);
  if (a === 'activate') {
    if (me.admin && !me.master) {                     /* the office PIN works only on computers approved with the developer PIN */
      const all = officeDevs_(store), devs = all.slice(-OFFICE_MACHINES), d = String(p.dev || '');
      if (devs.indexOf(d) < 0) {
        if (!devOk_(p, store)) return { ok: false, code: 'NEWDEV', error: all.indexOf(d) >= 0
          ? 'The office PIN has been moved to another computer. The developer PIN (Thady Juinio) is needed to use it here.'
          : 'The office PIN works only on its approved computers (' + OFFICE_MACHINES + '). The developer PIN (Thady Juinio) is needed to use it here.' };
        const next = devs.filter(x => x !== d).concat([d]).slice(-OFFICE_MACHINES);
        store.setProp('OFFICE_DEVS', JSON.stringify(next)); store.log([now_(), '', 'Office PIN moved to a new device', 'developer', d.slice(0, 8), '', '', '']);
      }
    }
    const bad = appRefused_(me, p.app);
    if (bad) return { ok: false, error: bad, code: 'WRONGAPP' };
    return Object.assign({ ok: true, name: me.name, role: me.role, admin: me.admin, first: !!me.first, logoV: store.prop('LOGO_V') }, unlock);
  }
  if (a === 'logo') return { ok: true, logo: getLogo_(store), logoV: store.prop('LOGO_V') };
  if (a === 'devPinSet') {
    if (!me.admin) return { ok: false, error: 'Only the office can do this' };
    if (!devOk_(p, store)) return { ok: false, code: 'BADDEV', error: 'The current developer PIN is not correct' };
    const np = String(p.newDevPin || '').trim();
    if (!/^\d{4,8}$/.test(np)) return { ok: false, error: 'The new developer PIN must be 4 to 8 numbers' };
    if (np === officePin_(store)) return { ok: false, error: 'The developer PIN must be different from the office PIN' };
    store.setProp('DEV_PIN', np); store.log([now_(), '', 'Developer PIN changed', 'developer', '', '', '', '']);
    return { ok: true };
  }
  if (a === 'devCheck' || a === 'logoSet') {
    if (!me.admin) return { ok: false, error: 'Only the office can do this' };
    if (!devOk_(p, store)) return { ok: false, code: 'BADDEV', error: 'Wrong developer PIN' };
    if (a === 'devCheck') return { ok: true };
    const data = String(p.logo || '');
    if (data && !/^data:image\/(png|jpeg|webp);base64,/.test(data)) return { ok: false, error: 'Not a picture' };
    if (data.length > 400000) return { ok: false, error: 'The picture is too big — use a smaller logo' };
    setLogo_(store, data); store.log([now_(), '', data ? 'Logo changed' : 'Logo reset to default', 'developer', '', '', '', '']);
    return { ok: true, logoV: store.prop('LOGO_V') };
  }
  if (a === 'all') return { ok: true, projects: store.all() };

  /* ---- saved lists: a list still being made, kept online so it survives app updates and other phones ---- */
  if (/^list/.test(a)) {
    const lc = String(p.code || '').toUpperCase().replace(/\s+/g, ''), lf = String(p.fmt || 'txt');
    if (a === 'listIndex') return { ok: true, lists: store.lists().map(l => ({ code: l.code, fmt: l.fmt, name: l.name, pieces: l.pieces, saved: l.saved, by: l.by })) };
    if (!/\d/.test(lc)) return { ok: false, error: 'Type the project code first' };
    if (a === 'listSave') {
      const data = String(p.data || ''); if (!data) return { ok: false, error: 'Empty list' };
      if (data.length > 190000) return { ok: false, error: 'The list is too big to keep online' };
      store.putList({ code: lc, fmt: lf, name: String(p.name || '').slice(0, 120), pieces: parseInt(p.pieces, 10) || 0, saved: now_(), by: by, data: data });
      return { ok: true, saved: now_() };
    }
    const l = store.lists().find(x => x.code === lc && x.fmt === lf);
    if (a === 'listGet') return l ? { ok: true, list: l } : { ok: false, error: 'No saved list for ' + lc };
    if (a === 'listDel') { if (l && !me.admin && l.by !== me.name) return { ok: false, error: 'Only the office or ' + l.by + ' can remove it' }; store.delList(lc, lf); return { ok: true }; }
    return { ok: false, error: 'Unknown action' };
  }

  /* ---- user keys: office (PIN) only ---- */
  if (/^user/.test(a)) {
    if (!me.admin) return { ok: false, error: 'Only the office can manage keys' };
    if (a === 'users') return { ok: true, users: store.users() };
    if (a === 'userPin') {
      const np = String(p.newPin || '').trim();
      if (!/^\d{4,8}$/.test(np)) return { ok: false, error: 'The new PIN must be 4 to 8 numbers' };
      if (String(p.oldPin || '') !== officePin_(store)) return { ok: false, error: 'The current PIN is not correct' };
      store.setPin(np); store.log([now_(), '', 'Office PIN changed', 'office', '', '', '', '']);
      return { ok: true };
    }
    if (a === 'userAdd') {
      const name = String(p.name || '').trim(); if (!name) return { ok: false, error: 'Type the person\'s name' };
      const u = { name: name, role: String(p.role || 'TXT maker'), key: newKey_(store), active: true, device: '', activated: '', seen: '', notes: String(p.notes || '') };
      store.putUser(u); store.log([now_(), '', 'Key created', 'office', u.name + ' (' + u.role + ')', '', '', '']);
      return { ok: true, user: u, users: store.users() };
    }
    const u = store.users().find(x => nkey_(x.key) === nkey_(p.key));
    if (!u) return { ok: false, error: 'Key not found' };
    if (a === 'userSet') { u.active = !!p.active; store.putUser(u); store.log([now_(), '', u.active ? 'Key switched on' : 'Key switched off', 'office', u.name, '', '', '']); }
    else if (a === 'userReset') { u.device = ''; u.activated = ''; store.putUser(u); store.log([now_(), '', 'Key device reset', 'office', u.name, '', '', '']); }
    else if (a === 'userDel') { store.delUser(u.key); store.log([now_(), '', 'Key deleted', 'office', u.name, '', '', '']); }
    else return { ok: false, error: 'Unknown action' };
    return { ok: true, users: store.users() };
  }

  const key = nrm_(p.code || (p.project && p.project.code));
  if (!key) return { ok: false, error: 'Project code missing' };

  if (a === 'project') { const pj = store.get(key); return pj ? { ok: true, project: pj } : { ok: false, error: 'Project code ' + p.code + ' is not registered' }; }

  if (a === 'register') {
    const inc = p.project || {}, old = store.get(key), pieces = {}, lost = [];
    Object.keys(inc.pieces || {}).forEach(k => {
      const x = inc.pieces[k];
      pieces[nrm_(k)] = { name: String(x.name || k), qty: Math.max(1, parseInt(x.qty, 10) || 1), done: [], size: x.size || '', mat: x.mat || '', view: x.view || '' };
    });
    if (old) Object.keys(old.pieces).forEach(k => { const o = old.pieces[k]; if (pieces[k]) { pieces[k].done = o.done.slice(0, pieces[k].qty); pieces[k].dl = (o.dl || []).slice(0, pieces[k].qty); } else if (o.done.length) lost.push(o.name); });
    const pj = { code: String(inc.code).toUpperCase(), name: inc.name || '', location: inc.location || '', client: inc.client || '', registered: old ? old.registered : now_(), updated: now_(), sentBy: by, pieces: pieces };
    if (old && old.completed) pj.completed = old.completed;
    store.put(key, pj);
    store.log([now_(), pj.code, old ? 'Updated list' : 'Registered list', by, Object.keys(pieces).length + ' marks', '', '', stats_(pj).b]);
    return { ok: true, project: pj, lost: lost, isNew: !old };
  }

  const pj = store.get(key);
  if (!pj) return { ok: false, error: 'Project code ' + p.code + ' is not registered' };

  if (a === 'report') {
    const mode = p.mode === 'done' ? 'done' : 'bal', keys = (p.keys || []).map(nrm_), at = String(p.at || now_());
    const cut = [], back = [], ignored = [], cnt = {};
    keys.forEach(k => { if (pj.pieces[k]) cnt[k] = (cnt[k] || 0) + 1; else ignored.push(k); });
    if (mode === 'done') {
      Object.keys(cnt).forEach(k => { const x = pj.pieces[k]; for (let i = 0; i < cnt[k]; i++) if (x.done.length < x.qty) { x.done.push({ at: at, by: by }); cut.push(x.name); } });
    } else {
      Object.keys(pj.pieces).forEach(k => {
        const x = pj.pieces[k], want = Math.max(0, x.qty - Math.min(x.qty, cnt[k] || 0));
        while (x.done.length < want) { x.done.push({ at: at, by: by }); cut.push(x.name); }
        while (x.done.length > want) { x.done.pop(); back.push(x.name); }
      });
    }
    pj.updated = now_(); store.put(key, pj);
    const st = stats_(pj);
    store.log([now_(), pj.code, mode === 'bal' ? 'Balance report' : 'Completed report', by, keys.join(', ') || (mode === 'bal' ? 'NONE' : ''), cut.join(', '), back.join(', '), st.b]);
    return { ok: true, project: pj, cut: cut, back: back, ignored: ignored, stats: st };
  }

  /* ---- delivery: tick the pieces that went to site; mark the whole project completed ---- */
  if (a === 'deliver') {
    if (me.role && roleApp_(me.role) === 'cutter') return { ok: false, error: 'Delivery is ticked in the TXT Maker or the office app' };
    const k = nrm_(p.piece || p.key), x = pj.pieces[k];
    if (!x) return { ok: false, error: 'Piece not found' };
    const n = Math.max(0, Math.min(x.qty, parseInt(p.n, 10) || 0)); x.dl = x.dl || [];
    while (x.dl.length < n) x.dl.push({ at: now_(), by: by }); while (x.dl.length > n) x.dl.pop();
    if (n < x.qty && pj.completed) delete pj.completed;
    pj.updated = now_(); store.put(key, pj);
    store.log([now_(), pj.code, 'Delivered', by, x.name + ' ' + n + '/' + x.qty, '', '', stats_(pj).b]);
    return { ok: true, project: pj };
  }
  if (a === 'complete') {
    if (me.role && roleApp_(me.role) === 'cutter') return { ok: false, error: 'Completed is set in the TXT Maker or the office app' };
    if (p.undo) delete pj.completed;
    else { Object.keys(pj.pieces).forEach(k => { const x = pj.pieces[k]; x.dl = x.dl || []; while (x.dl.length < x.qty) x.dl.push({ at: now_(), by: by }); }); pj.completed = { at: now_(), by: by }; }
    pj.updated = now_(); store.put(key, pj);
    store.log([now_(), pj.code, p.undo ? 'Completed — undone' : 'Fully completed', by, '', '', '', stats_(pj).b]);
    return { ok: true, project: pj };
  }

  if (a === 'set') {
    if (!me.admin) return { ok: false, error: 'Only the office can change pieces by hand' };
    const k = nrm_(p.key2 || p.piece || p.key), x = pj.pieces[k];
    if (!x) return { ok: false, error: 'Piece not found' };
    if (p.op === 'undo') { if (x.done.length) x.done.pop(); } else if (x.done.length < x.qty) x.done.push({ at: now_(), by: by });
    pj.updated = now_(); store.put(key, pj);
    store.log([now_(), pj.code, p.op === 'undo' ? 'Office undo' : 'Office marked cut', by, x.name, p.op === 'undo' ? '' : x.name, p.op === 'undo' ? x.name : '', stats_(pj).b]);
    return { ok: true, project: pj };
  }

  if (a === 'delete') {
    if (!me.admin) return { ok: false, error: 'Only the office can remove projects' };
    store.del(key); store.log([now_(), pj.code, 'Removed from monitor', by, '', '', '', '']); return { ok: true };
  }

  return { ok: false, error: 'Unknown action' };
}

/* for local testing only (ignored by Google) */
if (typeof module !== 'undefined') module.exports = { handle_, stats_, nrm_, nkey_, PIN };
