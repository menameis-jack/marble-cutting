/**
 * Marble Cutting Monitor — online store
 * Designed & Developed by Thady Juinio © 2026
 *
 * Paste this whole file into Google Apps Script (Extensions ▸ Apps Script in a Google Sheet),
 * change the PIN below, then Deploy ▸ New deployment ▸ Web app
 *   Execute as: Me      Who has access: Anyone
 * Copy the Web app URL into Marble Cutting List Prep ▸ Online monitor.
 */
const PIN = '1234';          // ← change this to your team PIN (the same PIN goes into the app)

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
function sheetStore_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Projects') || ss.insertSheet('Projects');
  const lg = ss.getSheetByName('Log') || ss.insertSheet('Log');
  if (sh.getLastRow() === 0) sh.appendRow(['Key', 'Project code', 'Project', 'Total', 'Cut', 'Balance', 'Updated', 'Data (do not edit)']);
  if (lg.getLastRow() === 0) lg.appendRow(['Time', 'Project code', 'Action', 'By', 'Pieces', 'Cut', 'Back to balance', 'Balance after']);
  const rows = () => sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues() : [];
  return {
    all() { const o = {}; rows().forEach(r => { try { o[r[0]] = JSON.parse(r[7]); } catch (e) {} }); return o; },
    get(k) { const r = rows().find(r => r[0] === k); return r ? JSON.parse(r[7]) : null; },
    put(k, pj) {
      const st = stats_(pj), line = [k, pj.code, [pj.name, pj.location].filter(String).join(' · '), st.t, st.c, st.b, pj.updated, JSON.stringify(pj)];
      const i = rows().findIndex(r => r[0] === k);
      if (i >= 0) sh.getRange(i + 2, 1, 1, 8).setValues([line]); else sh.appendRow(line);
    },
    del(k) { const i = rows().findIndex(r => r[0] === k); if (i >= 0) sh.deleteRow(i + 2); },
    log(a) { lg.appendRow(a); }
  };
}

/* ===================== logic (pure — no Google services) ===================== */
function nrm_(x) { return String(x || '').toUpperCase().replace(/\s+/g, '').replace(/[‐–—]/g, '-'); }
function stats_(pj) { let t = 0, c = 0; Object.keys(pj.pieces || {}).forEach(k => { const x = pj.pieces[k]; t += x.qty; c += Math.min(x.qty, x.done.length); }); return { t: t, c: c, b: t - c }; }
function now_() { const d = new Date(), z = n => String(n).padStart(2, '0'); return z(d.getDate()) + '/' + z(d.getMonth() + 1) + '/' + d.getFullYear() + ' ' + z(d.getHours()) + ':' + z(d.getMinutes()); }

function handle_(p, store) {
  if (String(p.pin || '') !== String(PIN)) return { ok: false, error: 'Wrong PIN' };
  const a = String(p.action || '');
  if (a === 'ping') return { ok: true, time: now_() };
  if (a === 'all') return { ok: true, projects: store.all() };
  const key = nrm_(p.code || (p.project && p.project.code));
  if (!key) return { ok: false, error: 'Project code missing' };

  if (a === 'project') { const pj = store.get(key); return pj ? { ok: true, project: pj } : { ok: false, error: 'Project code ' + p.code + ' is not registered' }; }

  if (a === 'register') {
    const inc = p.project || {}, old = store.get(key), pieces = {}, lost = [];
    Object.keys(inc.pieces || {}).forEach(k => {
      const x = inc.pieces[k];
      pieces[nrm_(k)] = { name: String(x.name || k), qty: Math.max(1, parseInt(x.qty, 10) || 1), done: [], size: x.size || '', mat: x.mat || '', view: x.view || '' };
    });
    if (old) Object.keys(old.pieces).forEach(k => { const o = old.pieces[k]; if (pieces[k]) pieces[k].done = o.done.slice(0, pieces[k].qty); else if (o.done.length) lost.push(o.name); });
    const pj = { code: String(inc.code), name: inc.name || '', location: inc.location || '', client: inc.client || '', registered: old ? old.registered : now_(), updated: now_(), pieces: pieces };
    store.put(key, pj);
    store.log([now_(), pj.code, old ? 'Updated list' : 'Registered list', p.by || '', Object.keys(pieces).length + ' marks', '', '', stats_(pj).b]);
    return { ok: true, project: pj, lost: lost, isNew: !old };
  }

  const pj = store.get(key);
  if (!pj) return { ok: false, error: 'Project code ' + p.code + ' is not registered' };

  if (a === 'report') {
    const mode = p.mode === 'done' ? 'done' : 'bal', keys = (p.keys || []).map(nrm_), by = String(p.by || ''), at = String(p.at || now_());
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

  if (a === 'set') {
    const k = nrm_(p.key), x = pj.pieces[k];
    if (!x) return { ok: false, error: 'Piece not found' };
    if (p.op === 'undo') { if (x.done.length) x.done.pop(); } else if (x.done.length < x.qty) x.done.push({ at: now_(), by: String(p.by || 'office') });
    pj.updated = now_(); store.put(key, pj);
    store.log([now_(), pj.code, p.op === 'undo' ? 'Office undo' : 'Office marked cut', p.by || 'office', x.name, p.op === 'undo' ? '' : x.name, p.op === 'undo' ? x.name : '', stats_(pj).b]);
    return { ok: true, project: pj };
  }

  if (a === 'delete') { store.del(key); store.log([now_(), pj.code, 'Removed from monitor', p.by || '', '', '', '', '']); return { ok: true }; }

  return { ok: false, error: 'Unknown action' };
}

/* for local testing only (ignored by Google) */
if (typeof module !== 'undefined') module.exports = { handle_, stats_, nrm_, PIN };
