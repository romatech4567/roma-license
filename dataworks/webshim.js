/* Browser replacement for the desktop bridge. Data stays in this browser (IndexedDB). */
(function () {
'use strict';
const SERVER = 'https://roma-license.roma-tech4567.workers.dev', PRODUCT = 'dataworks', GRACE = 7, VER = '1.1.0-web';
const PUB = {"key_ops":["verify"],"ext":true,"kty":"EC","x":"ahfvAD1Y77s0zq_dzWaGYygKrg-oD5OFnSgSznmTJoE","y":"dEsiE7sP5kpBRL31DFI1O_ulXMQamBLhH_g5VzVS0R4","crv":"P-256"};
let dbp; const db = () => dbp || (dbp = new Promise((res, rej) => { const r = indexedDB.open('romadw', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }));
async function kv(mode, fn) { const d = await db(); return new Promise((res, rej) => { const tx = d.transaction('kv', mode), st = tx.objectStore('kv'), rq = fn(st); tx.oncomplete = () => res(rq && rq.result); tx.onerror = () => rej(tx.error); }); }
const get = k => kv('readonly', s => s.get(k)), set = (k, v) => kv('readwrite', s => s.put(v, k)), del = k => kv('readwrite', s => s.delete(k));
const b64u = s => { s = s.replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; const b = atob(s), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; };
const utf8 = u => new TextDecoder().decode(u);
const today = () => new Date().toISOString().slice(0, 10);
let pk; const pubKey = async () => pk || (pk = await crypto.subtle.importKey('jwk', PUB, { name: 'ECDSA', namedCurve: 'P-256' }, false, ['verify']));
const verifySigned = async (p, s) => crypto.subtle.verify({ name: 'ECDSA', hash: 'SHA-256' }, await pubKey(), b64u(s), b64u(p));
let HW = '';
async function hwId() { if (HW) return HW; let id = await get('hwid'); if (!id) { const a = crypto.getRandomValues(new Uint8Array(6)); id = [...a].map(x => x.toString(16).padStart(2, '0')).join('').toUpperCase(); id = id.slice(0, 4) + '-' + id.slice(4, 8) + '-' + id.slice(8, 12); await set('hwid', id); } return HW = id; }
async function parseKey(key) { try { key = String(key).replace(/\s+/g, ''); if (!key.startsWith('RDW1-')) return null; const [p, s] = key.slice(5).split('.'); if (!p || !s || !(await verifySigned(p, s))) return null; const d = JSON.parse(utf8(b64u(p))); return d.prod === PRODUCT ? { key, d } : null; } catch (e) { return null; } }
async function post(path, body) { const c = new AbortController(), t = setTimeout(() => c.abort(), 8000); try { const r = await fetch(SERVER + path, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body), signal: c.signal, cache: 'no-store' }); if (!r.ok) throw new Error('http'); return await r.json(); } finally { clearTimeout(t); } }
const nonce = () => [...crypto.getRandomValues(new Uint8Array(8))].map(x => x.toString(16).padStart(2, '0')).join('');
const loadS = async () => (await get('lic')) || {}; const saveS = S => set('lic', S);
async function refresh(opts) {
  opts = opts || {}; const S = await loadS(), hw = await hwId();
  if (S.key) { const n = nonce(); try { const o = await post('/api/check', { key: S.key, dev: hw, prod: PRODUCT, ver: VER, n }); if (o.st === 'invalid') S.kst = { st: 'invalid', ok: Date.now() }; else { if (!o.p || !o.s || !(await verifySigned(o.p, o.s))) return; const d = JSON.parse(utf8(b64u(o.p))); if (d.type !== 'chk' || d.prod !== PRODUCT || d.n !== n || Math.abs(Date.now() - d.t) > 2 * 864e5) return; S.kst = { st: d.st, plan: d.plan, f: d.f || [], e: d.e || '', g: d.g || 0, msg: d.msg || '', ok: Date.now(), sv: d.t }; } await saveS(S); } catch (e) {} return; }
  const n = nonce(), body = { hw, prod: PRODUCT, ver: VER, n }; if (opts.trial) body.trial = 1; else if (opts.request) { body.req = 1; body.name = String(opts.request.name || '').slice(0, 80); body.phone = String(opts.request.phone || '').slice(0, 30); }
  try { const o = await post('/api/act', body); if (!o.p || !o.s || !(await verifySigned(o.p, o.s))) return; const d = JSON.parse(utf8(b64u(o.p))); if (d.type !== 'act' || d.prod !== PRODUCT || d.hw !== hw || d.n !== n) return; if (Math.abs(Date.now() - d.t) > 2 * 864e5) { S.clockErr = 1; await saveS(S); return; } delete S.clockErr; S.act = { st: d.st, plan: d.plan, f: d.f || [], e: d.e || '', g: d.g || 0, td: d.td || 0, msg: d.msg || '', req: d.req || 0, ok: Date.now(), sv: d.t }; await saveS(S); } catch (e) {}
}
async function state() {
  const S = await loadS(), t = today(), hw = await hwId();
  const back = !!S.lastSeen && t < S.lastSeen && (new Date(S.lastSeen) - new Date(t)) > 864e5;
  if (!back && (!S.lastSeen || t > S.lastSeen)) { S.lastSeen = t; await saveS(S); }
  const out = (state, x) => Object.assign({ state, locked: !['trial', 'active'].includes(state), plan: '', feats: [], exp: '', days: undefined, req: 0, trialDays: 0, why: '', hw }, x || {});
  if (back) return out('bad', { why: 'System date moved back' });
  if (S.key) { const k = S.kst; let kd = {}; try { kd = JSON.parse(utf8(b64u(S.key.slice(5).split('.')[0]))); } catch (e) {}
    const e = (k && k.e !== undefined ? k.e : kd.e) || '', f = (k && k.f) || kd.f || [], plan = (k && k.plan) || kd.p || '';
    if (k && (k.st === 'invalid' || k.st === 'revoked')) return out('bad', { why: 'Key revoked or invalid' });
    if (k && k.st === 'suspended') return out('suspended', { plan, why: k.msg });
    const days = e ? Math.ceil((new Date(e) - new Date(t)) / 864e5) : undefined; if (e && days < 0) return out('expired', { plan, exp: e, days });
    const last = k ? k.ok : S.kok, g = (k && k.g) || GRACE; if (Date.now() - last > g * 864e5) return out('offline', { plan, why: 'Connect to the internet to verify the license' });
    return out('active', { plan, feats: f, exp: e, days }); }
  const a = S.act; if (!a) return out('offline', { why: S.clockErr ? 'Fix the system date and time' : 'Internet needed the first time' });
  if (a.st === 'pending') return out('pending', { req: a.req, trialDays: a.td });
  if (a.st === 'suspended') return out('suspended', { plan: a.plan, req: a.req, why: a.msg });
  const sv = new Date(a.sv).toISOString().slice(0, 10), eff = t > sv ? t : sv, days = a.e ? Math.ceil((new Date(a.e) - new Date(eff)) / 864e5) : undefined;
  if (a.e && days < 0) return out('expired', { plan: a.plan, exp: a.e, days, req: a.req, why: a.st === 'trial' ? 'Trial ended' : 'Subscription ended' });
  if (Date.now() - a.ok > (a.g || GRACE) * 864e5) return out('offline', { plan: a.plan, why: 'Connect to the internet to verify the license' });
  return out(a.st === 'trial' ? 'trial' : 'active', { plan: a.plan, feats: a.f, exp: a.e, days, req: a.req });
}
function dl(name, blob) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000); }
const b64blob = b => { const u = atob(b), a = new Uint8Array(u.length); for (let i = 0; i < u.length; i++) a[i] = u.charCodeAt(i); return new Blob([a]); };
window.native = {
  load: async k => { const v = await get('f_' + k); return v == null ? null : v; },
  save: (k, v) => set('f_' + k, v).then(() => true), remove: k => del('f_' + k).then(() => true),
  openFile: filters => new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.accept = (filters && filters[0] ? filters[0].extensions : ['xlsx', 'xls', 'csv', 'txt']).map(e => '.' + e).join(','); i.onchange = () => { const f = i.files[0]; if (!f) return res(null); const r = new FileReader(); r.onload = () => res({ name: f.name, b64: r.result.split(',')[1] }); r.readAsDataURL(f); }; i.oncancel = () => res(null); i.click(); }),
  saveFile: async (name, b64) => { dl(name, b64blob(b64)); return 'Downloads/' + name; },
  printPdf: async (html, name) => new Promise(res => { const f = document.createElement('iframe'); f.style.cssText = 'position:fixed;width:0;height:0;border:0;right:0;bottom:0'; document.body.appendChild(f); f.onload = () => setTimeout(() => { const old = document.title; try { f.contentWindow.focus(); f.contentWindow.print(); } catch (e) {} setTimeout(() => { f.remove(); res(name + ' (print / Save as PDF)'); }, 1000); }, 500); f.srcdoc = html; }),
  device: hwId, version: async () => VER,
  licState: state, licRefresh: async o => { await refresh(o); return state(); },
  licKey: async k => { const p = await parseKey(k); if (!p) return Object.assign({ ok: false }, await state()); const S = await loadS(); S.key = p.key; S.kok = Date.now(); delete S.kst; await saveS(S); await refresh(); return Object.assign({ ok: true }, await state()); }
};
})();
