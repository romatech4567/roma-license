(function () {
'use strict';
const C = window.Core, N = window.native || null, FREE_LIMIT = 300, PAGE = 100;
const S = { prefs: { theme: 'light', cur: 'EGP', dfmt: 'iso', company: '', logo: '' }, lang: 'ar', tab: 'home', idx: [], ds: null, page: 0, q: '', hist: [], lic: { locked: true }, dev: '', ver: '', work: { me: '', projects: [] }, msg: '', msgCls: '', entry: { mode: 'normal', pass: 1, first: null, vals: [], bad: [], n: 0, ok: 0, t0: 0, last: null }, pv: { g: 0, v: -1, a: 'sum', s: -1, ch: 'bar' }, ck: {}, timer: null, chart: null };
const t = (k, p) => { let s = (window.I18N[S.lang] && window.I18N[S.lang][k]) || window.I18N.en[k] || k; if (p) for (const x in p) s = s.split('{' + x + '}').join(p[x]); return s; };
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const $ = (s, r) => (r || document).querySelector(s), $$ = (s, r) => [...(r || document).querySelectorAll(s)];
const store = {
  async get(k) { if (N) { const v = await N.load(k); return v ? JSON.parse(v) : null; } const v = localStorage.getItem('dw_' + k); return v ? JSON.parse(v) : null; },
  async set(k, v) { const s = JSON.stringify(v); if (N) return N.save(k, s); localStorage.setItem('dw_' + k, s); },
  async del(k) { if (N) return N.remove(k); localStorage.removeItem('dw_' + k); }
};
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const rtl = () => S.lang === 'ar';
const limit = () => Infinity;
const locked = () => N && (!S.lic || S.lic.locked !== false);
const has = f => { const L = S.lic || {}; if (L.locked) return false; if (f === 'std') return true; const fs = L.feats || []; if (L.state === 'trial' && !fs.length) return true; return fs.includes('pro') || fs.includes('team'); };
const needPro = () => `<div class="msg warn">${t('needPro')}</div>`;
function say(m, cls) { S.msg = m; S.msgCls = cls || ''; }
async function saveDs() { if (!S.ds) return; await store.set('ds_' + S.ds.id, S.ds); const m = S.idx.find(x => x.id === S.ds.id); if (m) { m.rows = S.ds.rows.length; m.cols = S.ds.cols.length; m.name = S.ds.name; } await store.set('index', S.idx); }
function snap() { if (!S.ds) return; S.hist.push(JSON.stringify({ cols: S.ds.cols, rows: S.ds.rows })); if (S.hist.length > 15) S.hist.shift(); }
function b64ToBytes(b) { const s = atob(b), a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; }
function bytesToB64(u) { let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(s); }
function fromAOA(aoa, header, name) {
  aoa = aoa.filter(r => r && r.some(c => c !== '' && c != null)); if (!aoa.length) return null;
  const w = Math.max(...aoa.map(r => r.length));
  aoa = aoa.map(r => { const x = []; for (let i = 0; i < w; i++) x.push(r[i] == null ? '' : (r[i] instanceof Date ? C.isoDate(r[i]) : r[i])); return x; });
  let cols = header ? aoa.shift().map((c, i) => String(c || '').trim() || 'Col ' + (i + 1)) : aoa[0].map((_, i) => 'Col ' + (i + 1));
  const seen = {}; cols = cols.map(c => { seen[c] = (seen[c] || 0) + 1; return seen[c] > 1 ? c + ' ' + seen[c] : c; });
  return { id: uid(), name: name || 'Data', cols, rows: aoa, created: Date.now() };
}
async function adopt(ds) {
  if (!ds) return;
  if (ds.rows.length > limit()) { ds.rows = ds.rows.slice(0, limit()); say(t('limit', { n: FREE_LIMIT }), 'warn'); } else say(t('done'));
  S.ds = ds; S.hist = []; S.page = 0; S.q = ''; S.idx.push({ id: ds.id, name: ds.name, rows: ds.rows.length, cols: ds.cols.length }); await saveDs(); S.tab = 'data'; render();
}
async function pasteConvert() {
  const txt = $('#pasteBox').value; if (!txt.trim()) return;
  const aoa = txt.replace(/\r/g, '').split('\n').filter(l => l.length).map(l => l.split(l.includes('\t') ? '\t' : (l.includes(';') ? ';' : ',')));
  await adopt(fromAOA(aoa, $('#pasteHdr').checked, 'Paste ' + new Date().toISOString().slice(0, 10)));
}
function wbOf(ds) { const ws = XLSX.utils.aoa_to_sheet([ds.cols].concat(ds.rows)); const wb = XLSX.utils.book_new(); if (rtl()) ws['!views'] = [{ RTL: true }]; XLSX.utils.book_append_sheet(wb, ws, 'Data'); if (rtl()) wb.Workbook = { Views: [{ RTL: true }] }; return wb; }
async function exportAs(kind) {
  if (!S.ds) return; let out, ext, filt;
  if (kind === 'xlsx') { out = bytesToB64(window.ExcelJS ? await xlsxStyled(S.ds) : new Uint8Array(XLSX.write(wbOf(S.ds), { type: 'array', bookType: 'xlsx' }))); ext = 'xlsx'; filt = [{ name: 'Excel', extensions: ['xlsx'] }]; }
  else { const csv = '\uFEFF' + XLSX.utils.sheet_to_csv(wbOf(S.ds).Sheets.Data); out = bytesToB64(new TextEncoder().encode(csv)); ext = 'csv'; filt = [{ name: 'CSV', extensions: ['csv'] }]; }
  const p = N && await N.saveFile(S.ds.name + '.' + ext, out, filt); if (p) say(t('pdfSaved') + ': ' + p);
  render();
}
/* ---------- views ---------- */
const IC = { transform: '<path d="M4 7h12M13 4l3 3-3 3M20 17H8M11 14l-3 3 3 3"/>', filter: '<path d="M3 5h18l-7 8v6l-4-2v-4z"/>', home: '<path d="M3 11l9-8 9 8v10a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>', data: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M9 4v16"/>', clean: '<path d="M12 3l1.8 4.6L18.5 9l-4.7 1.4L12 15l-1.8-4.6L5.5 9l4.7-1.4z"/><path d="M19 15l.8 2 2 .8-2 .8-.8 2-.8-2-2-.8 2-.8z"/>', check: '<path d="M9 12l2 2 4-4"/><path d="M12 3l7 3v6c0 4.5-3 8-7 9-4-1-7-4.5-7-9V6z"/>', entry: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>', analyze: '<path d="M4 20V10M10 20V4M16 20v-8M22 20H2"/>', report: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M9 13h6M9 17h6"/>', work: '<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M8 7V5a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2M3 13h18"/>', settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>', upload: '<path d="M12 16V4M7 9l5-5 5 5M4 20h16"/>', paste: '<rect x="8" y="3" width="8" height="4" rx="1"/><path d="M16 5h2a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h2"/>', moon: '<path d="M21 13A9 9 0 1 1 11 3a7 7 0 0 0 10 10z"/>', sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>', lock: '<rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>', copy: '<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/>', db: '<ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v14c0 1.7 3.6 3 8 3s8-1.3 8-3V5M4 12c0 1.7 3.6 3 8 3s8-1.3 8-3"/>', user: '<circle cx="12" cy="8" r="4"/><path d="M4 21c0-4 4-6 8-6s8 2 8 6"/>', star: '<path d="M12 2l3 6.5 7 .8-5.2 4.7 1.5 7L12 17.8 5.7 21l1.5-7L2 9.3l7-.8z"/>', shield: '<path d="M12 3l7 3v6c0 4.5-3 8-7 9-4-1-7-4.5-7-9V6z"/>', rows: '<path d="M4 6h16M4 12h16M4 18h16"/>' };
const icon = n => `<svg class="i" viewBox="0 0 24 24">${IC[n] || ''}</svg>`;
const LOGO = `<svg class="lg" viewBox="0 0 64 64"><rect width="64" height="64" rx="16" fill="#13295a"/><rect x="12" y="38" width="9" height="14" rx="2.5" fill="#fff"/><rect x="25" y="28" width="9" height="24" rx="2.5" fill="#fff"/><rect x="38" y="33" width="9" height="19" rx="2.5" fill="#fff"/><rect x="51" y="14" width="0" height="0"/><path d="M13 26l14-10 10 6 15-12" stroke="#f5b82e" stroke-width="4.5" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
const fmtDate = iso => { if (!iso) return ''; const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/); if (!m) return iso; return S.prefs.dfmt === 'dmy' ? m[3] + '/' + m[2] + '/' + m[1] : S.prefs.dfmt === 'mdy' ? m[2] + '/' + m[3] + '/' + m[1] : iso; };
function applyTheme() { document.documentElement.setAttribute('data-theme', S.prefs.theme === 'dark' ? 'dark' : 'light'); }
async function savePrefs() { await store.set('prefs', S.prefs); applyTheme(); }

const TABS = ['home', 'data', 'clean', 'check', 'entry', 'analyze', 'report', 'work', 'settings'];
function needDs(inner) { return S.ds ? inner() : `<div class="card mut">${t('noData')}</div>`; }
function colOpts(sel, none) { return (none ? `<option value="-1">${t('none')}</option>` : '') + S.ds.cols.map((c, i) => `<option value="${i}" ${+sel === i ? 'selected' : ''}>${esc(c)}</option>`).join(''); }
function vHome() {
  const tr = S.idx.reduce((a, d) => a + d.rows, 0), L = S.lic || {};
  const list = S.idx.map(d => `<div class="ds"><div><b>${esc(d.name)}</b> <span class="mut">${d.rows} ${t('rows')} · ${d.cols} ${t('cols')}</span></div><div class="row" style="margin:0"><button class="b" data-act="openDs" data-id="${d.id}">${t('open')}</button><button class="b g" data-act="renDs" data-id="${d.id}">${t('rename')}</button><button class="b r" data-act="delDs" data-id="${d.id}">${t('del')}</button></div></div>`).join('') || `<span class="mut">${t('noData')}</span>`;
  return `<div class="kpis"><div class="kpi"><div class="ic">${icon('db')}</div><div><b>${S.idx.length}</b><span>${t('kDs')}</span></div></div><div class="kpi"><div class="ic">${icon('rows')}</div><div><b>${C.fmt(tr, S.lang)}</b><span>${t('kRows')}</span></div></div><div class="kpi"><div class="ic">${icon('data')}</div><div><b style="font-size:16px">${S.ds ? esc(S.ds.name) : t('noDs')}</b><span>${t('kCur')}</span></div></div><div class="kpi"><div class="ic">${icon('star')}</div><div><b style="font-size:16px">${esc(L.plan || '—')}</b><span>${t('kPlan')}${L.days != null ? ' · ' + t('daysLeft', { n: L.days }) : ''}</span></div></div></div>
  <h3>${t('quickT')}</h3><div class="quick"><button class="qa" data-act="import"><div class="ic">${icon('upload')}</div><div><b>${t('importFile')}</b><span>${t('qaImportS')}</span></div></button><button class="qa" data-act="goPaste"><div class="ic">${icon('paste')}</div><div><b>${t('paste')}</b><span>${t('pasteHint').slice(0, 38)}</span></div></button><button class="qa" data-act="goTab" data-tab2="entry"><div class="ic">${icon('entry')}</div><div><b>${t('entry')}</b><span>${t('qaEntryS')}</span></div></button><button class="qa" data-act="goTab" data-tab2="analyze"><div class="ic">${icon('analyze')}</div><div><b>${t('analyze')}</b><span>${t('qaAnalyzeS')}</span></div></button></div>
  <div class="card"><h3 style="margin-top:0">${t('tplT')}</h3><div class="mut" style="margin-bottom:8px">${t('tplHint')}</div><div class="row">${Object.keys(Ops.TEMPLATES).map(k => `<button class="b g" data-act="tplNew" data-k="${k}">${t('tpl_' + k)}</button>`).join('')}</div></div>
  <div class="card"><h3>${icon('db')} ${t('datasets')}</h3>${list}</div>`;
}
function vData() {
  const paste = `<div class="card"><h3 style="margin-top:0">${t('paste')}</h3><textarea id="pasteBox" placeholder="${esc(t('pasteHint'))}"></textarea><div class="row"><label><input type="checkbox" id="pasteHdr" checked> ${t('firstHeader')}</label><button class="b" data-act="pasteGo">${t('pasteGo')}</button></div></div>`;
  const top = `${importPanel()}<div class="row"><button class="b y" data-act="import">${t('importFile')}</button><button class="b g" data-act="importOpts">${t('imT')}</button><button class="b" data-act="exportXlsx">${t('exportXlsx')}</button><button class="b g" data-act="exportCsv">${t('exportCsv')}</button><button class="b g" data-act="addRow">${t('addRow')}</button><button class="b g" data-act="addCol">${t('addCol')}</button><button class="b g" data-act="undo" ${S.hist.length ? '' : 'disabled'}>${t('undo')}</button></div>`;
  if (!S.ds) return `<h2>${t('data')}</h2>${top}${paste}`;
  const ds = S.ds, q = S.q ? C.keyOf(S.q) : '';
  let ids = S.flt.length ? Ops.matchRows(ds, S.flt, true) : ds.rows.map((_, i) => i); if (q) ids = ids.filter(i => ds.rows[i].some(c => C.keyOf(c).includes(q)));
  const pages = Math.max(1, Math.ceil(ids.length / PAGE)); S.page = Math.min(S.page, pages - 1);
  const slice = ids.slice(S.page * PAGE, S.page * PAGE + PAGE);
  const hl = S.ck.hl || {};
  const vis = ds.cols.map((_, i) => i).filter(i => !S.hide.includes(ds.cols[i]));
  const th = '<th>#</th>' + vis.map(i => `<th>${esc(ds.cols[i])}<span class="srt" data-act="sortCol" data-c="${i}" data-dir="asc" title="${esc(t('sortAsc'))}">▲</span><span class="srt" data-act="sortCol" data-c="${i}" data-dir="desc" title="${esc(t('sortDesc'))}">▼</span></th>`).join('');
  const tr = slice.map(r => `<tr><td class="rn">${r + 1}</td>${vis.map(c => { const v = ds.rows[r][c]; return `<td class="${hl[r + ':' + c] ? 'bad' : ''}"><input data-r="${r}" data-c="${c}" value="${esc(v)}"></td>`; }).join('')}</tr>`).join('');
  return `<h2>${esc(ds.name)} <small class="mut">${ds.rows.length} ${t('rows')} · ${ds.cols.length} ${t('cols')}${S.flt.length ? ' · ' + ids.length + ' ' + t('fltShown') : ''}</small></h2>${top}${filterBar()}<div class="row"><input id="q" placeholder="${esc(t('search'))}" value="${esc(S.q)}"></div>
  <div class="grid"><table><thead><tr>${th}</tr></thead><tbody>${tr}</tbody></table></div>
  <div class="pg"><button class="b g" data-act="pg" data-d="-1">‹</button>${t('page')} ${S.page + 1} / ${pages}<button class="b g" data-act="pg" data-d="1">›</button></div>${S.ds.rows.length ? '' : paste}`;
}
function colPick(id) { return `<div class="row"><label><input type="checkbox" id="${id}All" checked> ${t('allCols')}</label></div><div id="${id}List">${S.ds.cols.map((c, i) => `<label class="chk"><input type="checkbox" class="${id}c" value="${i}"> ${esc(c)}</label>`).join('')}</div>`; }
function pickedCols(id) { if ($('#' + id + 'All') && $('#' + id + 'All').checked) return S.ds.cols.map((_, i) => i); return $$('.' + id + 'c:checked').map(x => +x.value); }
function vClean() {
  return `` + needDs(() => `<div class="card"><h3 style="margin-top:0">${t('colsToApply')}</h3>${colPick('cl')}
  <label class="chk"><input type="checkbox" id="oTrim" checked> ${t('opTrim')}</label><label class="chk"><input type="checkbox" id="oAr" checked> ${t('opArabic')}</label><label class="chk"><input type="checkbox" id="oDg" checked> ${t('opDigits')}</label><label class="chk"><input type="checkbox" id="oTt"> ${t('opTitle')}</label><label class="chk"><input type="checkbox" id="oEm" checked> ${t('opEmpty')}</label>
  <div class="row"><button class="b y" data-act="runClean">${t('runClean')}</button><button class="b g" data-act="undo" ${S.hist.length ? '' : 'disabled'}>${t('undo')}</button></div></div>
  <div class="card"><h3 style="margin-top:0">${t('opDups')}</h3><div class="mut">${t('dupCols')}</div>${colPick('dp')}${has('pro') ? `<label class="chk"><input type="checkbox" id="dpFz"> ${t('fuzzy')}</label>` : ''}
  <div class="row"><button class="b" data-act="findDups">${t('findDups')}</button>${S.dupGroups ? `<button class="b r" data-act="rmDups" ${S.dupGroups.length ? '' : 'disabled'}>${t('removeDupsKeep')}</button>` : ''}</div>
  ${S.dupGroups ? `<div class="msg ${S.dupGroups.length ? 'warn' : ''}">${S.dupGroups.length} ${t('dupFound')}</div>${S.dupGroups.slice(0, 15).map(g => `<div class="mut">${g.map(i => i + 1).join(', ')}: ${esc(S.ds.rows[g[0]].slice(0, 3).join(' | '))}</div>`).join('')}` : ''}</div>`);
}
const CHKTYPES = ['required', 'nid', 'phone', 'email', 'date', 'number'];
function vCheck() {
  return `` + needDs(() => {
    const rows = S.ds.cols.map((c, i) => { const ty = S.ck.types && S.ck.types[i] || (S.ds.rules && S.ds.rules[c]) || (C.detectType(S.ds.rows.map(r => r[i])).replace('text', 'required')); return `<tr><td style="padding:6px 8px">${esc(c)}</td><td><select class="ckt" data-c="${i}"><option value="">—</option>${CHKTYPES.map(x => `<option value="${x}" ${ty === x ? 'selected' : ''}>${t('t_' + x)}</option>`).join('')}</select></td></tr>`; }).join('');
    const iss = S.ck.issues;
    return `<div class="card"><table><thead><tr><th>${t('colName')}</th><th>${t('type')}</th></tr></thead><tbody>${rows}</tbody></table>
    <div class="row" style="margin-top:10px"><button class="b y" data-act="runCheck">${t('runCheck')}</button><button class="b" data-act="fixPhones">${t('fixPhones')}</button><button class="b" data-act="extractNid">${t('extractNid')}</button></div></div>
    ${iss ? (iss.length ? `<div class="msg bad">${iss.length} ${t('issues')}</div><div class="card">${iss.slice(0, 200).map(x => `<div class="ds"><span>#${x.r + 1} · ${esc(S.ds.cols[x.c])}: <b>${esc(S.ds.rows[x.r][x.c])}</b> <span class="mut">${t(x.why)}</span></span><button class="b g" data-act="jumpCell" data-r="${x.r}" data-c="${x.c}">${t('jump')}</button></div>`).join('')}</div>` : `<div class="msg">${t('allGood')}</div>`) : ''}`;
  });
}
function validate(type, v) {
  const s = v == null ? '' : String(v); if (type === 'required') return C.trimAll(s) ? null : 'r_empty';
  if (!C.trimAll(s)) return null;
  if (type === 'nid') { const r = C.nationalId(s); return r.ok ? null : 'r_' + r.reason; }
  if (type === 'phone') return C.phoneEG(s).ok ? null : 'r_bad';
  if (type === 'email') return C.EMAIL.test(C.trimAll(s)) ? null : 'r_bad';
  if (type === 'date') return C.parseDate(s) ? null : 'r_bad';
  if (type === 'number') return isNaN(C.toNum(s)) ? 'r_bad' : null; return null;
}
function runCheck() {
  S.ck.types = {}; $$('.ckt').forEach(s => S.ck.types[+s.dataset.c] = s.value);
  const iss = [], hl = {};
  S.ds.rows.forEach((r, ri) => S.ds.cols.forEach((_, c) => { const ty = S.ck.types[c]; if (!ty) return; const w = validate(ty, r[c]); if (w) { iss.push({ r: ri, c, why: w }); hl[ri + ':' + c] = 1; } }));
  S.ck.issues = iss; S.ck.hl = hl; render();
}
function vEntry() {
  return `` + needDs(() => {
    const E = S.entry, mins = E.t0 ? (Date.now() - E.t0) / 3600000 : 0;
    const flds = S.ds.cols.map((c, i) => entryFld(c, i)).join('');
    return `<div class="card"><div class="row"><label>${t('mode')}: <select id="eMode"><option value="normal" ${E.mode === 'normal' ? 'selected' : ''}>${t('normal')}</option>${has('pro') ? `<option value="dbl" ${E.mode === 'dbl' ? 'selected' : ''}>${t('dbl')}</option>` : ''}</select></label>
    <span class="stat"><b>${E.n}</b>${t('recs')}</span><span class="stat"><b>${mins > 0 && E.n ? Math.round(E.n / mins) : 0}</b>${t('recHour')}</span>${E.mode === 'dbl' ? `<span class="stat"><b>${E.n ? Math.round(E.ok / E.n * 100) : 100}%</b>${t('acc')}</span>` : ''}</div>
    ${E.mode === 'dbl' ? `<div class="msg warn">${E.pass === 1 ? t('pass1') : t('pass2')}</div>` : ''}${E.msg ? `<div class="msg ${E.msgBad ? 'bad' : ''}">${E.msg}</div>` : ''}
    <div class="mut" style="margin-bottom:8px">${t('entryHelp')}</div>${flds}<button class="b y" data-act="saveRec">${t('saveRec')}</button></div>${entryCfgCard()}`;
  });
}
function entryCollect() { return $$('.ef').map(i => i.value); }
async function entrySave() {
  const E = S.entry, v = entryCollect(); if (!v.some(x => x.trim())) return;
  if (!E.t0) E.t0 = Date.now(); E.msg = ''; E.msgBad = false;
  if (E.mode === 'dbl' && E.pass === 1) { E.first = v; E.pass = 2; E.vals = []; E.bad = []; return render(true); }
  if (E.mode === 'dbl') { const bad = v.map((x, i) => C.trimAll(x) !== C.trimAll(E.first[i]) ? i : -1).filter(i => i >= 0); if (bad.length) { E.bad = bad; E.vals = v; E.msg = t('mismatch'); E.msgBad = true; E.pass = 2; return render(true, bad[0]); } E.ok++; }
  if (S.ds.rows.length >= limit()) { E.msg = t('limit', { n: FREE_LIMIT }); E.msgBad = true; return render(true); }
  snap(); S.ds.rows.push(v.map(x => C.trimAll(x))); await saveDs(); E.n++; E.pass = 1; E.first = null; E.vals = []; E.bad = []; E.msg = t('matchOk') + ' (#' + S.ds.rows.length + ')'; render(true, 0);
}
function numCols() { return S.ds.cols.map((c, i) => ({ i, st: C.colStats(S.ds.rows.map(r => r[i])), n: S.ds.rows.filter(r => !isNaN(C.toNum(r[i]))).length })).filter(x => x.st && x.n >= Math.max(3, S.ds.rows.length * .6) && C.detectType(S.ds.rows.map(r => r[x.i])) === 'number'); }
function pivotData() { const p = S.pv; if (!S.ds || p.g >= S.ds.cols.length) return null; if (p.a !== 'count' && p.v < 0) { const nc = numCols(); if (!nc.length) return null; p.v = nc[0].i; } let rows = S.ds.rows; const dg = p.dg && p.dg !== 'none'; if (dg) rows = rows.map(r => { const x = r.slice(); x[p.g] = Ops.dateGroup(r[p.g], p.dg) || '—'; return x; });
  const pd = C.pivot(rows, p.g, p.v, p.a, p.s); if (dg) pd.rows.sort((a, b) => a.key < b.key ? -1 : a.key > b.key ? 1 : 0); else if (p.top > 0) pd.rows = pd.rows.slice(0, p.top); return pd; }
function summaryLines() {
  const L = [], ds = S.ds; L.push(t('sumRows', { n: ds.rows.length, c: ds.cols.length }));
  const nc = numCols(); const pd = nc.length ? (S.pv.v >= 0 ? C.pivot(ds.rows, S.pv.g, S.pv.v, 'sum') : C.pivot(ds.rows, S.pv.g, nc[0].i, 'sum')) : null;
  if (pd && pd.rows.length > 1) { const tot = pd.rows.reduce((a, r) => a + r.total, 0), vi = S.pv.v >= 0 ? S.pv.v : nc[0].i, top = pd.rows[0], low = pd.rows[pd.rows.length - 1]; L.push(t('sumTop', { g: ds.cols[S.pv.g], v: ds.cols[vi], k: top.key, x: C.fmt(top.total, S.lang), p: tot ? Math.round(top.total / tot * 100) : 0 })); L.push(t('sumLow', { k: low.key, x: C.fmt(low.total, S.lang) })); }
  nc.slice(0, 4).forEach(x => { L.push(t('sumRange', { c: ds.cols[x.i], a: C.fmt(x.st.min, S.lang), b: C.fmt(x.st.max, S.lang), m: C.fmt(x.st.mean, S.lang) })); const o = C.outliers(ds.rows.map(r => r[x.i])); if (o.length) L.push(t('sumOut', { n: o.length, c: ds.cols[x.i] })); });
  ds.cols.forEach((c, i) => { const e = ds.rows.filter(r => !C.trimAll(r[i] == null ? '' : r[i])).length; if (e) L.push(t('sumEmpty', { c, n: e })); });
  return L;
}
function vAnalyze() {
  return `` + needDs(() => {
    const nc = numCols(), p = S.pv;
    const st = nc.length ? `<table><thead><tr><th>${t('colName')}</th><th>${t('count')}</th><th>${t('sum')}</th><th>${t('mean')}</th><th>${t('median')}</th><th>${t('min')}</th><th>${t('max')}</th><th>${t('sd')}</th></tr></thead><tbody>${nc.map(x => `<tr><td style="padding:5px 8px">${esc(S.ds.cols[x.i])}</td>${['count', 'sum', 'mean', 'median', 'min', 'max', 'sd'].map(k => `<td style="padding:5px 8px">${C.fmt(x.st[k], S.lang)}</td>`).join('')}</tr>`).join('')}</tbody></table>` : '';
    const pd = pivotData();
    const ptab = pd ? `<table><thead><tr><th>${esc(S.ds.cols[p.g])}</th>${pd.cols.map(c => `<th>${esc(c || t('total'))}</th>`).join('')}${pd.cols.length > 1 ? `<th>${t('total')}</th>` : ''}</tr></thead><tbody>${pd.rows.slice(0, 200).map(r => `<tr><td style="padding:5px 8px">${esc(r.key)}</td>${r.vals.map(v => `<td style="padding:5px 8px">${C.fmt(v, S.lang)}</td>`).join('')}${pd.cols.length > 1 ? `<td style="padding:5px 8px"><b>${C.fmt(r.total, S.lang)}</b></td>` : ''}</tr>`).join('')}</tbody></table>` : '';
    const outs = nc.map(x => ({ c: x.i, o: C.outliers(S.ds.rows.map(r => r[x.i])) })).filter(x => x.o.length);
    return `${kpiCards()}<div class="card"><h3 style="margin-top:0">${t('stats')}</h3>${st || `<span class="mut">—</span>`}</div>
    <div class="card"><h3 style="margin-top:0">${t('pivotT')}</h3><div class="row"><label>${t('groupBy')} <select id="pvG">${colOpts(p.g)}</select></label><label>${t('valueCol')} <select id="pvV">${colOpts(p.v, true)}</select></label><label>${t('aggr')} <select id="pvA">${['sum', 'count', 'avg', 'min', 'max'].map(a => `<option value="${a}" ${p.a === a ? 'selected' : ''}>${t(a)}</option>`).join('')}</select></label><label>${t('splitBy')} <select id="pvS">${colOpts(p.s, true)}</select></label><label>${t('dateGrp')} <select id="pvD">${[['none','dgNone'],['month','dgMonth'],['quarter','dgQuarter'],['year','dgYear']].map(([k,n]) => `<option value="${k}" ${p.dg === k ? 'selected' : ''}>${t(n)}</option>`).join('')}</select></label><label>${t('topN')} <input id="pvT" type="number" min="0" value="${p.top}" style="max-width:80px"></label><label class="chk"><input type="checkbox" id="pvK" ${p.stk ? 'checked' : ''}> ${t('stacked')}</label><label>${t('chart')} <select id="pvC">${['bar', 'hbar', 'line', 'pie', 'doughnut'].map(a => `<option value="${a}" ${p.ch === a ? 'selected' : ''}>${t(a)}</option>`).join('')}</select></label></div>
    ${pd ? `<canvas id="chart" height="110"></canvas><div class="grid" style="margin-top:10px;max-height:300px">${ptab}</div>` : ''}</div>
    <div class="card"><h3 style="margin-top:0">${t('outT')}</h3>${outs.length ? outs.map(x => `<div>${esc(S.ds.cols[x.c])}: ${x.o.slice(0, 12).map(i => `<a href="#" data-act="jumpCell" data-r="${i}" data-c="${x.c}">#${i + 1} (${esc(S.ds.rows[i][x.c])})</a>`).join(' , ')}</div>`).join('') : `<span class="mut">${t('outNone')}</span>`}</div>
    <div class="card"><h3 style="margin-top:0">${t('summaryT')}</h3>${summaryLines().map(l => `<div style="margin:4px 0">• ${esc(l)}</div>`).join('')}</div>`;
  });
}
function drawChart() {
  const cv = $('#chart'); if (!cv) return; const pd = pivotData(); if (!pd) return; if (S.chart) S.chart.destroy();
  const pal = [S.prefs.theme === 'dark' ? '#6c93ee' : '#0f1f3d', '#f5b82e', '#2e7dd6', '#1f9d63', '#d64545', '#8a5cd0', '#e07a2e', '#3bb3b3'];
  const ch = S.pv.ch, rows = pd.rows.slice(0, S.pv.dg !== 'none' ? 48 : 20), pie = ch === 'pie' || ch === 'doughnut';
  const ds = pie || pd.cols.length <= 1 ? [{ label: S.ds.cols[S.pv.g], data: rows.map(r => r.total), backgroundColor: pie ? rows.map((_, i) => pal[i % 8]) : pal[0], borderColor: pal[0] }] : pd.cols.map((c, i) => ({ label: c || '', data: rows.map(r => r.vals[i]), backgroundColor: pal[i % 8], borderColor: pal[i % 8] }));
  S.chart = new Chart(cv, { type: ch === 'hbar' ? 'bar' : ch, data: { labels: rows.map(r => r.key), datasets: ds }, options: Object.assign({ animation: false, responsive: true, plugins: { legend: { display: pie || pd.cols.length > 1 } } }, ch === 'hbar' ? { indexAxis: 'y' } : {}, S.pv.stk && !pie ? { scales: { x: { stacked: true }, y: { stacked: true } } } : {}) });
}
function vReport() {
  return `` + (!has('pro') ? needPro() : '') + (!has('pro') ? '' : needDs)(() => `<div class="card"><div class="fld"><label>${t('repName')}</label><input id="rpT" value="${esc(S.ds.name)}"></div><div class="fld"><label>${t('repLogo')}</label><input id="rpL" value="${esc(S.prefs.company || S.work.me)}"></div><div class="fld"><label>${t('repBy')}</label><input id="rpB"></div>
  <label class="chk"><input type="checkbox" id="rS" checked> ${t('incStats')}</label><label class="chk"><input type="checkbox" id="rP" checked> ${t('incPivot')}</label><label class="chk"><input type="checkbox" id="rM" checked> ${t('incSummary')}</label><label class="chk"><input type="checkbox" id="rD"> ${t('incTable')}</label>
  <button class="b y" data-act="makeReport">${t('makePdf')}</button></div>`);
}
const PDFCSS = `body{font-family:'Segoe UI','Noto Sans Arabic',Tahoma,sans-serif;color:#1b2433;margin:0;font-size:12px}h1{color:#0f1f3d;margin:0 0 4px}h3{color:#0f1f3d;border-bottom:2px solid #f5b82e;padding-bottom:3px;margin-top:20px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #cfd6e4;padding:4px 7px;text-align:start}th{background:#eef1f8}.hd{background:#0f1f3d;color:#fff;padding:14px 18px;margin-bottom:14px}.hd b{color:#f5b82e;font-size:18px}.m{color:#6b7587}img{max-width:100%}.t{text-align:end}.wm{color:#b00;font-size:10px;margin-top:20px}`;
function shell(inner) { return `<!doctype html><html dir="${rtl() ? 'rtl' : 'ltr'}" lang="${S.lang}"><head><meta charset="utf-8"><style>${PDFCSS}</style></head><body>${inner}</body></html>`; }
async function makeReport() {
  const ds = S.ds, nc = numCols(), pd = $('#rP').checked ? pivotData() : null; let img = '';
  if ($('#rP').checked && pd) { const c = document.createElement('canvas'); c.width = 900; c.height = 360; c.style.display = 'none'; document.body.appendChild(c); const ch = new Chart(c, { type: S.pv.ch, data: { labels: pd.rows.slice(0, 15).map(r => r.key), datasets: [{ label: ds.cols[S.pv.g], data: pd.rows.slice(0, 15).map(r => r.total), backgroundColor: S.pv.ch === 'pie' ? pd.rows.slice(0, 15).map((_, i) => ['#0f1f3d', '#f5b82e', '#2e7dd6', '#1f9d63', '#d64545', '#8a5cd0', '#e07a2e', '#3bb3b3'][i % 8]) : '#0f1f3d', borderColor: '#0f1f3d' }] }, options: { animation: false, responsive: false } }); img = c.toDataURL('image/png'); ch.destroy(); c.remove(); }
  let h = `<div class="hd">${S.prefs.logo ? `<img src="${S.prefs.logo}" style="height:46px;float:inline-end;background:#fff;border-radius:8px;padding:4px">` : ''}<b>${esc($('#rpL').value || t('app'))}</b><h1 style="color:#fff">${esc($('#rpT').value)}</h1><span>${fmtDate(new Date().toISOString().slice(0, 10))}${$('#rpB').value ? ' · ' + t('repBy') + ': ' + esc($('#rpB').value) : ''}</span></div>`;
  if ($('#rM').checked) h += `<h3>${t('summaryT')}</h3>` + summaryLines().map(l => `<div>• ${esc(l)}</div>`).join('');
  if ($('#rS').checked && nc.length) h += `<h3>${t('stats')}</h3><table><tr><th>${t('colName')}</th><th>${t('count')}</th><th>${t('sum')}</th><th>${t('mean')}</th><th>${t('min')}</th><th>${t('max')}</th></tr>${nc.map(x => `<tr><td>${esc(ds.cols[x.i])}</td>${['count', 'sum', 'mean', 'min', 'max'].map(k => `<td>${C.fmt(x.st[k], S.lang)}</td>`).join('')}</tr>`).join('')}</table>`;
  if (pd) h += `<h3>${t('pivotT')}: ${esc(ds.cols[S.pv.g])}</h3>${img ? `<img src="${img}">` : ''}<table><tr><th>${esc(ds.cols[S.pv.g])}</th>${pd.cols.map(c => `<th>${esc(c || t('total'))}</th>`).join('')}${pd.cols.length > 1 ? `<th>${t('total')}</th>` : ''}</tr>${pd.rows.slice(0, 40).map(r => `<tr><td>${esc(r.key)}</td>${r.vals.map(v => `<td>${C.fmt(v, S.lang)}</td>`).join('')}${pd.cols.length > 1 ? `<td><b>${C.fmt(r.total, S.lang)}</b></td>` : ''}</tr>`).join('')}</table>`;
  if ($('#rD').checked) h += `<h3>${t('data')}</h3><table><tr>${ds.cols.map(c => `<th>${esc(c)}</th>`).join('')}</tr>${ds.rows.slice(0, 30).map(r => `<tr>${r.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</table>`;
  const p = N && await N.printPdf(shell(h), ($('#rpT').value || 'report') + '.pdf'); say(p ? t('pdfSaved') + ': ' + p : ''); render();
}
function vWork() {
  if (!has('pro')) return `` + needPro();
  const W = S.work, cur = W.projects.find(p => p.id === W.cur) || null;
  const plist = W.projects.map(p => `<button class="b ${p.id === W.cur ? 'y' : 'g'}" data-act="selProj" data-id="${p.id}">${esc(p.name)} · ${esc(p.client)}</button>`).join(' ');
  let body = '';
  if (cur) {
    const un = cur.logs.filter(l => !l.billed), tot = C.invoiceTotal(un.map(l => ({ qty: l.qty, rate: cur.rate })), cur.tax);
    body = `<div class="card"><h3 style="margin-top:0">${esc(cur.name)} <small class="mut">${esc(cur.client)} · ${t(cur.billing === 'rec' ? 'perRec' : 'perHour')} · ${cur.rate} ${esc(cur.cur)}</small></h3>
    <div class="row"><label>${t('date')} <input type="date" id="lgD" value="${new Date().toISOString().slice(0, 10)}"></label><label>${t('qty')} <input type="number" id="lgQ" step="any" style="width:100px" value="${W.timerQty || ''}"></label><label>${t('note')} <input id="lgN"></label><button class="b y" data-act="addLog">${t('addLog')}</button>
    <span class="mut">${t('timer')}:</span><button class="b g" data-act="timer">${S.timer ? t('stop') : t('start')}</button><b id="tm"></b></div>
    <table><thead><tr><th>${t('date')}</th><th>${t('qty')}</th><th>${t('note')}</th><th>${t('amount')}</th><th></th></tr></thead><tbody>${cur.logs.map((l, i) => `<tr style="${l.billed ? 'opacity:.5' : ''}"><td style="padding:5px 8px">${fmtDate(l.d)}</td><td style="padding:5px 8px">${l.qty}</td><td style="padding:5px 8px">${esc(l.note)}</td><td style="padding:5px 8px">${C.fmt(l.qty * cur.rate, S.lang)}</td><td><button class="b g" data-act="delLog" data-i="${i}">×</button></td></tr>`).join('')}</tbody></table>
    <div class="row" style="margin-top:10px"><span class="stat"><b>${C.fmt(tot.total, S.lang)} ${esc(cur.cur)}</b>${t('unbilled')}</span><button class="b" data-act="makeInv" ${un.length ? '' : 'disabled'}>${t('makeInv')}</button></div></div>`;
  }
  return `<div class="card"><div class="fld"><label>${t('yourName')}</label><input id="meN" value="${esc(W.me)}"></div></div>
  <div class="card"><h3 style="margin-top:0">${t('projects')}</h3><div class="row">${plist}</div>
  <div class="row"><input id="npN" placeholder="${esc(t('projName'))}"><input id="npC" placeholder="${esc(t('client'))}"><select id="npB"><option value="rec">${t('perRec')}</option><option value="hr">${t('perHour')}</option></select><input id="npR" type="number" step="any" placeholder="${esc(t('rate'))}" style="width:90px"><input id="npU" value="${esc(S.prefs.cur)}" style="width:70px" title="${esc(t('currency'))}"><input id="npT" type="number" placeholder="${esc(t('tax'))}" style="width:80px"><button class="b" data-act="newProj">${t('newProj')}</button></div></div>${body}`;
}
function vSettings() {
  const L = S.lic || {}, P = S.prefs;
  const langs = [['ar', 'العربية'], ['en', 'English'], ['es', 'Español'], ['it', 'Italiano']];
  return `<div class="cols"><div class="card"><h3>${icon('settings')} ${t('general')}</h3>
  <div class="fld"><label>${t('lang')}</label><select id="langSel">${langs.map(([k, n]) => `<option value="${k}" ${S.lang === k ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
  <div class="fld"><label>${t('theme')}</label><select id="pfTheme"><option value="light" ${P.theme !== 'dark' ? 'selected' : ''}>${t('themeLight')}</option><option value="dark" ${P.theme === 'dark' ? 'selected' : ''}>${t('themeDark')}</option></select></div>
  <div class="fld"><label>${t('defCur')}</label><input id="pfCur" value="${esc(P.cur)}" style="max-width:140px" dir="ltr"></div>
  <div class="fld"><label>${t('dateFmt')}</label><select id="pfDate"><option value="iso" ${P.dfmt === 'iso' ? 'selected' : ''}>2026-12-31</option><option value="dmy" ${P.dfmt === 'dmy' ? 'selected' : ''}>31/12/2026</option><option value="mdy" ${P.dfmt === 'mdy' ? 'selected' : ''}>12/31/2026</option></select></div></div>
  <div class="card"><h3>${icon('work')} ${t('business')}</h3><div class="mut" style="margin-bottom:10px">${t('bizNote')}</div>
  <div class="fld"><label>${t('company')}</label><input id="pfCo" value="${esc(P.company)}"></div>
  <div class="fld"><label>${t('companyLogo')}</label><div class="row"><div class="logoPrev">${P.logo ? `<img src="${P.logo}">` : icon('user')}</div><button class="b g" data-act="logoUp">${icon('upload')} ${t('uploadLogo')}</button>${P.logo ? `<button class="b g" data-act="logoDel">${t('removeLogo')}</button>` : ''}</div></div></div>
  <div class="card"><h3>${icon('lock')} ${t('licenseT')}</h3>
  <div class="kv"><span>${t('status')}</span><span><span class="tag">${t('activated')}</span></span></div><div class="kv"><span>${t('planName')}</span><b>${esc(L.plan || '—')}</b></div>
  ${L.exp ? `<div class="kv"><span>${t('expires')}</span><b>${fmtDate(L.exp)}${L.days != null ? ' · ' + t('daysLeft', { n: L.days }) : ''}</b></div>` : ''}
  <div class="kv"><span>${t('features')}</span><span>${(L.feats || []).map(f => `<span class="tag">${esc(f)}</span>`).join('') || '—'}</span></div>
  <div class="fld" style="margin-top:12px"><label>${t('deviceCode')}</label><code class="big">${esc(S.dev)}</code> <button class="b g" data-act="copyDev" style="padding:7px 10px">${icon('copy')}</button></div>
  <div class="fld"><label>${t('newKey')}</label><textarea id="keyBox" dir="ltr" style="min-height:60px"></textarea></div><div class="row"><button class="b y" data-act="lkKey">${t('activate')}</button><button class="b g" data-act="lkRefresh2">${t('runCheck')} ↻</button></div></div>
  <div class="card"><h3>${icon('shield')} ${t('backup')}</h3><div class="mut" style="margin-bottom:10px">${t('privacy')}</div><div class="row"><button class="b" data-act="backup">${t('backupNow')}</button><button class="b g" data-act="restore">${t('restore')}</button></div></div>
  <div class="card"><h3>${icon('star')} ${t('about')}</h3><div class="kv"><span>${t('app')}</span><b>${t('version')} ${esc(S.ver)}</b></div><div class="kv"><span>Roma Tech</span><span>© 2026</span></div></div></div>`;
}
/* ===== v1.1 additions ===== */
const Ops = window.Ops;
Object.assign(S, { flt: [], hide: [], rec: { on: false, steps: [] }, recipes: [], oc: {}, lk: { other: '', cols: [] }, fk: 'arith', clus: null, imp: null });
Object.assign(S.pv, { dg: 'none', top: 0, stk: false });
const V = id => { const e = $('#' + id); return e ? e.value : ''; };
const CK = id => { const e = $('#' + id); return !!(e && e.checked); };
const MS = cls => $$('.' + cls + ':checked').map(x => x.value);
const sel = (id, none, sv) => `<select id="${id}">${none ? '<option value="">—</option>' : ''}${S.ds.cols.map(c => `<option value="${esc(c)}" ${sv === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>`;
const multi = cls => `<div class="chips">${S.ds.cols.map(c => `<label class="chk"><input type="checkbox" class="${cls}" value="${esc(c)}"> ${esc(c)}</label>`).join('')}</div>`;
const CONDS = ['contains', 'notcontains', 'eq', 'neq', 'starts', 'ends', 'gt', 'lt', 'ge', 'le', 'empty', 'notempty', 'dup', 'after', 'before'];
const condSel = (id, noDup) => `<select id="${id}">${CONDS.filter(x => !(noDup && x === 'dup')).map(x => `<option value="${x}">${t('c_' + x)}</option>`).join('')}</select>`;
const STD = ['date', 'number', 'phone', 'name', 'upper', 'lower', 'title', 'special'];
const STDK = { date: 'stdDate', number: 'stdNumber', phone: 'stdPhone', name: 'stdName', upper: 'stdUpper', lower: 'stdLower', title: 'stdTitle', special: 'stdSpecial' };
async function runOp(op) {
  if (!S.ds) return;
  if (op.other && !S.oc[op.other]) S.oc[op.other] = await store.get('ds_' + op.other);
  snap(); const r = Ops.apply(S.ds, op, { lang: S.lang, getDs: id => S.oc[id] });
  if (r.info === 'missing') { S.hist.pop(); say(t('noOther'), 'warn'); return render(); }
  S.ds.cols = r.cols; S.ds.rows = r.rows;
  if (S.rec.on && !op.other) S.rec.steps.push(op);
  await saveDs(); S.dupGroups = null; S.ck = {}; S.flt = [];
  say(t('done') + (r.info !== '' && r.info != null && !isNaN(+r.info) ? ': ' + r.info : '')); render();
}
function fFields(k) {
  const c = (id, n) => `<label>${n} ${sel(id)}</label>`;
  switch (k) {
    case 'arith': return c('fa_a', t('colA')) + `<select id="fa_o">${['+', '-', '*', '/'].map(o => `<option>${o}</option>`).join('')}</select><label>${t('colB')} ${sel('fa_b', true)}</label><label>${t('constant')} <input id="fa_k" style="max-width:110px" dir="ltr"></label>`;
    case 'percent': return c('fa_a', t('colA')) + c('fa_b', t('colB'));
    case 'concat': return multi('fa_m') + `<label>${t('mergeSep')} <input id="fa_s" value=" " style="max-width:90px"></label>`;
    case 'len': case 'age': return c('fa_a', t('selCol'));
    case 'datepart': return c('fa_a', t('selCol')) + `<select id="fa_p">${['year', 'month', 'monthname', 'day', 'ym'].map(x => `<option value="${x}">${t({ year: 'pYear', month: 'pMonth', monthname: 'pMonthName', day: 'pDay', ym: 'pYm' }[x])}</option>`).join('')}</select>`;
    case 'if': return c('fa_a', t('selCol')) + condSel('fa_c', true) + `<input id="fa_v" placeholder="${esc(t('value'))}" style="max-width:130px"><label>${t('thenV')} <input id="fa_t" style="max-width:130px"></label><label>${t('elseV')} <input id="fa_e" style="max-width:130px"></label>`;
    case 'round': return c('fa_a', t('selCol')) + `<label>${t('decimals')} <input id="fa_d" type="number" value="2" min="0" max="8" style="max-width:80px"></label>`;
  } return '';
}
function buildF(k) {
  const a = { col: V('fa_a') };
  switch (k) {
    case 'arith': { const b = V('fa_k') !== '' ? { v: V('fa_k') } : { col: V('fa_b') }; if (b.col === '') return null; return { kind: 'arith', a, o: V('fa_o'), b }; }
    case 'percent': return { kind: 'percent', a, b: { col: V('fa_b') } };
    case 'concat': { const m = MS('fa_m'); if (m.length < 2) return null; return { kind: 'concat', parts: m.map(x => ({ col: x })), sep: V('fa_s') }; }
    case 'len': return { kind: 'len', a }; case 'age': return { kind: 'age', a };
    case 'datepart': return { kind: 'datepart', a, part: V('fa_p') };
    case 'if': return { kind: 'if', a, op: V('fa_c'), val: V('fa_v'), then: V('fa_t'), else: V('fa_e') };
    case 'round': return { kind: 'round', a, d: +V('fa_d') || 0 };
  } return null;
}
function vTransform() {
  return needDs(() => {
    const others = S.idx.filter(d => d.id !== S.ds.id), fk = S.fk;
    const R = S.rec;
    const rec = `<div class="card"><h3 style="margin-top:0">${icon('transform')} ${t('rcT')}</h3>
    ${R.on ? `<div class="msg warn">${t('rcRecording')} (${R.steps.length} ${t('rcSteps')})</div><div class="row"><input id="rcName" placeholder="${esc(t('rcName'))}"><button class="b y" data-act="rcSave">${t('rcSave')}</button><button class="b g" data-act="rcStop">${t('rcStop')}</button></div>` : `<div class="row"><button class="b" data-act="rcStart">● ${t('rcRec')}</button></div>`}
    ${S.recipes.length ? S.recipes.map(r => `<div class="ds"><div><b>${esc(r.name)}</b> <span class="mut">${r.steps.length} ${t('rcSteps')}</span></div><div class="row" style="margin:0"><button class="b" data-act="rcRun" data-id="${r.id}">${t('rcApply')}</button><button class="b r" data-act="rcDel" data-id="${r.id}">${t('del')}</button></div></div>`).join('') : `<span class="mut">${t('rcEmpty')}</span>`}</div>`;
    const lk = S.lk;
    const clus = S.clus ? (S.clus.groups.length ? S.clus.groups.map((g, i) => `<div class="ds"><label class="chk"><input type="checkbox" class="clg" value="${i}" checked> <b>${g.count}</b></label><input id="clc_${i}" value="${esc(g.canon)}" style="max-width:200px"><span class="mut" style="flex:1">${esc(g.variants.join(' | '))}</span></div>`).join('') + `<div class="row"><button class="b y" data-act="clusApply">${t('clusApply')}</button></div>` : `<div class="msg">${t('clusNone')}</div>`) : '';
    return `${rec}
    <details class="card" open><summary>${t('colOps')}</summary><div class="row"><label>${t('selCol')} ${sel('co_c')}</label><input id="co_n" placeholder="${esc(t('newColName'))}"><button class="b" data-act="tfRename">${t('rename')}</button><button class="b g" data-act="tfDup">${t('dupCol')}</button><button class="b g" data-act="tfMove" data-d="-1">‹ ${t('moveL')}</button><button class="b g" data-act="tfMove" data-d="1">${t('moveR')} ›</button><button class="b r" data-act="tfDel">${t('delCol')}</button></div></details>
    <details class="card"><summary>${t('splitT')}</summary><div class="row"><label>${t('selCol')} ${sel('sp_c')}</label><select id="sp_m"><option value="name">${t('splitName')}</option><option value="delim">${t('splitDelim')}</option></select><input id="sp_d" placeholder="${esc(t('delim'))}" style="max-width:170px" dir="ltr"><label class="chk"><input type="checkbox" id="sp_k"> ${t('keepOrig')}</label><button class="b y" data-act="tfSplit">${t('applyB')}</button></div></details>
    <details class="card"><summary>${t('mergeT')}</summary>${multi('mg_c')}<div class="row"><input id="mg_n" placeholder="${esc(t('newColName'))}"><label>${t('mergeSep')} <input id="mg_s" value=" " style="max-width:80px"></label><label class="chk"><input type="checkbox" id="mg_d"> ${t('dropMerged')}</label><button class="b y" data-act="tfMerge">${t('applyB')}</button></div></details>
    <details class="card"><summary>${t('frT')}</summary>${multi('fr_c')}<div class="mut">${t('allCols')}</div><div class="row"><input id="fr_f" placeholder="${esc(t('find'))}"><input id="fr_r" placeholder="${esc(t('replaceWith'))}"><select id="fr_m"><option value="contains">${t('mContains')}</option><option value="exact">${t('mExact')}</option><option value="regex">${t('mRegex')}</option></select><button class="b y" data-act="tfReplace">${t('applyB')}</button></div></details>
    <details class="card"><summary>${t('fillT')}</summary>${multi('fi_c')}<div class="row"><select id="fi_m"><option value="down">${t('fillDown')}</option><option value="value">${t('fillValue')}</option></select><input id="fi_v" placeholder="${esc(t('value'))}"><button class="b y" data-act="tfFill">${t('applyB')}</button></div></details>
    <details class="card"><summary>${t('stdT')}</summary>${multi('sd_c')}<div class="row"><select id="sd_k">${STD.map(k => `<option value="${k}">${t(STDK[k])}</option>`).join('')}</select><button class="b y" data-act="tfStd">${t('applyB')}</button></div></details>
    <details class="card" ${S.clus ? 'open' : ''}><summary>${t('clusT')}</summary><div class="row"><label>${t('selCol')} ${sel('cl_c', false, S.clus && S.clus.col)}</label><label class="chk"><input type="checkbox" id="cl_f" ${S.clus && S.clus.fuzzy ? 'checked' : ''}> ${t('clusFuzzy')}</label><button class="b" data-act="clusFind">${t('clusFind')}</button></div>${clus}</details>
    <details class="card" ${fk !== 'arith' ? 'open' : ''}><summary>${t('fmT')}</summary><div class="row"><select id="fkSel">${[['arith', 'fArith'], ['percent', 'fPercent'], ['concat', 'fConcat'], ['len', 'fLen'], ['age', 'fAge'], ['datepart', 'fDatePart'], ['if', 'fIf'], ['round', 'fRound']].map(([k, n]) => `<option value="${k}" ${fk === k ? 'selected' : ''}>${t(n)}</option>`).join('')}</select><input id="fm_n" placeholder="${esc(t('newColName'))}"></div><div class="row">${fFields(fk)}</div><div class="row"><button class="b y" data-act="tfFormula">${t('applyB')}</button></div></details>
    <details class="card"><summary>${t('lkT')}</summary>${others.length ? `<div class="row"><label>${t('lkOther')} <select id="lk_o"><option value="">—</option>${others.map(d => `<option value="${d.id}" ${lk.other === d.id ? 'selected' : ''}>${esc(d.name)}</option>`).join('')}</select></label>${lk.other && lk.cols.length ? `<label>${t('lkKey')} ${sel('lk_k')}</label><label>${t('lkOtherKey')} <select id="lk_ok">${lk.cols.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select></label>` : ''}</div>${lk.other && lk.cols.length ? `<div class="mut">${t('lkTake')}</div><div class="chips">${lk.cols.map(c => `<label class="chk"><input type="checkbox" class="lk_t" value="${esc(c)}"> ${esc(c)}</label>`).join('')}</div><div class="row"><button class="b y" data-act="tfLookup">${t('applyB')}</button></div>` : ''}` : `<span class="mut">${t('noOther')}</span>`}</details>
    <details class="card"><summary>${t('apT')}</summary>${others.length ? `<div class="row"><select id="ap_o">${others.map(d => `<option value="${d.id}">${esc(d.name)}</option>`).join('')}</select><button class="b y" data-act="tfAppend">${t('applyB')}</button></div>` : `<span class="mut">${t('noOther')}</span>`}</details>`;
  });
}
function entryFld(c, i) {
  const E = S.entry, cf = (S.ds.cfg || {})[c] || {}; let val = E.vals[i];
  if (val == null || val === '') { if (cf.auto) { const m = S.ds.rows.reduce((a, r) => { const n = C.toNum(r[i]); return isNaN(n) ? a : Math.max(a, n); }, 0); val = String(m + 1); } else val = cf.def || ''; }
  const bad = E.bad.includes(i) ? 'bad' : '';
  let inp;
  if (cf.list) { const L = cf.list.split(',').map(x => x.trim()).filter(Boolean); inp = `<select class="ef" data-c="${i}"><option value=""></option>${L.map(x => `<option ${x === val ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>`; }
  else inp = `<input class="ef" data-c="${i}" value="${esc(val)}" autocomplete="off" ${cf.mask ? `data-mask="${cf.mask}" inputmode="numeric" dir="ltr"` : ''}>`;
  return `<div class="fld ${bad}"><label>${esc(c)}</label>${inp}</div>`;
}
function entryCfgCard() {
  const rows = S.ds.cols.map((c, i) => { const cf = (S.ds.cfg || {})[c] || {}; return `<tr><td style="padding:6px 8px">${esc(c)}</td><td><input id="cs_l_${i}" value="${esc(cf.list || '')}" placeholder="${esc(t('csList'))}"></td><td><input id="cs_d_${i}" value="${esc(cf.def || '')}" style="max-width:120px"></td><td style="text-align:center"><input type="checkbox" id="cs_a_${i}" ${cf.auto ? 'checked' : ''}></td><td><select id="cs_m_${i}">${[['', 'mNone'], ['phone', 'mPhone'], ['nid', 'mNid'], ['digits', 'mDigits']].map(([k, n]) => `<option value="${k}" ${cf.mask === k ? 'selected' : ''}>${t(n)}</option>`).join('')}</select></td></tr>`; }).join('');
  return `<details class="card"><summary>${t('csT')}</summary><div class="grid" style="max-height:none"><table><thead><tr><th>${t('colName')}</th><th>${t('csList')}</th><th>${t('csDef')}</th><th>${t('csAuto')}</th><th>${t('csMask')}</th></tr></thead><tbody>${rows}</tbody></table></div><div class="row" style="margin-top:10px"><button class="b y" data-act="csSave">${t('csSave')}</button></div></details>`;
}
/* import */
function decodeCsv(u, enc) { if (enc === 'auto') { try { return new TextDecoder('utf-8', { fatal: true }).decode(u).replace(/^\uFEFF/, ''); } catch (e) { enc = 'windows-1256'; } } return new TextDecoder(enc).decode(u).replace(/^\uFEFF/, ''); }
function readAoa(imp) {
  const key = imp.sheet + '|' + imp.enc; if (imp.cache && imp.cache.key === key) return imp.cache;
  let wb; if (imp.csv) wb = XLSX.read(decodeCsv(imp.u, imp.enc), { type: 'string', raw: true }); else wb = imp.wb || (imp.wb = XLSX.read(imp.u, { type: 'array', cellDates: true }));
  const sn = imp.sheet && wb.SheetNames.includes(imp.sheet) ? imp.sheet : wb.SheetNames[0];
  imp.cache = { key, sheets: wb.SheetNames, aoa: XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' }) }; return imp.cache;
}
function importPanel() {
  const I = S.imp; if (!I) return ''; const r = readAoa(I), n = +I.hdr || 0, a = r.aoa.slice(Math.max(0, n - 1));
  return `<div class="card"><h3 style="margin-top:0">${icon('upload')} ${t('imT')}</h3><div class="row"><span class="mut">${t('imFile')}: <b>${esc(I.name)}</b></span>${I.csv ? '' : `<label>${t('imSheet')} <select id="im_s">${r.sheets.map(s => `<option ${s === (I.sheet || r.sheets[0]) ? 'selected' : ''}>${esc(s)}</option>`).join('')}</select></label>`}<label>${t('imHeaderRow')} <input id="im_h" type="number" min="0" value="${n}" style="max-width:80px"></label>${I.csv ? `<label>${t('imEnc')} <select id="im_e">${[['auto', 'Auto'], ['utf-8', 'UTF-8'], ['windows-1256', t('imWin')]].map(([k, v]) => `<option value="${k}" ${I.enc === k ? 'selected' : ''}>${v}</option>`).join('')}</select></label>` : ''}</div>
  <div class="grid" style="max-height:200px"><table><tbody>${a.slice(0, 6).map(row => `<tr>${row.slice(0, 12).map(c => `<td style="padding:5px 8px">${esc(c instanceof Date ? C.isoDate(c) : c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div><div class="row" style="margin-top:10px"><button class="b y" data-act="imGo">${t('imGo')}</button><button class="b g" data-act="imCancel">${t('del') === 'مسح' ? 'إلغاء' : (S.lang === 'es' ? 'Cancelar' : S.lang === 'it' ? 'Annulla' : 'Cancel')}</button></div></div>`;
}
async function importFile(opts) {
  let f; if (N) f = await N.openFile(); else return; if (!f) return;
  const I = { name: f.name.replace(/\.[^.]+$/, ''), csv: /\.(csv|txt)$/i.test(f.name), u: b64ToBytes(f.b64), enc: 'auto', sheet: '', hdr: 1 }; const r = readAoa(I);
  if (opts || (!I.csv && r.sheets.length > 1)) { S.imp = I; S.tab = 'data'; return render(); }
  await adopt(fromAOA(r.aoa, true, I.name));
}
/* filter / hide */
function filterBar() {
  const ds = S.ds, chips = S.flt.map(c => `<span class="tag">${esc(c.col)} ${t('c_' + c.op)} ${esc(c.val || '')}</span>`).join(' ');
  return `<div class="row"><span class="mut">${icon('filter')} ${t('fltT')}</span><select id="fl_c">${ds.cols.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('')}</select>${condSel('fl_o')}<input id="fl_v" style="max-width:150px"><button class="b" data-act="fltApply">${t('fltAdd')}</button>${S.flt.length ? `<button class="b g" data-act="fltClear">${t('fltClear')}</button>` : ''}
  <details class="dd"><summary class="b g">${t('hideCols')}</summary><div>${ds.cols.map(c => `<label class="chk"><input type="checkbox" class="hv" value="${esc(c)}" ${S.hide.includes(c) ? '' : 'checked'}> ${esc(c)}</label>`).join('')}</div></details></div>
  ${S.flt.length ? `<div class="row">${chips}<button class="b g" data-act="fltKeep">${t('fltKeep')}</button><button class="b r" data-act="fltDelete">${t('fltDelete')}</button></div>` : ''}`;
}
/* excel */
async function xlsxStyled(ds) {
  const wb = new ExcelJS.Workbook(); wb.creator = 'Roma DataWorks';
  const nm = (ds.name || 'Data').replace(/[\\\/?*\[\]:]/g, '_').slice(0, 28) || 'Data';
  const hdr = ws => { const h = ws.getRow(1); h.height = 22; h.eachCell(c => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF13295A' } }; c.alignment = { vertical: 'middle', horizontal: 'center' }; }); };
  const ws = wb.addWorksheet(nm, { views: [{ state: 'frozen', ySplit: 1, rightToLeft: rtl() }] });
  ws.addRow(ds.cols); const types = ds.cols.map((_, i) => C.detectType(ds.rows.map(r => r[i])));
  ds.rows.forEach(r => ws.addRow(r.map((v, i) => { if (v === '' || v == null) return null; if (types[i] === 'number') { const n = C.toNum(v); return isNaN(n) ? v : n; } if (types[i] === 'date') { const d = C.parseDate(v); return d || v; } return v; })));
  ds.cols.forEach((c, i) => { const col = ws.getColumn(i + 1); let w = String(c).length; ds.rows.slice(0, 500).forEach(r => { w = Math.max(w, String(r[i] == null ? '' : r[i]).length); }); col.width = Math.min(50, Math.max(9, w + 4)); if (types[i] === 'date') col.numFmt = 'yyyy-mm-dd'; });
  hdr(ws); const thin = { style: 'thin', color: { argb: 'FFD5DAE5' } };
  ws.eachRow((row, n) => { row.eachCell({ includeEmpty: true }, c => { c.border = { top: thin, bottom: thin, left: thin, right: thin }; if (n > 1 && n % 2 === 1) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4F6FB' } }; }); });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ds.cols.length } };
  const pd = pivotData();
  if (pd) { const p2 = wb.addWorksheet(t('sheetPivot'), { views: [{ rightToLeft: rtl() }] }); p2.addRow([ds.cols[S.pv.g]].concat(pd.cols.map(c => c || t('total'))).concat(pd.cols.length > 1 ? [t('total')] : [])); pd.rows.forEach(r => p2.addRow([r.key].concat(r.vals).concat(pd.cols.length > 1 ? [r.total] : []))); p2.columns.forEach(c => { c.width = 18; }); hdr(p2); }
  return new Uint8Array(await wb.xlsx.writeBuffer());
}
function kpiCards() {
  const ds = S.ds, cells = ds.rows.length * ds.cols.length || 1, empty = ds.rows.reduce((a, r) => a + r.filter(c => !C.trimAll(c == null ? '' : c)).length, 0), nc = numCols(), k = nc[0];
  const cards = [[ds.rows.length, t('kRows')], [Math.round(empty / cells * 1000) / 10 + '%', t('opEmpty')]];
  if (k) { cards.push([C.fmt(k.st.sum, S.lang), t('sum') + ': ' + ds.cols[k.i]]); cards.push([C.fmt(k.st.mean, S.lang), t('mean') + ': ' + ds.cols[k.i]]); }
  return `<div class="kpis">${cards.map(c => `<div class="kpi"><div><b style="font-size:20px">${esc(c[0])}</b><span>${esc(c[1])}</span></div></div>`).join('')}</div>`;
}
const A2 = {
  async tfRename() { const n = V('co_n').trim(); if (!n) return; return runOp({ op: 'rename', col: V('co_c'), name: n }); },
  tfDup() { return runOp({ op: 'dup', col: V('co_c') }); },
  tfMove(el) { const i = S.ds.cols.indexOf(V('co_c')); return runOp({ op: 'move', col: V('co_c'), to: i + (+el.dataset.d) }); },
  tfDel() { if (confirm(t('confirmDel'))) return runOp({ op: 'delete', cols: [V('co_c')] }); },
  tfSplit() { return runOp({ op: 'split', col: V('sp_c'), mode: V('sp_m'), delim: V('sp_d') || ' ', keep: CK('sp_k') }); },
  tfMerge() { const c = MS('mg_c'); if (c.length < 2) return; return runOp({ op: 'merge', cols: c, name: V('mg_n'), sep: V('mg_s'), drop: CK('mg_d') }); },
  tfReplace() { if (!V('fr_f')) return; return runOp({ op: 'replace', cols: MS('fr_c'), find: V('fr_f'), repl: V('fr_r'), mode: V('fr_m') }); },
  tfFill() { const c = MS('fi_c'); if (!c.length) return; return runOp({ op: 'fill', cols: c, mode: V('fi_m'), value: V('fi_v') }); },
  tfStd() { const c = MS('sd_c'); if (!c.length) return; return runOp({ op: 'standardize', cols: c, kind: V('sd_k') }); },
  clusFind() { const col = V('cl_c'), i = S.ds.cols.indexOf(col), fz = CK('cl_f'); S.clus = { col, fuzzy: fz, groups: Ops.cluster(S.ds.rows.map(r => r[i]), fz) }; render(); },
  async clusApply() { const map = {}; MS('clg').forEach(i => { const g = S.clus.groups[+i], canon = V('clc_' + i) || g.canon; g.variants.forEach(v => { if (v !== canon) map[v] = canon; }); }); const col = S.clus.col; S.clus = null; return runOp({ op: 'mapvals', col, map }); },
  tfFormula() { const f = buildF(S.fk); if (!f) return; return runOp({ op: 'formula', name: V('fm_n') || undefined, f }); },
  tfLookup() { const take = MS('lk_t'); if (!take.length) return; return runOp({ op: 'lookup', other: S.lk.other, key: V('lk_k'), otherKey: V('lk_ok'), take }); },
  tfAppend() { return runOp({ op: 'append', other: V('ap_o') }); },
  rcStart() { S.rec = { on: true, steps: [] }; render(); },
  rcStop() { S.rec = { on: false, steps: [] }; render(); },
  async rcSave() { if (!S.rec.steps.length) { S.rec = { on: false, steps: [] }; return render(); } S.recipes.push({ id: uid(), name: V('rcName') || 'Recipe ' + (S.recipes.length + 1), steps: S.rec.steps }); S.rec = { on: false, steps: [] }; await store.set('recipes', S.recipes); say(t('done')); render(); },
  async rcDel(el) { S.recipes = S.recipes.filter(r => r.id !== el.dataset.id); await store.set('recipes', S.recipes); render(); },
  async rcRun(el) { const r = S.recipes.find(x => x.id === el.dataset.id); if (!r || !S.ds) return; snap(); let ds = S.ds; for (const op of r.steps) { const o = Ops.apply(ds, op, { lang: S.lang, getDs: () => null }); ds = { cols: o.cols, rows: o.rows }; } S.ds.cols = ds.cols; S.ds.rows = ds.rows; await saveDs(); S.ck = {}; say(t('done') + ': ' + r.name); render(); },
  fltApply() { const o = V('fl_o'); S.flt.push({ col: V('fl_c'), op: o, val: V('fl_v') }); S.page = 0; render(); },
  fltClear() { S.flt = []; S.page = 0; render(); },
  fltKeep() { const conds = S.flt.slice(); return runOp({ op: 'keep', conds }).then(() => { S.flt = []; render(); }); },
  fltDelete() { const conds = S.flt.slice(); return runOp({ op: 'keep', conds, invert: true }).then(() => { S.flt = []; render(); }); },
  sortCol(el) { return runOp({ op: 'sort', col: S.ds.cols[+el.dataset.c], dir: el.dataset.dir }); },
  async csSave() { const cfg = {}; S.ds.cols.forEach((c, i) => { const o = { list: V('cs_l_' + i).trim(), def: V('cs_d_' + i), auto: CK('cs_a_' + i), mask: V('cs_m_' + i) }; if (o.list || o.def || o.auto || o.mask) cfg[c] = o; }); S.ds.cfg = cfg; await saveDs(); say(t('done')); render(); },
  async tplNew(el) { const k = el.dataset.k, T = Ops.TEMPLATES[k]; if (!T) return; const cols = (T.cols[S.lang] || T.cols.en).slice(), en = T.cols.en, cfg = {}, rules = {};
    Object.keys(T.rules).forEach(i => { const ty = T.rules[i]; rules[cols[i]] = ty; if (ty === 'nid' || ty === 'phone') cfg[cols[i]] = { mask: ty, list: '', def: '', auto: false }; });
    if (T.auto != null) cfg[cols[T.auto]] = Object.assign(cfg[cols[T.auto]] || {}, { auto: true });
    const ds = { id: uid(), name: t('tpl_' + k), cols, rows: [], created: Date.now(), cfg, rules }; S.imp = null; await adopt(ds); S.tab = 'entry'; render(); },
  imGo() { const I = S.imp, r = readAoa(I), n = +I.hdr || 0, a = r.aoa.slice(Math.max(0, n - 1)); S.imp = null; return adopt(fromAOA(a, n > 0, I.name)); },
  imCancel() { S.imp = null; render(); },
  importOpts() { return importFile(true); }
};
async function change2(el) {
  const id = el.id;
  if (id === 'fkSel') { S.fk = el.value; render(); return true; }
  if (id === 'lk_o') { S.lk = { other: el.value, cols: [] }; if (el.value) { S.oc[el.value] = await store.get('ds_' + el.value); S.lk.cols = S.oc[el.value] ? S.oc[el.value].cols : []; } render(); return true; }
  if (id === 'im_s') { S.imp.sheet = el.value; render(); return true; }
  if (id === 'im_h') { S.imp.hdr = +el.value || 0; render(); return true; }
  if (id === 'im_e') { S.imp.enc = el.value; render(); return true; }
  if (el.classList.contains('hv')) { S.hide = $$('.hv').filter(x => !x.checked).map(x => x.value); S.page = 0; const open = $('.dd') && $('.dd').open; render(); if (open) $('.dd').open = true; return true; }
  if (id === 'pvD') { S.pv.dg = el.value; render(); return true; } if (id === 'pvT') { S.pv.top = +el.value || 0; render(); return true; } if (id === 'pvK') { S.pv.stk = el.checked; render(); return true; }
  return false;
}

const VIEWS = { transform: vTransform, home: vHome, data: vData, clean: vClean, check: vCheck, entry: vEntry, analyze: vAnalyze, report: vReport, work: vWork, settings: vSettings };
function vLock() {
  const L = S.lic || {}, st = L.state || 'offline', msgKey = { pending: 'st_pending', expired: 'st_expired', suspended: 'st_suspended', offline: 'st_offline', bad: 'st_bad' }[st] || 'st_offline';
  const langs = [['ar', 'العربية'], ['en', 'English'], ['es', 'Español'], ['it', 'Italiano']];
  return `<div class="lock"><div class="bp">${LOGO}<h1>${t('app')}</h1><p>${t('tag')}</p><ul><li><span class="ic">${icon('clean')}</span>${t('feat1')}</li><li><span class="ic">${icon('entry')}</span>${t('feat2')}</li><li><span class="ic">${icon('analyze')}</span>${t('feat3')}</li><li><span class="ic">${icon('shield')}</span>${t('feat4')}</li></ul></div>
  <div class="lp"><div class="box"><div class="langrow"><select id="langSel">${langs.map(([k, n]) => `<option value="${k}" ${S.lang === k ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
  <h2 style="font-size:24px;margin-bottom:6px">${t('lockTitle')}</h2><div class="msg warn">${t(msgKey)}${L.why && st !== 'pending' ? '<br><small>' + esc(L.why) + '</small>' : ''}</div>${S.lockMsg ? `<div class="msg ${S.lockBad ? 'bad' : ''}">${esc(S.lockMsg)}</div>` : ''}
  <div class="step"><i>1</i>${t('step1')}</div><div class="row"><code class="big">${esc(S.dev)}</code><button class="b g" data-act="copyDev" style="padding:8px 10px">${icon('copy')}</button></div>
  ${st === 'pending' || st === 'expired' ? `<div class="two"><input id="lkN" placeholder="${esc(t('yourName2'))}"><input id="lkP" placeholder="${esc(t('yourPhone'))}" dir="ltr"></div><div class="row"><button class="b y" data-act="lkReq" ${L.req ? 'disabled' : ''}>${t('reqAct')}</button></div>${L.req ? `<div class="mut">${t('reqSent')}</div>` : ''}` : ''}
  ${st === 'pending' && L.trialDays > 0 ? `<div class="row"><button class="b g" data-act="lkTrial">${t('startTrial')} (${L.trialDays})</button></div>` : ''}
  <div class="step"><i>2</i>${t('step2')}</div><textarea id="keyBox" dir="ltr" placeholder="RDW1-…" style="min-height:70px"></textarea><div class="row" style="margin-top:10px"><button class="b y" data-act="lkKey">${t('activate')}</button><button class="b g" data-act="lkRefresh">${t('runCheck')} ↻</button></div></div></div></div>`;
}
async function licRefresh(o) { if (!N) return; try { S.lic = await N.licRefresh(o); } catch (e) { S.lockMsg = t('netErr'); S.lockBad = 1; } }
function render(keepEntry, focusC) {
  applyTheme();
  if (locked()) { document.documentElement.lang = S.lang; document.documentElement.dir = rtl() ? 'rtl' : 'ltr'; $('#app').innerHTML = vLock(); return; }
  document.documentElement.lang = S.lang; document.documentElement.dir = rtl() ? 'rtl' : 'ltr';
  const grp = { work: ['home', 'data', 'transform', 'clean', 'check', 'entry'], gInsight: ['analyze', 'report'], gBiz: ['work', 'settings'] };
  const nav = Object.keys(grp).map(g => `<div class="ngrp">${g === 'work' ? t('gWork') : t(g)}</div>` + grp[g].map(k => `<button class="nv ${S.tab === k ? 'on' : ''}" data-tab="${k}">${icon(k)}<span>${t(k)}</span></button>`).join('')).join('');
  const L = S.lic || {};
  $('#app').innerHTML = `<div class="shell"><aside class="side"><div class="brand">${LOGO}<div><b>${t('app')}</b><small>${t('tag')}</small></div></div>${nav}<div class="sp"></div><div class="planbox"><b>${icon('star')} ${esc(L.plan || t('activated'))}</b><span>${L.days != null ? t('daysLeft', { n: L.days }) : t('activated')}</span></div></aside>
  <section class="mainwrap"><header class="top"><h1>${t(S.tab === 'work' ? 'work' : S.tab)}</h1><span class="chip">${icon('db')} ${S.ds ? esc(S.ds.name) : t('dsCur')}</span><div class="grow"></div><button class="ib" data-act="toggleTheme" title="${t('theme')}">${icon(S.prefs.theme === 'dark' ? 'sun' : 'moon')}</button></header>
  <main>${S.msg ? `<div class="msg ${S.msgCls}">${esc(S.msg)}</div>` : ''}${VIEWS[S.tab]()}</main></section></div>`;
  S.msg = ''; if (S.tab === 'analyze') drawChart();
  if (S.tab === 'entry') { const f = $$('.ef'); if (f.length) f[focusC || 0].focus(); }
  if (S.tab === 'work' && S.timer) tick();
}
function tick() { const e = $('#tm'); if (e && S.timer) { const s = Math.floor((Date.now() - S.timer) / 1000); e.textContent = String(Math.floor(s / 3600)).padStart(2, '0') + ':' + String(Math.floor(s / 60) % 60).padStart(2, '0') + ':' + String(s % 60).padStart(2, '0'); setTimeout(tick, 1000); } }
/* ---------- actions ---------- */
async function runClean() {
  const cols = pickedCols('cl'), oT = $('#oTrim').checked, oA = $('#oAr').checked, oD = $('#oDg').checked, oTt = $('#oTt').checked, oE = $('#oEm').checked; snap(); let ch = 0;
  S.ds.rows.forEach(r => cols.forEach(c => { let v = r[c]; if (typeof v !== 'string') return; let n = v; if (oT) n = C.trimAll(n); if (oD) n = C.digits(n); if (oA) n = C.arNorm(n, { keepTaa: true }); if (oTt && /[A-Za-z]/.test(n)) n = C.titleCase(n); if (n !== v) { r[c] = n; ch++; } }));
  let rm = 0; if (oE) { const b = S.ds.rows.length; S.ds.rows = S.ds.rows.filter(r => r.some(c => C.trimAll(c == null ? '' : c) !== '')); rm = b - S.ds.rows.length; }
  await saveDs(); say(t('done') + ': ' + ch + ' ' + t('changed') + (rm ? ', ' + rm + ' ' + t('removed') : '')); render();
}
async function act(a, el) {
  const d = el.dataset; if (A2[a]) return A2[a](el);
  switch (a) {
    case 'import': return importFile();
    case 'goPaste': S.tab = 'data'; S.ds = null; return render();
    case 'pasteGo': return pasteConvert();
    case 'openDs': S.ds = await store.get('ds_' + d.id); S.hist = []; S.page = 0; S.ck = {}; S.flt = []; S.hide = []; S.clus = null; S.dupGroups = null; S.entry = { mode: 'normal', pass: 1, first: null, vals: [], bad: [], n: 0, ok: 0, t0: 0 }; S.tab = 'data'; return render();
    case 'renDs': { const n = prompt(t('rename'), (S.idx.find(x => x.id === d.id) || {}).name); if (n) { const m = S.idx.find(x => x.id === d.id); m.name = n; const ds = await store.get('ds_' + d.id); ds.name = n; await store.set('ds_' + d.id, ds); if (S.ds && S.ds.id === d.id) S.ds.name = n; await store.set('index', S.idx); render(); } return; }
    case 'delDs': if (confirm(t('confirmDel'))) { await store.del('ds_' + d.id); S.idx = S.idx.filter(x => x.id !== d.id); await store.set('index', S.idx); if (S.ds && S.ds.id === d.id) S.ds = null; render(); } return;
    case 'exportXlsx': return exportAs('xlsx'); case 'exportCsv': return exportAs('csv');
    case 'addRow': if (S.ds) { if (S.ds.rows.length >= limit()) { say(t('limit', { n: FREE_LIMIT }), 'warn'); return render(); } snap(); S.ds.rows.push(S.ds.cols.map(() => '')); S.page = Math.floor((S.ds.rows.length - 1) / PAGE); await saveDs(); render(); } return;
    case 'addCol': if (S.ds) { const n = prompt(t('colName')); if (n) { snap(); S.ds.cols.push(n); S.ds.rows.forEach(r => r.push('')); await saveDs(); render(); } } return;
    case 'undo': if (S.hist.length) { const h = JSON.parse(S.hist.pop()); S.ds.cols = h.cols; S.ds.rows = h.rows; await saveDs(); render(); } return;
    case 'pg': S.page = Math.max(0, S.page + (+d.d)); return render();
    case 'goTab': S.tab = d.tab2; return render();
    case 'toggleTheme': S.prefs.theme = S.prefs.theme === 'dark' ? 'light' : 'dark'; await savePrefs(); return render();
    case 'copyDev': try { await navigator.clipboard.writeText(S.dev); say(t('copied')); } catch (e) {} return render();
    case 'logoUp': { const f = N && await N.openFile([{ name: 'Image', extensions: ['png', 'jpg', 'jpeg', 'svg'] }]); if (!f) return; const ext = f.name.split('.').pop().toLowerCase(); const mime = ext === 'svg' ? 'image/svg+xml' : ext === 'png' ? 'image/png' : 'image/jpeg'; if (f.b64.length > 600000) { say('Max ~400 KB', 'bad'); return render(); } S.prefs.logo = 'data:' + mime + ';base64,' + f.b64; await savePrefs(); return render(); }
    case 'logoDel': S.prefs.logo = ''; await savePrefs(); return render();
    case 'lkRefresh2': await licRefresh(); say(t('done')); return render();
    case 'runClean': return runClean();
    case 'findDups': { const cols = pickedCols('dp'); S.dupGroups = C.findDuplicates(S.ds.rows, cols, !!($('#dpFz') && $('#dpFz').checked)); return render(); }
    case 'rmDups': { snap(); const rm = new Set(S.dupGroups.flatMap(g => g.slice(1))); S.ds.rows = S.ds.rows.filter((_, i) => !rm.has(i)); S.dupGroups = null; await saveDs(); say(t('done') + ': ' + rm.size + ' ' + t('removed')); return render(); }
    case 'runCheck': return runCheck();
    case 'fixPhones': { S.ck.types = {}; $$('.ckt').forEach(s => S.ck.types[+s.dataset.c] = s.value); snap(); let n = 0; S.ds.rows.forEach(r => S.ds.cols.forEach((_, c) => { if (S.ck.types[c] === 'phone' && C.trimAll(r[c])) { const p = C.phoneEG(r[c]); if (p.ok && p.value !== r[c]) { r[c] = p.value; n++; } } })); await saveDs(); say(t('done') + ': ' + n + ' ' + t('changed')); return runCheck(); }
    case 'extractNid': { S.ck.types = {}; $$('.ckt').forEach(s => S.ck.types[+s.dataset.c] = s.value); const c = Object.keys(S.ck.types).find(k => S.ck.types[k] === 'nid'); if (c == null) return; snap(); const names = [t('t_date') + ' (' + S.ds.cols[c] + ')', t('type') === 'النوع' ? 'المحافظة' : 'Governorate', S.lang === 'ar' ? 'النوع (ذكر/أنثى)' : 'Gender']; S.ds.cols.push(...names);
      S.ds.rows.forEach(r => { const x = C.nationalId(r[c]); r.push(x.ok ? x.birth : '', x.ok ? (S.lang === 'ar' ? x.govAr : x.govEn) : '', x.ok ? (S.lang === 'ar' ? (x.gender === 'M' ? 'ذكر' : 'أنثى') : (x.gender === 'M' ? 'Male' : 'Female')) : ''); }); await saveDs(); say(t('extracted') + ': 3'); return render(); }
    case 'jumpCell': S.tab = 'data'; S.q = ''; S.page = Math.floor(+d.r / PAGE); S.ck.hl = Object.assign(S.ck.hl || {}, {}); render(); { const i = $(`input[data-r="${d.r}"][data-c="${d.c}"]`); if (i) { i.scrollIntoView({ block: 'center' }); i.focus(); } } return;
    case 'saveRec': return entrySave();
    case 'makeReport': return makeReport();
    case 'selProj': S.work.cur = d.id; await store.set('work', S.work); return render();
    case 'newProj': { const n = $('#npN').value.trim(); if (!n) return; const p = { id: uid(), name: n, client: $('#npC').value.trim(), billing: $('#npB').value, rate: +$('#npR').value || 0, cur: $('#npU').value || 'EGP', tax: +$('#npT').value || 0, logs: [] }; S.work.projects.push(p); S.work.cur = p.id; await store.set('work', S.work); return render(); }
    case 'timer': if (S.timer) { const h = (Date.now() - S.timer) / 3600000; S.timer = null; const cur = S.work.projects.find(p => p.id === S.work.cur); S.work.timerQty = cur && cur.billing === 'hr' ? Math.round(h * 100) / 100 : ''; } else S.timer = Date.now(); return render();
    case 'addLog': { const q = +$('#lgQ').value; if (!q) return; const cur = S.work.projects.find(p => p.id === S.work.cur); cur.logs.push({ d: $('#lgD').value, qty: q, note: $('#lgN').value, billed: false }); S.work.timerQty = ''; await store.set('work', S.work); return render(); }
    case 'delLog': { const cur = S.work.projects.find(p => p.id === S.work.cur); cur.logs.splice(+d.i, 1); await store.set('work', S.work); return render(); }
    case 'makeInv': return makeInvoice();
    case 'lkReq': { await licRefresh({ request: { name: $('#lkN').value, phone: $('#lkP').value } }); S.lockMsg = ''; return render(); }
    case 'lkTrial': { await licRefresh({ trial: true }); S.lockMsg = ''; return render(); }
    case 'lkRefresh': S.lockMsg = t('checking'); S.lockBad = 0; render(); await licRefresh(); if (S.lic.locked) { S.lockMsg = ''; } return render();
    case 'lkKey': { const k = $('#keyBox').value.trim(); if (!k) return; const r = await N.licKey(k); S.lic = r; S.lockMsg = r.ok && !r.locked ? '' : (r.ok ? '' : t('actBad')); S.lockBad = !r.ok; return render(); }
    case 'backup': { const all = { index: S.idx, work: S.work, ds: {} }; for (const m of S.idx) all.ds[m.id] = await store.get('ds_' + m.id); const p = N && await N.saveFile('dataworks-backup-' + new Date().toISOString().slice(0, 10) + '.json', bytesToB64(new TextEncoder().encode(JSON.stringify(all))), [{ name: 'Backup', extensions: ['json'] }]); if (p) say(t('pdfSaved') + ': ' + p); return render(); }
    case 'restore': { const f = N && await N.openFile([{ name: 'Backup', extensions: ['json'] }]); if (!f) return; const all = JSON.parse(new TextDecoder().decode(b64ToBytes(f.b64))); S.idx = all.index || []; S.work = all.work || S.work; for (const id in all.ds) await store.set('ds_' + id, all.ds[id]); await store.set('index', S.idx); await store.set('work', S.work); S.ds = null; say(t('done')); return render(); }
  }
}
async function makeInvoice() {
  const cur = S.work.projects.find(p => p.id === S.work.cur), un = cur.logs.filter(l => !l.billed), tot = C.invoiceTotal(un.map(l => ({ qty: l.qty, rate: cur.rate })), cur.tax), no = 'INV-' + new Date().toISOString().slice(0, 10).replace(/-/g, '') + '-' + (Math.floor(Math.random() * 900) + 100);
  const unit = cur.billing === 'rec' ? t('perRec') : t('perHour');
  const h = `<div class="hd">${S.prefs.logo ? `<img src="${S.prefs.logo}" style="height:46px;float:inline-end;background:#fff;border-radius:8px;padding:4px">` : ''}<b>${esc(S.prefs.company || S.work.me || t('app'))}</b><h1 style="color:#fff">${t('invoice')} ${no}</h1><span>${fmtDate(new Date().toISOString().slice(0, 10))}</span></div><p><b>${t('billTo')}:</b> ${esc(cur.client)}<br><b>${esc(cur.name)}</b></p>
  <table><tr><th>${t('date')}</th><th>${t('desc')}</th><th>${t('qty')}</th><th>${t('rate')} (${unit})</th><th>${t('amount')}</th></tr>${un.map(l => `<tr><td>${fmtDate(l.d)}</td><td>${esc(l.note || cur.name)}</td><td>${l.qty}</td><td>${cur.rate}</td><td>${C.fmt(l.qty * cur.rate, S.lang)}</td></tr>`).join('')}</table>
  <table style="width:50%;margin-top:12px;margin-inline-start:auto"><tr><td>${t('sub')}</td><td>${C.fmt(tot.sub, S.lang)} ${esc(cur.cur)}</td></tr>${cur.tax ? `<tr><td>${t('tax')} ${cur.tax}</td><td>${C.fmt(tot.tax, S.lang)}</td></tr>` : ''}<tr><th>${t('grand')}</th><th>${C.fmt(tot.total, S.lang)} ${esc(cur.cur)}</th></tr></table>`;
  const p = N && await N.printPdf(shell(h), no + '.pdf');
  if (p) { if (confirm(t('markBilled') + '?')) { un.forEach(l => l.billed = true); await store.set('work', S.work); } say(t('pdfSaved') + ': ' + p); } render();
}
/* ---------- events ---------- */
document.addEventListener('click', e => { const tb = e.target.closest('[data-tab]'); if (tb) { S.tab = tb.dataset.tab; S.msg = ''; return render(); } const a = e.target.closest('[data-act]'); if (a) { e.preventDefault(); act(a.dataset.act, a); } });
document.addEventListener('change', async e => {
  const el = e.target; if (await change2(el)) return;
  if (el.id === 'pfTheme') { S.prefs.theme = el.value; await savePrefs(); return render(); }
  if (el.id === 'pfCur') { S.prefs.cur = el.value.trim() || 'EGP'; await savePrefs(); }
  if (el.id === 'pfDate') { S.prefs.dfmt = el.value; await savePrefs(); return render(); }
  if (el.id === 'pfCo') { S.prefs.company = el.value; await savePrefs(); }
  if (el.id === 'langSel') { S.lang = el.value; await store.set('settings', { lang: S.lang }); return render(); }
  if (el.id === 'eMode') { S.entry = { mode: el.value, pass: 1, first: null, vals: [], bad: [], n: S.entry.n, ok: S.entry.ok, t0: S.entry.t0 }; return render(); }
  if (el.id === 'clAll' || el.id === 'dpAll') { $$('.' + el.id.slice(0, 2) + 'c').forEach(x => x.checked = false); }
  if (el.classList.contains('clc') || el.classList.contains('dpc')) { const p = el.classList.contains('clc') ? 'cl' : 'dp'; if (el.checked) $('#' + p + 'All').checked = false; }
  if (el.id === 'pvG') S.pv.g = +el.value; if (el.id === 'pvV') S.pv.v = +el.value; if (el.id === 'pvA') S.pv.a = el.value; if (el.id === 'pvS') S.pv.s = +el.value; if (el.id === 'pvC') S.pv.ch = el.value;
  if (/^pv/.test(el.id)) return render();
  if (el.id === 'meN') { S.work.me = el.value; await store.set('work', S.work); }
  if (el.dataset && el.dataset.r != null && el.closest('td')) { const r = +el.dataset.r, c = +el.dataset.c; if (S.ds.rows[r][c] !== el.value) { snap(); S.ds.rows[r][c] = el.value; await saveDs(); } }
});
document.addEventListener('input', e => { if (e.target.dataset && e.target.dataset.mask) { const mx = { phone: 11, nid: 14 }[e.target.dataset.mask] || 40; e.target.value = C.digits(e.target.value).replace(/\D/g, '').slice(0, mx); return; } if (e.target.id === 'q') { S.q = e.target.value; S.page = 0; const pos = e.target.selectionStart; render(); const q = $('#q'); q.focus(); q.setSelectionRange(pos, pos); } });
document.addEventListener('keydown', e => {
  if (!e.target.classList || !e.target.classList.contains('ef')) return;
  if (e.key === 'Enter') { e.preventDefault(); const f = $$('.ef'), i = f.indexOf(e.target); if (e.ctrlKey || i === f.length - 1) { S.entry.vals = entryCollect(); entrySave(); } else f[i + 1].focus(); }
});
async function boot() {
  const st = await store.get('settings'); if (st && st.lang) S.lang = st.lang; else if (!N) S.lang = (navigator.language || 'ar').slice(0, 2); if (!window.I18N[S.lang]) S.lang = 'ar';
  const pf = await store.get('prefs'); if (pf) Object.assign(S.prefs, pf); delete S.prefs.support; delete S.prefs.anydesk; { const rc = await store.get('recipes'); if (rc) S.recipes = rc; } applyTheme();
  S.idx = (await store.get('index')) || []; const w = await store.get('work'); if (w) S.work = w;
  if (N) { S.dev = await N.device(); S.ver = await N.version(); S.lic = await N.licState(); render(); await licRefresh(); setInterval(async () => { const was = S.lic.locked; if (!was && Date.now() - (S.lastRef || 0) < 3600000) return; S.lastRef = Date.now(); await licRefresh(); if (was || S.lic.locked) { if (!document.activeElement || !['TEXTAREA', 'INPUT'].includes(document.activeElement.tagName)) render(); } }, 40000); } else { S.dev = 'XXXX-XXXX-XXXX-XXXX'; S.ver = 'web'; }
  window.__dw = { xlsxStyled, runOp, licRefresh, S, render, act, adopt, fromAOA, store, t }; render();
}
boot();
})();
