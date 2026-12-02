(function () {
'use strict';
const C = window.Core, N = window.native || null, FREE_LIMIT = 300, PAGE = 100;
const S = { lang: 'ar', tab: 'home', idx: [], ds: null, page: 0, q: '', hist: [], lic: { locked: true }, dev: '', ver: '', work: { me: '', projects: [] }, msg: '', msgCls: '', entry: { mode: 'normal', pass: 1, first: null, vals: [], bad: [], n: 0, ok: 0, t0: 0, last: null }, pv: { g: 0, v: -1, a: 'sum', s: -1, ch: 'bar' }, ck: {}, timer: null, chart: null };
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
async function importFile() {
  let f; if (N) f = await N.openFile(); else return;
  if (!f) return; const u = b64ToBytes(f.b64); let aoa;
  if (/\.(csv|txt)$/i.test(f.name)) { const txt = new TextDecoder('utf-8').decode(u).replace(/^\uFEFF/, ''); const wb = XLSX.read(txt, { type: 'string', raw: true }); aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' }); }
  else { const wb = XLSX.read(u, { type: 'array', cellDates: true }); aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' }); }
  await adopt(fromAOA(aoa, true, f.name.replace(/\.[^.]+$/, '')));
}
async function pasteConvert() {
  const txt = $('#pasteBox').value; if (!txt.trim()) return;
  const aoa = txt.replace(/\r/g, '').split('\n').filter(l => l.length).map(l => l.split(l.includes('\t') ? '\t' : (l.includes(';') ? ';' : ',')));
  await adopt(fromAOA(aoa, $('#pasteHdr').checked, 'Paste ' + new Date().toISOString().slice(0, 10)));
}
function wbOf(ds) { const ws = XLSX.utils.aoa_to_sheet([ds.cols].concat(ds.rows)); const wb = XLSX.utils.book_new(); if (rtl()) ws['!views'] = [{ RTL: true }]; XLSX.utils.book_append_sheet(wb, ws, 'Data'); if (rtl()) wb.Workbook = { Views: [{ RTL: true }] }; return wb; }
async function exportAs(kind) {
  if (!S.ds) return; let out, ext, filt;
  if (kind === 'xlsx') { out = bytesToB64(new Uint8Array(XLSX.write(wbOf(S.ds), { type: 'array', bookType: 'xlsx' }))); ext = 'xlsx'; filt = [{ name: 'Excel', extensions: ['xlsx'] }]; }
  else { const csv = '\uFEFF' + XLSX.utils.sheet_to_csv(wbOf(S.ds).Sheets.Data); out = bytesToB64(new TextEncoder().encode(csv)); ext = 'csv'; filt = [{ name: 'CSV', extensions: ['csv'] }]; }
  const p = N && await N.saveFile(S.ds.name + '.' + ext, out, filt); if (p) say(t('pdfSaved') + ': ' + p);
  render();
}
/* ---------- views ---------- */
const TABS = ['home', 'data', 'clean', 'check', 'entry', 'analyze', 'report', 'work', 'settings'];
function needDs(inner) { return S.ds ? inner() : `<div class="card mut">${t('noData')}</div>`; }
function colOpts(sel, none) { return (none ? `<option value="-1">${t('none')}</option>` : '') + S.ds.cols.map((c, i) => `<option value="${i}" ${+sel === i ? 'selected' : ''}>${esc(c)}</option>`).join(''); }
function vHome() {
  const list = S.idx.map(d => `<div class="ds"><div><b>${esc(d.name)}</b> <span class="mut">${d.rows} ${t('rows')} · ${d.cols} ${t('cols')}</span></div><div class="row"><button class="b" data-act="openDs" data-id="${d.id}">${t('open')}</button><button class="b g" data-act="renDs" data-id="${d.id}">${t('rename')}</button><button class="b r" data-act="delDs" data-id="${d.id}">${t('del')}</button></div></div>`).join('') || `<span class="mut">${t('noData')}</span>`;
  return `<h2>${t('app')}</h2><div class="card"><div class="row"><button class="b y" data-act="import">${t('importFile')}</button><button class="b" data-act="goPaste">${t('paste')}</button></div></div><div class="card"><h3 style="margin-top:0">${t('datasets')}</h3>${list}</div>
  <div class="card mut">${t('privacy')}</div>`;
}
function vData() {
  const paste = `<div class="card"><h3 style="margin-top:0">${t('paste')}</h3><textarea id="pasteBox" placeholder="${esc(t('pasteHint'))}"></textarea><div class="row"><label><input type="checkbox" id="pasteHdr" checked> ${t('firstHeader')}</label><button class="b" data-act="pasteGo">${t('pasteGo')}</button></div></div>`;
  const top = `<div class="row"><button class="b y" data-act="import">${t('importFile')}</button><button class="b" data-act="exportXlsx">${t('exportXlsx')}</button><button class="b g" data-act="exportCsv">${t('exportCsv')}</button><button class="b g" data-act="addRow">${t('addRow')}</button><button class="b g" data-act="addCol">${t('addCol')}</button><button class="b g" data-act="undo" ${S.hist.length ? '' : 'disabled'}>${t('undo')}</button></div>`;
  if (!S.ds) return `<h2>${t('data')}</h2>${top}${paste}`;
  const ds = S.ds, q = S.q ? C.keyOf(S.q) : '';
  let ids = ds.rows.map((_, i) => i); if (q) ids = ids.filter(i => ds.rows[i].some(c => C.keyOf(c).includes(q)));
  const pages = Math.max(1, Math.ceil(ids.length / PAGE)); S.page = Math.min(S.page, pages - 1);
  const slice = ids.slice(S.page * PAGE, S.page * PAGE + PAGE);
  const hl = S.ck.hl || {};
  const th = '<th>#</th>' + ds.cols.map((c, i) => `<th>${esc(c)}</th>`).join('');
  const tr = slice.map(r => `<tr><td class="rn">${r + 1}</td>${ds.rows[r].map((v, c) => `<td class="${hl[r + ':' + c] ? 'bad' : ''}"><input data-r="${r}" data-c="${c}" value="${esc(v)}"></td>`).join('')}</tr>`).join('');
  return `<h2>${esc(ds.name)} <small class="mut">${ds.rows.length} ${t('rows')} · ${ds.cols.length} ${t('cols')}</small></h2>${top}<div class="row"><input id="q" placeholder="${esc(t('search'))}" value="${esc(S.q)}"></div>
  <div class="grid"><table><thead><tr>${th}</tr></thead><tbody>${tr}</tbody></table></div>
  <div class="pg"><button class="b g" data-act="pg" data-d="-1">‹</button>${t('page')} ${S.page + 1} / ${pages}<button class="b g" data-act="pg" data-d="1">›</button></div>${S.ds.rows.length ? '' : paste}`;
}
function colPick(id) { return `<div class="row"><label><input type="checkbox" id="${id}All" checked> ${t('allCols')}</label></div><div id="${id}List">${S.ds.cols.map((c, i) => `<label class="chk"><input type="checkbox" class="${id}c" value="${i}"> ${esc(c)}</label>`).join('')}</div>`; }
function pickedCols(id) { if ($('#' + id + 'All') && $('#' + id + 'All').checked) return S.ds.cols.map((_, i) => i); return $$('.' + id + 'c:checked').map(x => +x.value); }
function vClean() {
  return `<h2>${t('cleanTitle')}</h2>` + needDs(() => `<div class="card"><h3 style="margin-top:0">${t('colsToApply')}</h3>${colPick('cl')}
  <label class="chk"><input type="checkbox" id="oTrim" checked> ${t('opTrim')}</label><label class="chk"><input type="checkbox" id="oAr" checked> ${t('opArabic')}</label><label class="chk"><input type="checkbox" id="oDg" checked> ${t('opDigits')}</label><label class="chk"><input type="checkbox" id="oTt"> ${t('opTitle')}</label><label class="chk"><input type="checkbox" id="oEm" checked> ${t('opEmpty')}</label>
  <div class="row"><button class="b y" data-act="runClean">${t('runClean')}</button><button class="b g" data-act="undo" ${S.hist.length ? '' : 'disabled'}>${t('undo')}</button></div></div>
  <div class="card"><h3 style="margin-top:0">${t('opDups')}</h3><div class="mut">${t('dupCols')}</div>${colPick('dp')}${has('pro') ? `<label class="chk"><input type="checkbox" id="dpFz"> ${t('fuzzy')}</label>` : ''}
  <div class="row"><button class="b" data-act="findDups">${t('findDups')}</button>${S.dupGroups ? `<button class="b r" data-act="rmDups" ${S.dupGroups.length ? '' : 'disabled'}>${t('removeDupsKeep')}</button>` : ''}</div>
  ${S.dupGroups ? `<div class="msg ${S.dupGroups.length ? 'warn' : ''}">${S.dupGroups.length} ${t('dupFound')}</div>${S.dupGroups.slice(0, 15).map(g => `<div class="mut">${g.map(i => i + 1).join(', ')}: ${esc(S.ds.rows[g[0]].slice(0, 3).join(' | '))}</div>`).join('')}` : ''}</div>`);
}
const CHKTYPES = ['required', 'nid', 'phone', 'email', 'date', 'number'];
function vCheck() {
  return `<h2>${t('checkTitle')}</h2>` + needDs(() => {
    const rows = S.ds.cols.map((c, i) => { const ty = S.ck.types && S.ck.types[i] || (C.detectType(S.ds.rows.map(r => r[i])).replace('text', 'required')); return `<tr><td style="padding:6px 8px">${esc(c)}</td><td><select class="ckt" data-c="${i}"><option value="">—</option>${CHKTYPES.map(x => `<option value="${x}" ${ty === x ? 'selected' : ''}>${t('t_' + x)}</option>`).join('')}</select></td></tr>`; }).join('');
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
  return `<h2>${t('entryTitle')}</h2>` + needDs(() => {
    const E = S.entry, mins = E.t0 ? (Date.now() - E.t0) / 3600000 : 0;
    const flds = S.ds.cols.map((c, i) => `<div class="fld ${E.bad.includes(i) ? 'bad' : ''}"><label>${esc(c)}</label><input class="ef" data-c="${i}" value="${esc(E.vals[i] || '')}" autocomplete="off"></div>`).join('');
    return `<div class="card"><div class="row"><label>${t('mode')}: <select id="eMode"><option value="normal" ${E.mode === 'normal' ? 'selected' : ''}>${t('normal')}</option>${has('pro') ? `<option value="dbl" ${E.mode === 'dbl' ? 'selected' : ''}>${t('dbl')}</option>` : ''}</select></label>
    <span class="stat"><b>${E.n}</b>${t('recs')}</span><span class="stat"><b>${mins > 0 && E.n ? Math.round(E.n / mins) : 0}</b>${t('recHour')}</span>${E.mode === 'dbl' ? `<span class="stat"><b>${E.n ? Math.round(E.ok / E.n * 100) : 100}%</b>${t('acc')}</span>` : ''}</div>
    ${E.mode === 'dbl' ? `<div class="msg warn">${E.pass === 1 ? t('pass1') : t('pass2')}</div>` : ''}${E.msg ? `<div class="msg ${E.msgBad ? 'bad' : ''}">${E.msg}</div>` : ''}
    <div class="mut" style="margin-bottom:8px">${t('entryHelp')}</div>${flds}<button class="b y" data-act="saveRec">${t('saveRec')}</button></div>`;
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
function pivotData() { const p = S.pv; if (!S.ds || p.g >= S.ds.cols.length) return null; if (p.a !== 'count' && p.v < 0) { const nc = numCols(); if (!nc.length) return null; p.v = nc[0].i; } return C.pivot(S.ds.rows, p.g, p.v, p.a, p.s); }
function summaryLines() {
  const L = [], ds = S.ds; L.push(t('sumRows', { n: ds.rows.length, c: ds.cols.length }));
  const nc = numCols(); const pd = nc.length ? (S.pv.v >= 0 ? C.pivot(ds.rows, S.pv.g, S.pv.v, 'sum') : C.pivot(ds.rows, S.pv.g, nc[0].i, 'sum')) : null;
  if (pd && pd.rows.length > 1) { const tot = pd.rows.reduce((a, r) => a + r.total, 0), vi = S.pv.v >= 0 ? S.pv.v : nc[0].i, top = pd.rows[0], low = pd.rows[pd.rows.length - 1]; L.push(t('sumTop', { g: ds.cols[S.pv.g], v: ds.cols[vi], k: top.key, x: C.fmt(top.total, S.lang), p: tot ? Math.round(top.total / tot * 100) : 0 })); L.push(t('sumLow', { k: low.key, x: C.fmt(low.total, S.lang) })); }
  nc.slice(0, 4).forEach(x => { L.push(t('sumRange', { c: ds.cols[x.i], a: C.fmt(x.st.min, S.lang), b: C.fmt(x.st.max, S.lang), m: C.fmt(x.st.mean, S.lang) })); const o = C.outliers(ds.rows.map(r => r[x.i])); if (o.length) L.push(t('sumOut', { n: o.length, c: ds.cols[x.i] })); });
  ds.cols.forEach((c, i) => { const e = ds.rows.filter(r => !C.trimAll(r[i] == null ? '' : r[i])).length; if (e) L.push(t('sumEmpty', { c, n: e })); });
  return L;
}
function vAnalyze() {
  return `<h2>${t('analyzeTitle')}</h2>` + needDs(() => {
    const nc = numCols(), p = S.pv;
    const st = nc.length ? `<table><thead><tr><th>${t('colName')}</th><th>${t('count')}</th><th>${t('sum')}</th><th>${t('mean')}</th><th>${t('median')}</th><th>${t('min')}</th><th>${t('max')}</th><th>${t('sd')}</th></tr></thead><tbody>${nc.map(x => `<tr><td style="padding:5px 8px">${esc(S.ds.cols[x.i])}</td>${['count', 'sum', 'mean', 'median', 'min', 'max', 'sd'].map(k => `<td style="padding:5px 8px">${C.fmt(x.st[k], S.lang)}</td>`).join('')}</tr>`).join('')}</tbody></table>` : '';
    const pd = pivotData();
    const ptab = pd ? `<table><thead><tr><th>${esc(S.ds.cols[p.g])}</th>${pd.cols.map(c => `<th>${esc(c || t('total'))}</th>`).join('')}${pd.cols.length > 1 ? `<th>${t('total')}</th>` : ''}</tr></thead><tbody>${pd.rows.slice(0, 200).map(r => `<tr><td style="padding:5px 8px">${esc(r.key)}</td>${r.vals.map(v => `<td style="padding:5px 8px">${C.fmt(v, S.lang)}</td>`).join('')}${pd.cols.length > 1 ? `<td style="padding:5px 8px"><b>${C.fmt(r.total, S.lang)}</b></td>` : ''}</tr>`).join('')}</tbody></table>` : '';
    const outs = nc.map(x => ({ c: x.i, o: C.outliers(S.ds.rows.map(r => r[x.i])) })).filter(x => x.o.length);
    return `<div class="card"><h3 style="margin-top:0">${t('stats')}</h3>${st || `<span class="mut">—</span>`}</div>
    <div class="card"><h3 style="margin-top:0">${t('pivotT')}</h3><div class="row"><label>${t('groupBy')} <select id="pvG">${colOpts(p.g)}</select></label><label>${t('valueCol')} <select id="pvV">${colOpts(p.v, true)}</select></label><label>${t('aggr')} <select id="pvA">${['sum', 'count', 'avg', 'min', 'max'].map(a => `<option value="${a}" ${p.a === a ? 'selected' : ''}>${t(a)}</option>`).join('')}</select></label><label>${t('splitBy')} <select id="pvS">${colOpts(p.s, true)}</select></label><label>${t('chart')} <select id="pvC">${['bar', 'line', 'pie'].map(a => `<option value="${a}" ${p.ch === a ? 'selected' : ''}>${t(a)}</option>`).join('')}</select></label></div>
    ${pd ? `<canvas id="chart" height="110"></canvas><div class="grid" style="margin-top:10px;max-height:300px">${ptab}</div>` : ''}</div>
    <div class="card"><h3 style="margin-top:0">${t('outT')}</h3>${outs.length ? outs.map(x => `<div>${esc(S.ds.cols[x.c])}: ${x.o.slice(0, 12).map(i => `<a href="#" data-act="jumpCell" data-r="${i}" data-c="${x.c}">#${i + 1} (${esc(S.ds.rows[i][x.c])})</a>`).join(' , ')}</div>`).join('') : `<span class="mut">${t('outNone')}</span>`}</div>
    <div class="card"><h3 style="margin-top:0">${t('summaryT')}</h3>${summaryLines().map(l => `<div style="margin:4px 0">• ${esc(l)}</div>`).join('')}</div>`;
  });
}
function drawChart() {
  const cv = $('#chart'); if (!cv) return; const pd = pivotData(); if (!pd) return; if (S.chart) S.chart.destroy();
  const pal = ['#0f1f3d', '#f5b82e', '#2e7dd6', '#1f9d63', '#d64545', '#8a5cd0', '#e07a2e', '#3bb3b3'];
  const rows = pd.rows.slice(0, 20), ch = S.pv.ch;
  const ds = ch === 'pie' || pd.cols.length <= 1 ? [{ label: S.ds.cols[S.pv.g], data: rows.map(r => r.total), backgroundColor: ch === 'pie' ? rows.map((_, i) => pal[i % 8]) : pal[0], borderColor: pal[0] }] : pd.cols.map((c, i) => ({ label: c || '', data: rows.map(r => r.vals[i]), backgroundColor: pal[i % 8], borderColor: pal[i % 8] }));
  S.chart = new Chart(cv, { type: ch, data: { labels: rows.map(r => r.key), datasets: ds }, options: { animation: false, responsive: true, plugins: { legend: { display: ch === 'pie' || pd.cols.length > 1 } } } });
}
function vReport() {
  return `<h2>${t('reportTitle')}</h2>` + (!has('pro') ? needPro() : '') + (!has('pro') ? '' : needDs)(() => `<div class="card"><div class="fld"><label>${t('repName')}</label><input id="rpT" value="${esc(S.ds.name)}"></div><div class="fld"><label>${t('repLogo')}</label><input id="rpL" value="${esc(S.work.me)}"></div><div class="fld"><label>${t('repBy')}</label><input id="rpB"></div>
  <label class="chk"><input type="checkbox" id="rS" checked> ${t('incStats')}</label><label class="chk"><input type="checkbox" id="rP" checked> ${t('incPivot')}</label><label class="chk"><input type="checkbox" id="rM" checked> ${t('incSummary')}</label><label class="chk"><input type="checkbox" id="rD"> ${t('incTable')}</label>
  <button class="b y" data-act="makeReport">${t('makePdf')}</button></div>`);
}
const PDFCSS = `body{font-family:'Segoe UI','Noto Sans Arabic',Tahoma,sans-serif;color:#1b2433;margin:0;font-size:12px}h1{color:#0f1f3d;margin:0 0 4px}h3{color:#0f1f3d;border-bottom:2px solid #f5b82e;padding-bottom:3px;margin-top:20px}table{border-collapse:collapse;width:100%}td,th{border:1px solid #cfd6e4;padding:4px 7px;text-align:start}th{background:#eef1f8}.hd{background:#0f1f3d;color:#fff;padding:14px 18px;margin-bottom:14px}.hd b{color:#f5b82e;font-size:18px}.m{color:#6b7587}img{max-width:100%}.t{text-align:end}.wm{color:#b00;font-size:10px;margin-top:20px}`;
function shell(inner) { return `<!doctype html><html dir="${rtl() ? 'rtl' : 'ltr'}" lang="${S.lang}"><head><meta charset="utf-8"><style>${PDFCSS}</style></head><body>${inner}</body></html>`; }
async function makeReport() {
  const ds = S.ds, nc = numCols(), pd = $('#rP').checked ? pivotData() : null; let img = '';
  if ($('#rP').checked && pd) { const c = document.createElement('canvas'); c.width = 900; c.height = 360; c.style.display = 'none'; document.body.appendChild(c); const ch = new Chart(c, { type: S.pv.ch, data: { labels: pd.rows.slice(0, 15).map(r => r.key), datasets: [{ label: ds.cols[S.pv.g], data: pd.rows.slice(0, 15).map(r => r.total), backgroundColor: S.pv.ch === 'pie' ? pd.rows.slice(0, 15).map((_, i) => ['#0f1f3d', '#f5b82e', '#2e7dd6', '#1f9d63', '#d64545', '#8a5cd0', '#e07a2e', '#3bb3b3'][i % 8]) : '#0f1f3d', borderColor: '#0f1f3d' }] }, options: { animation: false, responsive: false } }); img = c.toDataURL('image/png'); ch.destroy(); c.remove(); }
  let h = `<div class="hd"><b>${esc($('#rpL').value || t('app'))}</b><h1 style="color:#fff">${esc($('#rpT').value)}</h1><span>${new Date().toISOString().slice(0, 10)}${$('#rpB').value ? ' · ' + t('repBy') + ': ' + esc($('#rpB').value) : ''}</span></div>`;
  if ($('#rM').checked) h += `<h3>${t('summaryT')}</h3>` + summaryLines().map(l => `<div>• ${esc(l)}</div>`).join('');
  if ($('#rS').checked && nc.length) h += `<h3>${t('stats')}</h3><table><tr><th>${t('colName')}</th><th>${t('count')}</th><th>${t('sum')}</th><th>${t('mean')}</th><th>${t('min')}</th><th>${t('max')}</th></tr>${nc.map(x => `<tr><td>${esc(ds.cols[x.i])}</td>${['count', 'sum', 'mean', 'min', 'max'].map(k => `<td>${C.fmt(x.st[k], S.lang)}</td>`).join('')}</tr>`).join('')}</table>`;
  if (pd) h += `<h3>${t('pivotT')}: ${esc(ds.cols[S.pv.g])}</h3>${img ? `<img src="${img}">` : ''}<table><tr><th>${esc(ds.cols[S.pv.g])}</th>${pd.cols.map(c => `<th>${esc(c || t('total'))}</th>`).join('')}${pd.cols.length > 1 ? `<th>${t('total')}</th>` : ''}</tr>${pd.rows.slice(0, 40).map(r => `<tr><td>${esc(r.key)}</td>${r.vals.map(v => `<td>${C.fmt(v, S.lang)}</td>`).join('')}${pd.cols.length > 1 ? `<td><b>${C.fmt(r.total, S.lang)}</b></td>` : ''}</tr>`).join('')}</table>`;
  if ($('#rD').checked) h += `<h3>${t('data')}</h3><table><tr>${ds.cols.map(c => `<th>${esc(c)}</th>`).join('')}</tr>${ds.rows.slice(0, 30).map(r => `<tr>${r.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`).join('')}</table>`;
  const p = N && await N.printPdf(shell(h), ($('#rpT').value || 'report') + '.pdf'); say(p ? t('pdfSaved') + ': ' + p : ''); render();
}
function vWork() {
  if (!has('pro')) return `<h2>${t('workTitle')}</h2>` + needPro();
  const W = S.work, cur = W.projects.find(p => p.id === W.cur) || null;
  const plist = W.projects.map(p => `<button class="b ${p.id === W.cur ? 'y' : 'g'}" data-act="selProj" data-id="${p.id}">${esc(p.name)} · ${esc(p.client)}</button>`).join(' ');
  let body = '';
  if (cur) {
    const un = cur.logs.filter(l => !l.billed), tot = C.invoiceTotal(un.map(l => ({ qty: l.qty, rate: cur.rate })), cur.tax);
    body = `<div class="card"><h3 style="margin-top:0">${esc(cur.name)} <small class="mut">${esc(cur.client)} · ${t(cur.billing === 'rec' ? 'perRec' : 'perHour')} · ${cur.rate} ${esc(cur.cur)}</small></h3>
    <div class="row"><label>${t('date')} <input type="date" id="lgD" value="${new Date().toISOString().slice(0, 10)}"></label><label>${t('qty')} <input type="number" id="lgQ" step="any" style="width:100px" value="${W.timerQty || ''}"></label><label>${t('note')} <input id="lgN"></label><button class="b y" data-act="addLog">${t('addLog')}</button>
    <span class="mut">${t('timer')}:</span><button class="b g" data-act="timer">${S.timer ? t('stop') : t('start')}</button><b id="tm"></b></div>
    <table><thead><tr><th>${t('date')}</th><th>${t('qty')}</th><th>${t('note')}</th><th>${t('amount')}</th><th></th></tr></thead><tbody>${cur.logs.map((l, i) => `<tr style="${l.billed ? 'opacity:.5' : ''}"><td style="padding:5px 8px">${l.d}</td><td style="padding:5px 8px">${l.qty}</td><td style="padding:5px 8px">${esc(l.note)}</td><td style="padding:5px 8px">${C.fmt(l.qty * cur.rate, S.lang)}</td><td><button class="b g" data-act="delLog" data-i="${i}">×</button></td></tr>`).join('')}</tbody></table>
    <div class="row" style="margin-top:10px"><span class="stat"><b>${C.fmt(tot.total, S.lang)} ${esc(cur.cur)}</b>${t('unbilled')}</span><button class="b" data-act="makeInv" ${un.length ? '' : 'disabled'}>${t('makeInv')}</button></div></div>`;
  }
  return `<h2>${t('workTitle')}</h2><div class="card"><div class="fld"><label>${t('yourName')}</label><input id="meN" value="${esc(W.me)}"></div></div>
  <div class="card"><h3 style="margin-top:0">${t('projects')}</h3><div class="row">${plist}</div>
  <div class="row"><input id="npN" placeholder="${esc(t('projName'))}"><input id="npC" placeholder="${esc(t('client'))}"><select id="npB"><option value="rec">${t('perRec')}</option><option value="hr">${t('perHour')}</option></select><input id="npR" type="number" step="any" placeholder="${esc(t('rate'))}" style="width:90px"><input id="npU" value="EGP" style="width:70px" title="${esc(t('currency'))}"><input id="npT" type="number" placeholder="${esc(t('tax'))}" style="width:80px"><button class="b" data-act="newProj">${t('newProj')}</button></div></div>${body}`;
}
function vSettings() {
  const L = S.lic;
  return `<h2>${t('setTitle')}</h2><div class="card"><div class="row"><label>${t('lang')}: <select id="langSel">${[['ar', 'العربية'], ['en', 'English'], ['es', 'Español'], ['it', 'Italiano']].map(([k, n]) => `<option value="${k}" ${S.lang === k ? 'selected' : ''}>${n}</option>`).join('')}</select></label></div></div>
  <div class="card"><h3 style="margin-top:0">${t('actTitle')}</h3><div class="msg">${t('activated')} · ${t('plan')}: ${esc(L.plan)}${L.exp ? ' · ' + t('expires') + ': ' + L.exp : ''}${L.days != null ? ' (' + t('daysLeft', { n: L.days }) + ')' : ''}</div>
  <div class="fld"><label>${t('deviceCode')}</label><code class="big">${esc(S.dev)}</code></div></div>
  <div class="card"><h3 style="margin-top:0">${t('backup')}</h3><div class="row"><button class="b" data-act="backup">${t('backupNow')}</button><button class="b g" data-act="restore">${t('restore')}</button></div></div>
  <div class="card mut">${t('privacy')}<br>${t('version')}: ${esc(S.ver)}</div>`;
}
const VIEWS = { home: vHome, data: vData, clean: vClean, check: vCheck, entry: vEntry, analyze: vAnalyze, report: vReport, work: vWork, settings: vSettings };
function vLock() {
  const L = S.lic || {}, st = L.state || 'offline', msgKey = { pending: 'st_pending', expired: 'st_expired', suspended: 'st_suspended', offline: 'st_offline', bad: 'st_bad' }[st] || 'st_offline';
  return `<div style="max-width:560px;margin:6vh auto"><div class="card"><div style="text-align:center"><b style="font-size:22px;color:var(--navy)">${t('app')}</b><div class="mut">${t('tag')}</div></div>
  <h3>${t('lockTitle')}</h3><div class="msg warn">${t(msgKey)}${L.why && st !== 'pending' ? '<br><small>' + esc(L.why) + '</small>' : ''}</div>${S.lockMsg ? `<div class="msg ${S.lockBad ? 'bad' : ''}">${esc(S.lockMsg)}</div>` : ''}
  <div class="fld"><label>${t('deviceCode')}</label><code class="big">${esc(S.dev)}</code></div>
  ${st === 'pending' || st === 'expired' ? `<div class="row"><input id="lkN" placeholder="${esc(t('yourName2'))}"><input id="lkP" placeholder="${esc(t('yourPhone'))}" dir="ltr"><button class="b y" data-act="lkReq" ${L.req ? 'disabled' : ''}>${t('reqAct')}</button></div>${L.req ? `<div class="mut">${t('reqSent')}</div>` : ''}` : ''}
  ${st === 'pending' && L.trialDays > 0 ? `<div class="row"><button class="b" data-act="lkTrial">${t('startTrial')} (${L.trialDays})</button></div>` : ''}
  <div class="fld" style="margin-top:12px"><label>${t('haveKey')}</label><textarea id="keyBox" dir="ltr" style="min-height:60px"></textarea></div><div class="row"><button class="b y" data-act="lkKey">${t('activate')}</button><button class="b g" data-act="lkRefresh">${t('runCheck')} ↻</button>
  <select id="langSel" style="margin-inline-start:auto">${[['ar', 'العربية'], ['en', 'English'], ['es', 'Español'], ['it', 'Italiano']].map(([k, n]) => `<option value="${k}" ${S.lang === k ? 'selected' : ''}>${n}</option>`).join('')}</select></div></div></div>`;
}
async function licRefresh(o) { if (!N) return; try { S.lic = await N.licRefresh(o); } catch (e) { S.lockMsg = t('netErr'); S.lockBad = 1; } }
function render(keepEntry, focusC) {
  if (locked()) { document.documentElement.lang = S.lang; document.documentElement.dir = rtl() ? 'rtl' : 'ltr'; $('#app').innerHTML = vLock(); return; }
  document.documentElement.lang = S.lang; document.documentElement.dir = rtl() ? 'rtl' : 'ltr';
  const nav = TABS.map(k => `<button data-tab="${k}" class="${S.tab === k ? 'on' : ''}">${t(k)}</button>`).join('');
  $('#app').innerHTML = `<nav><div class="brand"><b>${t('app')}</b><small>${t('tag')}</small></div>${nav}<div class="sp"></div><div class="plan">${S.lic.state === 'trial' ? 'Trial' + (S.lic.days != null ? ' · ' + t('daysLeft', { n: S.lic.days }) : '') : '✓ ' + esc(S.lic.plan || t('activated'))}</div></nav><main>${S.msg ? `<div class="msg ${S.msgCls}">${esc(S.msg)}</div>` : ''}${VIEWS[S.tab]()}</main>`;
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
  const d = el.dataset;
  switch (a) {
    case 'import': return importFile();
    case 'goPaste': S.tab = 'data'; S.ds = null; return render();
    case 'pasteGo': return pasteConvert();
    case 'openDs': S.ds = await store.get('ds_' + d.id); S.hist = []; S.page = 0; S.ck = {}; S.dupGroups = null; S.entry = { mode: 'normal', pass: 1, first: null, vals: [], bad: [], n: 0, ok: 0, t0: 0 }; S.tab = 'data'; return render();
    case 'renDs': { const n = prompt(t('rename'), (S.idx.find(x => x.id === d.id) || {}).name); if (n) { const m = S.idx.find(x => x.id === d.id); m.name = n; const ds = await store.get('ds_' + d.id); ds.name = n; await store.set('ds_' + d.id, ds); if (S.ds && S.ds.id === d.id) S.ds.name = n; await store.set('index', S.idx); render(); } return; }
    case 'delDs': if (confirm(t('confirmDel'))) { await store.del('ds_' + d.id); S.idx = S.idx.filter(x => x.id !== d.id); await store.set('index', S.idx); if (S.ds && S.ds.id === d.id) S.ds = null; render(); } return;
    case 'exportXlsx': return exportAs('xlsx'); case 'exportCsv': return exportAs('csv');
    case 'addRow': if (S.ds) { if (S.ds.rows.length >= limit()) { say(t('limit', { n: FREE_LIMIT }), 'warn'); return render(); } snap(); S.ds.rows.push(S.ds.cols.map(() => '')); S.page = Math.floor((S.ds.rows.length - 1) / PAGE); await saveDs(); render(); } return;
    case 'addCol': if (S.ds) { const n = prompt(t('colName')); if (n) { snap(); S.ds.cols.push(n); S.ds.rows.forEach(r => r.push('')); await saveDs(); render(); } } return;
    case 'undo': if (S.hist.length) { const h = JSON.parse(S.hist.pop()); S.ds.cols = h.cols; S.ds.rows = h.rows; await saveDs(); render(); } return;
    case 'pg': S.page = Math.max(0, S.page + (+d.d)); return render();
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
  const h = `<div class="hd"><b>${esc(S.work.me || t('app'))}</b><h1 style="color:#fff">${t('invoice')} ${no}</h1><span>${new Date().toISOString().slice(0, 10)}</span></div><p><b>${t('billTo')}:</b> ${esc(cur.client)}<br><b>${esc(cur.name)}</b></p>
  <table><tr><th>${t('date')}</th><th>${t('desc')}</th><th>${t('qty')}</th><th>${t('rate')} (${unit})</th><th>${t('amount')}</th></tr>${un.map(l => `<tr><td>${l.d}</td><td>${esc(l.note || cur.name)}</td><td>${l.qty}</td><td>${cur.rate}</td><td>${C.fmt(l.qty * cur.rate, S.lang)}</td></tr>`).join('')}</table>
  <table style="width:50%;margin-top:12px;margin-inline-start:auto"><tr><td>${t('sub')}</td><td>${C.fmt(tot.sub, S.lang)} ${esc(cur.cur)}</td></tr>${cur.tax ? `<tr><td>${t('tax')} ${cur.tax}</td><td>${C.fmt(tot.tax, S.lang)}</td></tr>` : ''}<tr><th>${t('grand')}</th><th>${C.fmt(tot.total, S.lang)} ${esc(cur.cur)}</th></tr></table>`;
  const p = N && await N.printPdf(shell(h), no + '.pdf');
  if (p) { if (confirm(t('markBilled') + '?')) { un.forEach(l => l.billed = true); await store.set('work', S.work); } say(t('pdfSaved') + ': ' + p); } render();
}
/* ---------- events ---------- */
document.addEventListener('click', e => { const tb = e.target.closest('[data-tab]'); if (tb) { S.tab = tb.dataset.tab; S.msg = ''; return render(); } const a = e.target.closest('[data-act]'); if (a) { e.preventDefault(); act(a.dataset.act, a); } });
document.addEventListener('change', async e => {
  const el = e.target;
  if (el.id === 'langSel') { S.lang = el.value; await store.set('settings', { lang: S.lang }); return render(); }
  if (el.id === 'eMode') { S.entry = { mode: el.value, pass: 1, first: null, vals: [], bad: [], n: S.entry.n, ok: S.entry.ok, t0: S.entry.t0 }; return render(); }
  if (el.id === 'clAll' || el.id === 'dpAll') { $$('.' + el.id.slice(0, 2) + 'c').forEach(x => x.checked = false); }
  if (el.classList.contains('clc') || el.classList.contains('dpc')) { const p = el.classList.contains('clc') ? 'cl' : 'dp'; if (el.checked) $('#' + p + 'All').checked = false; }
  if (el.id === 'pvG') S.pv.g = +el.value; if (el.id === 'pvV') S.pv.v = +el.value; if (el.id === 'pvA') S.pv.a = el.value; if (el.id === 'pvS') S.pv.s = +el.value; if (el.id === 'pvC') S.pv.ch = el.value;
  if (/^pv/.test(el.id)) return render();
  if (el.id === 'meN') { S.work.me = el.value; await store.set('work', S.work); }
  if (el.dataset && el.dataset.r != null && el.closest('td')) { const r = +el.dataset.r, c = +el.dataset.c; if (S.ds.rows[r][c] !== el.value) { snap(); S.ds.rows[r][c] = el.value; await saveDs(); } }
});
document.addEventListener('input', e => { if (e.target.id === 'q') { S.q = e.target.value; S.page = 0; const pos = e.target.selectionStart; render(); const q = $('#q'); q.focus(); q.setSelectionRange(pos, pos); } });
document.addEventListener('keydown', e => {
  if (!e.target.classList || !e.target.classList.contains('ef')) return;
  if (e.key === 'Enter') { e.preventDefault(); const f = $$('.ef'), i = f.indexOf(e.target); if (e.ctrlKey || i === f.length - 1) { S.entry.vals = entryCollect(); entrySave(); } else f[i + 1].focus(); }
});
async function boot() {
  const st = await store.get('settings'); if (st && st.lang) S.lang = st.lang; else if (!N) S.lang = (navigator.language || 'ar').slice(0, 2); if (!window.I18N[S.lang]) S.lang = 'ar';
  S.idx = (await store.get('index')) || []; const w = await store.get('work'); if (w) S.work = w;
  if (N) { S.dev = await N.device(); S.ver = await N.version(); S.lic = await N.licState(); render(); await licRefresh(); setInterval(async () => { const was = S.lic.locked; if (!was && Date.now() - (S.lastRef || 0) < 3600000) return; S.lastRef = Date.now(); await licRefresh(); if (was || S.lic.locked) { if (!document.activeElement || !['TEXTAREA', 'INPUT'].includes(document.activeElement.tagName)) render(); } }, 40000); } else { S.dev = 'XXXX-XXXX-XXXX-XXXX'; S.ver = 'web'; }
  window.__dw = { licRefresh, S, render, act, adopt, fromAOA, store, t }; render();
}
boot();
})();
