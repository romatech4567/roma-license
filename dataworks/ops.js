/* Roma DataWorks ops engine: pure transformations on {cols, rows}. Each op is plain data so it can be recorded as a recipe. */
(function (root) {
  const C = typeof module !== 'undefined' ? require('./core.js') : root.Core;
  const ci = (ds, c) => typeof c === 'number' ? c : ds.cols.indexOf(c);
  const S = v => (v == null ? '' : String(v));
  const MONTHS = { ar: ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'], en: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'] };
  function uniqName(ds, n) { let k = n, i = 2; while (ds.cols.includes(k)) k = n + ' ' + i++; return k; }
  function test(cond, v, dupSet) {
    const s = S(v), k = C.keyOf(s), q = C.keyOf(S(cond.val)), n = C.toNum(v), m = C.toNum(cond.val);
    switch (cond.op) {
      case 'contains': return k.includes(q); case 'notcontains': return !k.includes(q);
      case 'eq': return k === q || (!isNaN(n) && !isNaN(m) && n === m); case 'neq': return !(k === q || (!isNaN(n) && !isNaN(m) && n === m));
      case 'starts': return k.startsWith(q); case 'ends': return k.endsWith(q);
      case 'gt': return !isNaN(n) && n > m; case 'lt': return !isNaN(n) && n < m; case 'ge': return !isNaN(n) && n >= m; case 'le': return !isNaN(n) && n <= m;
      case 'empty': return !C.trimAll(s); case 'notempty': return !!C.trimAll(s);
      case 'dup': return dupSet ? dupSet.has(k) : false;
      case 'after': { const a = C.parseDate(v), b = C.parseDate(cond.val); return !!(a && b && a > b); }
      case 'before': { const a = C.parseDate(v), b = C.parseDate(cond.val); return !!(a && b && a < b); }
    } return true;
  }
  function matchRows(ds, conds, all) {
    conds = (conds || []).map(c => Object.assign({}, c, { ci: ci(ds, c.col) })).filter(c => c.ci >= 0); if (!conds.length) return ds.rows.map((_, i) => i);
    const dups = {}; conds.forEach(c => { if (c.op === 'dup') { const m = new Map(); ds.rows.forEach(r => { const k = C.keyOf(S(r[c.ci])); m.set(k, (m.get(k) || 0) + 1); }); dups[c.ci] = new Set([...m].filter(x => x[1] > 1 && x[0]).map(x => x[0])); } });
    const out = []; ds.rows.forEach((r, i) => { const res = conds.map(c => test(c, r[c.ci], dups[c.ci])); if (all === false ? res.some(Boolean) : res.every(Boolean)) out.push(i); }); return out;
  }
  function splitName(v) { const p = C.trimAll(S(v)).replace(/^(mr|mrs|ms|dr|eng|prof)\.?\s+/i, '').replace(/^(السيد|السيدة|الأستاذ|الاستاذ|الأستاذة|الدكتور|الدكتورة|د\.|م\.)\s*/, '').split(' '); return p.length < 2 ? [p[0] || '', ''] : [p[0], p.slice(1).join(' ')]; }
  function toDateOut(v, fmt) { const d = C.parseDate(v); return d ? C.isoDate(d) : S(v); }
  function cleanName(v) { let s = C.trimAll(C.digits(S(v))).replace(/[^\p{L}\s.'-]/gu, ''); s = s.replace(/^(mr|mrs|ms|dr|eng|prof)\.?\s+/i, '').replace(/^(السيد|السيدة|الأستاذ|الاستاذ|الأستاذة|الدكتور|الدكتورة|د\.|م\.)\s*/, ''); s = C.trimAll(s); return /[A-Za-z]/.test(s) ? C.titleCase(s) : C.arNorm(s, { keepTaa: true }); }
  function cluster(vals, fuzzy) {
    const freq = new Map(); vals.forEach(v => { const s = C.trimAll(S(v)); if (s) freq.set(s, (freq.get(s) || 0) + 1); });
    const keys = [...freq.keys()], groups = new Map(); keys.forEach(k => { const key = C.keyOf(k); (groups.get(key) || groups.set(key, []).get(key)).push(k); });
    let lst = [...groups.entries()].map(([key, arr]) => ({ key, arr }));
    if (fuzzy) { const used = new Set(); const merged = []; lst.sort((a, b) => b.arr.reduce((x, y) => x + freq.get(y), 0) - a.arr.reduce((x, y) => x + freq.get(y), 0)); lst.forEach((g, i) => { if (used.has(i)) return; const grp = { key: g.key, arr: g.arr.slice() }; for (let j = i + 1; j < lst.length; j++) if (!used.has(j) && lst[j].key.length > 3 && C.similar(g.key, lst[j].key, .84)) { grp.arr.push(...lst[j].arr); used.add(j); } merged.push(grp); }); lst = merged; }
    return lst.filter(g => g.arr.length > 1).map(g => { const sorted = g.arr.slice().sort((a, b) => freq.get(b) - freq.get(a)); return { canon: sorted[0], variants: sorted, count: g.arr.reduce((x, y) => x + freq.get(y), 0) }; });
  }
  function evalFormula(f, r, ds, lang) {
    const g = x => { if (x && x.col != null) { const i = ci(ds, x.col); return i >= 0 ? r[i] : ''; } return x && x.v != null ? x.v : ''; };
    const n = x => C.toNum(g(x));
    switch (f.kind) {
      case 'arith': { const a = n(f.a), b = n(f.b); if (isNaN(a) || isNaN(b)) return ''; const o = f.o; const v = o === '+' ? a + b : o === '-' ? a - b : o === '*' ? a * b : o === '/' ? (b ? a / b : '') : ''; return v === '' ? '' : Math.round(v * 1e6) / 1e6; }
      case 'percent': { const a = n(f.a), b = n(f.b); return isNaN(a) || isNaN(b) || !b ? '' : Math.round(a / b * 10000) / 100; }
      case 'concat': return (f.parts || []).map(p => S(g(p))).join(f.sep == null ? ' ' : f.sep);
      case 'len': return S(g(f.a)).length;
      case 'age': { const d = C.parseDate(g(f.a)); if (!d) return ''; const t = f.at ? C.parseDate(f.at) || new Date() : new Date(); let a = t.getUTCFullYear() - d.getUTCFullYear(); if (t.getUTCMonth() < d.getUTCMonth() || (t.getUTCMonth() === d.getUTCMonth() && t.getUTCDate() < d.getUTCDate())) a--; return a; }
      case 'datepart': { const d = C.parseDate(g(f.a)); if (!d) return ''; return f.part === 'year' ? d.getUTCFullYear() : f.part === 'month' ? d.getUTCMonth() + 1 : f.part === 'day' ? d.getUTCDate() : f.part === 'ym' ? d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') : (MONTHS[lang] || MONTHS.en)[d.getUTCMonth()]; }
      case 'if': { const ok = test({ op: f.op, val: f.val }, g(f.a)); return ok ? S(f.then) : S(f.else); }
      case 'round': { const a = n(f.a); return isNaN(a) ? '' : Math.round(a * Math.pow(10, f.d || 0)) / Math.pow(10, f.d || 0); }
      case 'text': return S(g(f.a));
    } return '';
  }
  function apply(ds, op, ctx) {
    ctx = ctx || {}; const rows = ds.rows, out = { cols: ds.cols.slice(), rows: rows.map(r => r.slice()), info: '' };
    const set = (r, c, v) => { r[c] = v; };
    switch (op.op) {
      case 'rename': { const c = ci(ds, op.col); if (c >= 0 && op.name) out.cols[c] = op.name; break; }
      case 'delete': { const del = new Set((op.cols || []).map(x => ci(ds, x)).filter(i => i >= 0)); out.cols = ds.cols.filter((_, i) => !del.has(i)); out.rows = rows.map(r => r.filter((_, i) => !del.has(i))); break; }
      case 'move': { const c = ci(ds, op.col); if (c < 0) break; const to = Math.max(0, Math.min(ds.cols.length - 1, op.to)); const mv = a => { const x = a.splice(c, 1)[0]; a.splice(to, 0, x); }; mv(out.cols); out.rows.forEach(mv); break; }
      case 'dup': { const c = ci(ds, op.col); if (c < 0) break; out.cols.splice(c + 1, 0, uniqName(out, ds.cols[c] + ' copy')); out.rows.forEach((r, i) => r.splice(c + 1, 0, rows[i][c])); break; }
      case 'split': { const c = ci(ds, op.col); if (c < 0) break; let n = 2, parts; if (op.mode === 'name') parts = rows.map(r => splitName(r[c])); else { const d = op.delim === '\\t' ? '\t' : (op.delim || ' '); parts = rows.map(r => S(r[c]).split(d).map(x => C.trimAll(x))); n = Math.min(10, Math.max(2, ...parts.map(p => p.length))); }
        const names = []; for (let i = 0; i < n; i++) names.push(uniqName({ cols: out.cols.concat(names) }, ds.cols[c] + ' ' + (op.mode === 'name' ? (i ? 2 : 1) : i + 1))); out.cols.splice(c + 1, 0, ...names); out.rows.forEach((r, i) => r.splice(c + 1, 0, ...Array.from({ length: n }, (_, k) => parts[i][k] || ''))); if (!op.keep) { const del = c; out.cols.splice(del, 1); out.rows.forEach(r => r.splice(del, 1)); } break; }
      case 'merge': { const cs = (op.cols || []).map(x => ci(ds, x)).filter(i => i >= 0); if (cs.length < 2) break; out.cols.push(uniqName(out, op.name || cs.map(i => ds.cols[i]).join('+'))); out.rows.forEach((r, i) => r.push(cs.map(k => C.trimAll(S(rows[i][k]))).filter(Boolean).join(op.sep == null ? ' ' : op.sep))); if (op.drop) { const del = new Set(cs); out.cols = out.cols.filter((_, i) => !del.has(i)); out.rows = out.rows.map(r => r.filter((_, i) => !del.has(i))); } break; }
      case 'replace': { const cs = (op.cols && op.cols.length ? op.cols : ds.cols.map((_, i) => i)).map(x => ci(ds, x)).filter(i => i >= 0); let n = 0; const f = S(op.find); if (!f) break; const fk = C.keyOf(f);
        out.rows.forEach(r => cs.forEach(c => { const v = S(r[c]); let nv = v; if (op.mode === 'exact') { if (C.keyOf(v) === fk) nv = S(op.repl); } else if (op.mode === 'regex') { try { nv = v.replace(new RegExp(f, 'g'), S(op.repl)); } catch (e) {} } else { if (/\p{L}/u.test(f) && /[\u0600-\u06FF]/.test(f)) { const nvn = C.arNorm(v), fn = C.arNorm(f); if (nvn.includes(fn)) nv = nvn.split(fn).join(S(op.repl)); } else nv = v.split(f).join(S(op.repl)); } if (nv !== v) { r[c] = nv; n++; } })); out.info = n; break; }
      case 'fill': { const cs = (op.cols || []).map(x => ci(ds, x)).filter(i => i >= 0); let n = 0; cs.forEach(c => { let last = ''; out.rows.forEach(r => { if (!C.trimAll(S(r[c]))) { const nv = op.mode === 'down' ? last : S(op.value); if (nv !== '') { r[c] = nv; n++; } } else last = r[c]; }); }); out.info = n; break; }
      case 'standardize': { const cs = (op.cols || []).map(x => ci(ds, x)).filter(i => i >= 0); let n = 0; cs.forEach(c => out.rows.forEach(r => { const v = r[c]; if (v === '' || v == null) return; let nv = v; switch (op.kind) { case 'date': nv = toDateOut(v); break; case 'number': { const x = C.toNum(S(v).replace(/[^\d.,٠-٩٫٬-]/g, '')); nv = isNaN(x) ? v : x; break; } case 'phone': { const p = C.phoneEG(v); nv = p.ok ? p.value : v; break; } case 'name': nv = cleanName(v); break; case 'upper': nv = S(v).toUpperCase(); break; case 'lower': nv = S(v).toLowerCase(); break; case 'title': nv = C.titleCase(S(v)); break; case 'special': nv = C.trimAll(S(v).replace(/[^\p{L}\p{N}\s.,@+\-_\/]/gu, '')); break; case 'text': nv = S(v); break; } if (nv !== v) { r[c] = nv; n++; } })); out.info = n; break; }
      case 'mapvals': { const c = ci(ds, op.col); if (c < 0) break; let n = 0; const m = op.map || {}; out.rows.forEach(r => { const v = C.trimAll(S(r[c])); if (m[v] != null && m[v] !== r[c]) { r[c] = m[v]; n++; } }); out.info = n; break; }
      case 'formula': { out.cols.push(uniqName(out, op.name || 'Formula')); out.rows.forEach((r, i) => r.push(evalFormula(op.f, rows[i], ds, ctx.lang))); break; }
      case 'sort': { const c = ci(ds, op.col); if (c < 0) break; const num = op.numeric !== false && rows.filter(r => !isNaN(C.toNum(r[c]))).length > rows.length * .7, dt = !num && rows.filter(r => C.parseDate(r[c])).length > rows.length * .7; const key = v => num ? C.toNum(v) : dt ? (C.parseDate(v) || 0).valueOf() : C.keyOf(S(v)); const dir = op.dir === 'desc' ? -1 : 1; out.rows.sort((a, b) => { const x = key(a[c]), y = key(b[c]); const ex = x === '' || (typeof x === 'number' && isNaN(x)), ey = y === '' || (typeof y === 'number' && isNaN(y)); if (ex && ey) return 0; if (ex) return 1; if (ey) return -1; return (x < y ? -1 : x > y ? 1 : 0) * dir; }); break; }
      case 'keep': { const keep = new Set(matchRows(ds, op.conds, op.any ? false : true)); const inv = op.invert; out.rows = rows.map(r => r.slice()).filter((_, i) => inv ? !keep.has(i) : keep.has(i)); out.info = rows.length - out.rows.length; break; }
      case 'lookup': { const o = ctx.getDs && ctx.getDs(op.other); if (!o) { out.info = 'missing'; break; } const k1 = ci(ds, op.key), k2 = ci(o, op.otherKey), take = (op.take || []).map(x => ci(o, x)).filter(i => i >= 0); if (k1 < 0 || k2 < 0) break; const idx = new Map(); o.rows.forEach(r => { const k = C.keyOf(S(r[k2])); if (k && !idx.has(k)) idx.set(k, r); }); let hit = 0; take.forEach(t => out.cols.push(uniqName(out, o.cols[t]))); out.rows.forEach((r, i) => { const m = idx.get(C.keyOf(S(rows[i][k1]))); if (m) hit++; take.forEach(t => r.push(m ? m[t] : '')); }); out.info = hit; break; }
      case 'append': { const o = ctx.getDs && ctx.getDs(op.other); if (!o) { out.info = 'missing'; break; } const map = o.cols.map(c => out.cols.findIndex(x => C.keyOf(x) === C.keyOf(c))); o.cols.forEach((c, j) => { if (map[j] < 0) { out.cols.push(c); out.rows.forEach(r => r.push('')); map[j] = out.cols.length - 1; } }); o.rows.forEach(r => { const nr = out.cols.map(() => ''); r.forEach((v, j) => { nr[map[j]] = v; }); out.rows.push(nr); }); out.info = o.rows.length; break; }
      case 'dedupe': { const cs = (op.cols && op.cols.length ? op.cols : ds.cols.map((_, i) => i)).map(x => ci(ds, x)).filter(i => i >= 0); const g = C.findDuplicates(rows, cs, !!op.fuzzy), rm = new Set(g.flatMap(x => x.slice(1))); out.rows = rows.filter((_, i) => !rm.has(i)).map(r => r.slice()); out.info = rm.size; break; }
      case 'trimempty': out.rows = out.rows.filter(r => r.some(c => C.trimAll(S(c)) !== '')); break;
    }
    return out;
  }
  function dateGroup(v, g) { const d = C.parseDate(v); if (!d) return ''; const y = d.getUTCFullYear(), m = String(d.getUTCMonth() + 1).padStart(2, '0'); return g === 'year' ? String(y) : g === 'quarter' ? y + '-Q' + (Math.floor(d.getUTCMonth() / 3) + 1) : g === 'month' ? y + '-' + m : g === 'weekday' ? String(d.getUTCDay()) : C.isoDate(d); }
  const TEMPLATES = {
    customers: { cols: { ar: ['الاسم', 'الرقم القومي', 'الموبايل', 'الإيميل', 'المحافظة', 'العنوان'], en: ['Name', 'National ID', 'Mobile', 'Email', 'Governorate', 'Address'] }, rules: { 1: 'nid', 2: 'phone', 3: 'email', 0: 'required' } },
    invoices: { cols: { ar: ['رقم الفاتورة', 'التاريخ', 'العميل', 'البيان', 'الكمية', 'السعر', 'الإجمالي'], en: ['Invoice #', 'Date', 'Customer', 'Description', 'Qty', 'Price', 'Total'] }, rules: { 1: 'date', 4: 'number', 5: 'number', 6: 'number' }, auto: 0, formulaTotal: [4, 5, 6] },
    students: { cols: { ar: ['الاسم', 'الرقم القومي', 'الصف', 'الفصل', 'ولي الأمر', 'موبايل ولي الأمر'], en: ['Name', 'National ID', 'Grade', 'Class', 'Guardian', 'Guardian mobile'] }, rules: { 1: 'nid', 5: 'phone', 0: 'required' } },
    employees: { cols: { ar: ['الاسم', 'الرقم القومي', 'الوظيفة', 'تاريخ التعيين', 'الراتب', 'الموبايل'], en: ['Name', 'National ID', 'Job title', 'Hire date', 'Salary', 'Mobile'] }, rules: { 1: 'nid', 3: 'date', 4: 'number', 5: 'phone' } },
    attendance: { cols: { ar: ['الاسم', 'التاريخ', 'الحضور', 'الانصراف', 'ملاحظات'], en: ['Name', 'Date', 'Check-in', 'Check-out', 'Notes'] }, rules: { 1: 'date', 0: 'required' } },
    inventory: { cols: { ar: ['كود الصنف', 'اسم الصنف', 'الكمية', 'سعر الشراء', 'سعر البيع', 'التصنيف'], en: ['SKU', 'Item', 'Qty', 'Cost', 'Price', 'Category'] }, rules: { 2: 'number', 3: 'number', 4: 'number', 0: 'required' }, auto: 0 },
    expenses: { cols: { ar: ['التاريخ', 'البند', 'التصنيف', 'المبلغ', 'طريقة الدفع'], en: ['Date', 'Item', 'Category', 'Amount', 'Payment'] }, rules: { 0: 'date', 3: 'number' } },
    survey: { cols: { ar: ['الاسم', 'السن', 'النوع', 'المحافظة', 'السؤال 1', 'السؤال 2', 'السؤال 3'], en: ['Name', 'Age', 'Gender', 'Governorate', 'Q1', 'Q2', 'Q3'] }, rules: { 1: 'number' } }
  };
  const api = { apply, matchRows, cluster, evalFormula, dateGroup, TEMPLATES, test, cleanName, MONTHS };
  if (typeof module !== 'undefined') module.exports = api; else root.Ops = api;
})(typeof window !== 'undefined' ? window : globalThis);
