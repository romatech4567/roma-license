/* Roma DataWorks core: pure functions (browser + node) */
(function (root) {
  const AR_DIG = '٠١٢٣٤٥٦٧٨٩', FA_DIG = '۰۱۲۳۴۵۶۷۸۹';
  function digits(s) {
    return String(s).replace(/[٠-٩]/g, c => AR_DIG.indexOf(c)).replace(/[۰-۹]/g, c => FA_DIG.indexOf(c));
  }
  function trimAll(s) { return String(s).replace(/[\u00A0\u200B-\u200F\u202A-\u202E\uFEFF]/g, ' ').replace(/\s+/g, ' ').trim(); }
  function arNorm(s, opts) {
    opts = opts || {};
    let t = trimAll(digits(s));
    t = t.replace(/[\u064B-\u065F\u0670\u0640]/g, '');       // tashkeel + tatweel
    t = t.replace(/[إأآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي');
    if (!opts.keepTaa) t = t.replace(/ة/g, 'ه');
    return t;
  }
  function keyOf(s) { return arNorm(s).toLowerCase().replace(/[^\p{L}\p{N} ]/gu, '').replace(/\s+/g, ' ').trim(); }
  function titleCase(s) { return trimAll(s).toLowerCase().replace(/(^|\s|-)(\p{L})/gu, (m, a, b) => a + b.toUpperCase()); }
  const GOV = { '01': ['القاهرة', 'Cairo'], '02': ['الإسكندرية', 'Alexandria'], '03': ['بورسعيد', 'Port Said'], '04': ['السويس', 'Suez'], '11': ['دمياط', 'Damietta'], '12': ['الدقهلية', 'Dakahlia'], '13': ['الشرقية', 'Sharqia'], '14': ['القليوبية', 'Qalyubia'], '15': ['كفر الشيخ', 'Kafr El Sheikh'], '16': ['الغربية', 'Gharbia'], '17': ['المنوفية', 'Monufia'], '18': ['البحيرة', 'Beheira'], '19': ['الإسماعيلية', 'Ismailia'], '21': ['الجيزة', 'Giza'], '22': ['بني سويف', 'Beni Suef'], '23': ['الفيوم', 'Fayoum'], '24': ['المنيا', 'Minya'], '25': ['أسيوط', 'Assiut'], '26': ['سوهاج', 'Sohag'], '27': ['قنا', 'Qena'], '28': ['أسوان', 'Aswan'], '29': ['الأقصر', 'Luxor'], '31': ['البحر الأحمر', 'Red Sea'], '32': ['الوادي الجديد', 'New Valley'], '33': ['مطروح', 'Matrouh'], '34': ['شمال سيناء', 'North Sinai'], '35': ['جنوب سيناء', 'South Sinai'], '88': ['خارج الجمهورية', 'Born abroad'] };
  function nationalId(v) {
    const s = digits(trimAll(v)).replace(/\D/g, '');
    if (s.length !== 14) return { ok: false, reason: 'len' };
    const c = s[0]; if (c !== '2' && c !== '3') return { ok: false, reason: 'century' };
    const y = (c === '2' ? 1900 : 2000) + +s.slice(1, 3), m = +s.slice(3, 5), d = +s.slice(5, 7);
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return { ok: false, reason: 'date' };
    if (dt > new Date()) return { ok: false, reason: 'future' };
    const g = GOV[s.slice(7, 9)]; if (!g) return { ok: false, reason: 'gov' };
    const iso = y + '-' + String(m).padStart(2, '0') + '-' + String(d).padStart(2, '0');
    return { ok: true, birth: iso, govAr: g[0], govEn: g[1], gender: (+s[12]) % 2 ? 'M' : 'F', id: s };
  }
  function phoneEG(v) {
    let s = digits(trimAll(v)).replace(/[^\d+]/g, '');
    s = s.replace(/^\+?0020/, '0').replace(/^\+20/, '0').replace(/^20(?=1\d{9}$)/, '0');
    if (/^1[0125]\d{8}$/.test(s)) s = '0' + s;
    return /^01[0125]\d{8}$/.test(s) ? { ok: true, value: s } : { ok: false, value: s };
  }
  const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;
  function parseDate(v) {
    if (v instanceof Date && !isNaN(v)) return v;
    const s = digits(trimAll(v)); let m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/))) return mk(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/))) return mk(+m[3], +m[2], +m[1]);   // day first (Egypt)
    return null;
    function mk(y, mo, d) { const dt = new Date(Date.UTC(y, mo - 1, d)); return dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d ? dt : null; }
  }
  function isoDate(d) { return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0'); }
  function toNum(v) {
    if (typeof v === 'number') return v;
    if (v == null || v === '') return NaN;
    const s = digits(trimAll(v)).replace(/٫/g, '.').replace(/٬/g, '').replace(/,(?=\d{3}(\D|$))/g, '').replace(/,/g, '.');
    return /^-?\d+(\.\d+)?$/.test(s) ? parseFloat(s) : NaN;
  }
  function detectType(vals) {
    const v = vals.filter(x => x !== '' && x != null).slice(0, 300); if (!v.length) return 'text';
    const rate = f => v.filter(f).length / v.length;
    if (rate(x => nationalId(x).ok) > .7) return 'nid';
    if (rate(x => phoneEG(x).ok) > .7) return 'phone';
    if (rate(x => EMAIL.test(trimAll(x))) > .7) return 'email';
    if (rate(x => !isNaN(toNum(x)) && !/^0\d/.test(String(x))) > .8) return 'number';
    if (rate(x => parseDate(x)) > .8) return 'date';
    return 'text';
  }
  function lev(a, b) {
    if (a === b) return 0; const m = a.length, n = b.length; if (!m || !n) return Math.max(m, n);
    let p = Array.from({ length: n + 1 }, (_, i) => i);
    for (let i = 1; i <= m; i++) { const c = [i]; for (let j = 1; j <= n; j++) c[j] = Math.min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); p = c; }
    return p[n];
  }
  function similar(a, b, thr) { const L = Math.max(a.length, b.length); return L > 0 && 1 - lev(a, b) / L >= (thr || .86); }
  // rows: array of arrays. cols: indexes to compare. returns groups of row indexes
  function findDuplicates(rows, cols, fuzzy) {
    const keys = rows.map(r => cols.map(c => keyOf(r[c] == null ? '' : r[c])).join('|'));
    const groups = new Map();
    keys.forEach((k, i) => { if (k.replace(/\|/g, '')) { (groups.get(k) || groups.set(k, []).get(k)).push(i); } });
    let res = [...groups.values()].filter(g => g.length > 1);
    if (fuzzy && rows.length <= 5000) {
      const used = new Set(res.flat()), uniq = [...groups.keys()].filter(k => groups.get(k).length === 1);
      const buckets = new Map();
      uniq.forEach(k => { const b = k.slice(0, 2) + '#' + Math.round(k.length / 3); (buckets.get(b) || buckets.set(b, []).get(b)).push(k); });
      for (const arr of buckets.values()) {
        for (let i = 0; i < arr.length; i++) for (let j = i + 1; j < arr.length; j++) {
          if (similar(arr[i], arr[j], .86)) res.push([groups.get(arr[i])[0], groups.get(arr[j])[0]]);
        }
      }
    }
    return res;
  }
  function colStats(vals) {
    const n = vals.map(toNum).filter(x => !isNaN(x)).sort((a, b) => a - b);
    if (!n.length) return null;
    const sum = n.reduce((a, b) => a + b, 0), mean = sum / n.length;
    const q = p => { const i = (n.length - 1) * p, lo = Math.floor(i); return n[lo] + (n[Math.min(lo + 1, n.length - 1)] - n[lo]) * (i - lo); };
    const sd = Math.sqrt(n.reduce((a, b) => a + (b - mean) ** 2, 0) / n.length);
    return { count: n.length, sum, mean, min: n[0], max: n[n.length - 1], median: q(.5), q1: q(.25), q3: q(.75), sd };
  }
  function outliers(vals) {
    const s = colStats(vals); if (!s) return [];
    const iqr = s.q3 - s.q1, lo = s.q1 - 1.5 * iqr, hi = s.q3 + 1.5 * iqr, out = [];
    vals.forEach((v, i) => { const x = toNum(v); if (!isNaN(x) && (x < lo || x > hi)) out.push(i); });
    return out;
  }
  const AGG = { sum: a => a.reduce((x, y) => x + y, 0), count: a => a.length, avg: a => a.reduce((x, y) => x + y, 0) / (a.length || 1), min: a => Math.min(...a), max: a => Math.max(...a) };
  function pivot(rows, rowCol, valCol, agg, colCol) {
    const rk = new Map(), ck = new Set();
    rows.forEach(r => {
      const a = trimAll(r[rowCol] == null ? '' : r[rowCol]) || '—', b = colCol == null || colCol < 0 ? '' : (trimAll(r[colCol] == null ? '' : r[colCol]) || '—');
      const x = agg === 'count' && (valCol == null || valCol < 0) ? 1 : toNum(r[valCol]); if (isNaN(x)) return;
      ck.add(b); const m = rk.get(a) || rk.set(a, new Map()).get(a); (m.get(b) || m.set(b, []).get(b)).push(x);
    });
    const cols = [...ck], out = [];
    for (const [k, m] of rk) { const vals = cols.map(c => m.has(c) ? AGG[agg](m.get(c)) : 0); out.push({ key: k, vals, total: AGG[agg](cols.flatMap(c => m.get(c) || [])) }); }
    out.sort((x, y) => y.total - x.total);
    return { cols, rows: out };
  }
  function fmt(n, lang) { if (n == null || isNaN(n)) return ''; const r = Math.abs(n) >= 100 ? Math.round(n) : Math.round(n * 100) / 100; return r.toLocaleString(lang === 'ar' ? 'en-US' : (lang || 'en-US')); }
  function invoiceTotal(items, taxPct) { const sub = items.reduce((a, i) => a + i.qty * i.rate, 0), tax = sub * (taxPct || 0) / 100; return { sub, tax, total: sub + tax }; }
  const api = { digits, trimAll, arNorm, keyOf, titleCase, nationalId, phoneEG, EMAIL, parseDate, isoDate, toNum, detectType, lev, similar, findDuplicates, colStats, outliers, pivot, fmt, invoiceTotal, GOV };
  if (typeof module !== 'undefined') module.exports = api; else root.Core = api;
})(typeof window !== 'undefined' ? window : globalThis);
