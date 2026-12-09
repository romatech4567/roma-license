/* جاهز للطبع — النواة: حالة، أدوات، تخزين محلي */
(function () {
  'use strict';
  var MM = 2.834645669;
  var PAPER = {
    A4: { w: 210, h: 297 },
    A5: { w: 148, h: 210 },
    A3: { w: 297, h: 420 }
  };

  var App = window.App = {
    MM: MM,
    PAPER: PAPER,
    items: [],
    sources: new Map(),
    seq: 0,
    els: {},
    state: {
      paper: 'A4',
      customW: 210,
      customH: 297,
      marginMm: 5,
      fit: 'contain',
      nup: 1,
      duplex: false,
      quality: 'balanced',
      enhance: true,
      header: { on: false, school: '', subject: '', cls: '' },
      footer: { on: true, text: '' },
      watermark: { on: false, text: '' },
      price: 1.5,
      name: ''
    }
  };

  var $ = function (id) { return document.getElementById(id); };
  App.$ = $;
  App.uid = function (p) { return (p || 'x') + (++App.seq) + '-' + Math.random().toString(36).slice(2, 7); };

  App.toast = function (msg, ms) {
    var t = $('toast');
    t.innerHTML = '';
    var s = document.createElement('span');
    s.textContent = msg;
    t.appendChild(s);
    t.hidden = false;
    clearTimeout(App.toast._t);
    App.toast._t = setTimeout(function () { t.hidden = true; }, ms || 3200);
  };

  App.busy = function (on, msg) {
    $('busy').hidden = !on;
    if (msg) $('busyText').textContent = msg;
  };
  App.busyMsg = function (msg) { $('busyText').textContent = msg; };

  App.frame = function () {
    return new Promise(function (r) { requestAnimationFrame(function () { setTimeout(r, 0); }); });
  };

  App.canvas = function (w, h) {
    var c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(w));
    c.height = Math.max(1, Math.round(h));
    return c;
  };

  App.canvasBytes = function (canvas, mime, q) {
    return new Promise(function (res, rej) {
      canvas.toBlob(function (b) {
        if (!b) return rej(new Error('تعذّر تجهيز الصورة'));
        b.arrayBuffer().then(function (ab) { res(new Uint8Array(ab)); }, rej);
      }, mime, q == null ? 0.92 : q);
    });
  };

  App.canvasBlob = function (canvas, mime, q) {
    return new Promise(function (res, rej) {
      canvas.toBlob(function (b) { b ? res(b) : rej(new Error('blob')); }, mime, q == null ? 0.9 : q);
    });
  };

  App.paperPt = function () {
    var s = App.state, p = PAPER[s.paper];
    var w = p ? p.w : Number(s.customW) || 210;
    var h = p ? p.h : Number(s.customH) || 297;
    return { w: w * MM, h: h * MM, mmW: w, mmH: h };
  };

  App.sheetBox = function () {
    var s = App.state;
    var p = App.paperPt();
    var m = (Number(s.marginMm) || 0) * MM;
    return { x: m, y: m, w: p.w - 2 * m, h: p.h - 2 * m, pageW: p.w, pageH: p.h };
  };

  // ---------- IndexedDB ----------
  var DB_NAME = 'print-ready', DB_VER = 2;
  var dbPromise = null;

  function openDB() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise(function (res, rej) {
      var req = indexedDB.open(DB_NAME, DB_VER);
      req.onupgradeneeded = function (e) {
        var db = e.target.result;
        if (!db.objectStoreNames.contains('kv')) db.createObjectStore('kv');
        if (!db.objectStoreNames.contains('blobs')) db.createObjectStore('blobs');
        if (!db.objectStoreNames.contains('history')) db.createObjectStore('history', { keyPath: 'id' });
      };
      req.onsuccess = function () { res(req.result); };
      req.onerror = function () { rej(req.error); };
    });
    return dbPromise;
  }

  function tx(store, mode) {
    return openDB().then(function (db) { return db.transaction(store, mode).objectStore(store); });
  }

  App.idb = {
    get: function (store, key) {
      return tx(store, 'readonly').then(function (s) {
        return new Promise(function (res, rej) {
          var r = s.get(key);
          r.onsuccess = function () { res(r.result); };
          r.onerror = function () { rej(r.error); };
        });
      });
    },
    put: function (store, key, val) {
      return tx(store, 'readwrite').then(function (s) {
        return new Promise(function (res, rej) {
          var r = store === 'history' ? s.put(val) : s.put(val, key);
          r.onsuccess = function () { res(true); };
          r.onerror = function () { rej(r.error); };
        });
      });
    },
    del: function (store, key) {
      return tx(store, 'readwrite').then(function (s) {
        return new Promise(function (res) {
          var r = s.delete(key);
          r.onsuccess = function () { res(true); };
          r.onerror = function () { res(false); };
        });
      });
    },
    all: function (store) {
      return tx(store, 'readonly').then(function (s) {
        return new Promise(function (res, rej) {
          var r = s.getAll();
          r.onsuccess = function () { res(r.result || []); };
          r.onerror = function () { rej(r.error); };
        });
      });
    },
    keys: function (store) {
      return tx(store, 'readonly').then(function (s) {
        return new Promise(function (res) {
          var r = s.getAllKeys();
          r.onsuccess = function () { res(r.result || []); };
          r.onerror = function () { res([]); };
        });
      });
    }
  };

  // ---------- حفظ تلقائي ----------
  var saveTimer = null;
  App.saveSoon = function () {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(function () { App.saveNow().catch(function () { }); }, 700);
  };

  App.serializeItem = function (it) {
    var o = {
      id: it.id, kind: it.kind, name: it.name, rot: it.rot || 0,
      crop: it.crop || null, view: it.view || null,
      srcId: it.srcId || null, pageIndex: it.pageIndex, pageW: it.pageW, pageH: it.pageH,
      thumb: it.thumb
    };
    return o;
  };

  App.saveNow = async function () {
    if (!window.indexedDB) return;
    var meta = {
      state: JSON.parse(JSON.stringify(App.state)),
      items: App.items.map(App.serializeItem),
      srcIds: Array.from(App.sources.keys()),
      savedAt: Date.now()
    };
    try {
      await App.idb.put('kv', 'doc', meta);
      for (var i = 0; i < App.items.length; i++) {
        var it = App.items[i];
        if (it.kind === 'image' && it.canvas) {
          var blob = await App.canvasBlob(it.canvas, it.mime || 'image/jpeg', 0.9);
          await App.idb.put('blobs', 'item:' + it.id, blob);
        }
      }
      for (var s of App.sources.values()) {
        if (s.blob) await App.idb.put('blobs', 'src:' + s.id, s.blob);
      }
      // مسح بLOBات قديمة مالهاش صاحب (بنحتفظ بحاجات السجل كمان)
      var keys = await App.idb.keys('blobs');
      var keep = new Set();
      App.items.forEach(function (x) { keep.add('item:' + x.id); });
      App.sources.forEach(function (v, k) { keep.add('src:' + k); });
      try {
        var hist = await App.idb.all('history');
        hist.forEach(function (h) {
          if (h.blobKey) keep.add(h.blobKey);
          (h.items || []).forEach(function (x) { keep.add('item:' + x.id); });
          (h.srcIds || []).forEach(function (x) { keep.add('src:' + x); });
        });
      } catch (e) { }
      for (var k of keys) { if (!keep.has(k)) await App.idb.del('blobs', k); }
    } catch (e) { /* التخزين ممكن يرفض لو المساحة امتلت */ }
  };

  App.loadSaved = async function () {
    if (!window.indexedDB) return false;
    var meta = await App.idb.get('kv', 'doc').catch(function () { return null; });
    if (!meta || !meta.items || !meta.items.length) return false;
    Object.assign(App.state, meta.state || {});
    App.items = [];
    for (var i = 0; i < meta.items.length; i++) {
      var m = meta.items[i];
      var it = Object.assign({}, m);
      if (m.kind === 'image') {
        var blob = await App.idb.get('blobs', 'item:' + m.id).catch(function () { return null; });
        if (!blob) continue;
        var bmp = await App.blobToCanvas(blob);
        if (!bmp) continue;
        it.canvas = bmp;
        it.mime = blob.type || 'image/jpeg';
      }
      App.items.push(it);
    }
    // مصادر PDF
    for (var j = 0; j < (meta.srcIds || []).length; j++) {
      var sid = meta.srcIds[j];
      if (App.sources.has(sid)) continue;
      var sb = await App.idb.get('blobs', 'src:' + sid).catch(function () { return null; });
      if (!sb) continue;
      try {
        var buf = new Uint8Array(await sb.arrayBuffer());
        var doc = await window.pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
        App.sources.set(sid, { id: sid, name: 'PDF', bytes: buf, blob: sb, pdfjsDoc: doc, pageCount: doc.numPages });
      } catch (e) { }
    }
    return App.items.length > 0;
  };

  App.blobToCanvas = function (blob) {
    return new Promise(function (res) {
      var url = URL.createObjectURL(blob);
      var img = new Image();
      img.onload = function () {
        var c = App.canvas(img.naturalWidth || img.width, img.naturalHeight || img.height);
        c.getContext('2d').drawImage(img, 0, 0);
        URL.revokeObjectURL(url);
        res(c);
      };
      img.onerror = function () { URL.revokeObjectURL(url); res(null); };
      img.src = url;
    });
  };

  // حفظ الملف جوه تطبيق الأندرويد لو موجود (WebView مش بينزّل blob)
  App.hasNativeSave = function () {
    return !!(window.PrintReadyNative && window.PrintReadyNative.saveBegin);
  };

  App.saveNative = async function (blob, filename, share) {
    var buf = new Uint8Array(await blob.arrayBuffer());
    var chunk = 196608;
    window.PrintReadyNative.saveBegin(filename, blob.type || 'application/octet-stream', !!share);
    for (var i = 0; i < buf.length; i += chunk) {
      window.PrintReadyNative.saveChunk(App.b64(buf.subarray(i, i + chunk)));
      if (i % (chunk * 16) === 0 && App.frame) await App.frame();
    }
    window.PrintReadyNative.saveEnd();
  };

  App.b64 = function (bytes) {
    var out = '';
    for (var i = 0; i < bytes.length; i += 8192) {
      out += String.fromCharCode.apply(null, bytes.subarray(i, i + 8192));
    }
    return btoa(out);
  };

  App.download = async function (blob, filename) {
    if (App.hasNativeSave()) {
      try { await App.saveNative(blob, filename, false); return; } catch (e) { }
    }
    if (navigator.msSaveOrOpenBlob) { navigator.msSaveOrOpenBlob(blob, filename); return; }
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 120000);
  };

  App.stamp = function () {
    var d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  };

  App.fileBaseName = function (ext) {
    var n = (App.state.name || '').trim();
    var base = n ? n : 'جاهز-للطبع-' + App.stamp();
    return base.replace(/[\\/:*?"<>|]+/g, '-') + '.' + ext;
  };
})();
