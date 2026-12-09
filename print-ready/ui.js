/* جاهز للطبع — الواجهة: إعدادات، معاينة، سجل، تشغيل */
(function () {
  'use strict';
  var App = window.App, $ = App.$;

  // ---------- السجل ----------
  App.history = {
    async add(name, blob, size) {
      if (!window.indexedDB) return;
      try {
        var id = App.uid('h');
        var sheets = App.layout.sheets();
        var thumb = '';
        if (sheets.length) {
          var c = await App.layout.renderSheet(sheets[0], 120, 1, {});
          thumb = c.toDataURL('image/jpeg', 0.6);
        }
        var entry = {
          id: id, name: name, date: Date.now(), pages: App.items.length,
          sheets: sheets.length, size: size || (blob ? blob.size : 0), thumb: thumb,
          items: App.items.map(App.serializeItem), state: JSON.parse(JSON.stringify(App.state)),
          srcIds: Array.from(App.sources.keys()), blobKey: 'exp:' + id
        };
        if (blob) await App.idb.put('blobs', entry.blobKey, blob);
        await App.idb.put('history', id, entry);
        var all = await App.idb.all('history');
        all.sort(function (a, b) { return b.date - a.date; });
        for (var i = 12; i < all.length; i++) {
          await App.idb.del('history', all[i].id);
          await App.idb.del('blobs', all[i].blobKey);
        }
      } catch (e) { }
    },
    async list() {
      try {
        var all = await App.idb.all('history');
        return all.sort(function (a, b) { return b.date - a.date; });
      } catch (e) { return []; }
    }
  };

  function fmtDate(ts) {
    var d = new Date(ts);
    var pad = function (n) { return String(n).padStart(2, '0'); };
    return pad(d.getDate()) + '/' + pad(d.getMonth() + 1) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes());
  }
  function fmtSize(b) {
    if (!b) return '';
    return b > 1048576 ? (b / 1048576).toFixed(1) + ' م.ب' : Math.round(b / 1024) + ' ك.ب';
  }

  async function renderHistory() {
    var body = $('historyBody');
    body.innerHTML = '';
    var list = await App.history.list();
    if (!list.length) {
      body.innerHTML = '<p class="hint">لسه مفيش ملفات اتعملت. أول ما تنزّلي ملف هيظهر هنا.</p>';
      return;
    }
    list.forEach(function (h) {
      var row = document.createElement('div');
      row.className = 'hItem';
      row.innerHTML =
        '<img alt="" src="' + (h.thumb || '') + '">' +
        '<div class="hMeta"><div class="hName">' + h.name + '</div>' +
        '<div class="hSub">' + fmtDate(h.date) + ' · ' + h.pages + ' صفحة · ' + h.sheets + ' ورقة · ' + fmtSize(h.size) + '</div></div>' +
        '<div class="hActs">' +
        '<button class="btn ghost small" data-act="open" type="button">كمّلي</button>' +
        '<button class="btn ghost small" data-act="dl" type="button">تنزيل</button>' +
        '</div>';
      row.querySelector('[data-act="open"]').onclick = async function () {
        await restoreEntry(h);
      };
      row.querySelector('[data-act="dl"]').onclick = async function () {
        var blob = await App.idb.get('blobs', h.blobKey);
        if (!blob) { App.toast('الملف مش موجود'); return; }
        App.download(blob, h.name);
      };
      body.appendChild(row);
    });
  }

  async function restoreEntry(h) {
    App.busy(true, 'بنفتح الملف…');
    try {
      var items = [];
      for (var i = 0; i < h.items.length; i++) {
        var m = h.items[i];
        var it = Object.assign({}, m);
        if (m.kind === 'image') {
          var blob = await App.idb.get('blobs', 'item:' + m.id);
          if (!blob) continue;
          var c = await App.blobToCanvas(blob);
          if (!c) continue;
          it.canvas = c;
          it.mime = blob.type || 'image/jpeg';
        }
        items.push(it);
      }
      App.items = items;
      Object.assign(App.state, h.state || {});
      for (var j = 0; j < (h.srcIds || []).length; j++) {
        var sid = h.srcIds[j];
        if (App.sources.has(sid)) continue;
        var sb = await App.idb.get('blobs', 'src:' + sid);
        if (!sb) continue;
        var buf = new Uint8Array(await sb.arrayBuffer());
        var doc = await window.pdfjsLib.getDocument({ data: buf.slice(0) }).promise;
        App.sources.set(sid, { id: sid, name: 'PDF', bytes: buf, blob: sb, pdfjsDoc: doc, pageCount: doc.numPages });
      }
      $('historyModal').hidden = true;
      syncSettingsUI();
      App.refresh();
      App.saveSoon();
      App.toast('فتحنا الملف — كمّلي براحتك');
    } catch (e) {
      App.toast('مش قدرت أفتح: ' + e.message);
    } finally { App.busy(false); }
  }

  // ---------- الإعدادات ----------
  function segOn(id, attr, val) {
    Array.prototype.forEach.call($(id).children, function (b) {
      b.classList.toggle('on', b.getAttribute(attr) === String(val));
    });
  }

  function syncSettingsUI() {
    var s = App.state;
    segOn('paperSeg', 'data-paper', s.paper);
    segOn('marginSeg', 'data-mm', s.marginMm);
    segOn('fitSeg', 'data-fit', s.fit);
    segOn('nupSeg', 'data-nup', s.nup);
    segOn('qualitySeg', 'data-q', s.quality);
    $('customSize').hidden = s.paper !== 'custom';
    $('customW').value = s.customW;
    $('customH').value = s.customH;
    $('duplexChk').checked = !!s.duplex;
    $('enhanceChk').checked = !!s.enhance;
    $('headerChk').checked = !!s.header.on;
    $('headerFields').hidden = !s.header.on;
    $('hSchool').value = s.header.school || '';
    $('hSubject').value = s.header.subject || '';
    $('hClass').value = s.header.cls || '';
    $('footerChk').checked = !!s.footer.on;
    $('fText').value = s.footer.text || '';
    $('wmChk').checked = !!s.watermark.on;
    $('wmText').value = s.watermark.text || '';
    $('priceInput').value = s.price;
    $('nameInput').value = s.name || '';
  }

  function bindSettings() {
    $('paperSeg').onclick = function (e) {
      var b = e.target.closest('button'); if (!b) return;
      App.state.paper = b.dataset.paper;
      syncSettingsUI(); App.refresh(); App.saveSoon();
    };
    $('marginSeg').onclick = function (e) {
      var b = e.target.closest('button'); if (!b) return;
      App.state.marginMm = Number(b.dataset.mm);
      syncSettingsUI(); App.refresh(); App.saveSoon();
    };
    $('fitSeg').onclick = function (e) {
      var b = e.target.closest('button'); if (!b) return;
      App.state.fit = b.dataset.fit;
      syncSettingsUI(); App.saveSoon();
    };
    $('nupSeg').onclick = function (e) {
      var b = e.target.closest('button'); if (!b) return;
      App.state.nup = Number(b.dataset.nup);
      syncSettingsUI(); App.refresh(); App.saveSoon();
    };
    $('qualitySeg').onclick = function (e) {
      var b = e.target.closest('button'); if (!b) return;
      App.state.quality = b.dataset.q;
      syncSettingsUI(); App.saveSoon();
    };
    $('duplexChk').onchange = function () { App.state.duplex = this.checked; App.refresh(); App.saveSoon(); };
    $('enhanceChk').onchange = function () { App.state.enhance = this.checked; App.saveSoon(); };
    $('headerChk').onchange = function () { App.state.header.on = this.checked; $('headerFields').hidden = !this.checked; App.saveSoon(); };
    ['hSchool', 'hSubject', 'hClass'].forEach(function (id) {
      $(id).oninput = function () {
        App.state.header[id === 'hSchool' ? 'school' : id === 'hSubject' ? 'subject' : 'cls'] = this.value;
        App.saveSoon();
      };
    });
    $('footerChk').onchange = function () { App.state.footer.on = this.checked; App.saveSoon(); };
    $('fText').oninput = function () { App.state.footer.text = this.value; App.saveSoon(); };
    $('wmChk').onchange = function () { App.state.watermark.on = this.checked; App.saveSoon(); };
    $('wmText').oninput = function () { App.state.watermark.text = this.value; App.saveSoon(); };
    $('priceInput').oninput = function () { App.state.price = Number(this.value) || 0; App.refresh(); App.saveSoon(); };
    $('nameInput').oninput = function () { App.state.name = this.value; App.refresh(); App.saveSoon(); };
    $('customW').oninput = function () { App.state.customW = Number(this.value) || 210; App.refresh(); App.saveSoon(); };
    $('customH').oninput = function () { App.state.customH = Number(this.value) || 297; App.refresh(); App.saveSoon(); };
    $('settingsDone').onclick = function () { $('settingsModal').hidden = true; };
    $('settingsBtn').onclick = function () { syncSettingsUI(); $('settingsModal').hidden = false; };
    $('settingsClose').onclick = function () { $('settingsModal').hidden = true; };
  }

  // ---------- المعاينة ----------
  async function openPreview() {
    if (!App.items.length) return;
    $('previewModal').hidden = false;
    var body = $('previewBody');
    body.innerHTML = '';
    var sheets = App.layout.sheets();
    var paper = App.paperPt();
    var s = App.state;
    var cost = (sheets.length * (Number(s.price) || 0)).toFixed(2).replace(/\.00$/, '');
    var summary = $('previewSummary');
    summary.innerHTML = '';
    var txt = document.createElement('div');
    txt.textContent = sheets.length + ' ورقة · ' + App.items.length + ' صفحة · ' +
      (s.nup > 1 ? s.nup + ' في الورقة' : 'صفحة في الورقة') + (s.duplex ? ' · على الوشين' : '') +
      ' · تكلفة تقديرية ' + cost + ' جنيه';
    summary.appendChild(txt);
    var splitRow = document.createElement('div');
    splitRow.className = 'quickRow2';
    splitRow.innerHTML = '<input class="rangeInput" id="splitN" type="number" min="2" value="10" style="max-width:80px">' +
      '<button class="btn ghost small" id="splitBtn" type="button">تقسيم الملف لأجزاء</button>';
    summary.appendChild(splitRow);
    splitRow.querySelector('#splitBtn').onclick = function () {
      App.export.split(Number(splitRow.querySelector('#splitN').value) || 10);
    };

    await App.frame();
    var avail = body.clientWidth - 32;
    var cssW = Math.max(220, Math.min(avail > 0 ? avail : 320, 520));
    var dpr = Math.min(window.devicePixelRatio || 1, 2);
    for (var i = 0; i < sheets.length; i++) {
      var wrap = document.createElement('div');
      wrap.className = 'sheetPage';
      var canvas = await App.layout.renderSheet(sheets[i], cssW, dpr, {});
      canvas.style.width = '100%';
      wrap.appendChild(canvas);
      var lab = document.createElement('div');
      lab.className = 'pgLabel';
      lab.textContent = 'ورقة ' + (i + 1) + ' من ' + sheets.length;
      wrap.appendChild(lab);
      body.appendChild(wrap);
      await App.frame();
    }
  }

  // ---------- التشغيل ----------
  function bindAll() {
    $('addBtn').onclick = function () { $('fileInput').click(); };
    $('fileInput').onchange = function () {
      var f = this.files;
      App.handleFiles(f).finally(function () { $('fileInput').value = ''; });
    };
    $('cameraBtn').onclick = function () { App.openCamera(); };
    $('camClose').onclick = function () { App.closeCamera(); };
    $('camShoot').onclick = function () { App.shoot(); };
    $('camInput').onchange = function () {
      var f = this.files;
      App.handleFiles(f).finally(function () { $('camInput').value = ''; });
    };

    ['dragenter', 'dragover'].forEach(function (ev) {
      document.addEventListener(ev, function (e) {
        if (!e.dataTransfer || Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') === -1) return;
        e.preventDefault();
        $('dropzone').classList.add('hot');
      });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      document.addEventListener(ev, function (e) {
        if (ev === 'dragleave' && e.relatedTarget) return;
        $('dropzone').classList.remove('hot');
      });
    });
    document.addEventListener('drop', function (e) {
      if (!e.dataTransfer || !e.dataTransfer.files || !e.dataTransfer.files.length) return;
      e.preventDefault();
      App.handleFiles(e.dataTransfer.files);
    });

    $('addBlankBtn').onclick = function () { App.addBlank(); };
    $('mergeBtn').onclick = function () { App.mergeFacing(); };
    $('clearBtn').onclick = function () {
      if (!App.items.length) return;
      if (!confirm('تحذفي كل الصفحات؟')) return;
      App.items = [];
      App.sources.clear();
      App.refresh();
      App.saveNow();
    };

    $('previewBtn').onclick = function () { openPreview(); };
    $('previewClose').onclick = function () { $('previewModal').hidden = true; $('previewBody').innerHTML = ''; };
    $('exportBtn').onclick = function () { App.export.pdf(); };
    $('exportBtn2').onclick = function () { App.export.pdf(); };
    $('jpgBtn').onclick = function () { App.export.jpg(); };
    $('shareBtn').onclick = function () { App.export.share(); };

    $('historyBtn').onclick = async function () {
      $('historyModal').hidden = false;
      await renderHistory();
      if (navigator.storage && navigator.storage.estimate) {
        try {
          var est = await navigator.storage.estimate();
          $('storageHint').textContent = 'مساحة مستخدمة: ' + fmtSize(est.usage || 0);
        } catch (e) { }
      }
    };
    $('historyClose').onclick = function () { $('historyModal').hidden = true; };
    $('backupBtn').onclick = function () { App.backup(); };

    App.initDrag();
    App.initEditor();
    bindSettings();
  }

  App.backup = async function () {
    App.busy(true, 'بنجهّز نسخة احتياطية…');
    try {
      var files = [];
      var meta = {
        state: App.state,
        items: App.items.map(App.serializeItem),
        srcIds: Array.from(App.sources.keys()),
        date: new Date().toISOString()
      };
      files.push({ name: 'meta.json', data: new TextEncoder().encode(JSON.stringify(meta)) });
      for (var i = 0; i < App.items.length; i++) {
        var it = App.items[i];
        if (it.kind === 'image' && it.canvas) {
          var b = await App.canvasBlob(it.canvas, 'image/jpeg', 0.9);
          files.push({ name: 'items/' + it.id + '.jpg', data: new Uint8Array(await b.arrayBuffer()) });
        }
      }
      for (var s of App.sources.values()) {
        if (s.bytes) files.push({ name: 'sources/' + s.id + '.pdf', data: s.bytes });
      }
      var zip = App.zip(files);
      App.download(new Blob([zip], { type: 'application/zip' }), 'print-ready-backup-' + App.stamp() + '.zip');
      App.busy(false);
      App.toast('نزلت النسخة الاحتياطية');
    } catch (e) {
      App.busy(false);
      App.toast('مشكلة في النسخة: ' + e.message);
    }
  };

  (async function init() {
    bindAll();
    syncSettingsUI();
    try {
      var restored = await App.loadSaved();
      if (restored) {
        App.toast('رجّعنا آخر شغل ليكي', 4000);
      }
    } catch (e) { }
    App.refresh();
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('sw.js').catch(function () { });
    }
  })();
})();
