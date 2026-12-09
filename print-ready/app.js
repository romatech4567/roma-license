/* جاهز للطبع — الصفحات: إضافة، اختيار، ترتيب، محرّر الصفحة، كاميرا */
(function () {
  'use strict';
  var App = window.App, $ = App.$;
  var MAX_EDGE = 3500;

  // ---------- صور ----------
  function imageToCanvas(file) {
    return new Promise(function (res, rej) {
      if (window.createImageBitmap) {
        createImageBitmap(file, { imageOrientation: 'from-image' }).then(function (bmp) {
          var c = App.canvas(bmp.width, bmp.height);
          c.getContext('2d').drawImage(bmp, 0, 0);
          if (bmp.close) bmp.close();
          res(c);
        }).catch(function () { fallback(); });
      } else fallback();
      function fallback() {
        var url = URL.createObjectURL(file);
        var img = new Image();
        img.onload = function () {
          var c = App.canvas(img.naturalWidth || img.width, img.naturalHeight || img.height);
          c.getContext('2d').drawImage(img, 0, 0);
          URL.revokeObjectURL(url);
          res(c);
        };
        img.onerror = function () { URL.revokeObjectURL(url); rej(new Error('مش قادر أقرا الصورة')); };
        img.src = url;
      }
    });
  }

  function shrink(canvas) {
    var longEdge = Math.max(canvas.width, canvas.height);
    if (longEdge <= MAX_EDGE) return canvas;
    var k = MAX_EDGE / longEdge;
    var out = App.canvas(canvas.width * k, canvas.height * k);
    var ctx = out.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(canvas, 0, 0, out.width, out.height);
    return out;
  }

  App.addImageCanvas = function (canvas, name, clean, fromCamera) {
    if (clean !== false && App.state.enhance) {
      try { canvas = App.enhance.clean(canvas, { orientation: !!fromCamera }); } catch (e) { }
    }
    canvas = shrink(canvas);
    var isPng = false;
    var item = {
      id: App.uid('i'), kind: 'image', name: name || 'صورة', canvas: canvas,
      mime: isPng ? 'image/png' : 'image/jpeg', rot: 0, crop: null,
      view: { s: 1, dx: 0, dy: 0 }, thumb: App.enhance.thumb(canvas, 240)
    };
    App.items.push(item);
    App.saveSoon();
    return item;
  };

  App.addImageFile = async function (file, clean) {
    var c = await imageToCanvas(file);
    return App.addImageCanvas(c, file.name, clean, false);
  };

  // ---------- PDF ----------
  App.addPdfFile = async function (file) {
    var bytes = new Uint8Array(await file.arrayBuffer());
    var blob = new Blob([bytes], { type: 'application/pdf' });
    var doc = await window.pdfjsLib.getDocument({ data: bytes.slice(0) }).promise;
    var src = { id: App.uid('s'), name: file.name, bytes: bytes, blob: blob, pdfjsDoc: doc, pageCount: doc.numPages };
    App.sources.set(src.id, src);
    var pages = await App.pickPages(src);
    if (!pages || !pages.length) return;
    App.busy(true, 'بنجهّز الصفحات…');
    try {
      for (var i = 0; i < pages.length; i++) {
        App.busyMsg('صفحة ' + (i + 1) + ' من ' + pages.length);
        var pg = await doc.getPage(pages[i] + 1);
        var vp = pg.getViewport({ scale: 1 });
        var thumbCanvas = await App.layout.renderSource({ kind: 'pdfpage', srcId: src.id, pageIndex: pages[i], pageW: vp.width, pageH: vp.height }, 240);
        App.items.push({
          id: App.uid('p'), kind: 'pdfpage', name: file.name, srcId: src.id, pageIndex: pages[i],
          pageW: vp.width, pageH: vp.height, rot: 0, crop: null, view: { s: 1, dx: 0, dy: 0 },
          thumb: App.enhance.thumb(thumbCanvas, 240)
        });
      }
    } finally { App.busy(false); }
    App.saveSoon();
  };

  function parseRange(text, max) {
    var out = new Set();
    text.split(/[,،\s]+/).forEach(function (part) {
      if (!part) return;
      var m = part.match(/^(\d+)\s*[-–]\s*(\d+)$/);
      if (m) {
        var a = parseInt(m[1], 10), b = parseInt(m[2], 10);
        if (a > b) { var t = a; a = b; b = t; }
        for (var i = a; i <= b; i++) if (i >= 1 && i <= max) out.add(i - 1);
      } else if (/^\d+$/.test(part)) {
        var n = parseInt(part, 10);
        if (n >= 1 && n <= max) out.add(n - 1);
      }
    });
    return Array.from(out).sort(function (x, y) { return x - y; });
  }

  App.pickPages = function (src) {
    return new Promise(function (resolve) {
      App.busy(false);
      var selected = new Set();
      var tiles = [];
      var cancelled = false;
      var grid = $('pickGrid');
      $('pickerName').textContent = src.name + ' — ' + src.pageCount + ' صفحة';
      grid.innerHTML = '';
      $('pickRange').value = '';

      function update() {
        $('pickCount').textContent = 'مختار ' + selected.size + ' من ' + src.pageCount;
        $('pickAdd').textContent = selected.size ? ('أضيفي ' + selected.size + ' صفحة') : 'أضيفي';
        $('pickAdd').disabled = selected.size === 0;
      }

      for (var i = 0; i < src.pageCount; i++) {
        (function (idx) {
          var tile = document.createElement('div');
          tile.className = 'pick on';
          tile.innerHTML = '<span class="tick">✓</span><span class="pn">' + (idx + 1) + '</span>';
          tile.addEventListener('click', function () {
            if (selected.has(idx)) { selected.delete(idx); tile.classList.remove('on'); }
            else { selected.add(idx); tile.classList.add('on'); }
            update();
          });
          selected.add(idx);
          grid.appendChild(tile);
          tiles.push(tile);
        })(i);
      }
      update();

      (async function () {
        var limit = Math.min(src.pageCount, 200);
        for (var i = 0; i < limit; i++) {
          if (cancelled) return;
          if (i % 5 === 0) { $('pickCount').textContent = 'بنجهّز الصور ' + (i + 1) + '/' + limit; await App.frame(); }
          try {
            var c = await App.layout.renderSource({ kind: 'pdfpage', srcId: src.id, pageIndex: i, pageW: 595, pageH: 842 }, 190);
            var img = new Image();
            img.src = c.toDataURL('image/jpeg', 0.7);
            tiles[i].insertBefore(img, tiles[i].firstChild);
          } catch (e) { }
        }
        update();
      })();

      function close(result) {
        cancelled = true;
        $('pickerModal').hidden = true;
        $('pickAll').onclick = $('pickNone').onclick = $('pickCancel').onclick = $('pickClose').onclick = $('pickAdd').onclick = null;
        resolve(result);
      }
      $('pickAll').onclick = function () {
        selected.clear();
        tiles.forEach(function (t) { t.classList.add('on'); });
        for (var i = 0; i < tiles.length; i++) selected.add(i);
        update();
      };
      $('pickNone').onclick = function () {
        selected.clear();
        tiles.forEach(function (t) { t.classList.remove('on'); });
        update();
      };
      $('pickRangeBtn').onclick = function () {
        var list = parseRange($('pickRange').value, src.pageCount);
        if (!list.length) { App.toast('اكتبي أرقام صفحات صح، مثال: 1-5، 8'); return; }
        selected.clear();
        tiles.forEach(function (t) { t.classList.remove('on'); });
        list.forEach(function (idx) { selected.add(idx); if (tiles[idx]) tiles[idx].classList.add('on'); });
        update();
      };
      $('pickCancel').onclick = function () { close(null); };
      $('pickClose').onclick = function () { close(null); };
      $('pickAdd').onclick = function () { close(Array.from(selected).sort(function (a, b) { return a - b; })); };
      $('pickerModal').hidden = false;
    });
  };

  // ---------- إضافة ملفات ----------
  App.handleFiles = async function (list) {
    var files = Array.prototype.slice.call(list || []);
    if (!files.length) return;
    var failed = [];
    for (var i = 0; i < files.length; i++) {
      var f = files[i];
      App.busy(true, 'ملف ' + (i + 1) + ' من ' + files.length);
      try {
        if (/pdf$/i.test(f.type) || /\.pdf$/i.test(f.name)) await App.addPdfFile(f);
        else if (/^image\//.test(f.type) || /\.(jpe?g|png|webp|heic|heif|bmp)$/i.test(f.name)) await App.addImageFile(f, true);
        else failed.push(f.name + ' (نوع مش مدعوم)');
      } catch (e) {
        failed.push(f.name + (e && e.message ? ' — ' + e.message : ''));
      }
      App.busy(false);
    }
    App.refresh();
    if (failed.length) App.toast('مش قدرت أضيف: ' + failed.join('، '), 5000);
  };

  // ---------- الكاميرا ----------
  var cam = { stream: null, shots: 0 };
  App.openCamera = async function () {
    var modal = $('cameraModal');
    modal.hidden = false;
    cam.shots = 0;
    $('camCount').textContent = '';
    try {
      cam.stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: 'environment' }, width: { ideal: 1920 }, height: { ideal: 1440 } },
        audio: false
      });
      var v = $('camVideo');
      v.srcObject = cam.stream;
      await v.play();
    } catch (e) {
      App.closeCamera();
      $('camInput').click();
    }
  };
  App.closeCamera = function () {
    if (cam.stream) { cam.stream.getTracks().forEach(function (t) { t.stop(); }); cam.stream = null; }
    $('camVideo').srcObject = null;
    $('cameraModal').hidden = true;
  };
  App.shoot = function () {
    var v = $('camVideo');
    if (!v.videoWidth) return;
    var c = App.canvas(v.videoWidth, v.videoHeight);
    c.getContext('2d').drawImage(v, 0, 0);
    App.addImageCanvas(c, 'صورة كاميرا', true, true);
    cam.shots++;
    $('camCount').textContent = cam.shots + ' صورة اتضافت';
    App.refresh();
    if (navigator.vibrate) navigator.vibrate(20);
  };

  // ---------- الشبكة ----------
  App.renumber = function () {
    Array.prototype.forEach.call($('grid').children, function (card, i) {
      var n = card.querySelector('.num');
      if (n) n.textContent = i + 1;
    });
  };

  App.refresh = function () {
    var n = App.items.length;
    $('pagesPanel').hidden = n === 0;
    $('quickPanel').hidden = n === 0;
    $('costPanel').hidden = n === 0;
    $('bottombar').hidden = n === 0;
    $('countBadge').textContent = n;
    $('bbCount').textContent = n;
    $('pageCount2').textContent = n;
    $('exportBtn').disabled = n === 0;

    var s = App.state;
    var paperNames = { A4: 'A4', A5: 'A5', A3: 'A3', custom: 'مخصص' };
    $('paperLabel').textContent = paperNames[s.paper] || 'A4';
    $('nupLabel').textContent = s.nup == 1 ? 'صفحة' : s.nup + ' صفحة';
    $('marginLabel').textContent = s.marginMm ? s.marginMm + ' مم' : 'بدون';
    $('docName').textContent = s.name || 'صور و PDF → ملف واحد جاهز للمكتبة';

    var sheets = App.layout.sheets();
    $('sheetCount').textContent = sheets.length;
    var price = Number(s.price) || 0;
    $('costValue').textContent = (sheets.length * price).toFixed(2).replace(/\.00$/, '');
    var hint = s.nup > 1 ? (s.nup + ' صفحات في الورقة') : 'صفحة واحدة في الورقة';
    if (s.duplex) hint += ' · على الوشين';
    $('costHint').textContent = hint + ' · سعر الورقة ' + price + ' جنيه (تقديري)';

    var grid = $('grid');
    grid.innerHTML = '';
    App.items.forEach(function (item) {
      var card = document.createElement('div');
      card.className = 'card';
      card.dataset.id = item.id;
      card.innerHTML =
        '<div class="thumbWrap"><img alt="" src="' + item.thumb + '"></div>' +
        '<span class="num"></span>' +
        '<div class="cardActions">' +
        '<button class="act handle" type="button" title="اسحبي للترتيب">⠿</button>' +
        '<button class="act del" type="button" title="حذف">✕</button>' +
        '</div>' +
        '<div class="meta">' + (item.kind === 'pdfpage' ? 'PDF ص' + (item.pageIndex + 1) : 'صورة') + '</div>';
      card.querySelector('.del').addEventListener('click', function (ev) {
        ev.stopPropagation();
        App.items = App.items.filter(function (x) { return x.id !== item.id; });
        card.remove();
        App.renumber();
        App.refresh();
        App.saveSoon();
      });
      card.addEventListener('click', function (ev) {
        if (ev.target.closest('button')) return;
        App.openEditor(item.id);
      });
      grid.appendChild(card);
    });
    App.renumber();
  };

  // ---------- السحب للترتيب ----------
  var drag = null;
  function cardFromNode(node) {
    while (node && node !== document.body) {
      if (node.classList && node.classList.contains('card')) return node;
      node = node.parentNode;
    }
    return null;
  }
  function onDown(e) {
    if (e.button !== undefined && e.button !== 0) return;
    var card = cardFromNode(e.target);
    if (!card) return;
    var onHandle = !!(e.target.closest && e.target.closest('.handle'));
    if (e.target.closest && e.target.closest('button') && !onHandle) return;
    if (e.pointerType !== 'mouse' && !onHandle) return;
    drag = { card: card, pointerId: e.pointerId, moved: false, x: e.clientX, y: e.clientY };
    document.addEventListener('pointermove', onMove, { passive: false });
    document.addEventListener('pointerup', onUp);
    document.addEventListener('pointercancel', onUp);
  }
  function onMove(e) {
    if (!drag || e.pointerId !== drag.pointerId) return;
    var dx = e.clientX - drag.x, dy = e.clientY - drag.y;
    if (!drag.moved && Math.abs(dx) < 6 && Math.abs(dy) < 6) return;
    if (!drag.moved) {
      drag.moved = true;
      drag.card.classList.add('dragging');
      drag.card.style.pointerEvents = 'none';
      document.body.classList.add('dragging-active');
    }
    e.preventDefault();
    var under = document.elementFromPoint(e.clientX, e.clientY);
    var target = under ? cardFromNode(under) : null;
    if (!target || target === drag.card) return;
    var grid = $('grid');
    var kids = Array.prototype.slice.call(grid.children);
    var di = kids.indexOf(drag.card), ti = kids.indexOf(target);
    if (di < 0 || ti < 0) return;
    if (ti > di) grid.insertBefore(drag.card, target.nextSibling);
    else grid.insertBefore(target, drag.card);
    App.renumber();
  }
  function onUp() {
    if (!drag) return;
    document.removeEventListener('pointermove', onMove);
    document.removeEventListener('pointerup', onUp);
    document.removeEventListener('pointercancel', onUp);
    if (drag.moved) {
      drag.card.classList.remove('dragging');
      drag.card.style.pointerEvents = '';
      document.body.classList.remove('dragging-active');
      var order = Array.prototype.map.call($('grid').children, function (c) { return c.dataset.id; });
      var byId = new Map(App.items.map(function (it) { return [it.id, it]; }));
      App.items = order.map(function (id) { return byId.get(id); }).filter(Boolean);
      App.renumber();
      App.saveSoon();
    }
    drag = null;
  }
  App.initDrag = function () { $('grid').addEventListener('pointerdown', onDown); };

  // ---------- محرّر الصفحة ----------
  var ed = { item: null, box: null, dragging: false, startX: 0, startY: 0, view0: null };

  App.openEditor = async function (id) {
    var item = App.items.find(function (x) { return x.id === id; });
    if (!item) return;
    ed.item = item;
    $('editorModal').hidden = false;
    $('edZoom').value = Math.round(((item.view && item.view.s) || 1) * 100);
    $('edZoomVal').textContent = $('edZoom').value + '%';
    await App.renderEditorNow();
  };

  App.renderEditorNow = async function () {
    var stage = $('editorStage');
    var cssW = Math.min(stage.clientWidth - 20, 520);
    ed.box = await App.layout.renderEditor($('editorCanvas'), ed.item, cssW, Math.min(2, window.devicePixelRatio || 1));
  };

  App.editorClose = function () {
    ed.item = null;
    $('editorModal').hidden = true;
    App.refresh();
    App.saveSoon();
  };

  App.initEditor = function () {
    $('editorClose').onclick = App.editorClose;
    $('edRotate').onclick = async function () {
      if (!ed.item) return;
      if (ed.item.kind === 'image') {
        // لف الصورة نفسها (بيتحفظ في الترتيب)
        ed.item.rot = ((ed.item.rot || 0) + 90) % 360;
      } else {
        ed.item.rot = ((ed.item.rot || 0) + 90) % 360;
      }
      await App.renderEditorNow();
      App.refresh();
      App.saveSoon();
    };
    $('edReset').onclick = async function () {
      if (!ed.item) return;
      ed.item.view = { s: 1, dx: 0, dy: 0 };
      ed.item.rot = 0;
      $('edZoom').value = 100;
      $('edZoomVal').textContent = '100%';
      await App.renderEditorNow();
      App.saveSoon();
    };
    $('edFit').onclick = async function () {
      if (!ed.item) return;
      ed.item.view = { s: 1, dx: 0, dy: 0 };
      App.state.fit = App.state.fit === 'cover' ? 'contain' : 'cover';
      await App.renderEditorNow();
      App.toast(App.state.fit === 'cover' ? 'ملء الصفحة' : 'حسب المقاس');
      App.saveSoon();
    };
    $('edEnhance').onclick = async function () {
      if (!ed.item || ed.item.kind !== 'image') { App.toast('التنضيف للصور بس'); return; }
      App.busy(true, 'بننضّف الصورة…');
      try {
        ed.item.canvas = App.enhance.clean(ed.item.canvas, {});
        ed.item.thumb = App.enhance.thumb(ed.item.canvas, 240);
        ed.item.crop = null;
        ed.item.view = { s: 1, dx: 0, dy: 0 };
        ed.item.rot = 0;
        await App.renderEditorNow();
        App.refresh();
        App.toast('اتنضفت');
      } finally { App.busy(false); }
      App.saveSoon();
    };
    $('edSplitV').onclick = function () { App.splitItem(ed.item, 'v'); };
    $('edSplitH').onclick = function () { App.splitItem(ed.item, 'h'); };
    $('edDup').onclick = function () {
      if (!ed.item) return;
      var copy = Object.assign({}, ed.item, {
        id: App.uid('d'),
        crop: ed.item.crop ? Object.assign({}, ed.item.crop) : null,
        view: Object.assign({}, ed.item.view || { s: 1, dx: 0, dy: 0 })
      });
      var idx = App.items.indexOf(ed.item);
      App.items.splice(idx + 1, 0, copy);
      App.toast('اتكررت');
      App.refresh();
      App.saveSoon();
    };
    $('edDelete').onclick = function () {
      if (!ed.item) return;
      var it = ed.item;
      App.items = App.items.filter(function (x) { return x.id !== it.id; });
      App.editorClose();
    };
    $('edZoom').oninput = async function () {
      if (!ed.item) return;
      var v = Number(this.value) / 100;
      ed.item.view = Object.assign({ dx: 0, dy: 0 }, ed.item.view, { s: v });
      $('edZoomVal').textContent = this.value + '%';
      await App.renderEditorNow();
    };
    $('edZoom').onchange = function () { App.saveSoon(); };

    var canvas = $('editorCanvas');
    canvas.addEventListener('pointerdown', function (e) {
      if (!ed.item) return;
      ed.dragging = true;
      ed.startX = e.clientX; ed.startY = e.clientY;
      ed.view0 = Object.assign({}, ed.item.view || { s: 1, dx: 0, dy: 0 });
      canvas.setPointerCapture(e.pointerId);
    });
    canvas.addEventListener('pointermove', async function (e) {
      if (!ed.dragging || !ed.item) return;
      var dx = (e.clientX - ed.startX) / (ed.box ? ed.box.w : 300);
      var dy = (e.clientY - ed.startY) / (ed.box ? ed.box.h : 400);
      ed.item.view = { s: ed.view0.s, dx: ed.view0.dx + dx, dy: ed.view0.dy + dy };
      await App.renderEditorNow();
    });
    canvas.addEventListener('pointerup', function () {
      if (ed.dragging) { ed.dragging = false; App.saveSoon(); }
    });
    canvas.addEventListener('pointercancel', function () { ed.dragging = false; });
  };

  // قصّ الصفحة نصين: نسختين، كل واحدة بنص
  App.splitItem = function (item, dir) {
    if (!item) return;
    var c = item.crop || { x: 0, y: 0, w: 1, h: 1 };
    var a, b;
    if (dir === 'v') {
      a = { x: c.x, y: c.y, w: c.w, h: c.h / 2 };
      b = { x: c.x, y: c.y + c.h / 2, w: c.w, h: c.h / 2 };
    } else {
      a = { x: c.x, y: c.y, w: c.w / 2, h: c.h };
      b = { x: c.x + c.w / 2, y: c.y, w: c.w / 2, h: c.h };
    }
    var idx = App.items.indexOf(item);
    var second = Object.assign({}, item, { id: App.uid('sp'), crop: b, view: { s: 1, dx: 0, dy: 0 } });
    item.crop = a;
    item.view = { s: 1, dx: 0, dy: 0 };
    App.items.splice(idx + 1, 0, second);
    App.editorClose();
    App.toast('اتقسمت نصين');
  };

  // دمج صفحتين متقابلتين في صفحة واحدة
  App.mergeFacing = async function () {
    if (App.items.length < 2) { App.toast('محتاجة صفحتين على الأقل'); return; }
    App.busy(true, 'بندمج…');
    try {
      var a = App.items[0], b = App.items[1];
      var ca = await App.layout.renderItemFlat(a, 2200);
      var cb = await App.layout.renderItemFlat(b, 2200);
      var h = Math.max(ca.height, cb.height);
      var w = ca.width + cb.width;
      var out = App.canvas(w, h);
      var ctx = out.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, w, h);
      ctx.drawImage(cb, 0, 0);            // الصفحة اليمين (التانية في الترتيب)
      ctx.drawImage(ca, cb.width, 0);     // الشمال
      var item = {
        id: App.uid('m'), kind: 'image', name: 'صفحتين متقابلتين', canvas: out,
        mime: 'image/jpeg', rot: 0, crop: null, view: { s: 1, dx: 0, dy: 0 },
        thumb: App.enhance.thumb(out, 240)
      };
      App.items = App.items.filter(function (x) { return x.id !== a.id && x.id !== b.id; });
      App.items.unshift(item);
      App.refresh();
      App.toast('اتدمجوا في صفحة واحدة');
    } catch (e) {
      App.toast('مش قدرت أدمج: ' + e.message);
    } finally { App.busy(false); App.saveSoon(); }
  };

  App.addBlank = function () {
    App.items.push({
      id: App.uid('b'), kind: 'blank', name: 'صفحة فاضية', rot: 0, crop: null,
      view: { s: 1, dx: 0, dy: 0 }, thumb: blankThumb()
    });
    App.refresh();
    App.saveSoon();
  };

  function blankThumb() {
    var c = App.canvas(240, 340);
    var ctx = c.getContext('2d');
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, 240, 340);
    ctx.strokeStyle = '#d8d3c7'; ctx.lineWidth = 2; ctx.strokeRect(12, 12, 216, 316);
    ctx.fillStyle = '#b9b3a6'; ctx.font = '700 22px Cairo, sans-serif'; ctx.textAlign = 'center';
    ctx.fillText('فاضية', 120, 178);
    return c.toDataURL('image/jpeg', 0.8);
  }
})();
