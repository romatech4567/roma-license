/* جاهز للطبع — كل حاجة client-side: مفيش سيرفر، مفيش رفع ملفات */
(function () {
  'use strict';

  var PDFLib = window.PDFLib;
  var A4 = { w: 595.28, h: 841.89 };          // A4 بالنقط (pt)
  var MM = 2.834645669;                        // مم → pt
  var MAX_EDGE = 3508;                         // أقصى بعد للصورة (حوالي 300 dpi على A4)

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  // ---------- state ----------
  var state = { items: [], marginMm: 0, fit: 'contain' };
  var sources = new Map();   // srcId -> { id, name, bytes, pdfjsDoc, pageCount }
  var seq = 0;

  // ---------- elements ----------
  var $ = function (id) { return document.getElementById(id); };
  var fileInput = $('fileInput'), addBtn = $('addBtn'), dropzone = $('dropzone');
  var settingsPanel = $('settingsPanel'), pagesPanel = $('pagesPanel');
  var grid = $('grid'), countBadge = $('countBadge'), bottombar = $('bottombar'), bbCount = $('bbCount');
  var exportBtn = $('exportBtn'), previewBtn = $('previewBtn'), clearBtn = $('clearBtn');
  var pickerModal = $('pickerModal'), pickGrid = $('pickGrid'), pickerName = $('pickerName');
  var pickCount = $('pickCount'), pickAdd = $('pickAdd');
  var previewModal = $('previewModal'), previewBody = $('previewBody');
  var toastEl = $('toast'), busyEl = $('busy'), busyText = $('busyText');

  // ---------- helpers ----------
  function toast(msg, ms) {
    toastEl.innerHTML = '';
    var s = document.createElement('span');
    s.textContent = msg;
    toastEl.appendChild(s);
    toastEl.hidden = false;
    clearTimeout(toast._t);
    toast._t = setTimeout(function () { toastEl.hidden = true; }, ms || 3200);
  }
  function busy(on, msg) {
    busyEl.hidden = !on;
    if (msg) busyText.textContent = msg;
  }
  function busyMsg(msg) { busyText.textContent = msg; }
  function nextFrame() { return new Promise(function (r) { requestAnimationFrame(function () { setTimeout(r, 0); }); }); }

  function newCanvas(w, h) {
    var c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(w));
    c.height = Math.max(1, Math.round(h));
    return c;
  }

  function canvasToBytes(canvas, mime) {
    return new Promise(function (res, rej) {
      canvas.toBlob(function (blob) {
        if (!blob) return rej(new Error('تعذّر تجهيز الصورة'));
        blob.arrayBuffer().then(function (ab) { res(new Uint8Array(ab)); }, rej);
      }, mime, 0.92);
    });
  }

  // ---------- image loading ----------
  function loadImageElement(file) {
    return new Promise(function (res, rej) {
      var url = URL.createObjectURL(file);
      var img = new Image();
      img.onload = function () { res({ img: img, url: url }); };
      img.onerror = function () { URL.revokeObjectURL(url); rej(new Error('مش قادر أقرا الصورة')); };
      img.src = url;
    });
  }

  async function imageFileToCanvas(file) {
    var srcCanvas = null;
    // 1) createImageBitmap بيتعامل مع اتجاه EXIF
    if (window.createImageBitmap) {
      try {
        var bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
        srcCanvas = newCanvas(bmp.width, bmp.height);
        srcCanvas.getContext('2d').drawImage(bmp, 0, 0);
        if (bmp.close) bmp.close();
      } catch (e) { srcCanvas = null; }
    }
    // 2) بديل: عنصر img (بيشتغل مع HEIC على سفاري)
    if (!srcCanvas) {
      var got = await loadImageElement(file);
      var w = got.img.naturalWidth || got.img.width;
      var h = got.img.naturalHeight || got.img.height;
      srcCanvas = newCanvas(w, h);
      srcCanvas.getContext('2d').drawImage(got.img, 0, 0, w, h);
      URL.revokeObjectURL(got.url);
    }
    if (!srcCanvas.width || !srcCanvas.height) throw new Error('صورة فاضية');
    // 3) تصغير لو أكبر من الحد
    var longEdge = Math.max(srcCanvas.width, srcCanvas.height);
    if (longEdge > MAX_EDGE) {
      var k = MAX_EDGE / longEdge;
      var small = newCanvas(srcCanvas.width * k, srcCanvas.height * k);
      var sctx = small.getContext('2d');
      sctx.imageSmoothingQuality = 'high';
      sctx.drawImage(srcCanvas, 0, 0, small.width, small.height);
      srcCanvas = small;
    }
    return srcCanvas;
  }

  function makeThumb(canvas, maxW) {
    var k = Math.min(1, maxW / canvas.width);
    var c = newCanvas(canvas.width * k, canvas.height * k);
    var ctx = c.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(canvas, 0, 0, c.width, c.height);
    return c.toDataURL('image/jpeg', 0.72);
  }

  async function addImageFile(file) {
    var canvas = await imageFileToCanvas(file);
    var isPng = /png/i.test(file.type) || /\.png$/i.test(file.name);
    state.items.push({
      id: 'i' + (++seq),
      kind: 'image',
      name: file.name,
      canvas: canvas,
      mime: isPng ? 'image/png' : 'image/jpeg',
      rot: 0,
      thumb: makeThumb(canvas, 240)
    });
  }

  // ---------- pdf loading ----------
  async function renderPdfPage(srcId, pageIndex, scale) {
    var src = sources.get(srcId);
    var page = await src.pdfjsDoc.getPage(pageIndex + 1);
    var vp = page.getViewport({ scale: scale });
    var c = newCanvas(vp.width, vp.height);
    var ctx = c.getContext('2d');
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, c.width, c.height);
    await page.render({ canvasContext: ctx, viewport: vp, background: '#ffffff' }).promise;
    return c;
  }

  async function pdfPageItem(src, pageIndex, pageW, pageH) {
    var scale = 220 / pageW;
    var c = await renderPdfPage(src.id, pageIndex, scale);
    return {
      id: 'p' + (++seq),
      kind: 'pdfpage',
      srcId: src.id,
      pageIndex: pageIndex,
      pageW: pageW,
      pageH: pageH,
      name: src.name,
      rot: 0,
      thumb: c.toDataURL('image/jpeg', 0.72)
    };
  }

  function pickPages(src) {
    return new Promise(function (resolve) {
      busy(false);
      var selected = new Set();
      var tiles = [];
      pickerName.textContent = src.name + ' — ' + src.pageCount + ' صفحة';
      pickGrid.innerHTML = '';
      pickCount.textContent = '';
      var cancelled = false;

      function updateCount() {
        pickCount.textContent = 'مختار ' + selected.size + ' من ' + src.pageCount;
        pickAdd.textContent = selected.size ? ('أضيفي ' + selected.size + ' صفحة') : 'أضيفي';
        pickAdd.disabled = selected.size === 0;
      }

      for (var i = 0; i < src.pageCount; i++) {
        (function (idx) {
          var tile = document.createElement('div');
          tile.className = 'pick on';
          tile.setAttribute('role', 'button');
          tile.setAttribute('aria-label', 'صفحة ' + (idx + 1));
          var tick = document.createElement('span');
          tick.className = 'tick';
          tick.textContent = '✓';
          var pn = document.createElement('span');
          pn.className = 'pn';
          pn.textContent = idx + 1;
          tile.appendChild(tick);
          tile.appendChild(pn);
          tile.addEventListener('click', function () {
            if (selected.has(idx)) { selected.delete(idx); tile.classList.remove('on'); }
            else { selected.add(idx); tile.classList.add('on'); }
            updateCount();
          });
          selected.add(idx);
          pickGrid.appendChild(tile);
          tiles.push(tile);
        })(i);
      }
      updateCount();

      (async function () {
        for (var i = 0; i < src.pageCount; i++) {
          if (cancelled) return;
          pickCount.textContent = 'بنجهّز الصور ' + (i + 1) + '/' + src.pageCount;
          try {
            var pg = await src.pdfjsDoc.getPage(i + 1);
            var vp = pg.getViewport({ scale: 1 });
            var scale = Math.min(0.34, 200 / vp.width);
            var c = await renderPdfPage(src.id, i, scale);
            var img = new Image();
            img.src = c.toDataURL('image/jpeg', 0.72);
            tiles[i].insertBefore(img, tiles[i].firstChild);
          } catch (e) { /* سيب المكان فاضي */ }
          if (i % 3 === 0) await nextFrame();
        }
        if (!cancelled) updateCount();
      })();

      function close(result) {
        cancelled = true;
        pickerModal.hidden = true;
        pickAdd.onclick = pickAll.onclick = pickNone.onclick = pickCancel.onclick = pickClose.onclick = null;
        resolve(result);
      }
      var pickAll = $('pickAll'), pickNone = $('pickNone'), pickCancel = $('pickCancel'), pickClose = $('pickClose');
      pickAll.onclick = function () {
        selected.clear();
        tiles.forEach(function (t) { t.classList.add('on'); });
        for (var i = 0; i < tiles.length; i++) selected.add(i);
        updateCount();
      };
      pickNone.onclick = function () {
        selected.clear();
        tiles.forEach(function (t) { t.classList.remove('on'); });
        updateCount();
      };
      pickCancel.onclick = function () { close(null); };
      pickClose.onclick = function () { close(null); };
      pickAdd.onclick = function () {
        close(Array.from(selected).sort(function (a, b) { return a - b; }));
      };
      pickerModal.hidden = false;
    });
  }

  async function addPdfFile(file) {
    var bytes = new Uint8Array(await file.arrayBuffer());
    var doc = await window.pdfjsLib.getDocument({ data: bytes.slice(0) }).promise;
    var src = { id: 's' + (++seq), name: file.name, bytes: bytes, pdfjsDoc: doc, pageCount: doc.numPages };
    sources.set(src.id, src);
    var pages = await pickPages(src);
    if (!pages || !pages.length) return;
    busy(true, 'بنجهّز الصفحات…');
    try {
      for (var i = 0; i < pages.length; i++) {
        busyMsg('صفحة ' + (i + 1) + ' من ' + pages.length);
        var pg = await doc.getPage(pages[i] + 1);
        var vp = pg.getViewport({ scale: 1 });
        state.items.push(await pdfPageItem(src, pages[i], vp.width, vp.height));
      }
    } finally { busy(false); }
  }

  // ---------- adding files ----------
  async function handleFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    busy(true, 'بنقرا الملفات…');
    var failed = [];
    try {
      for (var i = 0; i < files.length; i++) {
        var f = files[i];
        busyMsg('ملف ' + (i + 1) + ' من ' + files.length);
        try {
          if (/pdf$/i.test(f.type) || /\.pdf$/i.test(f.name)) await addPdfFile(f);
          else if (/^image\//.test(f.type) || /\.(jpe?g|png|webp|heic|heif|bmp|gif)$/i.test(f.name)) await addImageFile(f);
          else failed.push(f.name + ' (نوع مش مدعوم)');
        } catch (e) {
          failed.push(f.name + (e && e.message ? ' — ' + e.message : ''));
        }
      }
    } finally { busy(false); }
    render();
    if (failed.length) toast('مش قدرت أضيف: ' + failed.join('، '), 5000);
  }

  // ---------- rendering the grid ----------
  function renumber() {
    Array.prototype.forEach.call(grid.children, function (card, i) {
      var n = card.querySelector('.num');
      if (n) n.textContent = i + 1;
    });
  }

  function render() {
    var n = state.items.length;
    settingsPanel.hidden = n === 0;
    pagesPanel.hidden = n === 0;
    bottombar.hidden = n === 0;
    countBadge.textContent = n;
    bbCount.textContent = n;
    exportBtn.disabled = n === 0;

    grid.innerHTML = '';
    state.items.forEach(function (item) {
      var card = document.createElement('div');
      card.className = 'card';
      card.dataset.id = item.id;
      card.innerHTML =
        '<div class="thumbWrap"><img alt="" src="' + item.thumb + '"></div>' +
        '<span class="num"></span>' +
        '<div class="cardActions">' +
        '<button class="act handle" type="button" title="اسحبي للترتيب">⠿</button>' +
        (item.kind === 'image' ? '<button class="act rot" type="button" title="لف الصورة">⟳</button>' : '') +
        '<button class="act del" type="button" title="حذف">✕</button>' +
        '</div>' +
        '<div class="meta">' + (item.kind === 'pdfpage' ? 'PDF ص' + (item.pageIndex + 1) : 'صورة') + '</div>';

      var del = card.querySelector('.del');
      del.addEventListener('click', function (ev) {
        ev.stopPropagation();
        state.items = state.items.filter(function (x) { return x.id !== item.id; });
        card.remove();
        renumber();
        render();
      });
      var rot = card.querySelector('.rot');
      if (rot) rot.addEventListener('click', function (ev) {
        ev.stopPropagation();
        rotateImage(item);
      });
      grid.appendChild(card);
    });
    renumber();
  }

  function rotateImage(item) {
    var c = item.canvas;
    var out = newCanvas(c.height, c.width);
    var ctx = out.getContext('2d');
    ctx.translate(out.width / 2, out.height / 2);
    ctx.rotate(Math.PI / 2);
    ctx.drawImage(c, -c.width / 2, -c.height / 2);
    item.canvas = out;   // اللف بيتعمل جوه الصورة نفسها، فمفيش لف تاني وقت التصدير
    item.thumb = makeThumb(out, 240);
    var card = grid.querySelector('.card[data-id="' + item.id + '"] img');
    if (card) card.src = item.thumb;
  }

  // ---------- placement math ----------
  function placeBox(natW, natH, rot, box, fit) {
    var odd = rot % 180 !== 0;
    var ew = odd ? natH : natW;
    var eh = odd ? natW : natH;
    var s = fit === 'cover'
      ? Math.max(box.w / ew, box.h / eh)
      : Math.min(box.w / ew, box.h / eh);
    var W = ew * s, H = eh * s;
    return { s: s, W: W, H: H, X: box.x + (box.w - W) / 2, Y: box.y + (box.h - H) / 2 };
  }

  function boxFor(marginMm) {
    var m = marginMm * MM;
    return { x: m, y: m, w: A4.w - 2 * m, h: A4.h - 2 * m };
  }

  // ---------- preview ----------
  async function openPreview() {
    if (!state.items.length) return;
    previewModal.hidden = false;
    previewBody.innerHTML = '';
    await nextFrame();

    var avail = previewBody.clientWidth - 32;
    var cssW = Math.max(220, Math.min(avail > 0 ? avail : 320, 520));
    var dpr = Math.min(window.devicePixelRatio || 1, 2);
    var pxPerPt = cssW / A4.w;
    var mPt = state.marginMm * MM;
    var boxCss = { x: mPt * pxPerPt, y: mPt * pxPerPt, w: (A4.w - 2 * mPt) * pxPerPt, h: (A4.h - 2 * mPt) * pxPerPt };
    var cssH = cssW * (A4.h / A4.w);

    for (var i = 0; i < state.items.length; i++) {
      var item = state.items[i];
      var wrap = document.createElement('div');
      wrap.className = 'sheetPage';
      var canvas = newCanvas(cssW * dpr, cssH * dpr);
      canvas.style.width = '100%';
      wrap.appendChild(canvas);
      var lab = document.createElement('div');
      lab.className = 'pgLabel';
      lab.textContent = 'صفحة ' + (i + 1) + ' من ' + state.items.length;
      wrap.appendChild(lab);
      previewBody.appendChild(wrap);

      var ctx = canvas.getContext('2d');
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, cssW, cssH);
      if (state.marginMm > 0) {
        ctx.strokeStyle = 'rgba(18,89,74,.18)';
        ctx.setLineDash([4, 4]);
        ctx.lineWidth = 1;
        ctx.strokeRect(boxCss.x, boxCss.y, boxCss.w, boxCss.h);
        ctx.setLineDash([]);
      }
      try {
        await drawItemToCtx(ctx, item, boxCss, state.fit, dpr, true);
      } catch (e) {
        ctx.fillStyle = '#c33';
        ctx.font = '14px Cairo, sans-serif';
        ctx.fillText('تعذّر عرض الصفحة', 20, 30);
      }
      await nextFrame();
    }
  }

  async function drawItemToCtx(ctx, item, box, fit, dpr, clipToBox) {
    var natW = item.kind === 'image' ? item.canvas.width : item.pageW;
    var natH = item.kind === 'image' ? item.canvas.height : item.pageH;
    var p = placeBox(natW, natH, item.rot || 0, box, fit);
    var src;
    if (item.kind === 'image') src = item.canvas;
    else src = await renderPdfPage(item.srcId, item.pageIndex, p.s * dpr);

    ctx.save();
    if (clipToBox && fit === 'cover') {
      ctx.beginPath();
      ctx.rect(box.x, box.y, box.w, box.h);
      ctx.clip();
    }
    var cx = p.X + p.W / 2, cy = p.Y + p.H / 2;
    var dw = natW * p.s, dh = natH * p.s;
    ctx.translate(cx, cy);
    if (item.rot) ctx.rotate(item.rot * Math.PI / 180);
    ctx.drawImage(src, -dw / 2, -dh / 2, dw, dh);
    ctx.restore();
  }

  // ---------- export ----------
  async function exportPdf() {
    if (!state.items.length) return;
    exportBtn.disabled = true;
    busy(true, 'بنجهّز الـPDF…');
    try {
      var PDFDocument = PDFLib.PDFDocument;
      var out = await PDFDocument.create();
      out.setProducer('جاهز للطبع');
      out.setCreator('جاهز للطبع');
      var box = boxFor(state.marginMm);
      var fit = state.fit;

      // نجمع صفحات كل ملف PDF مرة واحدة ونعملها embed مرة واحدة
      var needed = new Map(); // srcId -> Set(pageIndex)
      state.items.forEach(function (it) {
        if (it.kind !== 'pdfpage') return;
        if (!needed.has(it.srcId)) needed.set(it.srcId, new Set());
        needed.get(it.srcId).add(it.pageIndex);
      });
      var srcDocs = new Map(), embeds = new Map(); // srcId -> Map(pageIndex -> embeddedPage)
      var entries = Array.from(needed.entries());
      for (var s = 0; s < entries.length; s++) {
        var srcId = entries[s][0];
        var idxs = Array.from(entries[s][1]).sort(function (a, b) { return a - b; });
        busyMsg('بنقرا ملف PDF…');
        var srcDoc = await PDFDocument.load(sources.get(srcId).bytes, { ignoreEncryption: true, updateMetadata: false });
        srcDocs.set(srcId, srcDoc);
        var embeddedList = await out.embedPdf(srcDoc, idxs);
        var map = new Map();
        idxs.forEach(function (pi, k) { map.set(pi, embeddedList[k]); });
        embeds.set(srcId, map);
      }

      for (var i = 0; i < state.items.length; i++) {
        var it = state.items[i];
        busyMsg('صفحة ' + (i + 1) + ' من ' + state.items.length);
        await nextFrame();
        var page = out.addPage([A4.w, A4.h]);
        var doClip = fit === 'cover';

        if (it.kind === 'image') {
          var mime = it.mime === 'image/png' ? 'image/png' : 'image/jpeg';
          var bytes = await canvasToBytes(it.canvas, mime);
          var img = mime === 'image/png' ? await out.embedPng(bytes) : await out.embedJpg(bytes);
          drawRotated(page, img.width, img.height, it.rot || 0, box, fit, function (opts) {
            page.drawImage(img, opts);
          }, doClip);
        } else {
          var emb = embeds.get(it.srcId).get(it.pageIndex);
          drawRotated(page, emb.width, emb.height, it.rot || 0, box, fit, function (opts) {
            page.drawPage(emb, opts);
          }, doClip);
        }
      }

      var outBytes = await out.save();
      var d = new Date();
      var stamp = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
      var name = 'print-ready-' + stamp + '.pdf';
      downloadBytes(outBytes, name);
      busy(false);
      toast('نزل الملف: ' + name + ' — ' + state.items.length + ' صفحة A4', 5200);
    } catch (e) {
      busy(false);
      console.error(e);
      toast('حصلت مشكلة في التصدير: ' + (e && e.message ? e.message : 'حاولي تاني'), 5200);
    } finally {
      exportBtn.disabled = state.items.length === 0;
    }
  }

  function drawRotated(page, natW, natH, rot, box, fit, drawFn, doClip) {
    var p = placeBox(natW, natH, rot, box, fit);
    var w = natW * p.s, h = natH * p.s;
    var opts = { width: w, height: h };
    if (rot === 0) { opts.x = p.X; opts.y = p.Y; }
    else if (rot === 90) { opts.x = p.X + p.W; opts.y = p.Y; opts.rotate = PDFLib.degrees(90); }
    else if (rot === 180) { opts.x = p.X + p.W; opts.y = p.Y + p.H; opts.rotate = PDFLib.degrees(180); }
    else { opts.x = p.X; opts.y = p.Y + p.H; opts.rotate = PDFLib.degrees(270); }

    if (doClip) {
      page.pushOperators(
        PDFLib.pushGraphicsState(),
        PDFLib.moveTo(box.x, box.y),
        PDFLib.lineTo(box.x + box.w, box.y),
        PDFLib.lineTo(box.x + box.w, box.y + box.h),
        PDFLib.lineTo(box.x, box.y + box.h),
        PDFLib.closePath(),
        PDFLib.clip(),
        PDFLib.endPath()
      );
    }
    drawFn(opts);
    if (doClip) page.pushOperators(PDFLib.popGraphicsState());
  }

  function downloadBytes(bytes, filename) {
    var blob = new Blob([bytes], { type: 'application/pdf' });
    if (window.navigator && window.navigator.msSaveOrOpenBlob) {
      window.navigator.msSaveOrOpenBlob(blob, filename);
      return;
    }
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 120000);
  }

  // ---------- events ----------
  addBtn.addEventListener('click', function () { fileInput.click(); });
  fileInput.addEventListener('change', function (e) {
    var files = e.target.files;
    handleFiles(files).finally(function () { fileInput.value = ''; });
  });

  ['dragenter', 'dragover'].forEach(function (ev) {
    document.addEventListener(ev, function (e) {
      if (!e.dataTransfer || Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') === -1) return;
      e.preventDefault();
      dropzone.classList.add('hot');
    });
  });
  ['dragleave', 'drop'].forEach(function (ev) {
    document.addEventListener(ev, function (e) {
      if (ev === 'dragleave' && e.relatedTarget) return;
      dropzone.classList.remove('hot');
    });
  });
  document.addEventListener('drop', function (e) {
    if (!e.dataTransfer || !e.dataTransfer.files || !e.dataTransfer.files.length) return;
    e.preventDefault();
    handleFiles(e.dataTransfer.files);
  });

  $('marginSeg').addEventListener('click', function (e) {
    var b = e.target.closest('button');
    if (!b) return;
    Array.prototype.forEach.call(this.children, function (x) { x.classList.toggle('on', x === b); });
    state.marginMm = Number(b.dataset.mm);
  });
  $('fitSeg').addEventListener('click', function (e) {
    var b = e.target.closest('button');
    if (!b) return;
    Array.prototype.forEach.call(this.children, function (x) { x.classList.toggle('on', x === b); });
    state.fit = b.dataset.fit;
  });

  clearBtn.addEventListener('click', function () {
    if (!state.items.length) return;
    if (!confirm('تحذفي كل الصفحات؟')) return;
    state.items = [];
    sources.clear();
    render();
  });

  previewBtn.addEventListener('click', function () { openPreview(); });
  $('previewClose').addEventListener('click', function () { previewModal.hidden = true; previewBody.innerHTML = ''; });
  exportBtn.addEventListener('click', function () { exportPdf(); });

  // ---- ترتيب الصفحات بالسحب (بائد أو لمس) ----
  var dragState = null;

  function cardFromNode(node) {
    while (node && node !== document.body) {
      if (node.classList && node.classList.contains('card')) return node;
      node = node.parentNode;
    }
    return null;
  }

  function onPointerDown(e) {
    if (e.button !== undefined && e.button !== 0) return;
    var card = cardFromNode(e.target);
    if (!card) return;
    var onHandle = !!(e.target.closest && e.target.closest('.handle'));
    if (e.target.closest && e.target.closest('button') && !onHandle) return;
    // على اللمس: السحب من علامة ⠿ بس، عشان الصفحة تفضل تعمل سكرول عادي
    if (e.pointerType !== 'mouse' && !onHandle) return;
    dragState = { card: card, pointerId: e.pointerId, moved: false, startX: e.clientX, startY: e.clientY };
    document.addEventListener('pointermove', onPointerMove, { passive: false });
    document.addEventListener('pointerup', onPointerUp);
    document.addEventListener('pointercancel', onPointerUp);
  }

  function onPointerMove(e) {
    if (!dragState || e.pointerId !== dragState.pointerId) return;
    var dx = e.clientX - dragState.startX, dy = e.clientY - dragState.startY;
    if (!dragState.moved && Math.abs(dx) < 6 && Math.abs(dy) < 6) return;
    if (!dragState.moved) {
      dragState.moved = true;
      dragState.card.classList.add('dragging');
      dragState.card.style.pointerEvents = 'none';
      document.body.classList.add('dragging-active');
    }
    e.preventDefault();
    var under = document.elementFromPoint(e.clientX, e.clientY);
    var target = under ? cardFromNode(under) : null;
    if (!target || target === dragState.card) return;
    var kids = Array.prototype.slice.call(grid.children);
    var di = kids.indexOf(dragState.card), ti = kids.indexOf(target);
    if (di < 0 || ti < 0) return;
    if (ti > di) grid.insertBefore(dragState.card, target.nextSibling);
    else grid.insertBefore(dragState.card, target);
    renumber();
  }

  function onPointerUp() {
    if (!dragState) return;
    document.removeEventListener('pointermove', onPointerMove);
    document.removeEventListener('pointerup', onPointerUp);
    document.removeEventListener('pointercancel', onPointerUp);
    if (dragState.moved) {
      dragState.card.classList.remove('dragging');
      dragState.card.style.pointerEvents = '';
      document.body.classList.remove('dragging-active');
      var order = Array.prototype.map.call(grid.children, function (c) { return c.dataset.id; });
      var byId = new Map(state.items.map(function (it) { return [it.id, it]; }));
      state.items = order.map(function (id) { return byId.get(id); }).filter(Boolean);
      renumber();
    }
    dragState = null;
  }

  grid.addEventListener('pointerdown', onPointerDown);

  render();
})();
