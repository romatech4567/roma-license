/* جاهز للطبع — التصدير: PDF، صور JPG، ZIP، مشاركة */
(function () {
  'use strict';
  var App = window.App, $ = App.$;
  var Ex = App.export = {};

  var Q = {
    high: { dpi: 300, q: 0.94 },
    balanced: { dpi: 220, q: 0.86 },
    small: { dpi: 150, q: 0.72 }
  };

  function quality() { return Q[App.state.quality] || Q.balanced; }

  function isSimpleVector(item) {
    if (!item || item.kind !== 'pdfpage') return false;
    if (item.crop) return false;
    if (item.rot) return false;
    var v = item.view || { s: 1, dx: 0, dy: 0 };
    if (v.s !== 1 || v.dx || v.dy) return false;
    return true;
  }

  async function overlayLayer(sheet, dpi) {
    var paper = App.paperPt();
    var pxW = Math.round(paper.mmW / 25.4 * dpi);
    var pxH = Math.round(paper.mmH / 25.4 * dpi);
    var c = App.canvas(pxW, pxH);
    var ctx = c.getContext('2d');
    var pxPerPt = pxW / paper.w;
    var boxPt = App.sheetBox();
    var box = { x: boxPt.x * pxPerPt, y: boxPt.y * pxPerPt, w: boxPt.w * pxPerPt, h: boxPt.h * pxPerPt };
    var boxes = App.layout.slotBoxes(box, Number(App.state.nup) || 1);
    for (var i = 0; i < boxes.length; i++) {
      if (!sheet.slots[i]) continue;
      App.layout.drawOverlays(ctx, boxes[i], sheet.startIndex + i + 1, { pxPerPt: pxPerPt });
    }
    return c;
  }

  async function buildPdf() {
    var PDFDocument = PDFLib.PDFDocument;
    var out = await PDFDocument.create();
    out.setProducer('جاهز للطبع');
    out.setCreator('جاهز للطبع');
    var paper = App.paperPt();
    var box = App.sheetBox();
    var sheets = App.layout.sheets();
    var q = quality();
    var fit = App.state.fit;

    // مستندات المصادر للـPDF
    var srcDocs = new Map(), embeds = new Map();
    var needVector = sheets.some(function (sh) {
      return App.state.quality !== 'small' && sh.slots.every(function (it) { return !it || isSimpleVector(it); }) &&
        sh.slots.some(function (it) { return !!it; });
    });
    if (needVector) {
      var ids = new Set();
      sheets.forEach(function (sh) {
        if (App.state.quality === 'small') return;
        if (!sh.slots.every(function (it) { return !it || isSimpleVector(it); })) return;
        sh.slots.forEach(function (it) { if (it) ids.add(it.srcId); });
      });
      for (var sid of ids) {
        var src = App.sources.get(sid);
        if (!src) continue;
        var doc = await PDFDocument.load(src.bytes, { ignoreEncryption: true, updateMetadata: false });
        srcDocs.set(sid, doc);
      }
    }

    for (var s = 0; s < sheets.length; s++) {
      var sheet = sheets[s];
      App.busyMsg('ورقة ' + (s + 1) + ' من ' + sheets.length);
      await App.frame();
      var page = out.addPage([paper.w, paper.h]);
      var vectorOk = App.state.quality !== 'small' && sheet.slots.every(function (it) { return !it || isSimpleVector(it); });

      if (vectorOk) {
        var boxes = App.layout.slotBoxes(box, Number(App.state.nup) || 1);
        for (var i = 0; i < boxes.length; i++) {
          var item = sheet.slots[i];
          if (!item) continue;
          var doc2 = srcDocs.get(item.srcId);
          if (!doc2) { vectorOk = false; break; }
          var key = item.srcId + ':' + item.pageIndex;
          var emb = embeds.get(key);
          if (!emb) {
            var list = await out.embedPdf(doc2, [item.pageIndex]);
            emb = list[0];
            embeds.set(key, emb);
          }
          var b = App.layout.contentBox(boxes[i], 1);
          var sc = fit === 'cover'
            ? Math.max(b.w / emb.width, b.h / emb.height)
            : Math.min(b.w / emb.width, b.h / emb.height);
          var w = emb.width * sc, h = emb.height * sc;
          // إحداثيات PDF من تحت لفوق، فبنقلب المحور الرأسي
          page.drawPage(emb, {
            x: b.x + (b.w - w) / 2,
            y: paper.h - (b.y + (b.h + h) / 2),
            width: w, height: h
          });
        }
        if (vectorOk) {
          var ov = await overlayLayer(sheet, q.dpi);
          var ovBytes = await App.canvasBytes(ov, 'image/png');
          var ovImg = await out.embedPng(ovBytes);
          page.drawImage(ovImg, { x: 0, y: 0, width: paper.w, height: paper.h });
          continue;
        }
      }

      // مسار الصور: نرسم الورقة كاملة بنفس كود المعاينة
      var cssW = Math.round(paper.mmW / 25.4 * q.dpi);
      var canvas = await App.layout.renderSheet(sheet, cssW, 1, {});
      var bytes = await App.canvasBytes(canvas, 'image/jpeg', q.q);
      var img = await out.embedJpg(bytes);
      page.drawImage(img, { x: 0, y: 0, width: paper.w, height: paper.h });
    }
    return out.save();
  }

  Ex.pdf = async function (opts) {
    opts = opts || {};
    if (!App.items.length) return null;
    App.busy(true, 'بنجهّز الـPDF…');
    try {
      var bytes = await buildPdf();
      var blob = new Blob([bytes], { type: 'application/pdf' });
      var name = App.fileBaseName('pdf');
      if (!opts.noDownload) App.download(blob, name);
      await App.history.add(name, blob, bytes.length);
      App.busy(false);
      if (!opts.noDownload) App.toast('نزل: ' + name + ' — ' + App.items.length + ' صفحة', 5200);
      return { blob: blob, bytes: bytes, name: name };
    } catch (e) {
      App.busy(false);
      console.error(e);
      App.toast('حصلت مشكلة في التصدير: ' + (e && e.message ? e.message : ''), 5200);
      return null;
    }
  };

  Ex.jpg = async function () {
    if (!App.items.length) return;
    App.busy(true, 'بنعمل الصور…');
    try {
      var sheets = App.layout.sheets();
      var paper = App.paperPt();
      var files = [];
      var q = quality();
      for (var i = 0; i < sheets.length; i++) {
        App.busyMsg('صورة ' + (i + 1) + ' من ' + sheets.length);
        var canvas = await App.layout.renderSheet(sheets[i], Math.round(paper.mmW / 25.4 * q.dpi), 1, {});
        var blob = await App.canvasBlob(canvas, 'image/jpeg', q.q);
        files.push({ name: 'page-' + String(i + 1).padStart(2, '0') + '.jpg', data: new Uint8Array(await blob.arrayBuffer()) });
        await App.frame();
      }
      if (files.length === 1) {
        App.download(new Blob([files[0].data], { type: 'image/jpeg' }), App.fileBaseName('jpg'));
      } else {
        var zip = App.zip(files);
        App.download(new Blob([zip], { type: 'application/zip' }), App.fileBaseName('zip'));
      }
      App.busy(false);
      App.toast('نزلت ' + files.length + ' صورة');
    } catch (e) {
      App.busy(false);
      App.toast('مشكلة في الصور: ' + e.message);
    }
  };

  Ex.split = async function (perPart) {
    perPart = Math.max(1, Number(perPart) || 10);
    var total = App.layout.sheets().length;
    if (total <= perPart) { App.toast('الملف مش كبير، مفيش داعي للتقسيم'); return; }
    App.busy(true, 'بنقسّم الملف…');
    try {
      var files = [];
      var allItems = App.items.slice();
      for (var start = 0, part = 1; start < allItems.length; start += perPart, part++) {
        App.items = allItems.slice(start, start + perPart);
        App.busyMsg('جزء ' + part);
        var bytes = await buildPdf();
        files.push({ name: 'part-' + part + '.pdf', data: bytes });
      }
      App.items = allItems;
      if (files.length === 1) {
        App.download(new Blob([files[0].data], { type: 'application/pdf' }), App.fileBaseName('pdf'));
      } else {
        App.download(new Blob([App.zip(files)], { type: 'application/zip' }), App.fileBaseName('zip'));
      }
      App.busy(false);
      App.toast('نزل ' + files.length + ' أجزاء');
    } catch (e) {
      App.busy(false);
      App.toast('مشكلة في التقسيم: ' + e.message);
    }
  };

  Ex.share = async function () {
    if (App.hasNativeSave()) {
      App.busy(true, 'بنجهّز للمشاركة…');
      try {
        var nres = await Ex.pdf({ noDownload: true });
        if (!nres) { App.busy(false); return; }
        App.busy(false);
        await App.saveNative(nres.blob, nres.name, true);
      } catch (e) {
        App.busy(false);
        App.toast('مش قدرت أشارك الملف');
      }
      return;
    }
    if (!navigator.canShare) { App.toast('المشاركة مش بدعمها المتصفح ده، نزّلي الملف وابعتيها'); return; }
    App.busy(true, 'بنجهّز للمشاركة…');
    try {
      var res = await Ex.pdf({ noDownload: true });
      if (!res) return;
      var file = new File([res.blob], res.name, { type: 'application/pdf' });
      if (!navigator.canShare({ files: [file] })) { App.toast('مش ممكن نشارك الملف هنا، نزّليه وابعته'); App.busy(false); return; }
      App.busy(false);
      await navigator.share({ files: [file], title: res.name, text: 'جاهز للطبع' });
    } catch (e) {
      App.busy(false);
      if (e && e.name === 'AbortError') return;
      App.toast('المشاركة اتلغت');
    }
  };

  // ---------- ZIP بسيط (بدون ضغط) ----------
  var crcTable = null;
  function crc32(buf) {
    if (!crcTable) {
      crcTable = new Uint32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c >>> 0;
      }
    }
    var crc = 0xFFFFFFFF;
    for (var i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  App.zip = function (files) {
    var enc = new TextEncoder();
    var parts = [], central = [], offset = 0;
    files.forEach(function (f) {
      var nameBytes = enc.encode(f.name);
      var data = f.data;
      var crc = crc32(data);
      var local = new Uint8Array(30 + nameBytes.length);
      var dv = new DataView(local.buffer);
      dv.setUint32(0, 0x04034b50, true);
      dv.setUint16(4, 20, true);
      dv.setUint16(6, 0x0800, true);
      dv.setUint16(8, 0, true);
      dv.setUint16(10, 0, true);
      dv.setUint16(12, 0, true);
      dv.setUint32(14, crc, true);
      dv.setUint32(18, data.length, true);
      dv.setUint32(22, data.length, true);
      dv.setUint16(26, nameBytes.length, true);
      dv.setUint16(28, 0, true);
      local.set(nameBytes, 30);
      parts.push(local, data);

      var cd = new Uint8Array(46 + nameBytes.length);
      var cv = new DataView(cd.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint32(42, offset, true);
      cd.set(nameBytes, 46);
      central.push(cd);
      offset += local.length + data.length;
    });
    var centralSize = central.reduce(function (a, b) { return a + b.length; }, 0);
    var end = new Uint8Array(22);
    var ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    var all = parts.concat(central, [end]);
    var total = all.reduce(function (a, b) { return a + b.length; }, 0);
    var out = new Uint8Array(total), pos = 0;
    all.forEach(function (a) { out.set(a, pos); pos += a.length; });
    return out;
  };
})();
