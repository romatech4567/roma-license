/* جاهز للطبع — التوزيع على الورق ورسم الصفحات (نفس الكود للمعاينة والتصدير) */
(function () {
  'use strict';
  var App = window.App;
  var MM = App.MM;
  var L = App.layout = {};

  L.cropOf = function (item) {
    return item.crop || { x: 0, y: 0, w: 1, h: 1 };
  };

  // مقاس المصدر بعد القصّ (بوحدات الصفحة الأصلية)
  L.sourceSize = function (item) {
    var c = L.cropOf(item);
    if (item.kind === 'image') {
      return { w: item.canvas.width * c.w, h: item.canvas.height * c.h };
    }
    if (item.kind === 'pdfpage') {
      return { w: item.pageW * c.w, h: item.pageH * c.h };
    }
    return { w: 595.28, h: 841.89 };
  };

  L.effectiveSize = function (item) {
    var s = L.sourceSize(item);
    var odd = (item.rot || 0) % 180 !== 0;
    return odd ? { w: s.h, h: s.w } : s;
  };

  L.fitScale = function (item, box, fit) {
    var e = L.effectiveSize(item);
    var base = (fit === 'cover')
      ? Math.max(box.w / e.w, box.h / e.h)
      : Math.min(box.w / e.w, box.h / e.h);
    var view = item.view || { s: 1, dx: 0, dy: 0 };
    return { s: base * (view.s || 1), base: base, view: view };
  };

  // توزيع الصفحات على ورقات حسب nup
  L.sheets = function () {
    var s = App.state;
    var nup = Number(s.nup) || 1;
    var pages = App.items.slice();
    if (s.duplex && pages.length) {
      var perSheet = nup;
      var sheetsNeeded = Math.ceil(pages.length / perSheet);
      if (sheetsNeeded % 2) {
        for (var k = 0; k < perSheet; k++) pages.push(null);  // ورقة فاضية للوش التاني
      }
    }
    var out = [];
    for (var i = 0; i < pages.length; i += nup) {
      var chunk = pages.slice(i, i + nup);
      while (chunk.length < nup) chunk.push(null);
      out.push({ slots: chunk, startIndex: i });
    }
    return out;
  };

  L.slotBoxes = function (box, nup) {
    var g = 4;  // فاصل بسيط بين الصفحات
    if (nup === 1) return [{ x: box.x, y: box.y, w: box.w, h: box.h }];
    if (nup === 2) {
      var h2 = (box.h - g) / 2;
      return [
        { x: box.x, y: box.y, w: box.w, h: h2 },
        { x: box.x, y: box.y + h2 + g, w: box.w, h: h2 }
      ];
    }
    var w2 = (box.w - g) / 2, hh = (box.h - g) / 2;
    // ترتيب عربي: يمين فوق، شمال فوق، يمين تحت، شمال تحت
    return [
      { x: box.x + w2 + g, y: box.y, w: w2, h: hh },
      { x: box.x, y: box.y, w: w2, h: hh },
      { x: box.x + w2 + g, y: box.y + hh + g, w: w2, h: hh },
      { x: box.x, y: box.y + hh + g, w: w2, h: hh }
    ];
  };

  // ---------- رسم عنصر داخل مستطيل ----------
  L.renderSource = async function (item, targetPx) {
    if (item.kind === 'image') return item.canvas;
    if (item.kind === 'pdfpage') {
      var src = App.sources.get(item.srcId);
      if (!src) return null;
      var page = await src.pdfjsDoc.getPage(item.pageIndex + 1);
      var base = page.getViewport({ scale: 1 });
      var scale = Math.max(0.2, Math.min(4, targetPx / base.width));
      var vp = page.getViewport({ scale: scale });
      var c = App.canvas(vp.width, vp.height);
      var ctx = c.getContext('2d');
      ctx.fillStyle = '#fff';
      ctx.fillRect(0, 0, c.width, c.height);
      await page.render({ canvasContext: ctx, viewport: vp, background: '#ffffff' }).promise;
      return c;
    }
    return null;
  };

  // نسخة مسطّحة من العنصر مع القصّ (للدمج والتصدير كصورة)
  L.renderItemFlat = async function (item, targetPx) {
    var src = await L.renderSource(item, targetPx);
    if (!src) return null;
    var c = L.cropOf(item);
    if (c.x === 0 && c.y === 0 && c.w === 1 && c.h === 1) return src;
    var out = App.canvas(src.width * c.w, src.height * c.h);
    out.getContext('2d').drawImage(src, src.width * c.x, src.height * c.y, src.width * c.w, src.height * c.h, 0, 0, out.width, out.height);
    return out;
  };

  L.drawItem = async function (ctx, item, box, opts) {
    opts = opts || {};
    if (!item) {
      ctx.fillStyle = '#fff';
      ctx.fillRect(box.x, box.y, box.w, box.h);
      return;
    }
    var fit = opts.fit || App.state.fit;
    var crop = L.cropOf(item);
    var view = item.view || { s: 1, dx: 0, dy: 0 };
    var src = await L.renderSource(item, Math.max(400, Math.round(box.w * (opts.dpr || 2))));
    if (!src) return;

    var sx = src.width * crop.x, sy = src.height * crop.y;
    var sw = src.width * crop.w, sh = src.height * crop.h;
    // المقياس من مقاس اللي ات رسم فعلاً، عشان الجودة العالية ما تقصّش الصفحة
    var odd = (item.rot || 0) % 180 !== 0;
    var ew = odd ? sh : sw, eh = odd ? sw : sh;
    var base = (fit === 'cover')
      ? Math.max(box.w / ew, box.h / eh)
      : Math.min(box.w / ew, box.h / eh);
    var s = base * (view.s || 1);
    var dw = sw * s, dh = sh * s;
    var cx = box.x + box.w / 2 + (view.dx || 0) * box.w;
    var cy = box.y + box.h / 2 + (view.dy || 0) * box.h;

    ctx.save();
    ctx.beginPath();
    ctx.rect(box.x, box.y, box.w, box.h);
    ctx.clip();
    ctx.translate(cx, cy);
    if (item.rot) ctx.rotate(item.rot * Math.PI / 180);
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(src, sx, sy, sw, sh, -dw / 2, -dh / 2, dw, dh);
    ctx.restore();
  };

  // ---------- الترويسة والفوتر والعلامة المائية ----------
  L.overlayText = function (kind) {
    var s = App.state;
    if (kind === 'header' && s.header.on) {
      var parts = [s.header.school, s.header.subject, s.header.cls].filter(Boolean);
      if (parts.length) return parts.join(' · ');
    }
    if (kind === 'footer' && s.footer.on && s.footer.text) return s.footer.text;
    return '';
  };

  // المساحة اللي المحتوى بيرسم فيها بعد ما نحجز شريط الترويسة والفوتر
  L.contentBox = function (box, pxPerPt) {
    var s = App.state;
    var fs = 10 * (pxPerPt || 1);
    var top = L.overlayText('header') ? fs * 2.6 : 0;
    var bot = s.footer.on ? fs * 2.4 : 0;
    var h = box.h - top - bot;
    if (h < box.h * 0.25) { top = 0; bot = 0; h = box.h; }
    return { x: box.x, y: box.y + top, w: box.w, h: h };
  };

  L.drawOverlays = function (ctx, box, pageNo, opts) {
    var s = App.state;
    var scale = opts.pxPerPt || 1;
    var fs = 10 * scale;
    ctx.save();
    ctx.textBaseline = 'middle';
    ctx.direction = 'rtl';
    ctx.font = '700 ' + fs + 'px Cairo, sans-serif';
    ctx.fillStyle = 'rgba(30,45,40,.85)';

    var headerText = L.overlayText('header');
    if (headerText) {
      ctx.textAlign = 'center';
      ctx.fillText(headerText, box.x + box.w / 2, box.y + fs * 0.9);
      ctx.beginPath();
      ctx.strokeStyle = 'rgba(18,89,74,.45)';
      ctx.lineWidth = Math.max(1, scale * 0.7);
      ctx.moveTo(box.x, box.y + fs * 1.9);
      ctx.lineTo(box.x + box.w, box.y + fs * 1.9);
      ctx.stroke();
    }

    var footerText = L.overlayText('footer');
    if (footerText || s.footer.on) {
      var fy = box.y + box.h - fs * 0.9;
      if (footerText) {
        ctx.textAlign = 'right';
        ctx.fillText(footerText, box.x + box.w, fy);
      }
      if (s.footer.on) {
        ctx.textAlign = 'left';
        ctx.font = '700 ' + (fs * 0.95) + 'px Cairo, sans-serif';
        ctx.fillText(String(pageNo), box.x, fy);
      }
    }

    if (s.watermark.on && s.watermark.text) {
      ctx.save();
      ctx.beginPath();
      ctx.rect(box.x, box.y, box.w, box.h);
      ctx.clip();
      ctx.globalAlpha = 0.11;
      ctx.translate(box.x + box.w / 2, box.y + box.h / 2);
      ctx.rotate(-Math.PI / 6);
      var wfs = Math.min(box.w / Math.max(7, s.watermark.text.length * 0.58), box.h * 0.085);
      wfs = Math.max(11, wfs);
      ctx.font = '800 ' + wfs + 'px Cairo, sans-serif';
      ctx.textAlign = 'center';
      ctx.fillStyle = '#a8442b';
      ctx.fillText(s.watermark.text, 0, 0);
      ctx.restore();
    }
    ctx.restore();
  };

  // ---------- رسم ورقة كاملة ----------
  L.renderSheet = async function (sheet, cssW, dpr, opts) {
    opts = opts || {};
    var paper = App.paperPt();
    var ratio = paper.h / paper.w;
    var canvas = App.canvas(cssW * dpr, cssW * ratio * dpr);
    var ctx = canvas.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, cssW, cssW * ratio);

    var pxPerPt = cssW / paper.w;
    var boxPt = App.sheetBox();
    var box = { x: boxPt.x * pxPerPt, y: boxPt.y * pxPerPt, w: boxPt.w * pxPerPt, h: boxPt.h * pxPerPt };
    var boxes = L.slotBoxes(box, Number(App.state.nup) || 1);

    for (var i = 0; i < boxes.length; i++) {
      var item = sheet.slots[i];
      var b = boxes[i];
      if (!item) { ctx.fillStyle = '#fff'; ctx.fillRect(b.x, b.y, b.w, b.h); continue; }
      await L.drawItem(ctx, item, L.contentBox(b, pxPerPt), { dpr: dpr, fit: App.state.fit });
      var pageNo = sheet.startIndex + i + 1;
      L.drawOverlays(ctx, b, pageNo, { pxPerPt: pxPerPt });
      if ((Number(App.state.nup) || 1) > 1) {
        ctx.strokeStyle = 'rgba(18,89,74,.25)';
        ctx.setLineDash([5, 5]);
        ctx.lineWidth = 1;
        ctx.strokeRect(b.x, b.y, b.w, b.h);
        ctx.setLineDash([]);
      }
    }
    return canvas;
  };

  // رسم صفحة واحدة (للمحرّر)
  L.renderEditor = async function (canvas, item, cssW, dpr) {
    var paper = App.paperPt();
    var ratio = paper.h / paper.w;
    canvas.width = Math.round(cssW * dpr);
    canvas.height = Math.round(cssW * ratio * dpr);
    canvas.style.width = cssW + 'px';
    var ctx = canvas.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, cssW, cssW * ratio);
    var pxPerPt = cssW / paper.w;
    var boxPt = App.sheetBox();
    var box = { x: boxPt.x * pxPerPt, y: boxPt.y * pxPerPt, w: boxPt.w * pxPerPt, h: boxPt.h * pxPerPt };
    ctx.strokeStyle = 'rgba(18,89,74,.2)';
    ctx.setLineDash([4, 4]);
    ctx.strokeRect(box.x, box.y, box.w, box.h);
    ctx.setLineDash([]);
    await L.drawItem(ctx, item, L.contentBox(box, pxPerPt), { dpr: dpr, fit: App.state.fit });
    L.drawOverlays(ctx, box, 1, { pxPerPt: pxPerPt });
    return box;
  };
})();
