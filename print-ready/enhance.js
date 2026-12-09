/* جاهز للطبع — تنضيف صور الورق: تعديل الميل، قصّ الحواف، تبييض، اتجاه الصفحة */
(function () {
  'use strict';
  var App = window.App;
  var E = App.enhance = {};

  function grayOf(canvas, maxW) {
    var k = Math.min(1, maxW / canvas.width);
    var c = App.canvas(canvas.width * k, canvas.height * k);
    var ctx = c.getContext('2d');
    ctx.drawImage(canvas, 0, 0, c.width, c.height);
    var d = ctx.getImageData(0, 0, c.width, c.height).data;
    var g = new Float32Array(c.width * c.height);
    for (var i = 0, j = 0; i < d.length; i += 4, j++) {
      g[j] = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    }
    return { g: g, w: c.width, h: c.height };
  }

  // تشتت مجموع الصفوف بعد تدوير الصورة بزاوية: بيبقى أعلى لما السطور الأفقية تبقى مضبوطة
  function projScore(gr, angleRad) {
    var w = gr.w, h = gr.h, g = gr.g;
    var cos = Math.cos(angleRad), sin = Math.sin(angleRad);
    var cx = w / 2, cy = h / 2;
    var bins = new Float32Array(h + 2);
    var step = 2;
    for (var y = 0; y < h; y += step) {
      var dy = y - cy;
      for (var x = 0; x < w; x += step) {
        var v = g[y * w + x];
        if (v > 246) continue;
        var yr = (x - cx) * sin + dy * cos + cy;
        var idx = yr | 0;
        if (idx < 0 || idx >= bins.length) continue;
        bins[idx] += (255 - v);
      }
    }
    var n = bins.length, sum = 0, sum2 = 0, cnt = 0;
    for (var i = 0; i < n; i++) { sum += bins[i]; sum2 += bins[i] * bins[i]; if (bins[i] > 0) cnt++; }
    if (!cnt) return 0;
    var mean = sum / n;
    return (sum2 / n - mean * mean);
  }

  function topHeavy(gr, angleRad) {
    var w = gr.w, h = gr.h, g = gr.g;
    var cos = Math.cos(angleRad), sin = Math.sin(angleRad);
    var cx = w / 2, cy = h / 2;
    var bins = new Float32Array(h + 2);
    for (var y = 0; y < h; y += 2) {
      var dy = y - cy;
      for (var x = 0; x < w; x += 2) {
        var v = g[y * w + x];
        if (v > 246) continue;
        var yr = ((x - cx) * sin + dy * cos + cy) | 0;
        if (yr >= 0 && yr < bins.length) bins[yr] += (255 - v);
      }
    }
    var half = bins.length * 0.45, top = 0, bot = 0;
    for (var i = 0; i < bins.length; i++) { if (i < half) top += bins[i]; else bot += bins[i]; }
    return bot ? top / bot : 1;
  }

  E.estimateSkew = function (canvas) {
    var gr = grayOf(canvas, 460);
    var best = 0, bestScore = -1;
    for (var a = -8; a <= 8; a += 1) {
      var s = projScore(gr, a * Math.PI / 180);
      if (s > bestScore) { bestScore = s; best = a; }
    }
    for (var b = best - 0.75; b <= best + 0.75; b += 0.25) {
      var s2 = projScore(gr, b * Math.PI / 180);
      if (s2 > bestScore) { bestScore = s2; best = b; }
    }
    return Math.abs(best) < 0.4 ? 0 : best;
  };

  E.bestOrientation = function (canvas) {
    var gr = grayOf(canvas, 420);
    var s0 = projScore(gr, 0), s90 = projScore(gr, Math.PI / 2);
    if (s90 > s0 * 1.45) {
      var up = topHeavy(gr, -Math.PI / 2), down = topHeavy(gr, Math.PI / 2);
      return up >= down ? 90 : 270;
    }
    return 0;
  };

  E.rotate = function (canvas, deg) {
    if (!deg) return canvas;
    var rad = deg * Math.PI / 180;
    var swap = Math.abs(deg) % 180 === 90;
    var out = App.canvas(swap ? canvas.height : canvas.width, swap ? canvas.width : canvas.height);
    var ctx = out.getContext('2d');
    ctx.translate(out.width / 2, out.height / 2);
    ctx.rotate(rad);
    ctx.drawImage(canvas, -canvas.width / 2, -canvas.height / 2);
    return out;
  };

  function otsu(g, n) {
    var hist = new Array(256).fill(0);
    for (var i = 0; i < n; i++) hist[Math.min(255, g[i] | 0)]++;
    var total = n, sum = 0;
    for (var t = 0; t < 256; t++) sum += t * hist[t];
    var sumB = 0, wB = 0, best = 0, thr = 128;
    for (var t2 = 0; t2 < 256; t2++) {
      wB += hist[t2];
      if (!wB) continue;
      var wF = total - wB;
      if (!wF) break;
      sumB += t2 * hist[t2];
      var mB = sumB / wB, mF = (sum - sumB) / wF;
      var between = wB * wF * (mB - mF) * (mB - mF);
      if (between > best) { best = between; thr = t2; }
    }
    return thr;
  }

  E.autoCrop = function (canvas) {
    var gr = grayOf(canvas, 500);
    var thr = otsu(gr.g, gr.w * gr.h);
    var minX = gr.w, minY = gr.h, maxX = -1, maxY = -1;
    for (var y = 0; y < gr.h; y++) {
      for (var x = 0; x < gr.w; x++) {
        if (gr.g[y * gr.w + x] > thr) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }
    if (maxX < 0) return canvas;
    var bw = maxX - minX + 1, bh = maxY - minY + 1;
    var frac = (bw * bh) / (gr.w * gr.h);
    if (frac < 0.12 || frac > 0.985) return canvas;   // مش ورقة واضحة أو مليانة خلاص
    var sx = canvas.width / gr.w, sy = canvas.height / gr.h;
    var pad = 0.012 * canvas.width;
    var cx = Math.max(0, minX * sx - pad);
    var cy = Math.max(0, minY * sy - pad);
    var cw = Math.min(canvas.width - cx, bw * sx + pad * 2);
    var ch = Math.min(canvas.height - cy, bh * sy + pad * 2);
    var out = App.canvas(cw, ch);
    out.getContext('2d').drawImage(canvas, cx, cy, cw, ch, 0, 0, cw, ch);
    return out;
  };

  E.whiten = function (canvas, strength) {
    var ctx = canvas.getContext('2d');
    var img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    var d = img.data, n = d.length / 4;
    var hist = new Array(256).fill(0);
    for (var i = 0, j = 0; i < d.length; i += 4, j++) {
      hist[(0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2]) | 0]++;
    }
    var lo = 0, hi = 255, acc = 0, target = n * 0.02;
    for (var a = 0; a < 256; a++) { acc += hist[a]; if (acc >= target) { lo = a; break; } }
    acc = 0;
    for (var b = 255; b >= 0; b--) { acc += hist[b]; if (acc >= n * 0.06) { hi = b; break; } }
    if (hi - lo < 40) return canvas;
    var k = (strength == null ? 1 : strength);
    var scale = 255 / (hi - lo);
    var lut = new Uint8ClampedArray(256);
    for (var v = 0; v < 256; v++) {
      var nv = (v - lo) * scale;
      nv = nv < 0 ? 0 : nv > 255 ? 255 : nv;
      // تبييض الخلفية: القريب من الأبيض يبقى أبيض
      if (nv > 236) nv = 255;
      lut[v] = 255 + (nv - 255) * k;
    }
    for (var p = 0; p < d.length; p += 4) {
      var l = (0.299 * d[p] + 0.587 * d[p + 1] + 0.114 * d[p + 2]) | 0;
      var delta = lut[l] - l;
      d[p] = d[p] + delta;
      d[p + 1] = d[p + 1] + delta;
      d[p + 2] = d[p + 2] + delta;
    }
    ctx.putImageData(img, 0, 0);
    return canvas;
  };

  E.clean = function (canvas, opts) {
    opts = opts || {};
    var out = canvas;
    if (opts.orientation === true) {
      var deg = E.bestOrientation(out);
      if (deg) out = E.rotate(out, deg);
    }
    if (opts.deskew !== false) {
      var ang = E.estimateSkew(out);
      if (ang) out = E.rotate(out, -ang);
    }
    if (opts.crop !== false) out = E.autoCrop(out);
    if (opts.whiten !== false) out = E.whiten(out, 0.85);
    return out;
  };

  E.thumb = function (canvas, maxW) {
    var k = Math.min(1, maxW / canvas.width);
    var c = App.canvas(canvas.width * k, canvas.height * k);
    var ctx = c.getContext('2d');
    ctx.imageSmoothingQuality = 'high';
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(canvas, 0, 0, c.width, c.height);
    return c.toDataURL('image/jpeg', 0.7);
  };
})();
