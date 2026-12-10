(function () {
  'use strict';

  var $ = function (s) { return document.querySelector(s); };
  var STORE = 'roma-committees-v2';

  var state = {
    names: [],
    settings: { stage: '', school: '', admin: '', date: '', startSeat: 1, per: 20, firstRoom: 1, floor: 'الأول' },
    rooms: [],
    view: 'committee',
    zoom: 0
  };

  /* ---------- helpers ---------- */
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function num(v, dflt) { var n = parseInt(v, 10); return isNaN(n) ? dflt : n; }
  function today() {
    var d = new Date();
    return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear();
  }
  function save() {
    try { localStorage.setItem(STORE, JSON.stringify({ names: state.names, settings: state.settings, rooms: state.rooms })); } catch (e) {}
  }
  function load() {
    try {
      var raw = localStorage.getItem(STORE);
      if (!raw) return;
      var o = JSON.parse(raw);
      if (o && typeof o === 'object') {
        if (Array.isArray(o.names)) state.names = o.names;
        if (o.settings) Object.assign(state.settings, o.settings);
        if (Array.isArray(o.rooms)) state.rooms = o.rooms;
      }
    } catch (e) {}
  }

  /* ---------- names ---------- */
  var HEADER_RE = /^(الاسم|الاسم بالكامل|اسم الطالب|اسم التلميذ|أسماء الطلاب|اسماء الطلاب|الطلاب|الأسماء|الاسماء|اسم|name|student|student name|رقم|م|الرقم|رقم الجلوس|كود|كود الطالب|code|no\.?|#)$/i;
  function cleanCell(v) { return String(v == null ? '' : v).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim(); }
  function isNumberish(s) { return /^[0-9\u0660-\u0669\u06f0-\u06f9\s.,\-\/\\]+$/.test(s); }
  function pickName(row) {
    var cells = (row || []).map(cleanCell).filter(Boolean);
    for (var i = 0; i < cells.length; i++) {
      var c = cells[i];
      if (isNumberish(c)) continue;
      if (HEADER_RE.test(c)) continue;
      var t = c.replace(/^[0-9\u0660-\u0669\u06f0-\u06f9]{1,4}\s*[-–.)]\s*/, '').trim();
      if (!t || HEADER_RE.test(t)) continue;
      if (/^[0-9\u0660-\u0669]{1,4}$/.test(t)) continue;
      return t;
    }
    return '';
  }
  function rowsToNames(rows) {
    var out = [];
    rows.forEach(function (r) { var n = pickName(r); if (n) out.push(n); });
    return out;
  }

  /* ---------- committees ---------- */
  function committees() {
    var n = state.names.length;
    var per = Math.max(1, num(state.settings.per, 20));
    var start = Math.max(0, num(state.settings.startSeat, 1));
    var firstRoom = Math.max(0, num(state.settings.firstRoom, 1));
    var floor = state.settings.floor || '';
    var count = Math.ceil(n / per);
    var list = [];
    for (var i = 0; i < count; i++) {
      var from = start + i * per;
      var to = Math.min(start + n - 1, from + per - 1);
      var keep = state.rooms[i] || {};
      list.push({
        i: i, no: i + 1, from: from, to: to, count: to - from + 1,
        room: keep.room != null && keep.room !== '' ? keep.room : String(firstRoom + i),
        floor: keep.floor != null && keep.floor !== '' ? keep.floor : floor
      });
    }
    return list;
  }
  function studentsOf(c) {
    var start = Math.max(0, num(state.settings.startSeat, 1));
    var offset = c.from - start;
    return state.names.slice(offset, offset + c.count);
  }

  /* ---------- panels ---------- */
  function renderStats() {
    var n = state.names.length;
    var list = committees();
    var last = list.length ? list[list.length - 1].count : 0;
    var html = '<span class="stat">الطلاب: ' + n + '</span>' +
      '<span class="stat">اللجان: ' + list.length + '</span>';
    if (list.length) html += '<span class="stat">آخر لجنة: ' + last + '</span>';
    if (list.length > 1) html += '<span class="stat">أرقام الجلوس: ' + list[0].from + ' - ' + list[list.length - 1].to + '</span>';
    $('#stats').innerHTML = html;
    $('#commPanel').hidden = n === 0;
    $('#outPanel').hidden = n === 0;
  }

  function renderCommTable() {
    var list = committees();
    $('#commBody').innerHTML = list.map(function (c) {
      return '<tr>' +
        '<td><b>لجنة ' + c.no + '</b></td>' +
        '<td class="range">' + c.from + ' - ' + c.to + '</td>' +
        '<td>' + c.count + '</td>' +
        '<td><input class="room" data-i="' + c.i + '" data-k="room" value="' + esc(c.room) + '"></td>' +
        '<td><input data-i="' + c.i + '" data-k="floor" value="' + esc(c.floor) + '"></td>' +
        '</tr>';
    }).join('');
  }

  function bindCommInputs() {
    $('#commBody').addEventListener('input', function (e) {
      var t = e.target;
      if (!t || !t.dataset || t.dataset.i == null) return;
      var i = +t.dataset.i, k = t.dataset.k;
      state.rooms[i] = state.rooms[i] || {};
      state.rooms[i][k] = t.value;
      save();
      renderPreview();
    });
  }

  /* ---------- page parts ---------- */
  function headBlock(title, c) {
    var s = state.settings;
    var right = '';
    if (s.school) right += '<div class="schoolName">' + esc(s.school) + '</div>';
    if (s.admin) right += '<div class="schoolAdmin">' + esc(s.admin) + '</div>';
    if (s.stage) right += '<div class="schoolStage">' + esc(s.stage) + '</div>';
    if (!right) right = '<div class="schoolName">&nbsp;</div>';
    return '' +
      '<div class="sheetHead">' +
        '<div class="right">' + right + '</div>' +
        '<div class="center">' +
          '<div class="docTitle">' + esc(title) + '</div>' +
          '<div class="docSub"><em>لجنة رقم ' + c.no + '</em></div>' +
        '</div>' +
        '<div class="left"><div class="kvRow">' +
          '<div class="kv"><b>الفصل</b><span>' + esc(c.room) + '</span></div>' +
          '<div class="kv"><b>الدور</b><span>' + esc(c.floor) + '</span></div>' +
        '</div></div>' +
      '</div>';
  }

  function metaRow(c) {
    var s = state.settings;
    var items = ['<div><b>عدد الطلاب</b><span>' + c.count + '</span></div>',
                 '<div><b>أرقام الجلوس</b><span>' + c.from + ' - ' + c.to + '</span></div>'];
    if (s.date) items.push('<div><b>التاريخ</b><span>' + esc(s.date) + '</span></div>');
    if (s.stage) items.push('<div><b>المرحلة</b><span>' + esc(s.stage) + '</span></div>');
    return '<div class="metaRow">' + items.join('') + '</div>';
  }

  function tableStyle(count) {
    var rowh = Math.max(6.2, Math.min(10.5, 210 / Math.max(1, count)));
    var fs = rowh >= 9 ? 11.5 : rowh >= 8 ? 10.8 : rowh >= 7 ? 10 : 9.4;
    var seatFs = Math.max(11, Math.min(16, rowh * 1.6));
    return 'style="--rowh:' + rowh.toFixed(2) + 'mm;font-size:' + fs.toFixed(1) + 'pt;--seatfs:' + seatFs.toFixed(1) + 'pt"';
  }

  function committeePage(c) {
    var st = studentsOf(c);
    var rows = st.map(function (name, k) {
      return '<tr>' +
        '<td class="idx">' + (k + 1) + '</td>' +
        '<td class="seat">' + (c.from + k) + '</td>' +
        '<td class="name">' + esc(name) + '</td>' +
        '<td class="room">' + esc(c.room) + '</td>' +
        '<td></td>' +
      '</tr>';
    }).join('');
    return '<div class="page"><div class="pgInner">' +
      headBlock('كشف لجنة', c) +
      metaRow(c) +
      '<table class="sheetTable" ' + tableStyle(c.count) + '>' +
        '<colgroup><col style="width:10mm"><col style="width:26mm"><col><col style="width:16mm"><col style="width:32mm"></colgroup>' +
        '<thead><tr><th>م</th><th>رقم الجلوس</th><th>اسم الطالب</th><th>الفصل</th><th>التوقيع</th></tr></thead>' +
        '<tbody>' + rows + '</tbody>' +
      '</table>' +
      '<div class="foot"><div><div class="line">رئيس اللجنة</div></div><div><div class="line">ملاحظ اللجنة</div></div></div>' +
    '</div></div>';
  }

  function rollPage(c) {
    var st = studentsOf(c);
    var rows = st.map(function (name, k) {
      return '<tr>' +
        '<td class="idx">' + (k + 1) + '</td>' +
        '<td class="seat">' + (c.from + k) + '</td>' +
        '<td class="name">' + esc(name) + '</td>' +
        '<td class="room">' + esc(c.room) + '</td>' +
        '<td class="mark"></td><td class="mark"></td><td></td>' +
      '</tr>';
    }).join('');
    return '<div class="page"><div class="pgInner">' +
      headBlock('كشف مناداة', c) +
      metaRow(c) +
      '<table class="sheetTable" ' + tableStyle(c.count) + '>' +
        '<colgroup><col style="width:10mm"><col style="width:24mm"><col><col style="width:14mm"><col style="width:16mm"><col style="width:16mm"><col style="width:26mm"></colgroup>' +
        '<thead><tr><th>م</th><th>رقم الجلوس</th><th>اسم الطالب</th><th>الفصل</th><th>حاضر</th><th>غائب</th><th>ملاحظات</th></tr></thead>' +
        '<tbody>' + rows + '</tbody>' +
      '</table>' +
      '<div class="foot">' +
        '<div><b>عدد الحاضرين:</b> ........</div>' +
        '<div><b>عدد الغائبين:</b> ........</div>' +
        '<div><div class="line">توقيع الملاحظ</div></div>' +
      '</div>' +
    '</div></div>';
  }

  function slipCard(c, name, seat) {
    var s = state.settings;
    return '<div class="slip">' +
      '<div class="sTop">' +
        (s.school ? '<div class="sSchool">' + esc(s.school) + '</div>' : '') +
        (s.stage ? '<div class="sStage">' + esc(s.stage) + '</div>' : '') +
      '</div>' +
      '<div class="sSeatBlock">' +
        '<div class="sSeatLabel">رقم الجلوس</div>' +
        '<div class="sSeat">' + seat + '</div>' +
      '</div>' +
      '<div>' +
        '<div class="sName">' + esc(name) + '</div>' +
        '<div class="sMeta">لجنة رقم ' + c.no + ' - فصل ' + esc(c.room) + (c.floor ? ' - الدور ' + esc(c.floor) : '') + '</div>' +
      '</div>' +
    '</div>';
  }

  function slipsPages(c) {
    var st = studentsOf(c);
    var pages = [];
    for (var i = 0; i < st.length; i += 6) {
      var chunk = st.slice(i, i + 6);
      pages.push('<div class="page"><div class="pgInner"><div class="slipsGrid">' +
        chunk.map(function (name, k) { return slipCard(c, name, c.from + i + k); }).join('') +
        '</div></div></div>');
    }
    return pages;
  }

  function buildPages(mode) {
    var list = committees(), out = [];
    if (mode === 'committee' || mode === 'all') list.forEach(function (c) { out.push(committeePage(c)); });
    if (mode === 'roll' || mode === 'all') list.forEach(function (c) { out.push(rollPage(c)); });
    if (mode === 'slips' || mode === 'all') list.forEach(function (c) { out = out.concat(slipsPages(c)); });
    return out;
  }

  /* ---------- preview ---------- */
  function fitZoom() {
    if (state.zoom) return state.zoom;
    var wrap = $('#previewWrap');
    var avail = (wrap ? wrap.clientWidth : 900) - 24;
    var page = 793.7; /* 210mm @96dpi */
    return Math.max(0.28, Math.min(1, avail / page));
  }
  function applyZoom() {
    var z = state.zoom || fitZoom();
    $('#previewArea').style.setProperty('--pv', z);
    $('#zoomLabel').textContent = Math.round(z * 100) + '%';
  }
  function renderPreview() {
    var area = $('#previewArea'), wrap = $('#previewWrap');
    if (!state.names.length) { wrap.hidden = true; area.innerHTML = ''; return; }
    wrap.hidden = false;
    var pages = buildPages(state.view);
    area.innerHTML = pages.length ? pages[0] : '';
    applyZoom();
  }

  /* ---------- print ---------- */
  function doPrint(mode) {
    if (!state.names.length) { alert('استوردي أو اكتبي أسماء الطلاب الأول.'); return; }
    $('#printArea').innerHTML = buildPages(mode).join('');
    setTimeout(function () { window.print(); }, 80);
  }

  /* ---------- import ---------- */
  function importFile(file) {
    if (!file) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name || '')) { alert('الملف لازم يكون Excel أو CSV.'); return; }
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        var names = [];
        for (var i = 0; i < wb.SheetNames.length; i++) {
          var arr = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[i]], { header: 1, raw: false, defval: '', blankrows: false });
          names = rowsToNames(arr);
          if (names.length) break;
        }
        if (!names.length) { alert('مفيش أسماء واضحة في الملف. اتأكدي إن الأسماء في عمود واحد.'); return; }
        $('#namesBox').value = names.join('\n');
        syncNames();
        $('#fileHint').textContent = 'تم قراءة ' + names.length + ' اسم';
      } catch (err) {
        alert('مقدرتش أقرا الملف: ' + (err && err.message ? err.message : err));
      }
    };
    reader.readAsArrayBuffer(file);
  }

  /* ---------- sync ---------- */
  function syncNames() {
    state.names = $('#namesBox').value.split(/\r?\n/)
      .map(function (s) { return s.replace(/\s+/g, ' ').trim(); })
      .filter(function (s) { return s.length > 0; });
    save(); renderStats(); renderCommTable(); renderPreview();
  }
  function syncSettings() {
    var s = state.settings;
    s.stage = $('#stage').value.trim();
    s.school = $('#school').value.trim();
    s.admin = $('#admin').value.trim();
    s.date = $('#dateBox').value.trim();
    s.startSeat = num($('#startSeat').value, 1);
    s.per = Math.max(1, num($('#per').value, 20));
    s.firstRoom = num($('#firstRoom').value, 1);
    s.floor = $('#floor').value.trim();
    save(); renderStats(); renderCommTable(); renderPreview();
  }
  function fillInputs() {
    var s = state.settings;
    $('#stage').value = s.stage || '';
    $('#school').value = s.school || '';
    $('#admin').value = s.admin || '';
    $('#dateBox').value = s.date || '';
    $('#startSeat').value = s.startSeat;
    $('#per').value = s.per;
    $('#firstRoom').value = s.firstRoom;
    $('#floor').value = s.floor || '';
    $('#namesBox').value = state.names.join('\n');
  }

  function setView(v) {
    state.view = v;
    document.querySelectorAll('.seg').forEach(function (b) { b.classList.toggle('on', b.dataset.view === v); });
    var labels = { committee: 'معاينة كشف اللجنة', roll: 'معاينة كشف المناداة', slips: 'معاينة البطاقات' };
    $('#previewLabel').textContent = labels[v] || 'معاينة';
    renderPreview();
  }

  function init() {
    load();
    if (!state.settings.date) state.settings.date = today();
    fillInputs();
    renderStats(); renderCommTable(); renderPreview();
    bindCommInputs();

    $('#pickBtn').addEventListener('click', function () { $('#fileInput').click(); });
    $('#fileInput').addEventListener('change', function (e) { importFile(e.target.files && e.target.files[0]); e.target.value = ''; });
    $('#namesBox').addEventListener('input', syncNames);
    ['#stage', '#school', '#admin', '#dateBox', '#startSeat', '#per', '#firstRoom', '#floor'].forEach(function (sel) {
      $(sel).addEventListener('input', syncSettings);
    });

    var dz = $('#dropzone');
    ['dragenter', 'dragover'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('over'); }); });
    dz.addEventListener('drop', function (e) {
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) importFile(f);
    });

    document.querySelectorAll('[data-print]').forEach(function (b) {
      b.addEventListener('click', function () { doPrint(b.dataset.print); });
    });
    $('#printOne').addEventListener('click', function () { doPrint(state.view); });
    document.querySelectorAll('.seg').forEach(function (b) {
      b.addEventListener('click', function () { setView(b.dataset.view); });
    });
    $('#zoomIn').addEventListener('click', function () { state.zoom = Math.min(1.3, (state.zoom || fitZoom()) + 0.1); applyZoom(); });
    $('#zoomOut').addEventListener('click', function () { state.zoom = Math.max(0.25, (state.zoom || fitZoom()) - 0.1); applyZoom(); });
    window.addEventListener('resize', function () { applyZoom(); });

    $('#resetBtn').addEventListener('click', function () {
      if (!confirm('تمسح الأسماء والإعدادات وتبدأي من جديد؟')) return;
      state.names = []; state.rooms = [];
      state.settings = { stage: '', school: '', admin: '', date: today(), startSeat: 1, per: 20, firstRoom: 1, floor: 'الأول' };
      save(); fillInputs(); renderStats(); renderCommTable(); renderPreview();
    });

    setView('committee');
  }

  document.addEventListener('DOMContentLoaded', init);
})();
