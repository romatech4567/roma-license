(function () {
  'use strict';

  var $ = function (s) { return document.querySelector(s); };
  var STORE = 'roma-committees-v1';

  var state = {
    names: [],
    settings: { stage: '', school: '', admin: '', date: '', startSeat: 1, per: 20, firstRoom: 1, floor: 'الأول' },
    rooms: [],
    view: 'committee',
    zoom: 0
  };

  /* ---------------- helpers ---------------- */
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function num(v, dflt) {
    var n = parseInt(v, 10);
    return isNaN(n) ? dflt : n;
  }
  function today() {
    var d = new Date();
    return ('0' + d.getDate()).slice(-2) + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + d.getFullYear();
  }

  /* ---------------- storage ---------------- */
  function save() {
    try {
      localStorage.setItem(STORE, JSON.stringify({
        names: state.names, settings: state.settings, rooms: state.rooms
      }));
    } catch (e) {}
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

  /* ---------------- names parsing ---------------- */
  var HEADER_RE = /^(الاسم|الاسم بالكامل|اسم الطالب|اسم التلميذ|أسماء الطلاب|اسماء الطلاب|الطلاب|الأسماء|الاسماء|اسم|name|student|student name|رقم|م|الرقم|رقم الجلوس|كود|كود الطالب|code|no\.?|#)$/i;

  function cleanCell(v) {
    return String(v == null ? '' : v).replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  }
  function isNumberish(s) {
    return /^[0-9\u0660-\u0669\u06f0-\u06f9\s.,\-\/\\]+$/.test(s);
  }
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
    rows.forEach(function (r) {
      var n = pickName(r);
      if (n) out.push(n);
    });
    return out;
  }

  /* ---------------- committees ---------------- */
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
        i: i,
        no: i + 1,
        from: from,
        to: to,
        count: to - from + 1,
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

  /* ---------------- rendering: panels ---------------- */
  function renderStats() {
    var n = state.names.length;
    var list = committees();
    var last = list.length ? list[list.length - 1].count : 0;
    var html = '';
    html += '<span class="stat">الطلاب: ' + n + '</span>';
    html += '<span class="stat">اللجان: ' + list.length + '</span>';
    if (list.length) html += '<span class="stat">آخر لجنة: ' + last + ' طالب</span>';
    if (list.length > 1) html += '<span class="stat">أرقام الجلوس: ' + list[0].from + ' - ' + list[list.length - 1].to + '</span>';
    $('#stats').innerHTML = html;

    $('#commPanel').hidden = n === 0;
    $('#outPanel').hidden = n === 0;
  }

  function renderCommTable() {
    var list = committees();
    var body = $('#commBody');
    if (!list.length) { body.innerHTML = ''; return; }
    body.innerHTML = list.map(function (c) {
      return '<tr>' +
        '<td><b>لجنة ' + c.no + '</b></td>' +
        '<td class="range">' + c.from + ' – ' + c.to + '</td>' +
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

  /* ---------------- page builders ---------------- */
  function headBlock(title, sub, c) {
    var s = state.settings;
    var right = '';
    if (s.school) right += '<div class="sch">' + esc(s.school) + '</div>';
    if (s.admin) right += '<div class="adm">' + esc(s.admin) + '</div>';
    if (!right) right = '<div class="sch">&nbsp;</div>';
    return '' +
      '<div class="sheet-head">' +
        '<div class="right">' + right + '</div>' +
        '<div class="center"><div class="sh-title">' + esc(title) + '</div><div class="sh-sub">' + esc(sub) + '</div></div>' +
        '<div class="left"><div><b>الفصل:</b> ' + esc(c.room) + '</div><div><b>الدور:</b> ' + esc(c.floor) + '</div></div>' +
      '</div>';
  }

  function metaRow(c, extra) {
    var s = state.settings;
    var parts = [];
    if (s.stage) parts.push('<span><b>المرحلة:</b> ' + esc(s.stage) + '</span>');
    parts.push('<span><b>عدد الطلاب:</b> ' + c.count + '</span>');
    parts.push('<span><b>أرقام الجلوس:</b> ' + c.from + ' – ' + c.to + '</span>');
    if (s.date) parts.push('<span><b>التاريخ:</b> ' + esc(s.date) + '</span>');
    if (extra) parts.push(extra);
    return '<div class="meta-row">' + parts.join('') + '</div>';
  }

  function tableStyle(count) {
    var rowh = Math.max(5.6, Math.min(10, 205 / Math.max(1, count)));
    var fs = rowh >= 8.4 ? 10.5 : rowh >= 7.2 ? 9.9 : 9.2;
    return '<table class="sheetTable" style="--rowh:' + rowh.toFixed(2) + 'mm;font-size:' + fs + 'pt">';
  }

  function committeePage(c) {
    var st = studentsOf(c);
    var rows = st.map(function (name, k) {
      return '<tr>' +
        '<td class="idx">' + (k + 1) + '</td>' +
        '<td class="seat">' + (c.from + k) + '</td>' +
        '<td class="name">' + esc(name) + '</td>' +
        '<td class="sign"></td>' +
      '</tr>';
    }).join('');
    return '<div class="page"><div class="pg-inner">' +
      headBlock('كشف لجنة', 'لجنة رقم ' + c.no, c) +
      metaRow(c) +
      tableStyle(c.count) +
        '<colgroup><col style="width:11mm"><col style="width:28mm"><col><col style="width:36mm"></colgroup>' +
        '<thead><tr><th>م</th><th>رقم الجلوس</th><th>اسم الطالب</th><th>التوقيع</th></tr></thead>' +
        '<tbody>' + rows + '</tbody>' +
      '</table>' +
      '<div class="sign-row"><span>رئيس اللجنة</span><span>ملاحظ اللجنة</span></div>' +
    '</div></div>';
  }

  function rollPage(c) {
    var st = studentsOf(c);
    var rows = st.map(function (name, k) {
      return '<tr>' +
        '<td class="idx">' + (k + 1) + '</td>' +
        '<td class="seat">' + (c.from + k) + '</td>' +
        '<td class="name">' + esc(name) + '</td>' +
        '<td class="mark"></td>' +
        '<td class="mark"></td>' +
        '<td class="notes"></td>' +
      '</tr>';
    }).join('');
    return '<div class="page"><div class="pg-inner">' +
      headBlock('كشف مناداة', 'لجنة رقم ' + c.no, c) +
      metaRow(c) +
      tableStyle(c.count) +
        '<colgroup><col style="width:11mm"><col style="width:28mm"><col><col style="width:20mm"><col style="width:20mm"><col style="width:32mm"></colgroup>' +
        '<thead><tr><th>م</th><th>رقم الجلوس</th><th>اسم الطالب</th><th>حاضر</th><th>غائب</th><th>ملاحظات</th></tr></thead>' +
        '<tbody>' + rows + '</tbody>' +
      '</table>' +
      '<div class="sign-row"><span>عدد الحاضرين: ........</span><span>عدد الغائبين: ........</span><span>توقيع الملاحظ</span></div>' +
    '</div></div>';
  }

  function slipCard(c, name, seat) {
    var s = state.settings;
    return '<div class="slip">' +
      '<div>' +
        (s.school ? '<div class="s-school">' + esc(s.school) + '</div>' : '') +
        (s.stage ? '<div class="s-stage">' + esc(s.stage) + '</div>' : '') +
        '<div class="s-comm">لجنة رقم ' + c.no + ' - فصل ' + esc(c.room) + '</div>' +
      '</div>' +
      '<div>' +
        '<div class="s-seatLabel">رقم الجلوس</div>' +
        '<div class="s-seat">' + seat + '</div>' +
      '</div>' +
      '<div class="s-name">' + esc(name) + '</div>' +
    '</div>';
  }

  function slipsPages(c) {
    var st = studentsOf(c);
    var pages = [];
    for (var i = 0; i < st.length; i += 6) {
      var chunk = st.slice(i, i + 6);
      var cards = chunk.map(function (name, k) { return slipCard(c, name, c.from + i + k); }).join('');
      pages.push('<div class="page"><div class="pg-inner"><div class="slipsGrid">' + cards + '</div></div></div>');
    }
    return pages;
  }

  function buildPages(mode) {
    var list = committees();
    var out = [];
    if (mode === 'committee' || mode === 'all') {
      list.forEach(function (c) { out.push(committeePage(c)); });
    }
    if (mode === 'roll' || mode === 'all') {
      list.forEach(function (c) { out.push(rollPage(c)); });
    }
    if (mode === 'slips' || mode === 'all') {
      list.forEach(function (c) { out = out.concat(slipsPages(c)); });
    }
    return out;
  }

  /* ---------------- preview ---------------- */
  function renderPreview() {
    var area = $('#previewArea');
    var wrap = $('#previewWrap');
    if (!state.names.length) { wrap.hidden = true; area.innerHTML = ''; return; }
    wrap.hidden = false;
    var pages = buildPages(state.view);
    // preview shows the first committee's page of the chosen kind, plus slips page
    area.innerHTML = pages.length ? pages[0] : '';
    if (state.view === 'all' || state.view === 'slips') {
      // show first slips page as well
      var sp = slipsPages(committees()[0] || { no: 1, room: '1', from: 1, count: 0 });
      if (sp.length && state.view === 'slips') area.innerHTML = sp[0];
    }
    if (state.zoom) area.style.zoom = state.zoom;
  }

  /* ---------------- print ---------------- */
  function doPrint(mode) {
    if (!state.names.length) {
      alert('استوردي أو اكتبي أسماء الطلاب الأول.');
      return;
    }
    var pages = buildPages(mode);
    $('#printArea').innerHTML = pages.join('');
    setTimeout(function () { window.print(); }, 60);
  }

  /* ---------------- file import ---------------- */
  function importFile(file) {
    if (!file) return;
    var name = (file.name || '').toLowerCase();
    if (!/\.(xlsx|xls|csv)$/.test(name)) {
      alert('الملف لازم يكون Excel (xlsx أو xls) أو CSV.');
      return;
    }
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        var rows = [];
        for (var i = 0; i < wb.SheetNames.length; i++) {
          var ws = wb.Sheets[wb.SheetNames[i]];
          var arr = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: false });
          var names = rowsToNames(arr);
          if (names.length) { rows = names; break; }
        }
        if (!rows.length) {
          alert('مفيش أسماء واضحة في الملف. اتأكدي إن الأسماء في عمود واحد.');
          return;
        }
        $('#namesBox').value = rows.join('\n');
        syncNames();
        $('#fileHint').textContent = 'تم قراءة ' + rows.length + ' اسم من: ' + file.name;
      } catch (err) {
        alert('مقدرتش أقرا الملف: ' + (err && err.message ? err.message : err));
      }
    };
    reader.readAsArrayBuffer(file);
  }

  /* ---------------- state sync ---------------- */
  function syncNames() {
    state.names = $('#namesBox').value.split(/\r?\n/)
      .map(function (s) { return s.replace(/\s+/g, ' ').trim(); })
      .filter(function (s) { return s.length > 0; });
    save();
    renderStats();
    renderCommTable();
    renderPreview();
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
    save();
    renderStats();
    renderCommTable();
    renderPreview();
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

  /* ---------------- wiring ---------------- */
  function init() {
    load();
    if (!state.settings.date) state.settings.date = today();
    fillInputs();
    renderStats();
    renderCommTable();
    renderPreview();
    bindCommInputs();

    $('#pickBtn').addEventListener('click', function () { $('#fileInput').click(); });
    $('#fileInput').addEventListener('change', function (e) {
      importFile(e.target.files && e.target.files[0]);
      e.target.value = '';
    });
    $('#namesBox').addEventListener('input', syncNames);

    ['#stage', '#school', '#admin', '#dateBox', '#startSeat', '#per', '#firstRoom', '#floor'].forEach(function (sel) {
      $(sel).addEventListener('input', syncSettings);
    });

    var dz = $('#dropzone');
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('over'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('over'); });
    });
    dz.addEventListener('drop', function (e) {
      var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) importFile(f);
    });

    document.querySelectorAll('[data-print]').forEach(function (b) {
      b.addEventListener('click', function () { doPrint(b.dataset.print); });
    });
    document.querySelectorAll('[data-view]').forEach(function (b) {
      b.addEventListener('click', function () {
        state.view = b.dataset.view;
        document.querySelectorAll('[data-view]').forEach(function (x) { x.classList.toggle('on', x === b); });
        renderPreview();
        $('#previewWrap').scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
    });
    $('#zoomIn').addEventListener('click', function () { setZoom(1); });
    $('#zoomOut').addEventListener('click', function () { setZoom(-1); });

    $('#resetBtn').addEventListener('click', function () {
      if (!confirm('تمسح الأسماء والإعدادات وتبدأي من جديد؟')) return;
      state.names = []; state.rooms = [];
      state.settings = { stage: '', school: '', admin: '', date: today(), startSeat: 1, per: 20, firstRoom: 1, floor: 'الأول' };
      save(); fillInputs(); renderStats(); renderCommTable(); renderPreview();
    });

    document.querySelector('[data-view="committee"]').classList.add('on');
  }

  function setZoom(dir) {
    var z = state.zoom || parseFloat(getComputedStyle($('#previewArea')).zoom) || 1;
    z = Math.min(1.3, Math.max(0.3, +(z + dir * 0.1).toFixed(2)));
    state.zoom = z;
    $('#previewArea').style.zoom = z;
    $('#zoomLabel').textContent = Math.round(z * 100) + '%';
  }

  document.addEventListener('DOMContentLoaded', init);
})();
