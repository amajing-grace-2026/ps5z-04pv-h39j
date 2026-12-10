/* app.js - tampilan Laporan Visit Harian. Data disimpan di localStorage browser. */
(function () {
  'use strict';
  var K_VISITS = 'vh_visits_v1', K_MASTER = 'vh_master_v1', K_DRAFT = 'vh_draft_v1';
  var $ = function (id) { return document.getElementById(id); };
  var B = VH.BRANDS;

  function load(k, d) { try { var v = JSON.parse(localStorage.getItem(k)); return v == null ? d : v; } catch (e) { return d; } }
  function store(k, v) { localStorage.setItem(k, JSON.stringify(v)); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function toast(msg) { var t = $('toast'); t.textContent = msg; t.classList.add('on'); clearTimeout(t._h); t._h = setTimeout(function () { t.classList.remove('on'); }, 2600); }

  var master = load(K_MASTER, null);
  function stores() { return master ? master.stores : window.VH_STORES; }
  function srcName() { return master ? master.source : window.VH_SOURCE; }
  var visits = load(K_VISITS, []);
  function live() { return visits.filter(function (v) { return !v.deleted; }); }
  var cur = VH.emptyVisit(), editingId = null, picked = null;

  /* ---------- tab ---------- */
  $('tabs').addEventListener('click', function (e) {
    var b = e.target.closest('button[data-tab]'); if (!b) return;
    showTab(b.dataset.tab);
  });
  function showTab(name) {
    document.querySelectorAll('#tabs button').forEach(function (x) { x.classList.toggle('on', x.dataset.tab === name); });
    document.querySelectorAll('.tab').forEach(function (x) { x.classList.toggle('on', x.id === 'tab-' + name); });
    if (name === 'simpan') { renderList(); sync(); }
    if (name === 'set' || name === 'upload') renderSet();
  }

  /* ---------- form qty ---------- */
  function buildQty(id) {
    $(id).innerHTML = B.map(function (b, i) {
      return '<label>' + b + '<input type="number" inputmode="numeric" min="0" data-g="' + id + '" data-i="' + i + '"><span class="sh" id="' + id + 'S' + i + '">0%</span></label>';
    }).join('');
  }
  buildQty('disp'); buildQty('sell');
  function qtyInputs(id) { return Array.prototype.slice.call(document.querySelectorAll('#' + id + ' input')); }
  function readQty(id) { return qtyInputs(id).map(function (x) { return x.value === '' ? '' : Number(x.value); }); }
  function updShare(id) {
    var s = VH.shares(readQty(id));
    s.forEach(function (v, i) { $(id + 'S' + i).textContent = Math.round(v * 100) + '%'; });
  }
  document.querySelectorAll('.qgrid').forEach(function (g) {
    g.addEventListener('input', function (e) { e.target.classList.remove('fromx'); updShare(g.id); saveDraft(); });
  });

  /* ---------- SKU & frontliner ---------- */
  $('skuT').querySelector('tbody').innerHTML = VH.SKU_BRANDS.map(function (b, i) {
    return '<tr><td><b>' + b + '</b></td>' + ['sku', 'cpu', 'ram', 'hdd', 'price'].map(function (f) {
      return '<td><input data-sku="' + i + '" data-f="' + f + '"' + (f === 'price' ? ' inputmode="numeric"' : '') + '></td>';
    }).join('') + '</tr>';
  }).join('');
  function renderFl(list) {
    $('flT').querySelector('tbody').innerHTML = list.map(function (f, i) {
      var who = flById(f.id);
      return '<tr><td><input data-fl="' + i + '" data-f="id" value="' + esc(f.id) + '" placeholder="ID2502A0102">' +
        (who ? '<small class="muted">' + esc(who.name) + (who.code === (picked && picked[0]) ? '' : ' · ' + esc(who.store)) + '</small>' : '') + '</td>' +
        '<td><select data-fl="' + i + '" data-f="uni"><option value=""></option><option' + (f.uni === 'Y' ? ' selected' : '') + '>Y</option><option' + (f.uni === 'N' ? ' selected' : '') + '>N</option></select></td>' +
        '<td><input data-fl="' + i + '" data-f="upl" type="number" min="0" inputmode="numeric" value="' + esc(f.upl) + '"></td>' +
        '<td><button class="sm danger" data-delfl="' + i + '">Hapus</button></td></tr>';
    }).join('');
    $('addFl').disabled = list.length >= VH.FL_SLOTS;
  }
  /* ---- data frontliner: List_ID.xlsx + data iChannel (tab Upload data), disimpan di perangkat ini saja ---- */
  var K_FL = 'vh_fl_v1', flData = null; localStorage.removeItem(K_FL);   // List_ID tidak dipakai lagi (diganti data iChannel)
  var K_DS = 'vh_ds_v1', dsData = load(K_DS, null);
  var K_IC = 'vh_ic_v1', icData = load(K_IC, null);
  function storeName(code) { var s = stores().find(function (x) { return x[0] === code; }); return s ? s[1] : ''; }
  function flPeople() {   // gabungan List_ID + frontliner yang muncul di data iChannel
    var l = flData ? flData.list.slice() : [], have = {};
    l.forEach(function (x) { have[x.id] = 1; });
    if (icData) {
      var codeOf = {};
      icData.rows.forEach(function (r) { codeOf[r[2]] = r[1]; });
      Object.keys(codeOf).forEach(function (id) { if (!have[id]) l.push({ id: id, name: icData.names[id] || '', code: codeOf[id], store: storeName(codeOf[id]) }); });
    }
    return l;
  }
  function flById(id) { if (!id) return null; var l = flPeople(); for (var i = 0; i < l.length; i++) if (l[i].id === id) return l[i]; return null; }
  function icWeek() { var r = VH.icRange(icData, $('date').value || VH.todayStr(), 'lastweek'); return [r.from, r.to, r.fallback]; }
  var skuPer = '', flPer = '';   // periode data iChannel yang dipakai (ditulis juga di Excel)
  function perText(a, b) { return VH.fmtDate(a) + ' s/d ' + VH.fmtDate(b); }
  function icNote(fallback, a, b, what) {
    return fallback ? ' ⚠ Data ' + what + ' belum ada di report iChannel (terakhir ' + VH.fmtDate(icData.to) + '), jadi yang ditampilkan data per ' + perText(a, b) + '. Upload report terbaru di tab Upload data untuk data terkini.' : '';
  }
  function flCount(id) {
    if (icData) { var w = icWeek(), n = 0; icData.rows.forEach(function (r) { if (r[2] === id && r[0] >= w[0] && r[0] <= w[1]) n++; }); return n; }
    var m = VH.flMonth(flData, $('date').value); return flData && m && flData.uploads[m] ? (flData.uploads[m][id] || 0) : 0;
  }
  function flMonthLabel() { var m = VH.flMonth(flData, $('date').value); if (!m || m === '?') return ''; var p = m.split('-'); return ['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des'][+p[1] - 1] + ' ' + p[0]; }
  function flAuto(code) {
    if (icData) {
      var w = icWeek(), f = VH.icFl(icData, code, w[0], w[1]), ids = f.ids.slice();
      if (flData) flData.list.forEach(function (x) { if (x.code === code && ids.indexOf(x.id) < 0) ids.push(x.id); });
      ids.sort(function (a, b) { return (f.count[b] || 0) - (f.count[a] || 0); });
      ids = ids.slice(0, VH.FL_SLOTS);
      renderFl(ids.map(function (id) { return { id: id, uni: '', upl: f.count[id] || 0 }; }));
      flPer = ids.length ? perText(w[0], w[1]) : '';
      $('flNote').textContent = (ids.length ? ids.length + ' frontliner (data iChannel' + (flData ? ' + List_ID' : '') + ') · upload ' + (w[2] ? '' : 'minggu lalu ') + 'per ' + perText(w[0], w[1]) + ' · University isi manual.'
        : 'Tidak ada frontliner toko ini di data iChannel' + (flData ? ' / List_ID' : '') + '. Cari di bawah kalau ada.') + icNote(w[2], w[0], w[1], 'minggu lalu');
      return;
    }
    if (!flData) { $('flNote').textContent = 'Upload report iChannel di tab Upload data supaya frontliner toko terisi otomatis.'; return; }
    var l = flData.list.filter(function (x) { return x.code === code; }).slice(0, VH.FL_SLOTS);
    renderFl(l.map(function (x) { return { id: x.id, uni: '', upl: flCount(x.id) }; }));
    $('flNote').textContent = l.length ? l.length + ' frontliner dari List_ID · upload bulan ' + flMonthLabel() + ' · University isi manual. (Upload report iChannel untuk angka minggu lalu.)'
      : 'Tidak ada frontliner toko ini di List_ID. Cari di bawah kalau ada (mis. nama toko ditulis beda).';
  }
  var flQ = $('flSearch'), flS = $('flSugg'), flRes = [];
  flQ.addEventListener('input', function () {
    var w = VH.norm(flQ.value).split(' ').filter(Boolean), people = flPeople();
    if (!people.length || !w.length) { flS.classList.add('hide'); if (!people.length && w.length) toast('Upload data iChannel atau List_ID di tab Upload data dulu.'); return; }
    flRes = people.filter(function (x) { var h = VH.norm(x.id + ' ' + x.name + ' ' + x.store); return w.every(function (k) { return h.indexOf(k) >= 0; }); }).slice(0, 8);
    flS.innerHTML = flRes.length ? flRes.map(function (x, i) { return '<button type="button" data-k="' + i + '">' + esc(x.id + ' – ' + x.name) + '<small>' + esc(x.store) + ' · upload ' + flCount(x.id) + '</small></button>'; }).join('') : '<div class="none">Tidak ketemu.</div>';
    flS.classList.remove('hide');
  });
  flS.addEventListener('mousedown', function (e) { e.preventDefault(); });
  flS.addEventListener('click', function (e) {
    var b = e.target.closest('[data-k]'); if (!b) return;
    var x = flRes[Number(b.dataset.k)], l = readFl().filter(function (f) { return f.id || f.uni || f.upl; });
    if (l.some(function (f) { return f.id === x.id; })) { toast('Frontliner ini sudah ada.'); return; }
    if (l.length >= VH.FL_SLOTS) { toast('Maksimal ' + VH.FL_SLOTS + ' frontliner.'); return; }
    l.push({ id: x.id, uni: '', upl: flCount(x.id) }); renderFl(l); flQ.value = ''; flS.classList.add('hide'); saveDraft();
  });
  document.addEventListener('click', function (e) { if (!e.target.closest('#flSearchBox')) flS.classList.add('hide'); });
  function readFl() {
    var out = [];
    document.querySelectorAll('#flT tbody tr').forEach(function (tr) {
      var o = {}; tr.querySelectorAll('[data-f]').forEach(function (x) { o[x.dataset.f] = x.value.trim(); });
      out.push(o);
    });
    return out;
  }
  $('addFl').onclick = function () { var l = readFl(); if (l.length < VH.FL_SLOTS) { l.push({ id: '', uni: '', upl: '' }); renderFl(l); } };
  $('flT').addEventListener('click', function (e) {
    var b = e.target.closest('[data-delfl]'); if (!b) return;
    var l = readFl(); l.splice(Number(b.dataset.delfl), 1); renderFl(l); saveDraft();
  });

  /* ---------- pilih toko ---------- */
  var sugg = $('sugg'), q = $('storeQ'), active = -1, results = [];
  function showSugg() {
    results = VH.search(stores(), q.value, 8); active = -1;
    if (!q.value.trim()) { sugg.classList.add('hide'); return; }
    sugg.innerHTML = results.length ? results.map(function (s, i) {
      return '<button type="button" data-i="' + i + '">' + esc(s[1]) + '<small>' + esc(s[0]) + ' · Grade ' + esc(s[2] || '-') + '</small></button>';
    }).join('') : '<div class="none">Toko tidak ketemu. Coba kata lain (mis. nama jalan / kota).</div>';
    sugg.classList.remove('hide');
  }
  q.addEventListener('input', function () { if (picked && q.value !== picked[1]) setStore(null, true); showSugg(); });
  q.addEventListener('focus', function () { if (!picked && q.value.trim()) showSugg(); });
  q.addEventListener('keydown', function (e) {
    var bs = sugg.querySelectorAll('button');
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault(); if (!bs.length) return;
      active = (active + (e.key === 'ArrowDown' ? 1 : -1) + bs.length) % bs.length;
      bs.forEach(function (b, i) { b.classList.toggle('act', i === active); });
      bs[active].scrollIntoView({ block: 'nearest' });
    } else if (e.key === 'Enter') {
      e.preventDefault(); var r = results[active >= 0 ? active : 0]; if (r) pick(r);
    } else if (e.key === 'Escape') sugg.classList.add('hide');
  });
  sugg.addEventListener('mousedown', function (e) { e.preventDefault(); });   // jangan hilangkan fokus sebelum klik
  sugg.addEventListener('click', function (e) { var b = e.target.closest('button[data-i]'); if (b) pick(results[Number(b.dataset.i)]); });
  document.addEventListener('click', function (e) { if (!e.target.closest('.ac')) sugg.classList.add('hide'); });

  function pick(s) {
    sugg.classList.add('hide'); q.value = s[1]; setStore(s, false);
    // isi Display & Sellout dari Excel
    fillQty('disp', s[3]); fillQty('sell', s[4]);
    $('dispNote').textContent = s[3] ? 'dari Excel – bisa diubah' : 'tidak ada di Excel – isi manual';
    $('sellNote').textContent = s[4] ? 'dari Excel – bisa diubah' : 'tidak ada di Excel – isi manual';
    flAuto(s[0]);
    saveDraft();
  }
  function fillQty(id, arr) {
    qtyInputs(id).forEach(function (x, i) { x.value = arr ? arr[i] : ''; x.classList.toggle('fromx', !!arr); });
    updShare(id);
  }
  function setStore(s, keepText) {
    picked = s;
    $('code').textContent = s ? s[0] || '-' : '-';
    $('grade').textContent = s ? s[2] || '-' : '-';
    $('srcNote').textContent = s ? '' : (keepText && q.value.trim() ? 'pilih toko dari daftar' : '');
    if (!s) { $('dispNote').textContent = ''; $('sellNote').textContent = ''; }
  }

  /* ---------- baca / isi form ---------- */
  function readForm() {
    var v = VH.emptyVisit();
    v.id = editingId || ''; v.date = $('date').value || VH.todayStr();
    v.code = picked ? picked[0] : ''; v.name = picked ? picked[1] : q.value.trim(); v.grade = picked ? picked[2] : '';
    v.disp = readQty('disp'); v.sell = readQty('sell');
    document.querySelectorAll('[data-sku]').forEach(function (x) { v.sku[Number(x.dataset.sku)][x.dataset.f] = x.value.trim(); });
    v.fl = readFl().filter(function (f) { return f.id || f.uni || f.upl; });
    v.skuPer = v.sku.some(function (s) { return s.sku; }) ? skuPer : ''; v.flPer = v.fl.length ? flPer : '';
    ['act', 'support', 'feedback', 'comp', 'photo'].forEach(function (k) { v[k] = $(k).value.replace(/\s+$/, ''); });
    return v;
  }
  function fillForm(v) {
    $('date').value = v.date || VH.todayStr();
    q.value = v.name || '';
    var s = v.code ? stores().find(function (x) { return x[0] === v.code; }) : null;
    setStore(v.name ? (s ? [v.code, v.name, v.grade, s[3], s[4]] : [v.code, v.name, v.grade, null, null]) : null, false);
    qtyInputs('disp').forEach(function (x, i) { x.value = v.disp[i] === '' || v.disp[i] == null ? '' : v.disp[i]; x.classList.remove('fromx'); });
    qtyInputs('sell').forEach(function (x, i) { x.value = v.sell[i] === '' || v.sell[i] == null ? '' : v.sell[i]; x.classList.remove('fromx'); });
    updShare('disp'); updShare('sell');
    $('dispNote').textContent = ''; $('sellNote').textContent = '';
    document.querySelectorAll('[data-sku]').forEach(function (x) { x.value = (v.sku[Number(x.dataset.sku)] || {})[x.dataset.f] || ''; });
    renderFl(v.fl || []); skuPer = v.skuPer || ''; flPer = v.flPer || '';
    ['act', 'support', 'feedback', 'comp', 'photo'].forEach(function (k) { $(k).value = v[k] || ''; });
  }

  var draftT;
  function saveDraft() { clearTimeout(draftT); draftT = setTimeout(function () { var v = readForm(); v.editingId = editingId; v.draftDay = VH.todayStr(); store(K_DRAFT, v); }, 300); }
  document.querySelector('#tab-isi').addEventListener('input', function (e) { if (e.target !== q) saveDraft(); });
  $('date').addEventListener('change', function () {   // angka upload FL ikut tanggal visit
    if (icData) { var l = readFl(); if (l.some(function (f) { return f.id; })) { l.forEach(function (f) { if (f.id) f.upl = flCount(f.id); }); renderFl(l);
      var w = icWeek(); flPer = perText(w[0], w[1]); $('flNote').textContent = 'Upload ' + (w[2] ? '' : 'minggu lalu ') + 'per ' + flPer + ' (dihitung ulang untuk tanggal visit baru).' + icNote(w[2], w[0], w[1], 'minggu lalu'); } }
    saveDraft();
  });

  function resetForm(keepDate) {
    var d = $('date').value;
    editingId = null; $('editBanner').classList.add('hide');
    fillForm(VH.emptyVisit());
    if (keepDate && d) $('date').value = d;
    localStorage.removeItem(K_DRAFT);
  }

  /* ---------- simpan ---------- */
  $('saveBtn').onclick = function () {
    var v = readForm();
    if (!picked) { q.focus(); toast('Pilih nama toko dari daftar dulu.'); if (q.value.trim()) showSugg(); return; }
    if (!v.date) { toast('Isi tanggal.'); return; }
    v.savedAt = new Date().toISOString(); v.upd = Date.now(); v.dirty = true;
    if (editingId) {
      var i = visits.findIndex(function (x) { return x.id === editingId; });
      if (i >= 0) { v.upd = Math.max(v.upd, stamp(visits[i]) + 1); visits[i] = v; } else visits.push(v);
    } else {
      var dup = live().find(function (x) { return x.date === v.date && x.code === v.code && x.name === v.name; });
      if (dup && !confirm('Toko ini sudah ada laporannya di tanggal ' + VH.fmtDate(v.date) + '. Timpa laporan lama?')) return;
      if (dup) { v.id = dup.id; v.upd = Math.max(v.upd, stamp(dup) + 1); visits[visits.indexOf(dup)] = v; }
      else { v.id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6); visits.push(v); }
    }
    store(K_VISITS, visits); updCount(); sync();
    toast('Tersimpan: ' + VH.shortName(v.name) + ' (' + VH.fmtDate(v.date) + ')');
    resetForm(true);
    window.scrollTo(0, 0);
  };
  $('resetBtn').onclick = function () { if (confirm('Kosongkan form?')) resetForm(true); };
  $('cancelEdit').onclick = function () { resetForm(true); };
  $('lastAct').onclick = function () {
    var last = live().sort(function (a, b) { return (b.savedAt || '').localeCompare(a.savedAt || ''); })
      .find(function (x) { return x.act && x.id !== editingId; });
    if (!last) { toast('Belum ada laporan tersimpan.'); return; }
    if ($('act').value.trim() && !confirm('Ganti isi Activities dengan teks dari ' + VH.shortName(last.name) + '?')) return;
    $('act').value = last.act; saveDraft();
  };

  /* ---------- SKU Best Sellout dari Data Upload ----------
   * Asus: data iChannel (kalau belum ada, dari Daily Sellout). Lenovo/Acer/HP/MSI: Daily Sellout. */
  var skuBest = null;
  function skuFill(i, g) {
    var vals = g ? { sku: g.sku, cpu: g.cpu, ram: g.ram, hdd: g.hdd } : { sku: '', cpu: '', ram: '', hdd: '' };
    Object.keys(vals).forEach(function (f) { var x = document.querySelector('[data-sku="' + i + '"][data-f="' + f + '"]'); if (x) x.value = vals[f] || ''; });
  }
  $('fromIc').onclick = function () {
    var panel = $('soPanel');
    if (!picked) { toast('Pilih nama toko dulu.'); q.focus(); return; }
    if (!icData && !dsData) { panel.innerHTML = '<p class="muted">Belum ada data. Upload report iChannel dan/atau Daily Sellout di tab <b>Upload data</b> dulu.</p>'; return; }
    var mode = $('soRange').value, day = $('date').value || VH.todayStr(), what = mode === 'month' ? 'bulan ini' : mode === '7' ? '7 hari terakhir' : 'minggu lalu';
    var lines = [], pers = [], best = VH.SKU_BRANDS.map(function () { return []; });
    if (dsData) {
      var dr = VH.icRange(dsData, day, mode), dp = perText(dr.from, dr.to), db = VH.dsBest(dsData, picked[0], dr.from, dr.to);
      var anyDs = dsData.rows.some(function (r) { return r[1] === picked[0]; });
      db.byBrand.forEach(function (l, i) { if (i > 0 || !icData) best[i] = l; });
      lines.push('Daily Sellout (' + (icData ? 'Lenovo, Acer, HP, MSI' : 'semua merek') + '): ' + (anyDs ? best.reduce(function (s, l, i) { return s + ((i > 0 || !icData) ? l.reduce(function (a, g) { return a + g.qty; }, 0) : 0); }, 0) + ' unit, data per ' + dp + '.' : 'toko ini tidak ada di Daily Sellout.') +
        (anyDs ? (dr.fallback ? ' ⚠ Data ' + what + ' belum ada (terakhir ' + VH.fmtDate(dsData.to) + '), jadi pakai data per ' + dp + '.' : '') : ''));
      if (anyDs) pers.push((icData ? 'kompetitor: Daily Sellout ' : 'Daily Sellout ') + dp);
    } else lines.push('Daily Sellout belum di-upload — Lenovo, Acer, HP, MSI isi manual.');
    if (icData) {
      var ir = VH.icRange(icData, day, mode), ip = perText(ir.from, ir.to), res = VH.icBestAsus(icData, picked[0], ir.from, ir.to);
      var anyIc = icData.rows.some(function (r) { return r[1] === picked[0]; });
      best[0] = res.list;
      lines.unshift('iChannel (Asus): ' + (anyIc ? res.units + ' unit, data per ' + ip + '.' : 'toko ini tidak ada di data iChannel.') + (anyIc ? icNote(ir.fallback, ir.from, ir.to, what) : ''));
      if (anyIc) pers.unshift('Asus: iChannel ' + ip);
    }
    skuBest = best;
    panel.innerHTML = lines.map(function (t) { return '<p class="muted">' + esc(t) + '</p>'; }).join('') +
      '<div class="sogrid">' + VH.SKU_BRANDS.map(function (b, i) {
        var l = best[i];
        return '<label>' + b + '<select data-so="' + i + '">' + l.slice(0, 15).map(function (g, k) {
          return '<option value="' + k + '">' + esc(g.sku) + ' — ' + g.qty + ' unit</option>';
        }).join('') + '<option value="">' + (l.length ? '(kosongkan)' : '(tidak ada data)') + '</option></select></label>';
      }).join('') + '</div><p class="muted">Price isi manual.</p>';
    VH.SKU_BRANDS.forEach(function (b, i) { if (best[i].length) skuFill(i, best[i][0]); });
    skuPer = pers.join('; ');
    saveDraft(); toast(best.some(function (l) { return l.length; }) ? 'SKU Best Sellout diisi dari Data Upload.' : 'Tidak ada data SKU untuk toko ini di periode itu.');
  };
  $('soPanel').addEventListener('change', function (e) {
    var s = e.target.closest('[data-so]'); if (!s || !skuBest) return;
    var i = Number(s.dataset.so); skuFill(i, s.value === '' ? null : skuBest[i][Number(s.value)]); saveDraft();
  });

  /* ---------- ambil dari Amajing Notulen ----------
   * Kedua aplikasi di-host di domain GitHub Pages yang sama, jadi database Notulen
   * (IndexedDB "amajing-notulen", tabel "rec") bisa dibaca langsung di browser yang sama. */
  var notDlg = $('notDlg'), notRecs = [];
  $('notOpen').href = /github\.io$/.test(location.hostname) ? '/hogh-eba8-xowp/' : '../notulen/';
  function notulenRecs() {
    return new Promise(function (res) {
      var r;
      try { r = indexedDB.open('amajing-notulen'); } catch (e) { res([]); return; }
      r.onupgradeneeded = function () { r.transaction.abort(); };   // belum ada → jangan buat database baru
      r.onerror = function () { res([]); };
      r.onsuccess = function () {
        var d = r.result;
        if (!d.objectStoreNames.contains('rec')) { d.close(); res([]); return; }
        var q = d.transaction('rec', 'readonly').objectStore('rec').getAll();
        q.onsuccess = function () { d.close(); res(q.result || []); };
        q.onerror = function () { d.close(); res([]); };
      };
    });
  }
  function recDay(rec) { var m = rec.meta || {}; return m.date || (rec.created ? VH.todayStr(new Date(rec.created)) : ''); }
  $('fromNotulen').onclick = function () {
    $('notStep1').classList.remove('hide'); $('notStep2').classList.add('hide');
    $('notList').innerHTML = '<p class="muted small">Membaca rekaman…</p>';
    notDlg.showModal();
    notulenRecs().then(function (list) {
      var day = $('date').value;
      notRecs = list.filter(function (x) { return x.sum; })
        .sort(function (a, b) { return ((recDay(b) === day) - (recDay(a) === day)) || (b.created || 0) - (a.created || 0); }).slice(0, 15);
      var waiting = list.length - list.filter(function (x) { return x.sum; }).length;
      $('notList').innerHTML = notRecs.length ? notRecs.map(function (x, i) {
        return '<button type="button" class="notrec" data-n="' + i + '"><b>' + esc(x.title || (x.sum && x.sum.judul) || 'Rekaman') + '</b>' +
          (recDay(x) === day ? ' <span class="tag">tanggal ini</span>' : '') +
          '<small>' + esc(x.created ? new Date(x.created).toLocaleString('id-ID', { dateStyle: 'medium', timeStyle: 'short' }) : recDay(x)) + '</small></button>';
      }).join('') + (waiting ? '<p class="muted small">' + waiting + ' rekaman lain belum punya ringkasan (proses dulu di Notulen).</p>' : '')
        : '<p class="muted small">Belum ada rekaman yang sudah diringkas di browser ini. ' +
          'Rekam & proses dulu di Amajing Notulen (di HP/browser yang sama), atau pilih file data.json di bawah.</p>';
    });
  };
  $('notList').addEventListener('click', function (e) { var b = e.target.closest('[data-n]'); if (b) notPreview(notRecs[Number(b.dataset.n)]); });
  $('notFile').addEventListener('change', function () {
    var f = this.files[0]; this.value = ''; if (!f) return;
    f.text().then(function (t) {
      var j = JSON.parse(t); if (!j.sum) throw new Error('no sum');
      notPreview(j);
    }).catch(function () { alert('File ini bukan data.json Amajing Notulen yang sudah punya ringkasan.'); });
  });
  function notPreview(rec) {
    $('notTitle').textContent = 'Dari: ' + (rec.title || (rec.sum && rec.sum.judul) || 'rekaman') + ' · ' + recDay(rec);
    $('notText').value = VH.notulenToActivities(rec.sum);
    $('notStep1').classList.add('hide'); $('notStep2').classList.remove('hide');
  }
  function notInsert(append) {
    var t = $('notText').value.replace(/\s+$/, ''); if (!t) return;
    var cur = $('act').value.replace(/\s+$/, '');
    $('act').value = append && cur ? cur + '\n' + t : t;
    notDlg.close(); saveDraft(); toast('Activities diisi dari Notulen.');
  }
  $('notReplace').onclick = function () { notInsert(false); };
  $('notAppend').onclick = function () { notInsert(true); };
  $('notBack').onclick = function () { $('notStep2').classList.add('hide'); $('notStep1').classList.remove('hide'); };
  $('notClose').onclick = function () { notDlg.close(); };

  /* ---------- daftar tersimpan ---------- */
  function updCount() { $('cnt').textContent = live().filter(function (v) { return v.date === VH.todayStr(); }).length; }
  function dayVisits(d) { return live().filter(function (v) { return v.date === d; }).sort(function (a, b) { return (a.savedAt || '').localeCompare(b.savedAt || ''); }); }
  $('listDate').addEventListener('change', renderList);
  function renderList() {
    if (!$('listDate').value) $('listDate').value = VH.todayStr();
    var d = $('listDate').value, list = dayVisits(d);
    var dates = {}; live().forEach(function (v) { dates[v.date] = (dates[v.date] || 0) + 1; });
    var other = Object.keys(dates).filter(function (x) { return x !== d; }).sort().reverse().slice(0, 6);
    $('listInfo').textContent = list.length + ' toko' + (other.length ? ' · tanggal lain: ' + other.map(function (x) { return VH.fmtDate(x) + ' (' + dates[x] + ')'; }).join(', ') : '');
    $('dlBtn').disabled = !list.length;
    $('list').innerHTML = list.length ? list.map(function (v, n) {
      var td = v.disp.reduce(function (a, b) { return a + (Number(b) || 0); }, 0), ts = v.sell.reduce(function (a, b) { return a + (Number(b) || 0); }, 0);
      return '<div class="report visit"><div class="head"><div><b>' + (n + 1) + '. ' + esc(v.name) + '</b><div class="small muted">' + esc(v.code) + ' · Grade ' + esc(v.grade || '-') +
        ' · Display ' + td + ' (Asus ' + (Number(v.disp[0]) || 0) + ') · Sellout ' + ts + ' (Asus ' + (Number(v.sell[0]) || 0) + ')</div></div>' +
        '<div class="acts"><button class="sm" data-edit="' + v.id + '">Edit</button> <button class="sm danger" data-del="' + v.id + '">Hapus</button></div></div>' +
        (v.act ? '<div class="mini">' + esc(v.act.length > 220 ? v.act.slice(0, 220) + '…' : v.act) + '</div>' : '') + '</div>';
    }).join('') : '<p class="muted">Belum ada laporan di tanggal ini.</p>';
  }
  $('list').addEventListener('click', function (e) {
    var ed = e.target.closest('[data-edit]'), de = e.target.closest('[data-del]');
    if (ed) {
      var v = live().find(function (x) { return x.id === ed.dataset.edit; }); if (!v) return;
      editingId = v.id; fillForm(v); $('editBanner').classList.remove('hide'); showTab('isi'); window.scrollTo(0, 0);
    } else if (de) {
      var w = live().find(function (x) { return x.id === de.dataset.del; });
      if (w && confirm('Hapus laporan ' + w.name + ' (' + VH.fmtDate(w.date) + ')?')) {
        w.deleted = true; w.upd = Math.max(Date.now(), stamp(w) + 1); w.dirty = true; store(K_VISITS, visits); updCount(); renderList(); sync();
      }
    }
  });
  $('dlBtn').onclick = function () {
    var d = $('listDate').value, list = dayVisits(d); if (!list.length) return;
    var blob = XLSXW.build(VH.workbook(list, $('mode').value));
    download(blob, 'Laporan Visit ' + d + '.xlsx');
  };
  function download(blob, name) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }

  /* ---------- pengaturan ---------- */
  function renderSet() {
    renderSync();
    var s = stores(), d = s.filter(function (x) { return x[3]; }).length, so = s.filter(function (x) { return x[4]; }).length;
    $('srcInfo').textContent = 'Sumber: ' + srcName() + (master ? ' (diunggah ' + new Date(master.at).toLocaleString('id-ID') + ')' : ' (bawaan)') +
      ' · ' + s.length + ' toko · ' + d + ' punya Display · ' + so + ' punya Sellout.';
    $('resetMaster').classList.toggle('hide', !master);
    if (dsData) {
      var dSt = {}, dU = 0; dsData.rows.forEach(function (r) { dSt[r[1]] = 1; dU += r[7]; });
      $('dsInfo').textContent = 'Sumber: ' + dsData.source + ' (diunggah ' + new Date(dsData.at).toLocaleString('id-ID') + ') · sellout ' + VH.fmtDate(dsData.from) + ' s/d ' + VH.fmtDate(dsData.to) +
        ' · ' + dU + ' unit di ' + Object.keys(dSt).length + ' toko.';
    } else $('dsInfo').textContent = 'Belum ada data Daily Sellout.';
    $('dsClear').classList.toggle('hide', !dsData);
    if (icData) {
      var nSt = {}; icData.rows.forEach(function (r) { nSt[r[1]] = 1; });
      $('icInfo').textContent = 'Sumber: ' + icData.source + ' (diunggah ' + new Date(icData.at).toLocaleString('id-ID') + ') · upload ' + VH.fmtDate(icData.from) + ' s/d ' + VH.fmtDate(icData.to) +
        ' · ' + icData.rows.length + ' serial di ' + Object.keys(nSt).length + ' toko kamu, ' + Object.keys(icData.names).length + ' frontliner.';
    } else $('icInfo').textContent = 'Belum ada data iChannel.';
    $('icClear').classList.toggle('hide', !icData);
  }
  $('icFile').addEventListener('change', function () {
    var f = this.files[0]; this.value = ''; if (!f) return;
    $('icInfo').textContent = 'Membaca ' + f.name + '… (file besar bisa beberapa detik)';
    f.arrayBuffer().then(function (buf) { return XLSXR.table(buf, VH.IC_COLS); }).then(function (t) {
      var d = VH.parseIChannel(t.rows, stores(), flData);
      if (!d.rows.length) throw new Error(t.rows.length + ' baris dibaca dari sheet "' + t.sheet + '", tapi tidak ada yang cocok dengan kode toko kamu.');
      icData = { source: f.name, at: Date.now(), rows: d.rows, names: d.names, from: d.from, to: d.to };
      store(K_IC, icData); renderSet();
      toast(d.rows.length + ' serial dari ' + Object.keys(d.names).length + ' frontliner dimuat.');
      if (picked && !readFl().some(function (x) { return x.id || x.upl; })) flAuto(picked[0]);
    }).catch(function (e) { renderSet(); alert('Gagal membaca file: ' + e.message); });
  });
  $('icClear').onclick = function () { if (confirm('Hapus data iChannel dari perangkat ini?')) { icData = null; localStorage.removeItem(K_IC); renderSet(); } };
  $('dsFile').addEventListener('change', function () {
    var fs = Array.prototype.slice.call(this.files); this.value = ''; if (!fs.length) return;
    $('dsInfo').textContent = 'Membaca ' + fs.length + ' file…';
    fs.reduce(function (p, f) {
      return p.then(function (acc) {
        return f.arrayBuffer().then(function (buf) { return XLSXR.table(buf, VH.DS_COLS); }).then(function (t) {
          var d = VH.parseDaily(t.rows, stores());
          if (!d.rows.length) throw new Error(f.name + ': tidak ada baris yang cocok dengan kode toko kamu.');
          return VH.mergeDaily(acc, d);
        });
      });
    }, Promise.resolve(dsData)).then(function (m) {
      dsData = { source: fs.map(function (f) { return f.name; }).join(', '), at: Date.now(), rows: m.rows, from: m.from, to: m.to };
      store(K_DS, dsData); renderSet(); toast('Daily Sellout dimuat: ' + VH.fmtDate(m.from) + ' s/d ' + VH.fmtDate(m.to) + '.');
    }).catch(function (e) { renderSet(); alert('Gagal membaca file: ' + e.message); });
  });
  $('dsClear').onclick = function () { if (confirm('Hapus data Daily Sellout dari perangkat ini?')) { dsData = null; localStorage.removeItem(K_DS); renderSet(); } };
  $('masterFile').addEventListener('change', function () {
    var f = this.files[0]; this.value = ''; if (!f) return;
    f.arrayBuffer().then(XLSXR.read).then(function (sheets) {
      var err, list;
      for (var i = 0; i < sheets.length && !list; i++) { try { list = VH.parseMaster(sheets[i].rows); } catch (e) { err = e; } }
      if (!list || !list.length) throw err || new Error('Tidak ada data toko.');
      master = { source: f.name, at: Date.now(), stores: list }; store(K_MASTER, master);
      renderSet(); toast('Data diganti: ' + list.length + ' toko dari ' + f.name);
    }).catch(function (e) { alert('Gagal membaca file: ' + e.message); });
  });
  $('resetMaster').onclick = function () { if (confirm('Kembali ke data bawaan?')) { master = null; localStorage.removeItem(K_MASTER); renderSet(); } };
  $('backup').onclick = function () {
    download(new Blob([JSON.stringify({ app: 'visit-harian', visits: live() }, null, 1)], { type: 'application/json' }), 'cadangan-visit-' + VH.todayStr() + '.json');
  };
  $('restore').addEventListener('change', function () {
    var f = this.files[0]; this.value = ''; if (!f) return;
    f.text().then(function (t) {
      var j = JSON.parse(t), add = (j.visits || []).filter(function (v) { return v && v.id && !visits.some(function (x) { return x.id === v.id; }); });
      add.forEach(function (v) { v.upd = Date.now(); v.dirty = true; }); visits = visits.concat(add); store(K_VISITS, visits); updCount(); sync(); toast(add.length + ' laporan dipulihkan.');
    }).catch(function () { alert('File cadangan tidak valid.'); });
  });

  /* ---------- database online (Google Sheet lewat Apps Script) ----------
   * Laporan tetap disimpan di HP dulu (bisa offline), lalu dikirim ke server.
   * Server mengembalikan semua laporan; versi yang "upd"-nya lebih baru yang dipakai. */
  var K_SYNC = 'vh_sync_v1', sy = load(K_SYNC, { url: '', key: '', last: 0, err: '' });
  var syncing = false, syncAgain = false;
  function stamp(v) { return Number(v.upd) || Date.parse(v.savedAt || '') || 0; }
  function pending() { return visits.filter(function (v) { return v.dirty; }); }
  function syncOn() { return !!(sy.url && sy.key); }
  function syncUi(msg) {
    var p = pending().length, t;
    if (!syncOn()) t = 'Database online belum dipasang — laporan hanya ada di perangkat ini.';
    else if (msg) t = msg;
    else if (sy.err) t = '⚠ Belum tersinkron: ' + sy.err + (p ? ' · ' + p + ' laporan menunggu dikirim.' : '');
    else t = '✓ Tersinkron ' + (sy.last ? new Date(sy.last).toLocaleString('id-ID', { dateStyle: 'medium', timeStyle: 'short' }) : '-') + (p ? ' · ' + p + ' laporan menunggu dikirim.' : '');
    ['syncSt', 'syInfo'].forEach(function (id) { var e = $(id); if (e) { e.textContent = t; e.classList.toggle('warn', !!sy.err && syncOn()); } });
  }
  function merge(list) {
    var n = 0;
    (list || []).forEach(function (sv) {
      if (!sv || !sv.id) return;
      delete sv.dirty;
      var i = visits.findIndex(function (x) { return x.id === sv.id; });
      if (i < 0) { visits.push(sv); n++; }
      else if (!visits[i].dirty && stamp(sv) > stamp(visits[i])) { visits[i] = sv; n++; }
    });
    return n;
  }
  function sync(manual) {
    if (!syncOn()) { syncUi(); if (manual) toast('Isi alamat server dan kunci dulu.'); return Promise.resolve(false); }
    if (syncing) { syncAgain = true; return Promise.resolve(false); }
    syncing = true; syncUi('Menyinkronkan…');
    var push = pending().map(function (v) { var c = Object.assign({}, v); delete c.dirty; return c; });
    return fetch(sy.url, { method: 'POST', body: JSON.stringify({ key: sy.key, push: push }), redirect: 'follow' })
      .then(function (r) { return r.text(); })
      .then(function (t) {
        var j; try { j = JSON.parse(t); } catch (e) { throw new Error('jawaban server tidak dikenali — cek alamat Web App dan aksesnya "Siapa saja"'); }
        if (!j.ok) throw new Error(j.error || 'server menolak');
        push.forEach(function (p) { var l = visits.find(function (x) { return x.id === p.id; }); if (l && stamp(l) === stamp(p)) delete l.dirty; });
        var n = merge(j.visits); store(K_VISITS, visits);
        sy.last = Date.now(); sy.err = ''; store(K_SYNC, sy);
        if (n) { updCount(); if ($('tab-simpan').classList.contains('on')) renderList(); }
        if (manual) toast('Sinkron selesai' + (push.length ? ', ' + push.length + ' dikirim' : '') + (n ? ', ' + n + ' diterima' : '') + '.');
        return true;
      })
      .catch(function (e) {
        sy.err = navigator.onLine === false ? 'sedang offline' : (/fetch|network/i.test(e.message) ? 'tidak bisa menghubungi server' : e.message);
        store(K_SYNC, sy); if (manual) toast('Gagal sinkron: ' + sy.err);
        return false;
      })
      .then(function (ok) {
        syncing = false; syncUi();
        if (syncAgain) { syncAgain = false; return sync(false); }
        return ok;
      });
  }
  function setSync(url, key) {
    url = (url || '').trim(); key = (key || '').trim();
    if (url && !/^https:\/\/script\.google(usercontent)?\.com\/.+/.test(url)) { alert('Alamat harus URL Web App Apps Script (https://script.google.com/macros/s/…/exec).'); return false; }
    var changed = url !== sy.url;
    sy.url = url; sy.key = key; sy.err = '';
    store(K_SYNC, sy);
    if (changed && url) { visits.forEach(function (v) { v.dirty = true; }); store(K_VISITS, visits); }   // server baru: kirim semua laporan
    return true;
  }
  function renderSync() { $('syUrl').value = sy.url; $('syKey').value = sy.key; $('syOff').classList.toggle('hide', !syncOn()); $('syLink').classList.toggle('hide', !syncOn()); syncUi(); }
  $('sySave').onclick = function () {
    if (!$('syUrl').value.trim() || !$('syKey').value.trim()) { toast('Isi alamat dan kunci.'); return; }
    if (setSync($('syUrl').value, $('syKey').value)) { renderSync(); sync(true); }
  };
  $('syNow').onclick = function () { sync(true); };
  $('syGen').onclick = function () {
    var a = new Uint8Array(12); crypto.getRandomValues(a);
    var k = Array.prototype.map.call(a, function (b) { return 'abcdefghjkmnpqrstuvwxyz23456789'[b % 31]; }).join('').replace(/(.{4})(?!$)/g, '$1-');
    $('syKey').value = k; $('syKey').type = 'text';
    if (navigator.clipboard) navigator.clipboard.writeText(k).then(function () { toast('Kunci dibuat & disalin. Tempel ke KUNCI di Code.gs.'); }, function () {});
  };
  $('syShow').onclick = function () { var k = $('syKey'); k.type = k.type === 'password' ? 'text' : 'password'; };
  $('syOff').onclick = function () {
    if (!confirm('Putuskan perangkat ini dari database online? Laporan di perangkat ini tetap ada.')) return;
    sy = { url: '', key: '', last: 0, err: '' }; store(K_SYNC, sy); renderSync();
  };
  $('syLink').onclick = function () {
    var link = location.origin + location.pathname + '#sambung=' + encodeURIComponent(btoa(JSON.stringify({ u: sy.url, k: sy.key })));
    var done = function () { toast('Tautan disalin. Kirim ke perangkat lain (mis. WA ke diri sendiri) lalu buka di sana.'); };
    if (navigator.share) navigator.share({ title: 'Sambungkan Laporan Visit Harian', url: link }).catch(function () {});
    else if (navigator.clipboard) navigator.clipboard.writeText(link).then(done, function () { prompt('Salin tautan ini:', link); });
    else prompt('Salin tautan ini:', link);
  };
  (function fromHash() {   // tautan "#sambung=…" dari perangkat lain
    var m = /[#&]sambung=([^&]+)/.exec(location.hash); if (!m) return;
    history.replaceState(null, '', location.pathname + location.search);
    try {
      var c = JSON.parse(atob(decodeURIComponent(m[1])));
      if (c.u && c.k && confirm('Sambungkan perangkat ini ke database online laporan visit?')) { setSync(c.u, c.k); toast('Tersambung. Mengambil laporan…'); }
    } catch (e) { alert('Tautan sambung tidak valid.'); }
  })();
  window.addEventListener('online', function () { sync(); });
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'visible') sync(); });

  /* ---------- mulai ---------- */
  renderFl([]);
  var dr = load(K_DRAFT, null);
  if (dr && dr.date) { fillForm(Object.assign(VH.emptyVisit(), dr)); editingId = dr.editingId || null; if (!editingId && dr.draftDay !== VH.todayStr()) $("date").value = VH.todayStr(); if (editingId) $('editBanner').classList.remove('hide'); }
  else $('date').value = VH.todayStr();
  updCount(); sync();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(function () {});

  window.VH_APP = { visits: function () { return visits; }, readForm: readForm, pick: pick };
})();
