/*
 * core.js - aturan Laporan Visit Harian (tanpa DOM, bisa dites dengan Node).
 * - Master toko: [kode, nama, grade, display[8], sellout[8]]
 * - Pencarian nama toko (saran menurun)
 * - Pembaca file "Display dan sellout.xlsx" (baris -> master)
 * - Penyusun grid Excel persis format laporan visit
 */
(function (global) {
  'use strict';

  var BRANDS = ['Asus', 'Lenovo', 'Acer', 'HP', 'MSI', 'Axioo', 'Advan', 'Other'];
  var SKU_BRANDS = ['Asus', 'Lenovo', 'Acer', 'HP', 'MSI'];
  var FL_SLOTS = 7;

  function norm(s) { return String(s || '').toLowerCase().replace(/&/g, ' ').replace(/[^a-z0-9]+/g, ' ').trim(); }

  /* ---------- pencarian toko ---------- */
  function search(stores, q, limit) {
    var words = norm(q).split(' ').filter(Boolean);
    if (!words.length) return [];
    var out = [];
    stores.forEach(function (s, i) {
      var name = norm(s[1]), code = norm(s[0]), hay = ' ' + name + ' ' + code + ' ';
      var score = 0;
      for (var k = 0; k < words.length; k++) {
        var w = words[k];
        if (hay.indexOf(' ' + w) >= 0) score += 3;          // awal kata
        else if (hay.indexOf(w) >= 0) score += 1;           // di tengah kata
        else return;                                        // semua kata wajib ada
      }
      if (name.indexOf(norm(q)) === 0) score += 5;          // nama diawali ketikan
      out.push({ i: i, score: score });
    });
    out.sort(function (a, b) { return b.score - a.score || stores[a.i][1].localeCompare(stores[b.i][1]); });
    return out.slice(0, limit || 8).map(function (o) { return stores[o.i]; });
  }

  /* ---------- baca file Excel master (baris dari XLSXR) ---------- */
  function parseMaster(rows) {
    var hi = -1, col = {};
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var row = rows[r] || [], names = row.map(function (v) { return norm(v); });
      var ci = names.findIndex(function (n) { return n === 'store id' || n === 'store code' || n === 'kode toko'; });
      var ni = names.findIndex(function (n) { return n === 'store name' || n === 'nama toko'; });
      if (ci >= 0 && ni >= 0) {
        hi = r; col.code = ci; col.name = ni;
        col.grade = names.findIndex(function (n) { return n.indexOf('grad') >= 0; });
        // dua kelompok merek: pertama Display, kedua Sellout (urutan di header)
        var ai = [];
        names.forEach(function (n, k) { if (n === 'asus') ai.push(k); });
        if (ai.length < 2) throw new Error('Kolom merek (Asus…Other) untuk Display dan Sellout tidak ketemu.');
        col.groups = ai.slice(0, 2).map(function (start) {
          return BRANDS.map(function (b) {
            var want = norm(b);
            for (var k = start; k < start + 12 && k < names.length; k++) if (names[k] === want) return k;
            return -1;
          });
        });
        // kalau ada judul "Display"/"Sellout" di baris atas, pastikan urutannya benar
        var above = rows[r - 1] || [];
        var t0 = norm(above[col.groups[0][0]]), t1 = norm(above[col.groups[1][0]]);
        if (/sell/.test(t0) && /display/.test(t1)) col.groups.reverse();
        break;
      }
    }
    if (hi < 0) throw new Error('Header "Store ID" dan "Store Name" tidak ketemu di 15 baris pertama.');
    var out = [];
    for (var j = hi + 1; j < rows.length; j++) {
      var x = rows[j] || [];
      var code = String(x[col.code] == null ? '' : x[col.code]).trim(), name = String(x[col.name] == null ? '' : x[col.name]).trim();
      if (!name) continue;
      var grade = col.grade >= 0 && x[col.grade] != null ? String(x[col.grade]).trim() : '';
      var g = col.groups.map(function (idx) {
        var vals = idx.map(function (k) { return k < 0 ? null : x[k]; });
        if (vals.every(function (v) { return v == null || v === ''; })) return null;
        return vals.map(function (v) { var n = Number(v); return isFinite(n) ? Math.round(n) : 0; });
      });
      out.push([code, name, grade, g[0], g[1]]);
    }
    return out;
  }

  /* ---------- tanggal ---------- */
  function todayStr(d) {
    d = d || new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function excelDate(iso) {   // 'YYYY-MM-DD' -> nomor seri Excel
    var p = String(iso).split('-').map(Number);
    return Math.round((Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  var BLN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function fmtDate(iso) { var p = String(iso).split('-').map(Number); return p[2] + '-' + BLN[p[1] - 1] + '-' + String(p[0]).slice(2); }

  function shares(arr) {
    var t = (arr || []).reduce(function (a, b) { return a + (Number(b) || 0); }, 0);
    return BRANDS.map(function (_, i) { return t ? (Number(arr[i]) || 0) / t : 0; });
  }

  /* nama pendek toko untuk nama sheet: "Calosa Laptop & Gadget Store - Panjaitan - Malang" -> "Calosa Panjaitan" */
  function shortName(name) {
    var parts = String(name || '').split(' - ');
    var first = (parts[0] || '').split(/\s+/)[0] || 'Toko';
    return parts.length > 1 ? first + ' ' + parts[1] : parts[0];
  }

  function emptyVisit() {
    return {
      id: '', date: todayStr(), code: '', name: '', grade: '',
      disp: BRANDS.map(function () { return ''; }), sell: BRANDS.map(function () { return ''; }),
      sku: SKU_BRANDS.map(function () { return { sku: '', cpu: '', ram: '', hdd: '', price: '' }; }),
      fl: [], skuPer: '', flPer: '', act: '', support: '', feedback: '', comp: '', photo: ''
    };
  }

  /* ---------- grid Excel 1 laporan, mulai di baris r0 ----------
   * Kolom: A=0 (sempit), B..I = 8 merek, J = jarak, K..R = share. */
  var C = { B: 1, C: 2, D: 3, E: 4, F: 5, G: 6, H: 7, I: 8, K: 10, R: 17 };
  function colL(n) { var s = ''; n++; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

  function writeVisit(g, r0, v) {
    var rows = g.rows, merges = g.merges, heights = g.heights;
    function set(r, c, val) { r += r0; (rows[r] = rows[r] || [])[c] = val; }
    function box(r, c1, c2, s) { for (var c = c1; c <= c2; c++) set(r, c, { v: '', s: s }); }
    function merge(r, c1, c2) { merges.push([r + r0, c1, r + r0, c2]); }
    function num(x) { return x === '' || x == null ? '' : Number(x); }

    set(0, C.B, { v: excelDate(v.date), s: 'date' });
    set(1, C.B, { v: 'Store Code', s: 'b' }); set(1, C.C, v.code || '');
    set(2, C.B, { v: 'Store name', s: 'b' }); set(2, C.C, v.name || '');
    set(3, C.B, { v: 'Grade', s: 'b' }); set(3, C.C, v.grade || '');

    function qtyBlock(r, title, shareTitle, arr) {
      set(r, C.B, { v: title, s: 'b' }); set(r, C.K, { v: shareTitle, s: 'b' });
      var vals = arr.map(num), tot = vals.reduce(function (a, b) { return a + (Number(b) || 0); }, 0);
      var rr = r + r0 + 3;
      BRANDS.forEach(function (b, i) {
        set(r + 1, C.B + i, { v: b, s: 'th' });
        set(r + 2, C.B + i, { v: vals[i], s: 'td' });
        set(r + 1, C.K + i, { v: b, s: 'th' });
        set(r + 2, C.K + i, {
          v: tot ? (Number(vals[i]) || 0) / tot : 0, s: 'pct',
          f: 'IF(SUM($' + colL(C.B) + '$' + rr + ':$' + colL(C.I) + '$' + rr + ')=0,0,' + colL(C.B + i) + rr + '/SUM($' + colL(C.B) + '$' + rr + ':$' + colL(C.I) + '$' + rr + '))'
        });
      });
    }
    qtyBlock(5, 'Display Qty', 'Display Share', v.disp);
    qtyBlock(9, 'SellOut Qty (last week)', 'Sellout Share', v.sell);

    // SKU Best Sellout
    set(13, C.B, { v: 'SKU Best Sellout' + (v.skuPer ? ' (' + (/:/.test(v.skuPer) ? v.skuPer : 'data iChannel ' + v.skuPer) + ')' : ''), s: 'b' });
    set(14, C.B, { v: 'Brand', s: 'thl' }); box(14, C.C, C.E, 'th'); set(14, C.C, { v: 'SKU', s: 'th' }); merge(14, C.C, C.E);
    ['CPU', 'RAM', 'HDD', 'Price'].forEach(function (h, i) { set(14, C.F + i, { v: h, s: 'th' }); });
    SKU_BRANDS.forEach(function (b, i) {
      var s = (v.sku && v.sku[i]) || {}, r = 15 + i;
      set(r, C.B, { v: b, s: 'tdl' });
      box(r, C.C, C.E, 'td'); set(r, C.C, { v: s.sku || '', s: 'td' }); merge(r, C.C, C.E);
      set(r, C.F, { v: s.cpu || '', s: 'td' }); set(r, C.G, { v: s.ram || '', s: 'td' });
      set(r, C.H, { v: s.hdd || '', s: 'td' }); set(r, C.I, { v: num(s.price), s: 'td' });
    });

    // Frontliner Upload: 7 pasang kolom (University, Upload) mulai kolom B
    set(21, C.B, { v: 'Frontliner Upload' + (v.flPer ? ' (upload iChannel ' + v.flPer + ')' : ''), s: 'b' });
    for (var k = 0; k < FL_SLOTS; k++) {
      var f = (v.fl && v.fl[k]) || {}, c = C.B + k * 2;
      box(22, c, c + 1, 'th'); set(22, c, { v: f.id || '', s: 'th' }); merge(22, c, c + 1);
      set(23, c, { v: 'University', s: 'uni' }); set(23, c + 1, { v: 'Upload', s: 'upl' });
      set(24, c, { v: f.uni || '', s: 'td' }); set(24, c + 1, { v: num(f.upl), s: 'td' });
    }

    // Activities dkk: label B..E, isi F..R
    var lines = [
      ['Activities (dealer update)', v.act, 27],
      ['Support needed', v.support, 28],
      ['Feedback', v.feedback, 29],
      ["Competitor's activity", v.comp, 30],
      ['Photo Visit', v.photo, 31]
    ];
    lines.forEach(function (L) {
      var r = L[2], txt = String(L[1] || '');
      box(r, C.B, C.E, 'actl'); set(r, C.B, { v: L[0], s: 'actl' }); merge(r, C.B, C.E);
      var isLink = L[0] === 'Photo Visit' && /^https?:\/\//i.test(txt.trim());
      box(r, C.F, C.R, isLink ? 'link' : 'actv');
      set(r, C.F, isLink ? { v: txt.trim(), s: 'link', link: txt.trim() } : { v: txt, s: 'actv' });
      merge(r, C.F, C.R);
      var n = txt ? txt.split('\n').reduce(function (a, l) { return a + Math.max(1, Math.ceil(l.length / 150)); }, 0) : 1;
      heights[r + r0] = Math.max(L[0] === 'Activities (dealer update)' ? 90 : (L[0] === 'Support needed' ? 36 : 16), n * 15 + 4);
    });
    return 32; // jumlah baris yang dipakai
  }

  var WIDTHS = [3, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5, 12.5];

  /* mode 'sheet' = 1 toko 1 sheet; 'stack' = semua ditumpuk di 1 sheet */
  function workbook(visits, mode) {
    if (mode === 'stack') {
      var g = { name: 'Visit ' + fmtDate(visits[0].date), rows: [], merges: [], heights: {}, widths: WIDTHS }, r = 0;
      visits.forEach(function (v) { r += writeVisit(g, r, v) + 3; });
      return [g];
    }
    return visits.map(function (v) {
      var g = { name: shortName(v.name), rows: [], merges: [], heights: {}, widths: WIDTHS };
      writeVisit(g, 0, v);
      return g;
    });
  }

  /* ringkasan Amajing Notulen (rec.sum) -> baris Activities gaya "- topik: poin -> hasil" */
  function notulenToActivities(s) {
    s = s || {};
    var clean = function (x) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().replace(/[.;]+$/, ''); };
    var lines = [], used = {};
    (s.agenda || []).forEach(function (a) {
      var pts = (a.poin || []).map(clean).filter(Boolean);
      var kep = (a.keputusan || []).map(clean).filter(Boolean);
      var head = clean(a.judul);
      var body = pts.length ? pts.join('; ') : clean(a.uraian);
      var line = '- ' + (head && body ? head + ': ' + body : head || body);
      if (kep.length) line += ' -> ' + kep.join('; ');
      kep.forEach(function (k) { used[k.toLowerCase()] = 1; });
      if (line.length > 2) lines.push(line);
    });
    if (!lines.length && s.ringkasan_umum) {
      String(s.ringkasan_umum).split(/\n+|(?<=\.)\s+/).map(clean).filter(Boolean).forEach(function (p) { lines.push('- ' + p); });
    }
    (s.keputusan || []).map(clean).filter(Boolean).forEach(function (k) {
      if (!used[k.toLowerCase()]) lines.push('- Kesepakatan: ' + k);
    });
    (s.tindak_lanjut || []).forEach(function (t) {
      var task = clean(t && t.tugas); if (!task) return;
      var extra = [t.pic && clean(t.pic) !== '-' ? 'PIC ' + clean(t.pic) : '', t.tenggat && clean(t.tenggat) !== '-' ? 'tenggat ' + clean(t.tenggat) : ''].filter(Boolean);
      lines.push('- Follow up: ' + task + (extra.length ? ' (' + extra.join(', ') + ')' : ''));
    });
    return lines.join('\n');
  }

  /* ---------- SKU Best Sellout dari Sellout Konverter (localStorage "so_reports_v1") ---------- */
  function addDays(iso, n) {
    var p = String(iso).split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2] + n);
    return todayStr(d);
  }
  /* rentang tanggal: 'lastweek' = Senin–Minggu minggu lalu, '7' = 7 hari sebelum tanggal visit, 'month' = bulan berjalan */
  function soRange(iso, mode) {
    if (mode === '7') return [addDays(iso, -7), addDays(iso, -1)];
    if (mode === 'month') return [iso.slice(0, 8) + '01', iso];
    var p = iso.split('-').map(Number), dow = (new Date(p[0], p[1] - 1, p[2]).getDay() + 6) % 7; // 0 = Senin
    var mon = addDays(iso, -dow - 7);
    return [mon, addDays(mon, 6)];
  }
  function ramHdd(text) {
    var u = ' ' + String(text || '').toUpperCase() + ' ', ram = '', hdd = '', m;
    if ((m = u.match(/\b(\d{1,2})\s*(?:GB)?\s*\/\s*(\d{3,4}|[12]\s*TB|[12]T)\b/))) {
      ram = m[1] + 'GB'; hdd = /T/.test(m[2]) ? m[2].replace(/\s*TB?$/, '') + 'TB' : m[2] + 'GB';
    }
    if (!ram && (m = u.match(/\b(4|8|12|16|24|32|64)\s*GB\b(?!\s*SSD)/))) ram = m[1] + 'GB';
    if (!hdd && (m = u.match(/\b(128|256|512|1024|2048)\s*GB\b|\b([12])\s*TB\b/))) hdd = m[1] ? m[1] + 'GB' : m[2] + 'TB';
    return { ram: ram, hdd: hdd };
  }
  function cpuOf(text) {
    var u = ' ' + String(text || '').toUpperCase() + ' ', m;
    if ((m = u.match(/\b(?:CORE\s*)?ULTRA\s*([3579])\b/))) return 'Ultra ' + m[1];
    if ((m = u.match(/\bCORE\s*I?\s*([3579])\b|\bI([3579])(?:[\s-]?\d{4,5}[A-Z]{0,2})?\b/))) return 'i' + (m[1] || m[2]);
    if ((m = u.match(/\bRYZEN\s*(?:AI\s*)?([3579])\b|\bR([3579])(?:[\s-]?\d{4}[A-Z]{0,2})?\b/))) return 'R' + (m[1] || m[2]);
    if (/CELERON|\bN\d{3,4}\b/.test(u)) return 'Celeron';
    return '';
  }
  function skuName(src, brand) {
    var s = String(src || '').replace(/\s+/g, ' ').trim();
    s = s.replace(new RegExp('^' + brand.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b\\s*', 'i'), '');
    s = s.replace(/\s*\(\s*\d{1,3}\s*(?:unit|pcs)?\s*\)\s*$/i, '').trim();
    return s;
  }
  function bestSkus(reports, code, from, to) {
    var groups = {}, nRep = 0;
    (reports || []).forEach(function (rp) {
      if (!rp || rp.storeCode !== code || rp.date < from || rp.date > to) return;
      nRep++;
      (rp.rows || []).forEach(function (r) {
        var bi = SKU_BRANDS.findIndex(function (b) { return b.toLowerCase() === String(r.brand || '').toLowerCase(); });
        if (bi < 0 || r.segment === 'ACCY') return;
        var name = skuName(r.src, SKU_BRANDS[bi]);
        if (!name) return;                                   // hanya "Lenovo: 2" tanpa tipe
        var key = bi + '|' + norm(name).replace(/ /g, '');
        var g = groups[key] || (groups[key] = { bi: bi, sku: name, cpu: '', qty: 0, text: '' });
        if (!g.cpu && r.cpugpu && !/^(N\/A|-)$/i.test(r.cpugpu)) g.cpu = r.cpugpu;
        g.qty += Number(r.qty) || 0;
        g.text += ' ' + (r.src || '') + ' ' + (r.remarks2 || '');
      });
    });
    var out = SKU_BRANDS.map(function () { return []; });
    Object.keys(groups).forEach(function (k) { var g = groups[k], rh = ramHdd(g.text); g.ram = rh.ram; g.hdd = rh.hdd; if (!g.cpu) g.cpu = cpuOf(g.text); delete g.text; out[g.bi].push(g); });
    out.forEach(function (l) { l.sort(function (a, b) { return b.qty - a.qty; }); });
    return { reports: nRep, byBrand: out };
  }

  /* ---------- Frontliner dari List_ID.xlsx ----------
   * Sheet "List ID": Login ID, First Name, AM, Store (teks bebas) -> dicocokkan ke master toko.
   * Sheet "Report_Upload": MONTH, PROMOTER_ID, SERIAL_NUMBER... -> jumlah upload per bulan per ID.
   * Nomor HP / Gopay / email sengaja TIDAK disimpan. */
  var STOP = { computer: 1, komputer: 1, com: 1, comp: 1, computers: 1, store: 1, laptop: 1, gadget: 1, cv: 1, pt: 1, dan: 1, and: 1, the: 1, by: 1, kab: 1, kota: 1, jl: 1, jalan: 1 };
  function toks(s) { return norm(s).split(' ').filter(function (w) { return w.length > 1 && !STOP[w]; }); }
  function matchStore(text, stores) {
    var t = norm(text); if (!t) return null;
    var exact = stores.filter(function (s) { return norm(s[1]) === t; });
    if (exact.length === 1) return exact[0];
    var parts = String(text).split(/\s+-\s*|\s*-\s+/), head = toks(parts[0]), all = toks(text);
    var best = null, second = 0;
    stores.forEach(function (s) {
      var sp = String(s[1]).split(' - '), sh = toks(sp[0]), sa = toks(s[1]), sc = 0;
      head.forEach(function (w) { if (sh.indexOf(w) >= 0) sc += 2; });
      all.forEach(function (w) { if (sa.indexOf(w) >= 0) sc += 1; });
      if (head.length && sh.length && head[0] !== sh[0] && sh.indexOf(head[0]) < 0) sc -= 2;   // nama toko utama beda
      var rest = toks(parts.slice(1).join(' ')), srest = toks(sp.slice(1).join(' '));
      if (rest.length && srest.length && !rest.some(function (w) { return srest.indexOf(w) >= 0; })) sc -= 3;   // lokasi beda
      if (!best || sc > best.sc) { second = best ? best.sc : 0; best = { s: s, sc: sc }; }
      else if (sc > second) second = sc;
    });
    return best && best.sc >= 4 && best.sc > second ? best.s : null;
  }
  function xdate(v) {                         // nomor seri Excel / teks tanggal -> 'YYYY-MM-DD'
    if (v == null || v === '') return '';
    if (typeof v === 'number' || /^\d{5}(\.\d+)?$/.test(String(v))) {
      var d = new Date(Date.UTC(1899, 11, 30) + Math.floor(Number(v)) * 86400000);
      return d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
    }
    var m = String(v).match(/(\d{4})-(\d{2})-(\d{2})/); return m ? m[1] + '-' + m[2] + '-' + m[3] : '';
  }
  function findHeader(rows, need) {
    for (var r = 0; r < Math.min(rows.length, 10); r++) {
      var n = (rows[r] || []).map(norm), idx = {};
      var ok = Object.keys(need).every(function (k) {
        var i = n.findIndex(function (x) { return need[k].indexOf(x) >= 0; }); idx[k] = i; return i >= 0;
      });
      if (ok) return { r: r, idx: idx };
    }
    return null;
  }
  function parseFL(sheets, stores) {
    var list = [], uploads = {}, dates = [];
    sheets.forEach(function (sh) {
      var h = findHeader(sh.rows, { id: ['login id', 'promoter id', 'id'], name: ['first name', 'nama'], store: ['store', 'toko'] });
      if (h) {
        var amI = (sh.rows[h.r] || []).map(norm).indexOf('am');
        for (var r = h.r + 1; r < sh.rows.length; r++) {
          var x = sh.rows[r] || [], id = String(x[h.idx.id] == null ? '' : x[h.idx.id]).trim();
          if (!id) continue;
          var st = String(x[h.idx.store] == null ? '' : x[h.idx.store]).trim(), m = matchStore(st, stores);
          list.push({ id: id, name: String(x[h.idx.name] || '').trim(), store: st, am: amI >= 0 ? String(x[amI] || '').trim() : '', code: m ? m[0] : '' });
        }
        return;
      }
      var u = findHeader(sh.rows, { id: ['promoter id'], sn: ['serial number', 'serial no'] });
      if (!u) return;
      var hdr = (sh.rows[u.r] || []).map(norm), mi = hdr.indexOf('month'), di = hdr.findIndex(function (x) { return /register date/.test(x); });
      for (var j = u.r + 1; j < sh.rows.length; j++) {
        var y = sh.rows[j] || [], pid = String(y[u.idx.id] == null ? '' : y[u.idx.id]).trim();
        if (!pid || y[u.idx.sn] == null || y[u.idx.sn] === '') continue;
        var dd = di >= 0 ? xdate(y[di]) : '', mo = (mi >= 0 ? xdate(y[mi]) : '') || dd;
        mo = mo ? mo.slice(0, 7) : '?';
        var b = uploads[mo] || (uploads[mo] = {});
        b[pid] = (b[pid] || 0) + 1;
        if (dd) dates.push(dd);
      }
    });
    dates.sort();
    return { list: list, uploads: uploads, from: dates[0] || '', to: dates[dates.length - 1] || '' };
  }
  /* bulan upload yang dipakai: bulan tanggal visit kalau ada, kalau tidak bulan terakhir di file */
  function flMonth(fl, iso) {
    var ms = Object.keys((fl && fl.uploads) || {}).filter(function (m) { return m !== '?'; }).sort();
    if (!ms.length) return Object.keys((fl && fl.uploads) || {})[0] || '';
    var want = String(iso || '').slice(0, 7);
    return ms.indexOf(want) >= 0 ? want : ms[ms.length - 1];
  }

  /* ---------- Data upload iChannel (report "Frontliner Weekly", sheet Raw) ----------
   * 1 baris = 1 serial yang di-upload frontliner. Disimpan ringkas: hanya toko yang ada di master. */
  var IC_COLS = {
    id: /^ID$|^PROMOTER[ _]?ID$|^LOGIN[ _]?ID$/i, sn: /^SERIAL[ _]?(NUMBER|NO)$/i, model: /^RP[ _]MODEL[ _]NAME$|^MODEL[ _]NAME$/i,
    '?desc': /^DESCRIPTION$/i, '?prod': /^PRODUCT[ _]NAME$/i, '?seg': /^Segment$/i, '?code': /^Store[ _]Code$/i, '?store': /^Store$/i,
    '?first': /^FIRST[ _]NAME$/i, '?last': /^LAST[ _]NAME$/i,
    '?ldate': /^Local[ _]REGISTER[ _]DATE/i, '?rdate': /^REGISTER[ _]DATE/i, '?sdate': /^Submit date$/i
  };
  /* "AS E1404F 7520U/0005DA/16G/UI//..." -> cpu kode, ram, ssd */
  function icSpec(desc, seg) {
    var p = String(desc || '').split('/'), head = (p[0] || '').trim().split(/\s+/), code = head.length > 2 ? head[head.length - 1] : '';
    var ram = '', ssd = '', m;
    p.slice(1, 5).forEach(function (t) {
      t = t.trim().toUpperCase();
      if (!ssd && (m = /^0*T?([125])D[A-Z]$|^([125])DZ$/.exec(t))) { var d = m[1] || m[2]; ssd = d === '1' ? '1TB' : d === '2' ? '256GB' : '512GB'; }
      else if (!ram && (m = /^(4|8|12|16|24|32|48|64)G?$/.exec(t))) ram = m[1] + 'GB';
    });
    var fam = String(seg || '').replace(/^(Intel|AMD)\s+/i, '').replace(/^Core I/, 'Core i');
    if (!/^(Core|Ryzen|Celeron|Athlon|Pentium|Snapdragon)/i.test(fam)) fam = '';
    if (/^SILVER/i.test(code)) code = 'Silver';
    return { cpu: (fam ? fam.replace(/\/.*$/, '') + ' ' : '') + code, ram: ram, ssd: ssd };
  }
  /* rows dari XLSXR.table(buf, VH.IC_COLS); fl = data List_ID (opsional) untuk toko yang kodenya kosong */
  function parseIChannel(rows, stores, fl) {
    var codes = {}, byFl = {}, out = [], names = {}, seen = {}, dates = [], skipped = 0;
    stores.forEach(function (s) { codes[s[0]] = 1; });
    ((fl && fl.list) || []).forEach(function (x) { if (x.code) byFl[x.id] = x.code; });
    rows.forEach(function (r) {
      var id = String(r.id || '').trim(), sn = String(r.sn || '').trim();
      if (!id || !sn) return;
      var code = String(r.code || '').trim();
      if (!codes[code]) code = byFl[id] || '';
      if (!codes[code]) { skipped++; return; }
      var date = xdate(r.ldate) || xdate(r.rdate) || xdate(r.sdate);
      if (!date || seen[id + '|' + sn]) return;
      seen[id + '|' + sn] = 1;
      var prod = String(r.prod || ''), acc = /ACCESSORY|OTHER/i.test(prod) || !r.model, sp = acc ? { cpu: '', ram: '', ssd: '' } : icSpec(r.desc, r.seg);
      out.push([date, code, id, acc ? '' : String(r.model).trim(), sp.cpu, sp.ram, sp.ssd]);
      if (!names[id]) names[id] = [String(r.first || '').trim(), String(r.last || '').replace(/^\.$/, '').trim()].join(' ').trim();
      dates.push(date);
    });
    dates.sort();
    return { rows: out, names: names, from: dates[0] || '', to: dates[dates.length - 1] || '', skipped: skipped };
  }
  /* Rentang yang dipakai untuk data iChannel. Kalau data rentang yang diminta belum lengkap
   * (report berhenti sebelum akhir rentang), pakai periode terakhir yang ada:
   * minggu lalu -> minggu Sen–Min terakhir yang lengkap; 7 hari -> 7 hari terakhir; bulan -> bulan terakhir s/d tanggal data. */
  function icRange(ic, iso, mode) {
    var rg = soRange(iso, mode);
    if (!ic || !ic.to || rg[1] <= ic.to) return { from: rg[0], to: rg[1], fallback: false };
    var to = ic.to, from;
    if (mode === '7') from = addDays(to, -6);
    else if (mode === 'month') from = to.slice(0, 8) + '01';
    else {
      var p = to.split('-').map(Number), dow = (new Date(p[0], p[1] - 1, p[2]).getDay() + 6) % 7;   // 0 = Senin
      if (dow !== 6 && addDays(to, -dow - 1) >= ic.from) to = addDays(to, -dow - 1);   // minggu terakhir yang lengkap
      from = addDays(to, -((new Date(to.split('-')[0], to.split('-')[1] - 1, to.split('-')[2]).getDay() + 6) % 7));
    }
    if (from < ic.from) from = ic.from;
    return { from: from, to: to, fallback: true };
  }
  /* SKU Asus terbanyak di toko & rentang tanggal */
  function icBestAsus(ic, code, from, to) {
    var g = {}, n = 0;
    ic.rows.forEach(function (r) {
      if (r[1] !== code || r[0] < from || r[0] > to || !r[3]) return;
      n++; var k = r[3], x = g[k] || (g[k] = { sku: k, cpu: r[4], ram: r[5], hdd: r[6], qty: 0 }); x.qty++;
    });
    return { units: n, list: Object.keys(g).map(function (k) { return g[k]; }).sort(function (a, b) { return b.qty - a.qty || (a.sku < b.sku ? -1 : 1); }) };
  }
  /* frontliner yang pernah upload di toko ini + jumlah upload per ID di rentang tanggal */
  function icFl(ic, code, from, to) {
    var ids = [], cnt = {};
    ic.rows.forEach(function (r) {
      if (r[1] === code && ids.indexOf(r[2]) < 0) ids.push(r[2]);
      if (r[0] >= from && r[0] <= to) cnt[r[2]] = (cnt[r[2]] || 0) + 1;
    });
    return { ids: ids, count: cnt };
  }

  /* ---------- Daily Sellout (export "… - Semua Brand.xlsx" dari Sellout Konverter) ----------
   * Dipakai untuk SKU Best Sellout merek kompetitor (Lenovo, Acer, HP, MSI). */
  var DS_COLS = {
    date: /^Date$/i, code: /^Store Code$/i, brand: /^Brand$/i, qty: /^Sellout Qty$/i, rem: /^Remarks$/i,
    '?seg': /^Segment$/i, '?cpugpu': /^CPU\/GPU$/i, '?rem2': /^Remarks 2$/i
  };
  function dsSku(rem, brand) {
    var t = String(rem || '').split('|')[0].replace(/\(promotor\)/i, '').trim();
    var b = String(brand || '').trim(); if (b && t.toUpperCase().indexOf(b.toUpperCase() + ' ') === 0) t = t.slice(b.length + 1);
    return t.replace(/\s+/g, ' ').trim();
  }
  function dsCpu(rem, rem2, cg) {
    var all = String(rem || '') + ' | ' + String(rem2 || ''), m;
    if ((m = /\bCPU\s*:?\s+(?:Intel\s+|AMD\s+)?([^,|;]+)/i.exec(all))) return m[1].trim();
    var p = String(rem2 || '').split('|').map(function (x) { return x.trim(); });
    for (var i = 1; i < p.length; i++) if (/^(R\d|i\d|Core|Ultra|N\d{3}|Celeron|Ryzen|Athlon)/i.test(p[i])) return p[i];
    return String(cg == null ? '' : cg);
  }
  function parseDaily(rows, stores) {
    var codes = {}, out = [], dates = [];
    stores.forEach(function (s) { codes[s[0]] = 1; });
    rows.forEach(function (r) {
      var code = String(r.code || '').trim(), date = xdate(r.date), qty = Number(r.qty) || 0;
      if (!codes[code] || !date || qty <= 0 || /ACCY/i.test(String(r.seg || ''))) return;
      var sku = dsSku(r.rem, r.brand); if (!sku) return;
      var spec = String(r.rem2 || '') + ' ' + String(r.rem || ''), rh = ramHdd(spec), mm = /\b(\d{1,2})\s*\/\s*(\d{3,4}|[12])\s*(GB|TB)/i.exec(spec);
      if (mm) { if (!rh.ram) rh.ram = mm[1] + 'GB'; if (!rh.hdd) rh.hdd = mm[2] + mm[3].toUpperCase(); }
      out.push([date, code, String(r.brand || '').trim(), sku, dsCpu(r.rem, r.rem2, r.cpugpu), rh.ram, rh.hdd, qty]);
      dates.push(date);
    });
    dates.sort();
    return { rows: out, from: dates[0] || '', to: dates[dates.length - 1] || '' };
  }
  /* gabung file baru: tanggal yang ada di file baru menggantikan data lama di tanggal itu */
  function mergeDaily(old, add) {
    if (!old || !old.rows) return add;
    var newDates = {}; add.rows.forEach(function (r) { newDates[r[0]] = 1; });
    var rows = old.rows.filter(function (r) { return !newDates[r[0]]; }).concat(add.rows);
    var ds = rows.map(function (r) { return r[0]; }).sort();
    return { rows: rows, from: ds[0] || '', to: ds[ds.length - 1] || '' };
  }
  /* SKU terbanyak per merek (indeks SKU_BRANDS) di toko & rentang tanggal */
  function dsBest(ds, code, from, to) {
    var g = {}, units = 0;
    ds.rows.forEach(function (r) {
      if (r[1] !== code || r[0] < from || r[0] > to) return;
      var bi = SKU_BRANDS.findIndex(function (b) { return b.toLowerCase() === r[2].toLowerCase(); }); if (bi < 0) return;
      units += r[7];
      var k = bi + '|' + r[3].toUpperCase(), x = g[k] || (g[k] = { bi: bi, sku: r[3], cpu: r[4], ram: r[5], hdd: r[6], qty: 0 }); x.qty += r[7];
      if (!x.ram && r[5]) x.ram = r[5]; if (!x.hdd && r[6]) x.hdd = r[6];
    });
    var by = SKU_BRANDS.map(function () { return []; });
    Object.keys(g).forEach(function (k) { by[g[k].bi].push(g[k]); });
    by.forEach(function (l) { l.sort(function (a, b) { return b.qty - a.qty || (a.sku < b.sku ? -1 : 1); }); });
    return { units: units, byBrand: by };
  }

  global.VH = {
    DS_COLS: DS_COLS, parseDaily: parseDaily, mergeDaily: mergeDaily, dsBest: dsBest,
    IC_COLS: IC_COLS, icRange: icRange, icSpec: icSpec, parseIChannel: parseIChannel, icBestAsus: icBestAsus, icFl: icFl,
    parseFL: parseFL, matchStore: matchStore, flMonth: flMonth,
    bestSkus: bestSkus, soRange: soRange, ramHdd: ramHdd,
    notulenToActivities: notulenToActivities,
    BRANDS: BRANDS, SKU_BRANDS: SKU_BRANDS, FL_SLOTS: FL_SLOTS,
    search: search, parseMaster: parseMaster, todayStr: todayStr, excelDate: excelDate, fmtDate: fmtDate,
    shares: shares, shortName: shortName, emptyVisit: emptyVisit, workbook: workbook, norm: norm
  };
})(typeof window !== 'undefined' ? window : globalThis);
