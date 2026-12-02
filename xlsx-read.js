/*
 * xlsx-read.js - pembaca file Excel (.xlsx) kecil tanpa library luar.
 * Unzip pakai DecompressionStream('deflate-raw') bawaan browser, XML pakai DOMParser.
 * XLSXR.read(arrayBuffer) -> Promise<[{ name, rows: [[nilai, ...], ...] }]>
 * Nilai: angka tetap angka (tanggal Excel = nomor seri), teks = string, kosong = null.
 */
(function (global) {
  'use strict';

  function u16(d, o) { return d.getUint16(o, true); }
  function u32(d, o) { return d.getUint32(o, true); }

  function inflate(bytes) {
    if (typeof DecompressionStream === 'undefined') return Promise.reject(new Error('Browser ini belum bisa membuka file Excel (DecompressionStream tidak ada). Coba Chrome terbaru.'));
    var stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).arrayBuffer().then(function (b) { return new Uint8Array(b); });
  }

  // daftar isi zip dari "central directory"
  function unzip(buf) {
    var d = new DataView(buf), n = buf.byteLength, eocd = -1;
    for (var i = n - 22; i >= Math.max(0, n - 70000); i--) { if (u32(d, i) === 0x06054b50) { eocd = i; break; } }
    if (eocd < 0) throw new Error('Bukan file .xlsx yang valid');
    var count = u16(d, eocd + 10), off = u32(d, eocd + 16), files = {}, dec = new TextDecoder();
    for (var k = 0; k < count; k++) {
      if (u32(d, off) !== 0x02014b50) break;
      var method = u16(d, off + 10), csize = u32(d, off + 20), nlen = u16(d, off + 28), xlen = u16(d, off + 30), clen = u16(d, off + 32), loc = u32(d, off + 42);
      var name = dec.decode(new Uint8Array(buf, off + 46, nlen));
      var start = loc + 30 + u16(d, loc + 26) + u16(d, loc + 28);
      files[name] = { method: method, data: new Uint8Array(buf, start, csize) };
      off += 46 + nlen + xlen + clen;
    }
    return files;
  }
  function text(files, name) {
    var f = files[name];
    if (!f) return Promise.resolve(null);
    var p = f.method === 0 ? Promise.resolve(f.data) : f.method === 8 ? inflate(f.data) : Promise.reject(new Error('Kompresi zip tidak dikenal'));
    return p.then(function (b) { return new TextDecoder().decode(b); });
  }
  function xml(s) { return new DOMParser().parseFromString(s, 'application/xml'); }
  function tags(node, name) { return node.getElementsByTagName(name); }
  function colIndex(ref) { var m = /^[A-Z]+/.exec(ref || ''), n = 0; if (!m) return -1; for (var i = 0; i < m[0].length; i++) n = n * 26 + m[0].charCodeAt(i) - 64; return n - 1; }

  function readSheet(doc, shared) {
    var rows = [];
    Array.prototype.forEach.call(tags(doc, 'row'), function (row) {
      var r = (+row.getAttribute('r') || rows.length + 1) - 1, out = [];
      Array.prototype.forEach.call(tags(row, 'c'), function (c, idx) {
        var t = c.getAttribute('t'), ci = colIndex(c.getAttribute('r')), v = tags(c, 'v')[0], val = null;
        if (ci < 0) ci = idx;
        if (t === 's') val = v ? shared[+v.textContent] : null;
        else if (t === 'inlineStr') val = Array.prototype.map.call(tags(c, 't'), function (x) { return x.textContent; }).join('');
        else if (t === 'str' || t === 'e') val = v ? v.textContent : null;
        else if (t === 'b') val = v ? v.textContent === '1' : null;
        else if (v) { var num = Number(v.textContent); val = isFinite(num) ? num : v.textContent; }
        if (val !== null && val !== '') out[ci] = val;
      });
      rows[r] = out;
    });
    for (var i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  function read(buf) {
    var files;
    try { files = unzip(buf); } catch (e) { return Promise.reject(e); }
    return Promise.all([text(files, 'xl/workbook.xml'), text(files, 'xl/_rels/workbook.xml.rels'), text(files, 'xl/sharedStrings.xml')]).then(function (r) {
      if (!r[0]) throw new Error('Bukan file Excel .xlsx');
      var wb = xml(r[0]), rels = {}, shared = [];
      if (r[1]) Array.prototype.forEach.call(tags(xml(r[1]), 'Relationship'), function (x) { rels[x.getAttribute('Id')] = x.getAttribute('Target'); });
      if (r[2]) Array.prototype.forEach.call(tags(xml(r[2]), 'si'), function (si) {
        shared.push(Array.prototype.map.call(tags(si, 't'), function (x) { return x.textContent; }).join(''));
      });
      var sheets = Array.prototype.map.call(tags(wb, 'sheet'), function (s) {
        var target = rels[s.getAttribute('r:id')] || '';
        var path = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
        return { name: s.getAttribute('name'), path: path };
      });
      return Promise.all(sheets.map(function (s) {
        return text(files, s.path).then(function (t) { return { name: s.name, rows: t ? readSheet(xml(t), shared) : [] }; });
      }));
    });
  }

  // CSV sederhana (pemisah , atau ; terdeteksi dari baris pertama)
  function readCsv(str) {
    var first = str.split(/\r?\n/)[0] || '', sep = (first.match(/;/g) || []).length > (first.match(/,/g) || []).length ? ';' : ',';
    var rows = [], row = [], cur = '', q = false;
    for (var i = 0; i < str.length; i++) {
      var ch = str[i];
      if (q) { if (ch === '"' && str[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; }
      else if (ch === '"') q = true;
      else if (ch === sep) { row.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && str[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; }
      else cur += ch;
    }
    if (cur || row.length) { row.push(cur); rows.push(row); }
    return [{ name: 'CSV', rows: rows.map(function (r) { return r.map(function (v) { v = v.trim(); return v === '' ? null : (/^-?\d+(\.\d+)?$/.test(v) ? Number(v) : v); }); }) }];
  }

  global.XLSXR = { read: read, readCsv: readCsv };
})(typeof window !== 'undefined' ? window : globalThis);
