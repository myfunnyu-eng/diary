/* 표 ↔ 엑셀 파일 (데이터 관리의 학생명부·교과차시·학교행사)
 * 외부 라이브러리 없이 동작해요.
 * - hkSheetIO.write(grid, sheetName, headerRows) → .xlsx Blob
 * - hkSheetIO.read(file) → Promise<grid>  (.xlsx 또는 .csv, 첫 번째 시트)
 *   grid는 글자들의 2차원 배열이에요. 날짜 칸은 yyyy-mm-dd 글자로 바꿔요. */
(function () {
  'use strict';

  /* ---------------- 쓰기 ---------------- */
  function xml(s) {
    return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F1"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border/><border><left style="thin"><color rgb="FFB7C3D0"/></left><right style="thin"><color rgb="FFB7C3D0"/></right>' +
    '<top style="thin"><color rgb="FFB7C3D0"/></top><bottom style="thin"><color rgb="FFB7C3D0"/></bottom></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="49" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
    '<xf numFmtId="49" fontId="0" fillId="0" borderId="1" applyBorder="1" applyNumberFormat="1"><alignment vertical="center" wrapText="1"/></xf></cellXfs>' +
    '</styleSheet>';

  function sheetXml(grid, headerRows) {
    var width = grid.reduce(function (a, r) { return Math.max(a, r.length); }, 1);
    var widths = [];
    for (var c = 0; c < width; c++) {
      var w = 8;
      grid.forEach(function (r) { var v = String(r[c] == null ? '' : r[c]).split('\n')[0]; var n = 0; for (var i = 0; i < v.length; i++) n += v.charCodeAt(i) > 255 ? 2 : 1; w = Math.max(w, n + 2); });
      widths.push(Math.min(w, 50));
    }
    var cols = '<cols>' + widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>';
    var rows = grid.map(function (r, ri) {
      var st = ri < headerRows ? 1 : 2;
      var cells = '';
      for (var c = 0; c < width; c++) {
        var v = r[c] == null ? '' : String(r[c]); var ref = colName(c) + (ri + 1);
        cells += v === '' ? '<c r="' + ref + '" s="' + st + '"/>' : '<c r="' + ref + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + xml(v) + '</t></is></c>';
      }
      return '<row r="' + (ri + 1) + '">' + cells + '</row>';
    }).join('');
    var pane = headerRows ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="' + headerRows + '" topLeftCell="A' + (headerRows + 1) + '" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + pane + cols + '<sheetData>' + rows + '</sheetData></worksheet>';
  }

  function write(grid, sheetName, headerRows) {
    var name = xml(String(sheetName || 'Sheet1').replace(/[\\\/?*\[\]:]/g, ' ').slice(0, 31) || 'Sheet1');
    var files = [
      ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="' + name + '" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml', STYLES],
      ['xl/worksheets/sheet1.xml', sheetXml(grid, headerRows || 0)]
    ];
    return zip(files);
  }

  var CRC_T = (function () { var t = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; } return t; })();
  function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC_T[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0, now = new Date();
    var dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    var dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    files.forEach(function (f) {
      var name = enc.encode(f[0]), data = enc.encode(f[1]), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
      h.setUint16(10, dosTime, true); h.setUint16(12, dosDate, true); h.setUint32(14, crc, true);
      h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
      c.setUint16(12, dosTime, true); c.setUint16(14, dosDate, true); c.setUint32(16, crc, true);
      c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true);
      c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var cSize = central.reduce(function (s, p) { return s + p.length; }, 0);
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, cSize, true); e.setUint32(16, offset, true);
    return new Blob(parts.concat(central, [new Uint8Array(e.buffer)]), { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  /* ---------------- 읽기 ---------------- */
  function unzip(buf) {
    var dv = new DataView(buf), u8 = new Uint8Array(buf), eocd = -1;
    for (var i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) { if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; } }
    if (eocd < 0) throw new Error('엑셀(.xlsx) 파일이 아니거나 손상되었어요.');
    var count = dv.getUint16(eocd + 10, true), p = dv.getUint32(eocd + 16, true), out = {};
    var dec = new TextDecoder();
    for (var k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      var nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), lho = dv.getUint32(p + 42, true);
      var name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
      var dstart = lho + 30 + dv.getUint16(lho + 26, true) + dv.getUint16(lho + 28, true);
      out[name] = { method: method, data: u8.subarray(dstart, dstart + csize) };
      p += 46 + nlen + xlen + clen;
    }
    return out;
  }
  function inflate(entry) {
    if (entry.method === 0) return Promise.resolve(new TextDecoder().decode(entry.data));
    if (entry.method !== 8) return Promise.reject(new Error('지원하지 않는 압축 방식이에요.'));
    if (typeof DecompressionStream === 'undefined') return Promise.reject(new Error('이 브라우저는 엑셀 파일 읽기를 지원하지 않아요. 크롬 최신 버전에서 해 주세요.'));
    var ds = new DecompressionStream('deflate-raw');
    var stream = new Blob([entry.data]).stream().pipeThrough(ds);
    return new Response(stream).text();
  }
  function parseXml(text) { return new DOMParser().parseFromString(text, 'application/xml'); }
  function tags(node, name) { return Array.prototype.slice.call(node.getElementsByTagName(name)); }
  function textOf(node) { return tags(node, 't').map(function (t) { return t.textContent; }).join(''); }
  function colIndex(ref) { var m = /^([A-Z]+)/.exec(ref || ''), n = 0; if (!m) return -1; for (var i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64); return n - 1; }
  function pad(n) { return String(n).padStart(2, '0'); }
  function serialToYmd(v) {
    var ms = Math.round((Number(v) - 25569) * 86400000), d = new Date(ms);
    return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
  }

  function readXlsx(buf) {
    var z = unzip(buf);
    function get(path) { return z[path] ? inflate(z[path]) : Promise.resolve(null); }
    var sheetPath = 'xl/worksheets/sheet1.xml';
    return Promise.all([get('xl/workbook.xml'), get('xl/_rels/workbook.xml.rels')]).then(function (r) {
      if (r[0] && r[1]) {
        var first = tags(parseXml(r[0]), 'sheet')[0];
        var rid = first && (first.getAttribute('r:id') || first.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
        var rel = tags(parseXml(r[1]), 'Relationship').filter(function (x) { return x.getAttribute('Id') === rid; })[0];
        if (rel) { var t = rel.getAttribute('Target').replace(/^\//, ''); sheetPath = t.indexOf('xl/') === 0 ? t : 'xl/' + t; }
      }
      if (!z[sheetPath]) { var any = Object.keys(z).filter(function (k) { return /^xl\/worksheets\/[^/]+\.xml$/.test(k); }).sort()[0]; if (!any) throw new Error('시트를 찾지 못했어요.'); sheetPath = any; }
      return Promise.all([get(sheetPath), get('xl/sharedStrings.xml'), get('xl/styles.xml')]);
    }).then(function (r) {
      var shared = r[1] ? tags(parseXml(r[1]), 'si').map(textOf) : [];
      // 날짜 서식 찾기
      var dateXf = {};
      if (r[2]) {
        var st = parseXml(r[2]), custom = {};
        tags(st, 'numFmt').forEach(function (f) { custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode') || ''; });
        var xfsNode = tags(st, 'cellXfs')[0];
        if (xfsNode) tags(xfsNode, 'xf').forEach(function (xf, i) {
          var id = Number(xf.getAttribute('numFmtId') || 0), code = custom[id] || '';
          var isDate = (id >= 14 && id <= 17) || id === 22 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58) ||
            (code && /[yd]/i.test(code.replace(/\[[^\]]*\]|"[^"]*"/g, '')) && !/^[#0.,%]+$/.test(code));
          if (isDate) dateXf[i] = true;
        });
      }
      var grid = [];
      tags(parseXml(r[0]), 'row').forEach(function (rowEl, ri) {
        var rn = Number(rowEl.getAttribute('r')) || (ri + 1), line = [];
        tags(rowEl, 'c').forEach(function (c, ci) {
          var idx = colIndex(c.getAttribute('r')); if (idx < 0) idx = ci;
          var t = c.getAttribute('t'), vEl = tags(c, 'v')[0], v = vEl ? vEl.textContent : '';
          var out;
          if (t === 's') out = shared[Number(v)] || '';
          else if (t === 'inlineStr') out = textOf(c);
          else if (t === 'b') out = v === '1' ? 'TRUE' : 'FALSE';
          else if (t === 'str' || t === 'e') out = v;
          else if (v !== '' && dateXf[Number(c.getAttribute('s') || 0)] && !isNaN(Number(v))) out = serialToYmd(v);
          else if (v !== '' && !isNaN(Number(v))) out = String(Number(Number(v).toPrecision(15)));
          else out = v;
          while (line.length < idx) line.push('');
          line[idx] = out;
        });
        while (grid.length < rn - 1) grid.push([]);
        grid[rn - 1] = line;
      });
      return grid;
    });
  }

  function parseCsv(text) {
    text = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n');
    var rows = [], row = [], cell = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (q) { if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += ch; }
      else if (ch === '"' && cell === '') q = true;
      else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += ch;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }

  function clean(grid) {
    grid = grid.map(function (r) { return (r || []).map(function (v) { return v == null ? '' : String(v); }); });
    while (grid.length && !grid[grid.length - 1].some(function (v) { return v.trim(); })) grid.pop();
    var width = 0;
    grid.forEach(function (r) { for (var c = r.length - 1; c >= 0; c--) if (r[c].trim()) { width = Math.max(width, c + 1); break; } });
    return grid.map(function (r) { var x = r.slice(0, width); while (x.length < width) x.push(''); return x; });
  }

  function read(file) {
    var name = String(file && file.name || '').toLowerCase();
    if (/\.xls$/.test(name)) return Promise.reject(new Error('옛 엑셀 형식(.xls)은 읽지 못해요. 엑셀에서 [다른 이름으로 저장] → "Excel 통합 문서(.xlsx)"로 저장한 뒤 올려 주세요.'));
    return file.arrayBuffer().then(function (buf) {
      var u8 = new Uint8Array(buf);
      if (u8[0] === 0x50 && u8[1] === 0x4B) return readXlsx(buf).then(clean);
      // CSV: UTF-8이 아니면(한글 엑셀의 CSV) EUC-KR로 읽기
      var text = new TextDecoder('utf-8').decode(u8);
      if (text.indexOf('\uFFFD') !== -1) { try { text = new TextDecoder('euc-kr').decode(u8); } catch (e) {} }
      return clean(parseCsv(text));
    });
  }

  window.hkSheetIO = { write: write, read: read };
})();
