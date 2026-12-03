/* 예산 장부 내보내기: 엑셀(.xlsx) 파일 / PDF(인쇄 창에서 PDF로 저장)
 * 외부 라이브러리 없이 동작해요. 화면에 보이는 표(bgState)를 그대로 내보내요. */
(function () {
  'use strict';

  var HEAD = ['연번', '사용일자', '분류', '사용내역', '구입처', '수량', '단가', '금액', '잔액', '링크'];

  /* ---------- 공통: 지금 표의 내용 모으기 ---------- */
  function collect() {
    // bgState·cacheData는 index.html에서 let으로 만든 전역 변수라 window.에 붙어 있지 않아요
    var st = (typeof bgState !== 'undefined') ? bgState : null;
    var cd = (typeof cacheData !== 'undefined') ? cacheData : null;
    var bName = st && st.bName;
    var budget = bName && cd && cd.budgetData && cd.budgetData[bName];
    if (!budget) { alert('먼저 내보낼 예산을 선택해 주세요.'); return null; }
    var active = document.activeElement;
    if (active && active.closest && active.closest('#budgetTableBody')) active.blur(); // 입력 중인 칸 반영
    var total = Number(budget.total) || 0, used = 0, rows = [];
    st.rows.forEach(function (r) {
      if (!r.saved && bgIsEmpty(r)) return;
      var sum = numOrBlank(r.sum);
      used += Number(sum) || 0;
      rows.push({
        no: rows.length + 1, date: r.date || '', category: r.category || '', item: r.item || '', vendor: r.vendor || '',
        qty: numOrBlank(r.qty), price: numOrBlank(r.price), sum: sum, remain: total - used, link: r.link || ''
      });
    });
    return { name: bName, total: total, used: used, remain: total - used, rows: rows };
  }
  function numOrBlank(v) { return (v === '' || v === null || v === undefined || isNaN(Number(v))) ? '' : Number(v); }
  function today() { var d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function pad(n) { return String(n).padStart(2, '0'); }
  function fmt(v) { return v === '' ? '' : Number(v).toLocaleString('ko-KR'); }
  function safeFile(s) { return String(s).replace(/[\\\/:*?"<>|]/g, '_').trim() || '예산'; }
  function xml(s) {
    return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ---------- 엑셀(.xlsx) 만들기 ---------- */
  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function cell(ref, v, style) {
    var s = style ? ' s="' + style + '"' : '';
    if (v === '' || v === null || v === undefined) return '<c r="' + ref + '"' + s + '/>';
    if (typeof v === 'number') return '<c r="' + ref + '"' + s + '><v>' + v + '</v></c>';
    return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + xml(v) + '</t></is></c>';
  }
  function row(n, cells, ht) {
    return '<row r="' + n + '"' + (ht ? ' ht="' + ht + '" customHeight="1"' : '') + '>' +
      cells.map(function (c, i) { return cell(colName(i) + n, c[0], c[1]); }).join('') + '</row>';
  }

  function sheetXml(d) {
    // 스타일 번호: 1 제목, 2 요약 이름, 3 요약 금액, 4 머리글, 5 글자칸, 6 숫자칸, 7 가운데칸, 8 합계 이름, 9 합계 숫자
    var out = [], r = 1;
    out.push(row(r++, [[d.name + ' 예산 장부', 1]], 28));
    out.push(row(r++, [['총 지급액', 2], [d.total, 3]]));
    out.push(row(r++, [['사용 금액', 2], [d.used, 3]]));
    out.push(row(r++, [['남은 잔액', 2], [d.remain, 3]]));
    out.push(row(r++, [['내보낸 날짜', 2], [today(), 0]]));
    r++;
    var headRow = r;
    out.push(row(r++, HEAD.map(function (h) { return [h, 4]; }), 22));
    d.rows.forEach(function (x) {
      out.push(row(r++, [[x.no, 7], [x.date, 7], [x.category, 5], [x.item, 5], [x.vendor, 5],
        [x.qty, 6], [x.price, 6], [x.sum, 6], [x.remain, 6], [x.link, 5]]));
    });
    out.push(row(r++, [['합계', 8], ['', 8], ['', 8], ['', 8], ['', 8], ['', 8], ['', 8], [d.used, 9], [d.remain, 9], ['', 8]]));
    var widths = [6, 12, 10, 30, 14, 7, 11, 12, 12, 30];
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="' + headRow + '" topLeftCell="A' + (headRow + 1) + '" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<cols>' + widths.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>' +
      '<sheetData>' + out.join('') + '</sheetData>' +
      '<mergeCells count="1"><mergeCell ref="A1:J1"/></mergeCells>' +
      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/>' +
      '</worksheet>';
  }

  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>' +
    '<fonts count="3"><font><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="11"/><name val="맑은 고딕"/></font><font><b/><sz val="15"/><name val="맑은 고딕"/></font></fonts>' +
    '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFDDE7F1"/><bgColor indexed="64"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
    '<border><left style="thin"><color rgb="FFB8C4D0"/></left><right style="thin"><color rgb="FFB8C4D0"/></right><top style="thin"><color rgb="FFB8C4D0"/></top><bottom style="thin"><color rgb="FFB8C4D0"/></bottom><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="10">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +                                                                       // 0
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +                                                         // 1 제목
    '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +                           // 2 요약 이름
    '<xf numFmtId="164" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>' +                 // 3 요약 금액
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 4 머리글
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' + // 5 글자
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>' + // 6 숫자
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' + // 7 가운데
    '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' + // 8 합계 이름
    '<xf numFmtId="164" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +   // 9 합계 숫자
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  function sheetName(s) { return (String(s).replace(/[\[\]:*?\/\\]/g, ' ').trim() || '예산').slice(0, 31); }

  function buildXlsx(d) {
    var files = [
      ['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<sheets><sheet name="' + xml(sheetName(d.name)) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml', STYLES],
      ['xl/worksheets/sheet1.xml', sheetXml(d)]
    ];
    return zip(files);
  }

  /* 압축 없이 묶는 간단한 ZIP 만들기 (xlsx는 ZIP 파일이에요) */
  var CRC_T = (function () { var t = new Uint32Array(256); for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1); t[n] = c >>> 0; } return t; })();
  function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC_T[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0;
    var now = new Date();
    var dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    var dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    files.forEach(function (f) {
      var name = enc.encode(f[0]), data = enc.encode(f[1]), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
      h.setUint16(10, dosTime, true); h.setUint16(12, dosDate, true); h.setUint32(14, crc, true);
      h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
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

  function download(blob, filename) {
    var url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = filename; a.style.display = 'none';
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 4000);
  }

  window.bgExportExcel = function () {
    var d = collect(); if (!d) return;
    try {
      download(buildXlsx(d), safeFile(d.name) + '_예산장부_' + today() + '.xlsx');
      if (window.showStatus) showStatus('📊 엑셀 파일을 내려받았어요.', 'green');
    } catch (err) { alert('엑셀 파일을 만들지 못했어요: ' + (err && err.message || err)); }
  };

  /* ---------- PDF: 인쇄용 화면을 만들어 인쇄 창 열기 ---------- */
  function h(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function printHtml(d) {
    var body = d.rows.map(function (x) {
      return '<tr><td class="c">' + x.no + '</td><td class="d">' + h(x.date) + '</td><td>' + h(x.category) + '</td><td>' + h(x.item) + '</td><td>' + h(x.vendor) +
        '</td><td class="n">' + fmt(x.qty) + '</td><td class="n">' + fmt(x.price) + '</td><td class="n">' + fmt(x.sum) +
        '</td><td class="n' + (x.remain < 0 ? ' neg' : '') + '">' + fmt(x.remain) + '</td><td class="lk">' + h(x.link) + '</td></tr>';
    }).join('') || '<tr><td colspan="10" class="c empty">아직 입력한 내역이 없어요.</td></tr>';
    return '<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><title>' + h(d.name) + ' 예산 장부</title><style>' +
      '@page { size: A4 landscape; margin: 12mm; }' +
      '* { -webkit-print-color-adjust: exact; print-color-adjust: exact; box-sizing: border-box; }' +
      'body { font-family: "Malgun Gothic","맑은 고딕","Apple SD Gothic Neo","Noto Sans KR",sans-serif; color: #1e293b; margin: 0; font-size: 10.5pt; }' +
      'h1 { font-size: 17pt; margin: 0 0 4px; } .meta { color: #64748b; font-size: 9pt; margin-bottom: 10px; }' +
      '.sum { display: flex; gap: 10px; margin-bottom: 12px; } .sum div { flex: 1; border: 1px solid #cbd5e1; border-radius: 8px; padding: 7px 10px; background: #f8fafc; }' +
      '.sum b { display: block; font-size: 13pt; margin-top: 2px; } .sum .u b { color: #d1566e; } .sum .r b { color: #2f8f6c; } .sum .r.neg b { color: #ef4444; }' +
      'table { width: 100%; border-collapse: collapse; table-layout: fixed; } thead { display: table-header-group; } tr { page-break-inside: avoid; }' +
      'th, td { border: 1px solid #b8c4d0; padding: 4px 6px; vertical-align: middle; word-break: break-all; }' +
      'th { background: #dde7f1; font-weight: 700; text-align: center; white-space: nowrap; }' +
      '.c { text-align: center; } .d { text-align: center; white-space: nowrap; } .n { text-align: right; white-space: nowrap; } .neg { color: #ef4444; } .lk { font-size: 8pt; color: #475569; }' +
      'tfoot td { background: #f1f5f9; font-weight: 800; } .empty { color: #94a3b8; padding: 16px; }' +
      '</style></head><body>' +
      '<h1>💰 ' + h(d.name) + ' 예산 장부</h1><div class="meta">출력일 ' + today() + ' · 총 ' + d.rows.length + '건</div>' +
      '<div class="sum"><div>총 지급액<b>₩' + fmt(d.total) + '</b></div><div class="u">사용 금액<b>₩' + fmt(d.used) + '</b></div>' +
      '<div class="r' + (d.remain < 0 ? ' neg' : '') + '">남은 잔액<b>₩' + fmt(d.remain) + '</b></div></div>' +
      '<table><colgroup><col style="width:4.5%"><col style="width:10%"><col style="width:9%"><col><col style="width:10%"><col style="width:5.5%"><col style="width:8.5%"><col style="width:9%"><col style="width:9%"><col style="width:13%"></colgroup>' +
      '<thead><tr>' + HEAD.map(function (x) { return '<th>' + x + '</th>'; }).join('') + '</tr></thead><tbody>' + body + '</tbody>' +
      '<tfoot><tr><td colspan="7" class="c">합계</td><td class="n">' + fmt(d.used) + '</td><td class="n' + (d.remain < 0 ? ' neg' : '') + '">' + fmt(d.remain) + '</td><td></td></tr></tfoot></table>' +
      '</body></html>';
  }

  window.bgExportPdf = function () {
    var d = collect(); if (!d) return;
    var old = document.getElementById('bgPrintFrame'); if (old) old.remove();
    var f = document.createElement('iframe');
    f.id = 'bgPrintFrame'; f.setAttribute('aria-hidden', 'true');
    f.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden;';
    document.body.appendChild(f);
    var doc = f.contentWindow.document;
    doc.open(); doc.write(printHtml(d)); doc.close();
    var go = function () {
      try { f.contentWindow.focus(); f.contentWindow.print(); }
      catch (err) { alert('인쇄 창을 열지 못했어요. 크롬이나 사파리에서 다시 해 주세요.'); }
    };
    setTimeout(go, 300);
    if (window.showStatus) showStatus('📄 인쇄 창에서 대상(프린터)을 "PDF로 저장"으로 고르세요.', 'green');
  };
})();
