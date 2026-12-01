/* =====================================================================
 * hk-extract.js : 공문 파일에서 글자 꺼내기 (모두 내 브라우저 안에서 처리)
 *  한글(.hwp, .hwpx) · 워드(.docx) · 텍스트(.txt)  /  PDF · 사진은 AI 가 직접 읽음
 * ===================================================================== */
(function (g) {
  'use strict';
  var HK = g.HK = g.HK || {};
  var MAX_INFLATED = 30 * 1024 * 1024;

  function fail(msg) { var e = new Error(msg); e.friendly = true; return e; }

  // 압축 풀기 (브라우저 내장 기능)
  function inflateRaw(bytes) {
    if (typeof g.DecompressionStream !== 'function') return Promise.reject(fail('이 브라우저는 파일 압축 풀기를 지원하지 않습니다. 최신 크롬·엣지를 사용해 주세요.'));
    var ds = new g.DecompressionStream('deflate-raw'), writer = ds.writable.getWriter();
    writer.write(bytes).catch(function () {}); writer.close().catch(function () {});
    var reader = ds.readable.getReader(), parts = [], total = 0;
    function done() {
      var out = new Uint8Array(total), p = 0;
      parts.forEach(function (c) { out.set(c, p); p += c.length; });
      return out;
    }
    function pump() {
      return reader.read().then(function (r) {
        if (r.done) return done();
        parts.push(r.value); total += r.value.length;
        if (total > MAX_INFLATED) { reader.cancel(); throw fail('파일 내용이 너무 큽니다.'); }
        return pump();
      }, function (e) { if (total) return done(); throw e; }); // 끝에 덧붙은 바이트가 있어도 읽은 만큼 사용
    }
    return pump();
  }

  /* ---------- ZIP (hwpx, docx) ---------- */
  function readZip(bytes) {
    var v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), eocd = -1;
    for (var i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) { if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; } }
    if (eocd < 0) throw fail('파일이 손상되었거나 형식이 다릅니다.');
    var count = v.getUint16(eocd + 10, true), p = v.getUint32(eocd + 16, true), entries = {};
    for (var n = 0; n < count && p + 46 <= bytes.length; n++) {
      if (v.getUint32(p, true) !== 0x02014b50) break;
      var method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true), nameLen = v.getUint16(p + 28, true);
      var extra = v.getUint16(p + 30, true), comment = v.getUint16(p + 32, true), local = v.getUint32(p + 42, true);
      var name = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nameLen));
      entries[name] = { method: method, size: size, local: local };
      p += 46 + nameLen + extra + comment;
    }
    return {
      names: Object.keys(entries),
      text: function (name) {
        var e = entries[name];
        if (!e) return Promise.resolve('');
        var start = e.local + 30 + v.getUint16(e.local + 26, true) + v.getUint16(e.local + 28, true);
        var data = bytes.subarray(start, start + e.size);
        var raw = e.method === 0 ? Promise.resolve(data) : e.method === 8 ? inflateRaw(data) : Promise.reject(fail('지원하지 않는 압축 방식입니다.'));
        return raw.then(function (b) { return new TextDecoder().decode(b); });
      }
    };
  }
  function unxml(s) {
    return s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|amp|quot|apos);/g, function (m, c) {
      if (c.charAt(0) === '#') { var n = c.charAt(1) === 'x' ? parseInt(c.slice(2), 16) : parseInt(c.slice(1), 10); return n <= 0x10ffff ? String.fromCodePoint(n) : ''; }
      return { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" }[c];
    });
  }
  // prefix: 'hp'(hwpx) 또는 'w'(docx). 글자 태그와 문단·탭·줄바꿈만 골라냄
  function xmlText(xml, prefix) {
    var re = new RegExp('<' + prefix + ':t(?:\\s[^>]*)?(?<!/)>([\\s\\S]*?)</' + prefix + ':t>|</' + prefix + ':p>|<' + prefix + ':(tab|lineBreak|br)\\b[^>]*/>', 'g');
    var out = '', m;
    while ((m = re.exec(xml))) {
      if (m[1] !== undefined) out += unxml(m[1].replace(/<[^>]*(?:tab)[^>]*>/g, '\t').replace(/<[^>]*(?:lineBreak)[^>]*>/g, '\n').replace(/<[^>]+>/g, ''));
      else if (m[2]) out += m[2] === 'tab' ? '\t' : '\n';
      else out += '\n';
    }
    return out;
  }
  function readHwpx(bytes) {
    var zip = readZip(bytes);
    var sections = zip.names.filter(function (n) { return /^Contents\/section\d+\.xml$/i.test(n); })
      .sort(function (a, b) { return parseInt(a.replace(/\D/g, ''), 10) - parseInt(b.replace(/\D/g, ''), 10); });
    if (!sections.length) throw fail('한글(hwpx) 본문을 찾지 못했습니다.');
    return Promise.all(sections.map(function (n) { return zip.text(n).then(function (x) { return xmlText(x, 'hp'); }); })).then(function (a) { return a.join('\n'); });
  }
  function readDocx(bytes) {
    return readZip(bytes).text('word/document.xml').then(function (x) {
      if (!x) throw fail('워드 본문을 찾지 못했습니다.');
      return xmlText(x, 'w');
    });
  }

  /* ---------- 한글 5.0 (.hwp) ---------- */
  function readCfb(bytes) {
    var v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length < 512 || v.getUint32(0, true) !== 0xE011CFD0) throw fail('한글(hwp) 파일 형식이 아닙니다.');
    var ss = 1 << v.getUint16(30, true), mss = 1 << v.getUint16(32, true), END = 0xFFFFFFFA;
    var cutoff = v.getUint32(56, true), maxSectors = Math.ceil(bytes.length / ss) + 1;
    function sector(n) { var s = (n + 1) * ss; if (s >= bytes.length) throw fail('한글 파일이 손상되었습니다.'); return bytes.subarray(s, Math.min(s + ss, bytes.length)); }
    var fatSectors = [];
    for (var i = 0; i < 109; i++) { var f = v.getUint32(76 + i * 4, true); if (f < END) fatSectors.push(f); }
    var difat = v.getUint32(68, true), guard = 0;
    while (difat < END && guard++ < maxSectors) {
      var ds = sector(difat), dv = new DataView(ds.buffer, ds.byteOffset, ds.byteLength);
      for (var j = 0; j < ss / 4 - 1; j++) { var x = dv.getUint32(j * 4, true); if (x < END) fatSectors.push(x); }
      difat = dv.getUint32(ss - 4, true);
    }
    var fat = [];
    fatSectors.forEach(function (n) {
      var s = sector(n), d = new DataView(s.buffer, s.byteOffset, s.byteLength);
      for (var k = 0; k + 4 <= s.length; k += 4) fat.push(d.getUint32(k, true));
    });
    function chain(start, table, read, unit, size) {
      var parts = [], n = start, total = 0, steps = 0;
      while (n < END && steps++ <= table.length && (size === undefined || total < size)) { var p = read(n); parts.push(p); total += p.length; n = table[n]; }
      var out = new Uint8Array(total), o = 0;
      parts.forEach(function (q) { out.set(q, o); o += q.length; });
      return size === undefined ? out : out.subarray(0, Math.min(size, total));
    }
    var dir = chain(v.getUint32(48, true), fat, sector, ss), entries = [];
    var dd = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
    for (var e = 0; e + 128 <= dir.length; e += 128) {
      var len = Math.max(0, Math.min(64, dd.getUint16(e + 64, true)) - 2);
      entries.push({
        name: new TextDecoder('utf-16le').decode(dir.subarray(e, e + len)), type: dir[e + 66],
        left: dd.getUint32(e + 68, true), right: dd.getUint32(e + 72, true), child: dd.getUint32(e + 76, true),
        start: dd.getUint32(e + 116, true), size: dd.getUint32(e + 120, true)
      });
    }
    if (!entries.length) throw fail('한글 파일이 손상되었습니다.');
    var root = entries[0], mini = null, miniFat = null;
    function stream(en) {
      if (en.size >= cutoff) return chain(en.start, fat, sector, ss, en.size);
      if (!mini) {
        mini = chain(root.start, fat, sector, ss, root.size);
        var mf = chain(v.getUint32(60, true), fat, sector, ss), md = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
        miniFat = []; for (var k = 0; k + 4 <= mf.length; k += 4) miniFat.push(md.getUint32(k, true));
      }
      return chain(en.start, miniFat, function (n) { return mini.subarray(n * mss, (n + 1) * mss); }, mss, en.size);
    }
    var files = {}, seen = {};
    (function walk(first, path) {
      var stack = [first];
      while (stack.length) {
        var id = stack.pop();
        if (id >= entries.length || seen[id]) continue;
        seen[id] = true;
        var en = entries[id];
        stack.push(en.left, en.right);
        if (en.type === 2) files[path + en.name] = en;
        else if (en.type === 1) walk(en.child, path + en.name + '/');
      }
    })(root.child, '');
    return { names: Object.keys(files), get: function (name) { return files[name] ? stream(files[name]) : null; } };
  }
  // 문단 글자 기록(UTF-16)에서 제어 문자를 걸러냄
  function paraText(view, from, len) {
    var out = '';
    for (var i = 0; i + 1 < len; i += 2) {
      var c = view.getUint16(from + i, true);
      if (c >= 32) out += String.fromCharCode(c);
      else if (c === 10 || c === 13) out += '\n';
      else if (c === 9) { out += '\t'; i += 14; }
      else if (c === 30 || c === 31) out += ' ';
      else if (c === 24) out += '-';
      else if (c === 0 || (c >= 25 && c <= 29)) continue;
      else i += 14; // 표·그림 등 8글자 길이의 제어 정보
    }
    return out;
  }
  function recordsText(data) {
    var v = new DataView(data.buffer, data.byteOffset, data.byteLength), p = 0, out = '';
    while (p + 4 <= data.length) {
      var h = v.getUint32(p, true), tag = h & 0x3ff, size = h >>> 20; p += 4;
      if (size === 0xfff) { if (p + 4 > data.length) break; size = v.getUint32(p, true); p += 4; }
      if (p + size > data.length) break;
      if (tag === 67) { var t = paraText(v, p, size); out += t.charAt(t.length - 1) === '\n' ? t : t + '\n'; }
      p += size;
    }
    return out;
  }
  function readHwp(bytes) {
    var cfb = readCfb(bytes), header = cfb.get('FileHeader');
    if (!header || new TextDecoder().decode(header.subarray(0, 17)) !== 'HWP Document File') throw fail('한글(hwp) 파일이 아니거나 아주 옛 형식입니다. PDF 로 저장해 올려 주세요.');
    var flags = new DataView(header.buffer, header.byteOffset, header.byteLength).getUint32(36, true);
    if (flags & 2) throw fail('암호가 걸린 한글 파일은 읽을 수 없습니다.');
    var preview = cfb.get('PrvText');
    var previewText = preview ? new TextDecoder('utf-16le').decode(preview) : '';
    function fromPreview() {
      if (!previewText.trim()) throw fail('이 한글 파일은 본문을 읽을 수 없습니다(배포용 문서 등). PDF 로 저장하거나 내용을 복사해 붙여넣어 주세요.');
      HK.extract.lastWarning = '본문 전체를 읽지 못해 앞부분(미리보기)만 읽었습니다.';
      return previewText;
    }
    if (flags & 4) return Promise.resolve().then(fromPreview); // 배포용 문서
    var sections = cfb.names.filter(function (n) { return /^BodyText\/Section\d+$/.test(n); })
      .sort(function (a, b) { return parseInt(a.replace(/\D/g, ''), 10) - parseInt(b.replace(/\D/g, ''), 10); });
    if (!sections.length) return Promise.resolve().then(fromPreview);
    return Promise.all(sections.map(function (n) {
      var raw = cfb.get(n);
      return (flags & 1 ? inflateRaw(raw) : Promise.resolve(raw)).then(recordsText);
    })).then(function (a) { var t = a.join('\n'); return t.trim() ? t : fromPreview(); }, fromPreview);
  }

  function decodeText(bytes) {
    try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch (e) { return new TextDecoder('euc-kr').decode(bytes); }
  }

  /* ---------- 파일 하나 → { kind: 'text', text } 또는 { kind: 'file', mime, b64 } ---------- */
  function toBase64(blob) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function () { resolve(String(r.result).split(',')[1] || ''); };
      r.onerror = function () { reject(fail('파일을 읽지 못했습니다.')); };
      r.readAsDataURL(blob);
    });
  }
  // 큰 사진은 글자가 읽히는 크기로 줄임
  function shrinkImage(file) {
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file), img = new Image();
      img.onload = function () {
        URL.revokeObjectURL(url);
        var scale = Math.min(1, 2200 / Math.max(img.width, img.height));
        var c = document.createElement('canvas'); c.width = Math.round(img.width * scale); c.height = Math.round(img.height * scale);
        var x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(img, 0, 0, c.width, c.height);
        resolve({ kind: 'file', mime: 'image/jpeg', b64: c.toDataURL('image/jpeg', 0.9).split(',')[1] });
      };
      img.onerror = function () { URL.revokeObjectURL(url); reject(fail('사진을 읽지 못했습니다. JPG 나 PNG 파일을 사용해 주세요.')); };
      img.src = url;
    });
  }
  function read(file) {
    var name = String(file.name || ''), ext = (name.split('.').pop() || '').toLowerCase();
    HK.extract.lastWarning = '';
    if (file.size > 20 * 1024 * 1024) return Promise.reject(fail(name + ': 20MB를 넘는 파일은 읽을 수 없습니다.'));
    if (ext === 'pdf') return toBase64(file).then(function (b64) { return { kind: 'file', mime: 'application/pdf', b64: b64 }; });
    if (/^(jpg|jpeg|png|webp|bmp|gif)$/.test(ext) || /^image\/(jpeg|png|webp)$/.test(file.type)) return shrinkImage(file);
    var reader = { hwp: readHwp, hwpx: readHwpx, docx: readDocx, txt: function (b) { return decodeText(b); } }[ext];
    if (!reader) return Promise.reject(fail(name + ': 읽을 수 없는 형식입니다. (한글, PDF, 사진, 워드, 텍스트만 가능)'));
    return file.arrayBuffer().then(function (buf) { return reader(new Uint8Array(buf)); }).then(function (text) {
      text = String(text).replace(/\u0000/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
      if (!text) throw fail(name + ': 글자를 찾지 못했습니다. 그림으로 된 문서라면 PDF 나 사진으로 올려 주세요.');
      return { kind: 'text', text: text, warning: HK.extract.lastWarning };
    }).catch(function (e) { throw e.friendly ? e : fail(name + ': 파일을 읽지 못했습니다. PDF 로 저장해 올려 주세요.'); });
  }

  /* ---------- 글자에서 공문번호·날짜·제목 찾기 (AI 없이) ---------- */
  function ymd(y, m, d) {
    var t = new Date(+y, +m - 1, +d);
    return t.getFullYear() === +y && t.getMonth() === +m - 1 && t.getDate() === +d ? y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2) : '';
  }
  function officialInfo(text) {
    var s = String(text || '').replace(/[－–—]/g, '-').replace(/ /g, ' ');
    function pick(word) {
      // 예) 시행 교육과정과-1234 (2026. 3. 5.)
      var re = new RegExp(word + '[ \\t]*[:：]?[ \\t]*([가-힣A-Za-z0-9·ㆍ()]{1,40}?-[ \\t]?\\d{1,7})[ \\t]*호?[ \\t\\n]*[(（]?[ \\t]*(20\\d\\d)[ \\t]*[.\\-/][ \\t]*(\\d{1,2})[ \\t]*[.\\-/][ \\t]*(\\d{1,2})', 'g');
      var m, last = null;
      while ((m = re.exec(s))) last = m; // 본문의 '관련' 보다 아래쪽(결재 정보)을 우선
      return last ? { number: last[1].replace(/[ \t]/g, ''), date: ymd(last[2], last[3], last[4]) } : { number: '', date: '' };
    }
    var spaced = function (w) { return w.split('').join('[ \\t]*'); };
    var out = pick(spaced('시행')), recv = pick(spaced('접수'));
    var title = /^[ \t]*제[ \t]*목[ \t]*[:：]?[ \t]*(.+)$/m.exec(s);
    var sender = /^[ \t]*([가-힣]{2,20}(?:교육청|교육지원청|교육부|교육연수원))(?:[ \t]*교육장)?[ \t]*$/m.exec(s);
    return { number: out.number, docDate: out.date, recvNumber: recv.number, recvDate: recv.date, title: title ? title[1].trim().slice(0, 300) : '', sender: sender ? sender[1] : '' };
  }
  // AI 에 보내기 전에 주민등록번호·휴대전화 번호는 가림
  function mask(text) {
    return String(text || '')
      .replace(/(?<!\d)\d{6}\s*-\s*[1-8]\d{6}(?!\d)/g, '[주민번호 가림]')
      .replace(/(?<!\d)01[016789][-.\s]?\d{3,4}[-.\s]?\d{4}(?!\d)/g, '[휴대전화 가림]');
  }

  HK.extract = { read: read, officialInfo: officialInfo, mask: mask, readZip: readZip, readCfb: readCfb, lastWarning: '' };
})(typeof window !== 'undefined' ? window : globalThis);
