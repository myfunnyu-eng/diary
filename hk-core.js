/* =====================================================================
 * hk-core.js : 구글시트·Apps Script 자리를 대신하는 부분
 *  - 표(시트)를 메모리에 두고, 바뀐 내용은 backend(파이어베이스)에 한 번에 저장
 *  - 화면의 google.script.run 호출을 받아 hk-server.js 의 함수를 실행
 * ===================================================================== */
(function (g) {
  'use strict';
  var HK = g.HK = g.HK || {};
  var TZ = 'Asia/Seoul';
  var CHUNK_CHARS = 200000; // Firestore 문서 1개 한도(1MB)보다 충분히 작게

  function pad(n) { return String(n).padStart(2, '0'); }
  function fmtDate(d, tz, f) {
    return String(f).replace('yyyy', d.getFullYear()).replace('MM', pad(d.getMonth() + 1)).replace('dd', pad(d.getDate()))
      .replace('HH', pad(d.getHours())).replace('mm', pad(d.getMinutes())).replace('ss', pad(d.getSeconds()));
  }
  function randomId(len, alphabet) {
    var bytes = new Uint8Array(len); g.crypto.getRandomValues(bytes);
    var out = ''; for (var i = 0; i < len; i++) out += alphabet[bytes[i] % alphabet.length];
    return out;
  }
  function uuid() {
    var h = randomId(32, '0123456789abcdef');
    return h.slice(0, 8) + '-' + h.slice(8, 12) + '-4' + h.slice(13, 16) + '-a' + h.slice(17, 20) + '-' + h.slice(20);
  }
  function hash(str) { // 내용 지문 (53비트)
    var h1 = 0xdeadbeef, h2 = 0x41c6ce57;
    for (var i = 0; i < str.length; i++) { var c = str.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36) + '-' + str.length.toString(36);
  }
  HK.util = { fmtDate: fmtDate, uuid: uuid, randomId: randomId, hash: hash };

  /* ---------- 칸 값의 저장 형식 ---------- */
  function encodeValue(v) { return v instanceof Date ? (isNaN(v.getTime()) ? '' : { $d: fmtDate(v, TZ, 'yyyy-MM-dd HH:mm:ss') }) : v; }
  function decodeValue(v) {
    if (v && typeof v === 'object' && v.$d) {
      var m = String(v.$d).match(/(\d+)-(\d+)-(\d+)(?:[ T](\d+):(\d+):(\d+))?/);
      return m ? new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)) : '';
    }
    return (v === null || v === undefined) ? '' : v;
  }
  function emptyRow() { return { v: [], f: null, b: null }; }
  function encodeRow(r) {
    var v = r.v.map(function (x) { return x === undefined ? '' : encodeValue(x); });
    while (v.length && v[v.length - 1] === '') v.pop();
    var hasF = r.f && Object.keys(r.f).length, hasB = r.b && Object.keys(r.b).length;
    if (!hasF && !hasB) return v;
    var o = { v: v }; if (hasF) o.f = r.f; if (hasB) o.b = r.b; return o;
  }
  function decodeRow(o) {
    if (Array.isArray(o)) return { v: o.map(decodeValue), f: null, b: null };
    return { v: (o.v || []).map(decodeValue), f: o.f ? Object.assign({}, o.f) : null, b: o.b ? Object.assign({}, o.b) : null };
  }
  function encodedRows(sheet) {
    var rows = sheet.data.map(encodeRow);
    while (rows.length) { var last = rows[rows.length - 1]; if (Array.isArray(last) && !last.length) rows.pop(); else break; }
    return rows;
  }
  // 시트 → 저장용 (행 묶음 문자열들)
  function serializeSheet(s) {
    var chunks = [], part = [], size = 0;
    encodedRows(s).forEach(function (row) {
      var str = JSON.stringify(row);
      if (part.length && size + str.length > CHUNK_CHARS) { chunks.push('[' + part.join(',') + ']'); part = []; size = 0; }
      part.push(str); size += str.length + 1;
    });
    if (part.length) chunks.push('[' + part.join(',') + ']');
    return { id: s.id, name: s.name, hidden: s.hidden, maxR: s.maxR, maxC: s.maxC, colFmt: s.colFmt, chunks: chunks };
  }
  function deserializeSheet(o) {
    var data = [];
    (o.chunks || []).forEach(function (c) { JSON.parse(c).forEach(function (r) { data.push(decodeRow(r)); }); });
    return { id: o.id || uuid(), name: o.name, hidden: !!o.hidden, maxR: Math.max(o.maxR || 1000, data.length), maxC: o.maxC || 26, colFmt: Object.assign({}, o.colFmt || {}), data: data };
  }

  /* ---------- 가상 스프레드시트 ---------- */
  function createBook() {
    var book = { sheets: [], tx: null };

    function touch(s) { // 처음 바꾸기 직전의 모습을 보관 (실패하면 되돌림)
      var tx = book.tx; if (!tx) return;
      tx.dirty = true;
      if (!tx.backup.has(s)) tx.backup.set(s, JSON.stringify(serializeSheet(s)));
    }
    function touchList() { var tx = book.tx; if (!tx) return; tx.dirty = true; if (!tx.list) tx.list = book.sheets.slice(); }

    function Sheet(s) { this.s = s; }
    function wrap(s) { return s._api || (Object.defineProperty(s, '_api', { value: new Sheet(s), enumerable: false }), s._api); }
    function lastRow(s) { for (var r = s.data.length; r > 0; r--) if (s.data[r - 1].v.some(function (x) { return x !== '' && x !== undefined; })) return r; return 0; }
    function lastCol(s) { var m = 0; s.data.forEach(function (row) { for (var i = row.v.length; i > m; i--) if (row.v[i - 1] !== '' && row.v[i - 1] !== undefined) { m = i; break; } }); return m; }
    function rowAt(s, r) { while (s.data.length < r) s.data.push(emptyRow()); return s.data[r - 1]; }
    function colNo(letters) { var n = 0; for (var i = 0; i < letters.length; i++) n = n * 26 + letters.charCodeAt(i) - 64; return n; }

    Sheet.prototype = {
      getName: function () { return this.s.name; },
      setName: function (n) { if (find(n) && find(n) !== this.s) throw new Error('같은 이름의 표가 있습니다: ' + n); touch(this.s); this.s.name = n; return this; },
      getLastRow: function () { return lastRow(this.s); },
      getLastColumn: function () { return lastCol(this.s); },
      getMaxRows: function () { return this.s.maxR; },
      getMaxColumns: function () { return this.s.maxC; },
      insertRowsAfter: function (after, n) {
        var s = this.s; touch(s);
        if (after < s.data.length) {
          var tmpl = s.data[after - 1], add = [];
          for (var i = 0; i < n; i++) add.push({ v: [], f: tmpl && tmpl.f ? Object.assign({}, tmpl.f) : null, b: tmpl && tmpl.b ? Object.assign({}, tmpl.b) : null });
          Array.prototype.splice.apply(s.data, [after, 0].concat(add));
        }
        s.maxR += n; return this;
      },
      insertColumnsAfter: function (after, n) {
        var s = this.s; touch(s);
        s.data.forEach(function (row) {
          if (row.v.length > after) { var args = [after, 0]; for (var i = 0; i < n; i++) args.push(''); Array.prototype.splice.apply(row.v, args); }
        });
        s.maxC += n; return this;
      },
      deleteRow: function (r) { var s = this.s; touch(s); if (r <= s.data.length) s.data.splice(r - 1, 1); s.maxR = Math.max(1, s.maxR - 1); return this; },
      appendRow: function (arr) { var r = lastRow(this.s) + 1; this.getRange(r, 1, 1, arr.length).setValues([arr]); return this; },
      getRange: function (r, c, nr, nc) {
        var s = this.s;
        if (typeof r === 'string') {
          var m = r.match(/^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/);
          if (!m) throw new Error('지원하지 않는 범위: ' + r);
          var c1 = colNo(m[1]), c2 = m[3] ? colNo(m[3]) : c1, whole = !m[2];
          var r1 = whole ? 1 : +m[2], r2 = whole ? s.maxR : (m[3] ? +m[4] : r1);
          return new Range(s, r1, c1, r2 - r1 + 1, c2 - c1 + 1, whole);
        }
        if (nr === undefined) nr = 1; if (nc === undefined) nc = 1;
        if (!(r >= 1 && c >= 1 && nr >= 1 && nc >= 1)) throw new Error('범위가 올바르지 않습니다. (' + [r, c, nr, nc].join(', ') + ')');
        return new Range(s, r, c, nr, nc, false);
      },
      getDataRange: function () { return this.getRange(1, 1, Math.max(1, lastRow(this.s)), Math.max(1, lastCol(this.s))); },
      setFrozenRows: function () { return this; }, setColumnWidth: function () { return this; },
      hideSheet: function () { touch(this.s); this.s.hidden = true; return this; },
      copyTo: function () {
        var o = serializeSheet(this.s); o.id = uuid();
        var base = this.s.name + '의 사본', name = base, i = 2;
        while (find(name)) name = base + ' ' + (i++);
        o.name = name; touchList();
        var copy = deserializeSheet(o); book.sheets.push(copy);
        if (book.tx) book.tx.created.add(copy);
        return wrap(copy);
      }
    };

    function isDateText(v) { return typeof v === 'string' && /^\d{4}[-.\/]\s?\d{1,2}[-.\/]\s?\d{1,2}/.test(v); }
    function sortKey(v) {
      if (v === '' || v === undefined) return [3, 0];
      if (v instanceof Date) return [0, v.getTime()];
      if (typeof v === 'number') return [0, v];
      if (isDateText(v)) { var m = v.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/); return [0, new Date(+m[1], +m[2] - 1, +m[3]).getTime()]; }
      return [1, String(v)];
    }

    function Range(s, r, c, nr, nc, wholeColumns) { this.s = s; this.r = r; this.c = c; this.nr = nr; this.nc = nc; this.whole = wholeColumns; }
    Range.prototype = {
      _get: function (fn) {
        var out = [];
        for (var i = 0; i < this.nr; i++) {
          var row = this.s.data[this.r + i - 1], line = [];
          for (var j = 0; j < this.nc; j++) line.push(fn(row, this.c + j - 1));
          out.push(line);
        }
        return out;
      },
      _set: function (fn) {
        var s = this.s; touch(s);
        s.maxR = Math.max(s.maxR, this.r + this.nr - 1); s.maxC = Math.max(s.maxC, this.c + this.nc - 1);
        for (var i = 0; i < this.nr; i++) {
          var row = rowAt(s, this.r + i);
          for (var j = 0; j < this.nc; j++) { var x = this.c + j - 1; while (row.v.length <= x) row.v.push(''); fn(row, x, i, j); }
        }
        return this;
      },
      _check: function (a) { var nc = this.nc; if (!a || a.length !== this.nr || a.some(function (x) { return x.length !== nc; })) throw new Error('값의 크기가 범위와 다릅니다.'); },
      _fmt: function (row, x) { return (row && row.f && row.f[x]) || this.s.colFmt[x] || 'General'; },
      _put: function (row, x, v) {
        if (v === null || v === undefined) v = '';
        if (v instanceof Date) v = new Date(v.getTime());
        else if (typeof v === 'string') {
          if (v.length > 50000) throw new Error('한 칸에 저장할 수 있는 글자 수(5만 자)를 넘었습니다. 내용이나 붙여 넣은 그림을 줄여 주세요.');
          if (v.indexOf("'=") === 0) v = v.slice(1);
          else if (this._fmt(row, x) !== '@') { // 구글시트처럼 숫자·참거짓·날짜 글자는 해당 형식으로 저장
            var d = v.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2})(?::(\d{2}))?)?$/);
            if (/^-?(0|[1-9]\d{0,14})(\.\d+)?$/.test(v)) v = Number(v);
            else if (/^(true|false)$/i.test(v)) v = v.toLowerCase() === 'true';
            else if (d && +d[2] >= 1 && +d[2] <= 12 && +d[3] >= 1 && +d[3] <= new Date(+d[1], +d[2], 0).getDate()) v = decodeValue({ $d: v });
          }
        }
        row.v[x] = v;
      },
      getValues: function () { return this._get(function (row, x) { var v = row ? row.v[x] : ''; return v === undefined ? '' : (v instanceof Date ? new Date(v.getTime()) : v); }); },
      getValue: function () { return this.getValues()[0][0]; },
      getDisplayValues: function () {
        return this.getValues().map(function (line) {
          return line.map(function (v) {
            if (v instanceof Date) return fmtDate(v, TZ, (v.getHours() || v.getMinutes() || v.getSeconds()) ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
            if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
            return String(v);
          });
        });
      },
      setValues: function (a) { this._check(a); var self = this; return this._set(function (row, x, i, j) { self._put(row, x, a[i][j]); }); },
      setValue: function (v) { var self = this; return this._set(function (row, x) { self._put(row, x, v); }); },
      getFormulasR1C1: function () { return this._get(function () { return ''; }); },
      setFormulaR1C1: function () { return this; },
      getNumberFormats: function () { var self = this; return this._get(function (row, x) { return self._fmt(row, x); }); },
      setNumberFormats: function (a) { this._check(a); return this._set(function (row, x, i, j) { (row.f || (row.f = {}))[x] = a[i][j]; }); },
      setNumberFormat: function (f) {
        var s = this.s;
        if (this.whole) { touch(s); for (var j = 0; j < this.nc; j++) s.colFmt[this.c + j - 1] = f; return this; }
        if (this.r <= 2 && this.nr > 100 && this.r + this.nr - 1 >= s.maxR) { // 사실상 열 전체
          touch(s);
          for (var k = 0; k < this.nc; k++) {
            var col = this.c + k - 1;
            for (var i = 0; i < s.data.length; i++) {
              var row = s.data[i];
              if (i + 1 < this.r) { if (!(row.f && row.f[col]) && (s.colFmt[col] || 'General') !== f) (row.f || (row.f = {}))[col] = s.colFmt[col] || 'General'; }
              else if (row.f) delete row.f[col];
            }
            s.colFmt[col] = f;
          }
          return this;
        }
        return this._set(function (row, x) { (row.f || (row.f = {}))[x] = f; });
      },
      getBackgrounds: function () { return this._get(function (row, x) { return (row && row.b && row.b[x]) || '#ffffff'; }); },
      setBackgrounds: function (a) { this._check(a); return this._set(function (row, x, i, j) { setBg(row, x, a[i][j]); }); },
      setBackground: function (color) { if (this.whole) return this; return this._set(function (row, x) { setBg(row, x, color); }); },
      setFontColor: function () { return this; }, setFontWeight: function () { return this; },
      breakApart: function () { return this; }, clearDataValidations: function () { return this; },
      clearContent: function () { return this._set(function (row, x) { row.v[x] = ''; }); },
      clear: function () { return this._set(function (row, x) { row.v[x] = ''; if (row.f) delete row.f[x]; if (row.b) delete row.b[x]; }); },
      copyTo: function (dest, opt) {
        var self = this;
        var src = this._get(function (row, x) { return { v: row && row.v[x] !== undefined ? row.v[x] : '', f: (row && row.f && row.f[x]) || self.s.colFmt[x] || null, b: (row && row.b && row.b[x]) || null }; });
        var target = new Range(dest.s, dest.r, dest.c, Math.max(this.nr, dest.nr), Math.max(this.nc, dest.nc), false);
        target._set(function (row, x, i, j) {
          var from = src[i % src.length][j % src[0].length];
          if (!(opt && opt.formatOnly)) row.v[x] = from.v instanceof Date ? new Date(from.v.getTime()) : from.v;
          if (from.f) (row.f || (row.f = {}))[x] = from.f; else if (row.f) delete row.f[x];
          setBg(row, x, from.b || '#ffffff');
        });
        return this;
      },
      sort: function (spec) {
        var s = this.s, self = this; touch(s);
        var key = (spec.column || this.c) - 1, asc = spec.ascending !== false;
        var items = this._get(function (row, x) { return { v: row ? row.v[x] : '', f: row && row.f ? row.f[x] : undefined, b: row && row.b ? row.b[x] : undefined }; });
        var keyAt = key - (this.c - 1);
        var order = items.map(function (line, i) { return { line: line, i: i, k: sortKey(line[keyAt] ? line[keyAt].v : '') }; });
        order.sort(function (a, b) {
          if (a.k[0] !== b.k[0]) return a.k[0] - b.k[0];
          var d = a.k[1] < b.k[1] ? -1 : (a.k[1] > b.k[1] ? 1 : 0);
          return (asc ? d : -d) || (a.i - b.i);
        });
        return self._set(function (row, x, i, j) {
          var c = order[i].line[j];
          row.v[x] = c.v === undefined ? '' : c.v;
          if (c.f !== undefined) (row.f || (row.f = {}))[x] = c.f; else if (row.f) delete row.f[x];
          setBg(row, x, c.b || '#ffffff');
        });
      }
    };
    function setBg(row, x, color) {
      if (!color || color === '#ffffff' || color === '#fff') { if (row.b) delete row.b[x]; return; }
      (row.b || (row.b = {}))[x] = color;
    }

    function find(name) { for (var i = 0; i < book.sheets.length; i++) if (book.sheets[i].name === name) return book.sheets[i]; return null; }

    book.api = {
      getSheetByName: function (n) { var s = find(n); return s ? wrap(s) : null; },
      getSheets: function () { return book.sheets.map(wrap); },
      insertSheet: function (n) {
        if (find(n)) throw new Error('같은 이름의 표가 있습니다: ' + n);
        touchList();
        var s = { id: uuid(), name: n, hidden: false, maxR: 1000, maxC: 26, colFmt: {}, data: [] };
        book.sheets.push(s); if (book.tx) { book.tx.created.add(s); }
        return wrap(s);
      },
      deleteSheet: function (api) { touchList(); var i = book.sheets.indexOf(api.s); if (i !== -1) book.sheets.splice(i, 1); },
      toast: function () {}
    };
    book.begin = function () { book.tx = { dirty: false, backup: new Map(), list: null, created: new Set() }; return book.tx; };
    book.rollback = function () {
      var tx = book.tx; if (!tx) return;
      if (tx.list) book.sheets = tx.list;
      tx.backup.forEach(function (json, s) {
        if (tx.created.has(s)) return;
        var old = deserializeSheet(JSON.parse(json));
        ['name', 'hidden', 'maxR', 'maxC', 'colFmt', 'data'].forEach(function (k) { s[k] = old[k]; });
      });
      book.tx = null;
    };
    book.end = function () { book.tx = null; };
    book.load = function (list) { book.sheets = (list || []).map(deserializeSheet); };
    book.serialize = function () { return book.sheets.map(serializeSheet); };
    return book;
  }
  HK.createBook = createBook;
  HK.serializeSheet = serializeSheet;

  /* ---------- 실행기 ---------- */
  // backend: load() → {rev, sheets, props, queue} | null,  commit(baseRev, state) → newRev (충돌이면 err.conflict)
  HK.createRuntime = function (options) {
    var backend = options.backend;
    var book = createBook();
    var state = { rev: 0, remoteRev: 0, forceStale: false, props: {}, queue: [] };
    var chain = Promise.resolve();
    var ctx = null; // 실행 중인 호출의 상태
    var listeners = [];
    var server = null;

    function enqueue(job) { var p = chain.then(job); chain = p.catch(function () {}); return p; }
    function notify() { listeners.forEach(function (f) { try { f(); } catch (e) {} }); }

    function services() {
      function props() {
        return {
          getProperty: function (k) { return Object.prototype.hasOwnProperty.call(state.props, k) ? state.props[k] : null; },
          setProperty: function (k, v) { state.props[k] = String(v); if (book.tx) book.tx.dirty = true; return this; },
          deleteProperty: function (k) { delete state.props[k]; if (book.tx) book.tx.dirty = true; return this; }
        };
      }
      var noCache = { get: function () { return null; }, getAll: function () { return {}; }, put: function () {}, putAll: function () {}, remove: function () {}, removeAll: function () {} };
      function unsupported() { throw new Error('파이어베이스 버전에서는 이 기능을 이렇게 호출할 수 없습니다.'); }
      var ui = { alert: function (m) { if (ctx) ctx.alerts.push(String(m)); }, createMenu: unsupported, prompt: unsupported };
      return {
        SpreadsheetApp: { getActiveSpreadsheet: function () { return book.api; }, flush: function () {}, getUi: function () { return ui; } },
        CacheService: { getScriptCache: function () { return noCache; } },
        LockService: { getScriptLock: function () { return { tryLock: function () { return true; }, releaseLock: function () {} }; } },
        Session: { getScriptTimeZone: function () { return TZ; } },
        Utilities: {
          formatDate: fmtDate, getUuid: uuid,
          DigestAlgorithm: { MD5: 'MD5' }, Charset: { UTF_8: 'UTF-8' },
          computeDigest: function (a, s) { return hash(String(s)); }, base64Encode: function (s) { return String(s); }
        },
        PropertiesService: { getDocumentProperties: props, getScriptProperties: props },
        CalendarApp: calendarApp(),
        // 외부 요청(AI): 처음에는 '필요함'을 표시하고 멈춘 뒤, 응답을 받아 같은 함수를 다시 실행
        UrlFetchApp: {
          fetch: function (url, opt) {
            opt = opt || {};
            var key = url + '\n' + (opt.payload || '');
            var hit = ctx && ctx.memo.get(key);
            if (!hit) { if (ctx) ctx.pendingFetch = { key: key, url: url, opt: opt }; throw new Error('HK_FETCH_PENDING'); }
            if (hit.error) throw new Error('외부 서버에 연결하지 못했습니다: ' + hit.error);
            return { getResponseCode: function () { return hit.status; }, getContentText: function () { return hit.text; } };
          }
        },
        ScriptApp: { getService: function () { return { getUrl: function () { return options.appUrl || ''; } }; }, requireAllScopes: function () {}, AuthMode: {} },
        HtmlService: {}, DriveApp: {},
        Logger: { log: function (m) { console.log(m); } }
      };
    }

    // 캘린더 변경은 '할 일 목록(queue)'에 적어 두었다가 저장이 끝난 뒤 실제로 반영
    function calendarApp() {
      var HOLIDAY = 'ko.south_korea#holiday@group.v.calendar.google.com';
      function ymd(d) { return fmtDate(d, TZ, 'yyyy-MM-dd'); }
      function parse(s) { var m = String(s).split('-'); return new Date(+m[0], +m[1] - 1, +m[2]); }
      function push(op) { op.opId = uuid(); state.queue.push(op); if (book.tx) book.tx.dirty = true; if (ctx) ctx.newOps.add(op.opId); return op; }
      function patch(eventId, field, value) {
        var op = state.queue.filter(function (o) { return o.op === 'patch' && o.eventId === eventId && ctx && ctx.newOps.has(o.opId); })[0] || push({ op: 'patch', eventId: eventId });
        op[field] = value;
      }
      function eventProxy(eventId) {
        return {
          getId: function () { return eventId; },
          setTitle: function (t) { patch(eventId, 'title', String(t)); return this; },
          setDescription: function (d) { patch(eventId, 'description', String(d)); return this; },
          setAllDayDate: function (d) { patch(eventId, 'date', ymd(d)); return this; },
          deleteEvent: function () { push({ op: 'delete', eventId: eventId }); }
        };
      }
      var classCalendar = {
        getId: function () { return state.props.CLASS_CALENDAR_ID || ''; },
        createAllDayEvent: function (title, date, opt) {
          var id = 'hk' + randomId(24, '0123456789abcdefghijklmnopqrstuv') + '@google.com';
          push({ op: 'create', eventId: id, title: String(title), date: ymd(date), description: (opt && opt.description) || '' });
          return eventProxy(id);
        },
        getEventById: function (id) { return id ? eventProxy(String(id)) : null; }
      };
      var holidays = {
        getTimeZone: function () { return TZ; },
        getEvents: function (start, end) {
          var list = []; try { list = JSON.parse(state.props.HOLIDAYS || '[]'); } catch (e) {}
          return list.filter(function (h) { return parse(h.e) > start && parse(h.s) < end; }).map(function (h) {
            return { getTitle: function () { return h.t; }, getDescription: function () { return h.d || ''; }, getStartTime: function () { return parse(h.s); }, getEndTime: function () { return parse(h.e); }, isAllDayEvent: function () { return true; } };
          });
        }
      };
      return { getCalendarById: function (id) { return id === HOLIDAY ? holidays : classCalendar; }, getCalendarsByName: function () { return [classCalendar]; }, createCalendar: function () { return classCalendar; }, Color: {}, classCalendar: classCalendar };
    }

    function reload() {
      return backend.load().then(function (data) {
        if (data) { book.load(data.sheets); state.rev = data.rev; state.props = data.props || {}; state.queue = data.queue || []; }
        else { book.load([]); state.rev = 0; state.props = {}; state.queue = []; }
        state.forceStale = false; state.remoteRev = state.rev;
        return data;
      });
    }

    // fn 을 실행하고 바뀐 것이 있으면 저장. 다른 기기가 먼저 저장했으면 새로 읽고 다시 실행
    function transact(fn) {
      var memo = new Map(), conflicts = 0, fetches = 0;
      function attempt() {
        return enqueue(function () {
          return (state.forceStale || state.remoteRev > state.rev ? reload() : Promise.resolve()).then(function () {
            var tx = book.begin(), propsBefore = JSON.stringify(state.props), queueBefore = JSON.stringify(state.queue);
            ctx = { memo: memo, pendingFetch: null, alerts: [], newOps: new Set() };
            var result, error = null, local = ctx;
            try { result = fn(server); result = result === undefined ? null : JSON.parse(JSON.stringify(result)); }
            catch (e) { error = e; }
            ctx = null;
            function undo() { book.rollback(); state.props = JSON.parse(propsBefore); state.queue = JSON.parse(queueBefore); }
            if (local.pendingFetch) { undo(); return { fetch: local.pendingFetch }; }
            if (error) { undo(); throw error; }
            if (!tx.dirty) { book.end(); return { result: result, alerts: local.alerts }; }
            return backend.commit(state.rev, { sheets: book.serialize(), props: state.props, queue: state.queue }).then(function (rev) {
              state.rev = rev; book.end(); notify();
              return { result: result, alerts: local.alerts, changed: true };
            }, function (e) {
              undo();
              if (e && e.conflict) { state.forceStale = true; return { retry: true }; }
              throw new Error('저장하지 못했습니다. 인터넷 연결을 확인해 주세요. (' + (e && e.message || e) + ')');
            });
          });
        }).then(function (out) {
          if (out.fetch) {
            if (++fetches > 6) throw new Error('외부 요청이 너무 많이 반복되었습니다.');
            // 응답을 기다리는 동안 다른 저장은 계속 처리됨
            return options.externalFetch(out.fetch.url, out.fetch.opt).then(function (res) { memo.set(out.fetch.key, res); return attempt(); });
          }
          if (out.retry) { if (++conflicts > 5) throw new Error('다른 기기에서 계속 저장 중입니다. 잠시 후 다시 시도해 주세요.'); return attempt(); }
          return out;
        });
      }
      return attempt();
    }

    var runtime = {
      book: book, state: state, handlers: {},
      onChange: function (f) { listeners.push(f); },
      start: function () {
        server = options.makeServer(services());
        runtime.server = server;
        return reload();
      },
      markStale: function (rev) { if (rev > state.remoteRev) state.remoteRev = rev; },
      // 캘린더에 반영을 마친 항목을 '할 일 목록'에서 지움
      removeOps: function (ids) {
        return transact(function () {
          var before = state.queue.length;
          state.queue = state.queue.filter(function (o) { return ids.indexOf(o.opId) === -1; });
          if (state.queue.length !== before) book.tx.dirty = true;
        });
      },
      transact: transact,
      // 화면에서 부른 서버 함수 실행
      // year: 이 호출에서 쓸 학년도(없으면 서버가 오늘 날짜의 학년도를 씀)
      call: function (name, args, year) {
        var copy = JSON.parse(JSON.stringify(args || []));
        if (runtime.handlers[name]) return Promise.resolve().then(function () { return runtime.handlers[name].apply(null, copy); });
        if (/_$/.test(name) || !server || typeof server[name] !== 'function') return Promise.reject(new Error('없는 기능입니다: ' + name));
        return transact(function (s) {
          if (s.hkSetCtxYear) s.hkSetCtxYear(year || null);
          try { return s[name].apply(null, JSON.parse(JSON.stringify(copy))); }
          finally { if (s.hkSetCtxYear) s.hkSetCtxYear(null); }
        }).then(function (o) { return o.result; });
      },
      /* ---------- 백업 · 가져오기 ---------- */
      exportBackup: function () {
        return transact(function () {
          return {
            format: 'hk-backup', version: 1, createdAt: fmtDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'),
            props: { CLASS_CALENDAR_ID: state.props.CLASS_CALENDAR_ID || '', CLASS_CALENDAR_NAME: state.props.CLASS_CALENDAR_NAME || '' },
            sheets: book.sheets.map(function (s) { return { name: s.name, hidden: s.hidden, maxR: s.maxR, maxC: s.maxC, colFmt: s.colFmt, rows: encodedRows(s) }; })
          };
        }).then(function (o) { return o.result; });
      },
      importBackup: function (data) {
        if (!data || data.format !== 'hk-backup' || !Array.isArray(data.sheets) || !data.sheets.length) return Promise.reject(new Error('이 앱의 백업(내보내기) 파일이 아닙니다.'));
        var seen = {};
        for (var i = 0; i < data.sheets.length; i++) {
          var s = data.sheets[i];
          if (!s || typeof s.name !== 'string' || !s.name || !Array.isArray(s.rows) || seen['$' + s.name]) return Promise.reject(new Error('파일 내용이 손상되었습니다.'));
          seen['$' + s.name] = true;
        }
        return transact(function () {
          book.tx.dirty = true; book.tx.list = book.sheets.slice();
          book.sheets = data.sheets.map(function (s) {
            var rows = s.rows.map(decodeRow);
            var sheet = { id: uuid(), name: s.name, hidden: !!s.hidden, maxR: Math.max(s.maxR || 1000, rows.length), maxC: s.maxC || 26, colFmt: s.colFmt || {}, data: rows };
            book.tx.created.add(sheet); return sheet;
          });
          var p = data.props || {};
          ['CLASS_CALENDAR_ID', 'CLASS_CALENDAR_NAME'].forEach(function (k) { if (p[k]) state.props[k] = String(p[k]); else delete state.props[k]; });
          state.queue = [];
          return data.sheets.length;
        }).then(function (o) { return o.result; });
      }
    };
    return runtime;
  };

  /* ---------- 저장소: 표를 여러 문서(조각)로 나눠 저장 ---------- */
  // db: getMeta(), getChunk(id), writeChunks([[id,str]]), deleteChunks(ids),
  //     transaction(fn(tx{getMeta,setMeta,setChunk,deleteChunk}))
  HK.createStore = function (db) {
    var cache = new Map(); // 조각 ID → 내용 (조각은 한 번 쓰면 바뀌지 않음)
    var current = null;    // 마지막으로 읽거나 쓴 목차
    function idsOf(meta) {
      var ids = [];
      if (!meta) return ids;
      (meta.sheets || []).forEach(function (s) { ids.push.apply(ids, s.chunks); });
      ids.push.apply(ids, meta.props || []); ids.push.apply(ids, meta.queue || []);
      return ids;
    }
    function split(str) { // 이모지처럼 두 글자로 된 문자가 조각 경계에서 갈라지지 않게 나눔
      var out = [];
      for (var i = 0; i < str.length;) {
        var end = Math.min(i + CHUNK_CHARS, str.length), c = str.charCodeAt(end - 1);
        if (end < str.length && c >= 0xd800 && c <= 0xdbff) end--;
        out.push(str.slice(i, end)); i = end;
      }
      return out;
    }
    function load(tries) {
      return db.getMeta().then(function (meta) {
        if (!meta) { current = null; return null; }
        var missing = idsOf(meta).filter(function (id) { return !cache.has(id); });
        return Promise.all(missing.map(function (id) {
          return db.getChunk(id).then(function (str) {
            if (typeof str !== 'string') { var e = new Error('저장된 자료 일부를 읽지 못했습니다. 새로고침해 주세요.'); e.missing = true; throw e; }
            cache.set(id, str);
          });
        })).then(function () {
          current = meta;
          function text(ids) { return (ids || []).map(function (id) { return cache.get(id); }).join(''); }
          return {
            rev: meta.rev,
            sheets: meta.sheets.map(function (s) { return { id: s.id, name: s.name, hidden: s.hidden, maxR: s.maxR, maxC: s.maxC, colFmt: JSON.parse(s.colFmt || '{}'), chunks: s.chunks.map(function (id) { return cache.get(id); }) }; }),
            props: JSON.parse(text(meta.props) || '{}'),
            queue: JSON.parse(text(meta.queue) || '[]')
          };
        }, function (e) {
          if (e.missing && (tries || 0) < 3) return load((tries || 0) + 1); // 읽는 사이에 다른 기기가 저장한 경우
          throw e;
        });
      });
    }
    function commit(baseRev, st) {
      var reuse = new Map(); idsOf(current).forEach(function (id) { if (cache.has(id)) reuse.set(cache.get(id), id); });
      var fresh = new Map();
      function put(str) {
        var id = reuse.get(str);
        if (!id) { id = randomId(24, '0123456789abcdefghijklmnopqrstuvwxyz'); reuse.set(str, id); fresh.set(id, str); }
        return id;
      }
      var meta = {
        rev: baseRev + 1, updatedAt: new Date().toISOString(),
        sheets: st.sheets.map(function (s) { return { id: s.id, name: s.name, hidden: !!s.hidden, maxR: s.maxR, maxC: s.maxC, colFmt: JSON.stringify(s.colFmt || {}), chunks: s.chunks.map(put) }; }),
        props: split(JSON.stringify(st.props)).map(put),
        queue: split(JSON.stringify(st.queue)).map(put)
      };
      var keep = new Set(idsOf(meta));
      var removed = Array.from(new Set(idsOf(current))).filter(function (id) { return !keep.has(id); });
      var entries = Array.from(fresh);
      var total = entries.reduce(function (n, e) { return n + e[1].length; }, 0);
      var separate = total > 1500000 || entries.length + removed.length > 300; // 한 번에 보내기에 큰 경우(가져오기 등)
      return (separate ? db.writeChunks(entries) : Promise.resolve()).then(function () {
        return db.transaction(function (tx) {
          return tx.getMeta().then(function (m) {
            if ((m ? m.rev : 0) !== baseRev) { var e = new Error('conflict'); e.conflict = true; throw e; }
            if (!separate) { entries.forEach(function (e) { tx.setChunk(e[0], e[1]); }); removed.forEach(function (id) { tx.deleteChunk(id); }); }
            tx.setMeta(meta);
          });
        });
      }).catch(function (err) {
        // 저장되지 않은 것이 확실할 때만 미리 올린 조각을 지움
        if (separate && err && err.conflict) db.deleteChunks(entries.map(function (e) { return e[0]; })).catch(function () {});
        throw err;
      }).then(function () {
        entries.forEach(function (e) { cache.set(e[0], e[1]); });
        removed.forEach(function (id) { cache.delete(id); });
        current = meta;
        if (separate && removed.length) db.deleteChunks(removed).catch(function () {});
        return meta.rev;
      });
    }
    return { load: function () { return load(0); }, commit: commit };
  };

  /* ---------- google.script.run 대신 ---------- */
  var resolveReady;
  HK.ready = new Promise(function (resolve) { resolveReady = resolve; });
  HK.setRuntime = function (rt) { HK.runtime = rt; resolveReady(rt); };

  function showFailure(name, err) {
    console.error(name, err);
    if (typeof g.showStatus === 'function') g.showStatus('⚠️ ' + (err && err.message || err), 'red');
  }
  // 학년도: withYear(y)로 정하지 않으면 화면에서 고른 학년도(g.HK_VIEW_YEAR), 그것도 없으면 오늘의 학년도
  function runner(ok, fail, userObject, year) {
    return new Proxy({}, {
      get: function (_, name) {
        if (name === 'withSuccessHandler') return function (f) { return runner(f, fail, userObject, year); };
        if (name === 'withFailureHandler') return function (f) { return runner(ok, f, userObject, year); };
        if (name === 'withUserObject') return function (u) { return runner(ok, fail, u, year); };
        if (name === 'withYear') return function (y) { return runner(ok, fail, userObject, y || null); };
        return function () {
          var args = Array.prototype.slice.call(arguments);
          var y = year !== undefined ? year : (g.HK_VIEW_YEAR || null);
          HK.ready.then(function (rt) { return rt.call(String(name), args, y); }).then(
            function (result) { if (ok) setTimeout(function () { ok(result, userObject); }, 0); },
            function (err) { setTimeout(function () { if (fail) fail(err, userObject); else showFailure(name, err); }, 0); });
        };
      }
    });
  }
  g.google = g.google || {};
  g.google.script = {
    get run() { return runner(); },
    url: { getLocation: function (cb) { var p = {}; new URLSearchParams((g.location && g.location.search) || '').forEach(function (v, k) { p[k] = v; }); cb({ parameter: p }); } }
  };
})(typeof window !== 'undefined' ? window : globalThis);
