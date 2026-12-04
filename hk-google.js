/* =====================================================================
 * hk-google.js : 구글 캘린더 · AI 서버와 통신
 * ===================================================================== */
(function (g) {
  'use strict';
  var HK = g.HK = g.HK || {};
  var CAL = 'https://www.googleapis.com/calendar/v3';
  var HOLIDAY = 'ko.south_korea#holiday@group.v.calendar.google.com';
  var enc = encodeURIComponent;

  // opts: runtime, getToken() → 문자열|null, expireToken(), fetch, onStatus()
  HK.createGoogle = function (opts) {
    var rt = opts.runtime;
    var doFetch = opts.fetch || function (u, o) { return g.fetch(u, o); };
    var flushing = false, again = false;
    var status = { error: '', warning: '' };
    function changed() { if (opts.onStatus) opts.onStatus(); }

    function needConnect(what) {
      var e = new Error(what + '에 구글 연결이 필요합니다. 화면 아래의 [🔗 구글 연결] 버튼을 누른 뒤 다시 시도해 주세요.');
      e.code = 'noToken'; return e;
    }
    // 구글 API 호출. 실패하면 status, reason 을 담은 오류
    function api(url, init) {
      var token = opts.getToken();
      if (!token) return Promise.reject(needConnect('이 작업'));
      init = init || {};
      var headers = Object.assign({ Authorization: 'Bearer ' + token }, init.headers || {});
      if (init.json !== undefined) { headers['Content-Type'] = 'application/json; charset=UTF-8'; init.body = JSON.stringify(init.json); delete init.json; }
      init.headers = headers;
      return doFetch(url, init).then(function (res) {
        if (res.ok) return res.status === 204 ? {} : res.text().then(function (t) { return t ? JSON.parse(t) : {}; });
        return res.text().then(function (t) {
          var reason = '', msg = t.slice(0, 200);
          try { var j = JSON.parse(t).error; msg = j.message || msg; reason = (j.errors && j.errors[0] && j.errors[0].reason) || j.status || ''; if (/SERVICE_DISABLED/.test(t)) reason = 'accessNotConfigured'; if (/ACCESS_TOKEN_SCOPE_INSUFFICIENT/.test(t)) reason = 'insufficientPermissions'; } catch (e) {}
          if (res.status === 401) { opts.expireToken(); throw needConnect('이 작업'); }
          var err = new Error(explain(res.status, reason, msg)); err.status = res.status; err.reason = reason; throw err;
        });
      });
    }
    function explain(code, reason, msg) {
      if (reason === 'accessNotConfigured') return 'Google Cloud 에서 Google Calendar API 를 [사용 설정]해 주세요. (설치 안내서 참고)';
      if (reason === 'insufficientPermissions') return '구글 연결 창에서 캘린더 권한이 허용되지 않았습니다. [🔗 구글 연결]을 다시 눌러 권한을 선택해 주세요.';
      return '구글 서버 오류(' + code + '): ' + msg;
    }

    /* ----- 캘린더 ----- */
    function nextDay(ymd) { var m = ymd.split('-'); var d = new Date(+m[0], +m[1] - 1, +m[2] + 1); return HK.util.fmtDate(d, '', 'yyyy-MM-dd'); }
    function calendarList(pageToken, found) {
      return api(CAL + '/users/me/calendarList?maxResults=250' + (pageToken ? '&pageToken=' + enc(pageToken) : '')).then(function (r) {
        var all = found.concat(r.items || []);
        return r.nextPageToken ? calendarList(r.nextPageToken, all) : all;
      });
    }
    function resolveCalendar() {
      return rt.call('hkCalendarInfo', []).then(function (info) {
        return calendarList('', []).then(function (list) {
          var byId = list.filter(function (c) { return info.id && c.id === info.id; })[0];
          if (byId) return byId.id;
          var byName = list.filter(function (c) { return c.summary === info.name && c.accessRole === 'owner'; })[0];
          var made = byName ? Promise.resolve(byName) : api(CAL + '/calendars', { method: 'POST', json: { summary: info.name, description: '하나로 학급경영 시스템에서 자동 생성된 학급 전용 캘린더입니다.', timeZone: 'Asia/Seoul' } });
          return made.then(function (c) { return rt.call('hkSetCalendarId', [c.id, info.name]).then(function () { return c.id; }); });
        });
      });
    }
    function eventBody(op) {
      var body = {};
      if (op.title !== undefined) body.summary = op.title;
      if (op.description !== undefined) body.description = op.description;
      if (op.date !== undefined) { body.start = { date: op.date, dateTime: null }; body.end = { date: nextDay(op.date), dateTime: null }; }
      return body;
    }
    function runOp(calId, op) {
      var base = CAL + '/calendars/' + enc(calId) + '/events';
      var own = /@google\.com$/.test(op.eventId);
      var find = own ? Promise.resolve(op.eventId.replace(/@google\.com$/, ''))
        : api(base + '?iCalUID=' + enc(op.eventId)).then(function (r) { return r.items && r.items[0] ? r.items[0].id : null; });
      return find.then(function (id) {
        function insert() {
          if (op.title === undefined || op.date === undefined) return {};
          var body = eventBody(op); delete body.start.dateTime; delete body.end.dateTime;
          if (id && /^[0-9a-v]{5,}$/.test(id)) body.id = id;
          return api(base, { method: 'POST', json: body }).catch(function (e) {
            if (e.status !== 409) throw e; // 이미 있는 ID(삭제했던 일정 등) → 되살려서 수정
            var again = eventBody(op); again.status = 'confirmed';
            return api(base + '/' + enc(id), { method: 'PATCH', json: again });
          });
        }
        if (op.op === 'create') return insert();
        if (!id) return {};
        if (op.op === 'delete') return api(base + '/' + enc(id), { method: 'DELETE' }).catch(function (e) { if (e.status !== 404 && e.status !== 410) throw e; });
        var body = eventBody(op); body.status = 'confirmed';
        return api(base + '/' + enc(id), { method: 'PATCH', json: body }).catch(function (e) { if (e.status !== 404 && e.status !== 410) throw e; return insert(); });
      });
    }
    function mustWait(e) {
      return e.code === 'noToken' || !e.status || e.status === 429 || e.status >= 500 ||
        /rateLimit|RateLimit|quota|accessNotConfigured|insufficientPermissions|RESOURCE_EXHAUSTED/.test(e.reason || '');
    }
    // 쌓여 있는 캘린더 변경을 차례대로 반영
    function flush() {
      if (flushing) { again = true; return Promise.resolve(); }
      if (!opts.getToken() || !rt.state.queue.length) { changed(); return Promise.resolve(); }
      flushing = true; status.error = '';
      var done = [], calId;
      function save() { if (!done.length) return Promise.resolve(); var ids = done; done = []; return rt.removeOps(ids); }
      var batch = rt.state.queue.slice();
      return resolveCalendar().then(function (id) {
        calId = id;
        return batch.reduce(function (p, op) {
          return p.then(function () {
            return runOp(calId, op).catch(function (e) {
              if (mustWait(e)) throw e;
              status.warning = '일정 1건은 캘린더에 반영하지 못해 건너뛰었습니다' + (op.title ? ' (' + op.title + ')' : '') + ': ' + e.message;
            }).then(function () { done.push(op.opId); if (done.length >= 20) return save(); changed(); });
          });
        }, Promise.resolve());
      }).catch(function (e) { status.error = e.message; }).then(save).catch(function (e) { status.error = e.message; }).then(function () {
        flushing = false; changed();
        if ((again || rt.state.queue.length) && !status.error) { again = false; if (rt.state.queue.length) return flush(); }
        again = false;
      });
    }

    /* ----- 공휴일: 하루에 한 번 받아 저장 ----- */
    function refreshHolidays(force) {
      if (!opts.getToken()) return Promise.resolve(false);
      var now = new Date(), today = HK.util.fmtDate(now, '', 'yyyy-MM-dd');
      return rt.call('hkHolidayStamp', []).then(function (stamp) {
        if (!force && stamp === today + ' v2') return false; // v2: 공휴일/기념일 구분 정보 포함
        var y = now.getFullYear();
        function page(token, acc) {
          var url = CAL + '/calendars/' + enc(HOLIDAY) + '/events?singleEvents=true&maxResults=2500&timeMin=' + enc((y - 1) + '-01-01T00:00:00+09:00') + '&timeMax=' + enc((y + 2) + '-01-01T00:00:00+09:00') + (token ? '&pageToken=' + enc(token) : '');
          return api(url).then(function (r) { var all = acc.concat(r.items || []); return r.nextPageToken ? page(r.nextPageToken, all) : all; });
        }
        return page('', []).then(function (items) {
          var list = items.filter(function (e) { return e.start && e.summary; }).map(function (e) {
            var s = e.start.date || String(e.start.dateTime).slice(0, 10);
            return { t: e.summary, s: s, e: (e.end && e.end.date) || nextDay(s), d: String(e.description || '').split('\n')[0].slice(0, 40) };
          }).sort(function (a, b) { return a.s < b.s ? -1 : a.s > b.s ? 1 : 0; });
          if (!list.length) return false;
          var first = !stamp;
          return rt.call('hkSetHolidays', [JSON.stringify(list), today + ' v2']).then(function () { return first ? 'first' : true; });
        });
      });
    }

    return { api: api, flush: flush, refreshHolidays: refreshHolidays, status: status };
  };

  // AI 서버 호출 (hk-server 의 UrlFetchApp 대신)
  HK.externalFetch = function (url, opt) {
    var headers = Object.assign({}, opt.headers || {});
    if (opt.contentType) headers['Content-Type'] = opt.contentType;
    var ctrl = new AbortController(), timer = setTimeout(function () { ctrl.abort(); }, 120000);
    return g.fetch(url, { method: (opt.method || 'get').toUpperCase(), headers: headers, body: opt.payload, signal: ctrl.signal }).then(function (res) {
      return res.text().then(function (text) { clearTimeout(timer); return { status: res.status, text: text }; });
    }).catch(function (e) { clearTimeout(timer); return { error: e && e.name === 'AbortError' ? '응답 시간이 너무 깁니다.' : (e.message || String(e)) }; });
  };
})(typeof window !== 'undefined' ? window : globalThis);
