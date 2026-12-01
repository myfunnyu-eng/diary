/* =====================================================================
 * hk-ui.js : 로그인 화면 · 구글 연결 표시 · 백업/가져오기
 * ===================================================================== */
(function (g) {
  'use strict';
  var HK = g.HK = g.HK || {};
  var app = null, gate = null, pill = null, pending = null, started = false, busy = false;
  var $ = function (id) { return document.getElementById(id); };
  function el(tag, attrs, text) { var e = document.createElement(tag); Object.keys(attrs || {}).forEach(function (k) { e.setAttribute(k, attrs[k]); }); if (text !== undefined) e.textContent = text; return e; }
  function toast(msg, color) { if (typeof g.showStatus === 'function') g.showStatus(msg, color); }

  var css = '#hkGate{position:fixed;inset:0;z-index:200000;background:#eef5f9;display:flex;align-items:center;justify-content:center;padding:20px;font-family:Pretendard,sans-serif}'
    + '#hkGate .box{background:#fff;border-radius:20px;box-shadow:0 10px 40px rgba(0,0,0,.12);padding:34px 30px;max-width:440px;width:100%;text-align:center;line-height:1.6}'
    + '#hkGate h2{margin:0 0 12px;font-size:1.35em}#hkGate p{white-space:pre-line;color:#475569;margin:0 0 18px;word-break:keep-all;overflow-wrap:anywhere}'
    + '#hkGate button{border:0;border-radius:12px;background:#4a90e2;color:#fff;font:700 1.05em Pretendard,sans-serif;padding:13px 24px;cursor:pointer}'
    + '#hkPill{position:fixed;left:12px;bottom:12px;z-index:150000;display:none;align-items:center;gap:8px;max-width:min(92vw,460px);background:#334155;color:#fff;border-radius:14px;padding:9px 12px;font:600 13px/1.45 Pretendard,sans-serif;box-shadow:0 6px 20px rgba(0,0,0,.2)}'
    + '#hkPill button{border:0;border-radius:9px;background:#fff;color:#334155;font:700 13px Pretendard,sans-serif;padding:6px 10px;cursor:pointer;white-space:nowrap}'
    + '@media print{#hkGate,#hkPill{display:none!important}}';

  function build() {
    if (gate || !document.body) return;
    document.head.appendChild(el('style', {}, css));
    gate = el('div', { id: 'hkGate' }); document.body.appendChild(gate);
    if (pending) { var p = pending; pending = null; showGate(p); } else showGate({ message: '불러오는 중입니다...' });
  }
  // o: {message, button, onClick}  /  null 이면 닫기
  function showGate(o) {
    if (o) started = started || !!o.fromAuth;
    if (!gate) { pending = o; if (!o && document.body) build(); return; }
    if (!o) { gate.style.display = 'none'; return; }
    gate.style.display = 'flex'; gate.innerHTML = '';
    var box = el('div', { class: 'box' });
    box.appendChild(el('h2', {}, '🏫 스마트 학급경영'));
    box.appendChild(el('p', { id: 'hkGateMsg' }, o.message));
    if (o.button) { var b = el('button', { type: 'button', id: 'hkGateBtn' }, o.button); b.onclick = o.onClick; box.appendChild(b); }
    gate.appendChild(box);
  }
  var closed = false;

  function pendingCount() { return app ? app.runtime.state.queue.length : 0; }
  function refresh() {
    if (!app) return;
    var connected = app.auth.hasToken(), n = pendingCount(), st = app.google.status;
    if (!pill) { pill = el('div', { id: 'hkPill', role: 'status' }); document.body.appendChild(pill); }
    var text = '', button = '', action = null;
    if (!connected) { text = n ? '📅 캘린더에 반영 대기 ' + n + '건' : '구글 캘린더 연결이 꺼져 있습니다'; button = '🔗 구글 연결'; action = connect; }
    else if (st.error && n) { text = '⚠️ 캘린더 반영 대기 ' + n + '건 · ' + st.error; button = '다시 시도'; action = function () { st.error = ''; app.google.flush(); }; }
    else if (n) text = '📅 구글 캘린더에 반영 중... ' + n + '건';
    else if (st.warning) { text = '⚠️ ' + st.warning; button = '확인'; action = function () { st.warning = ''; refresh(); }; }
    pill.innerHTML = '';
    if (text) { pill.appendChild(el('span', {}, text)); if (button) { var b = el('button', { type: 'button' }, button); b.onclick = action; pill.appendChild(b); } pill.style.display = 'flex'; }
    else pill.style.display = 'none';
    if ($('hkGoogleState')) {
      $('hkGoogleState').textContent = connected ? '🟢 구글 캘린더 연결됨' + (n ? ' (반영 대기 ' + n + '건)' : '') : '⚪ 구글 연결 필요' + (n ? ' (캘린더 반영 대기 ' + n + '건)' : '');
      $('hkConnect').textContent = connected ? '🔄 다시 연결' : '🔗 구글 연결';
    }
  }

  // 반드시 버튼을 누른 순간 바로 호출해야 팝업이 막히지 않음
  function connect() {
    return app.auth.connect().then(function () {
      app.google.status.error = ''; refresh();
      toast('✅ 구글에 연결했습니다.', 'green');
      return app.google.refreshHolidays().then(function (r) {
        if (r === 'first' && confirm('공휴일 정보를 처음 불러왔습니다. 달력에 반영하려면 새로고침해야 합니다. 지금 새로고침할까요?')) { location.reload(); return; }
        return app.google.flush();
      });
    }).catch(function (e) { alert('⚠️ 구글 연결에 실패했습니다.\n' + (e && e.message || e)); });
  }

  function syncEvents() {
    toast('캘린더 동기화를 준비합니다...', 'yellow');
    return app.runtime.transact(function (s) { s.syncEventsToCalendar(); return true; }).then(function (o) {
      var msg = (o.alerts || []).join('\n') || '동기화할 내용이 없습니다.';
      return app.google.flush().then(function () {
        var n = pendingCount();
        refresh();
        alert(msg + (n ? '\n\n아직 캘린더에 반영하지 못한 항목이 ' + n + '건 있습니다.\n' + (app.auth.hasToken() ? (app.google.status.error || '잠시 후 자동으로 다시 시도합니다.') : '[🔗 구글 연결]을 누르면 반영됩니다.') : '\n\n구글 캘린더에 반영했습니다.'));
        toast('✅ 동기화를 마쳤습니다.', 'green');
      });
    }).catch(function (e) { alert('⚠️ 동기화하지 못했습니다.\n' + (e && e.message || e)); });
  }

  function download(data) {
    var stamp = String(data.createdAt).replace(/\D/g, '').slice(0, 12);
    var url = URL.createObjectURL(new Blob([JSON.stringify(data)], { type: 'application/json' }));
    var a = el('a', { href: url, download: 'hk-backup-' + stamp + '.json' });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 60000);
  }
  function backup() { return app.runtime.exportBackup().then(function (d) { download(d); toast('⬇️ 백업 파일을 저장했습니다.', 'green'); return d; }); }

  function importFile(file) {
    if (!file || busy) return;
    file.text().then(function (text) {
      var data; try { data = JSON.parse(text.replace(/^﻿/, '')); } catch (e) { throw new Error('JSON 파일이 아니거나 내용이 잘렸습니다.'); }
      if (!data || data.format !== 'hk-backup' || !Array.isArray(data.sheets)) throw new Error('이 앱의 백업(내보내기) 파일이 아닙니다.');
      var rows = data.sheets.reduce(function (n, s) { return n + ((s.rows && s.rows.length) || 0); }, 0);
      if (!confirm('지금 저장된 자료를 모두 지우고 파일의 내용으로 바꿉니다.\n\n파일: ' + file.name + '\n만든 시각: ' + (data.createdAt || '-') + '\n표 ' + data.sheets.length + '개, 약 ' + rows + '줄\n\n계속할까요? (현재 자료는 먼저 백업 파일로 내려받습니다.)')) return;
      busy = true; showGate({ message: '자료를 가져오는 중입니다. 창을 닫지 마세요...' });
      var hasData = app.runtime.book.sheets.some(function (s) { return s.name === '학생명부' && s.data.length > 1; });
      return (hasData ? backup() : Promise.resolve())
        .then(function () { return app.runtime.importBackup(data); })
        .then(function () { return app.runtime.call('hkEnsureBase', []); })
        .then(function () { alert('✅ 가져왔습니다. 화면을 새로고침합니다.\n\n개인정보가 들어 있는 가져오기 파일은 안전한 곳에 보관하거나 지워 주세요.'); location.reload(); })
        .catch(function (e) { busy = false; showGate(null); throw e; });
    }).catch(function (e) { alert('⚠️ 가져오지 못했습니다.\n' + (e && e.message || e)); });
  }

  // a: { runtime, google, auth: {email, hasToken(), connect(), logout()} }
  function attach(a) {
    app = a;
    function on(id, fn) { var b = $(id); if (b) b.onclick = fn; }
    function loadName() { return a.runtime.call('hkCalendarInfo', []).then(function (i) { if ($('hkCalName')) $('hkCalName').value = i.name; }); }
    if ($('hkAccount')) $('hkAccount').textContent = '👤 ' + a.auth.email;
    on('hkLogout', function () { if (confirm('로그아웃할까요?')) a.auth.logout(); });
    on('hkConnect', connect);
    on('hkHoliday', function () {
      if (!a.auth.hasToken()) { alert('먼저 [🔗 구글 연결]을 눌러 주세요.'); return; }
      a.google.refreshHolidays(true).then(function (r) { alert(r ? '공휴일을 다시 받았습니다. 화면을 새로고침합니다.' : '받아 온 공휴일이 없습니다.'); if (r) location.reload(); }).catch(function (e) { alert('⚠️ ' + e.message); });
    });
    on('hkCalSave', function () {
      a.runtime.call('hkSetCalendarName', [$('hkCalName').value]).then(function (i) {
        $('hkCalName').value = i.name; toast('✅ 캘린더 이름을 저장했습니다.', 'green');
        alert('앞으로 일정은 [' + i.name + '] 캘린더에 반영됩니다.\n기존 일정을 이 캘린더에 올리려면 [학교행사 캘린더 동기화]를 눌러 주세요.');
      }).catch(function (e) { alert('⚠️ ' + e.message); });
    });
    on('hkSync', syncEvents);
    on('hkBackup', function () { backup().catch(function (e) { alert('⚠️ ' + e.message); }); });
    on('hkImport', function () { $('hkImportFile').value = ''; $('hkImportFile').click(); });
    if ($('hkImportFile')) $('hkImportFile').onchange = function () { importFile(this.files[0]); };
    a.runtime.onChange(function () { refresh(); setTimeout(function () { a.google.flush(); }, 50); });
    loadName(); refresh(); setInterval(refresh, 30000);
  }

  HK.ui = { showGate: showGate, attach: attach, refresh: refresh };
  g.HKApp = { syncEvents: syncEvents };
  // 화면 본문이 생기자마자 가림막을 보여 줌
  if (document.body) build();
  else {
    var watch = new MutationObserver(function () { if (document.body) { watch.disconnect(); build(); } });
    watch.observe(document.documentElement, { childList: true });
  }
  // 파이어베이스 파일을 불러오지 못한 경우 안내
  setTimeout(function () {
    if (!started) showGate({ message: '파이어베이스를 불러오지 못했습니다.\n인터넷 연결을 확인하고, 모든 파일이 올라가 있는지 확인해 주세요.', button: '새로고침', onClick: function () { location.reload(); } });
  }, 25000);
})(window);
