/* =====================================================================
 * hk-work.js : 📁 업무 화면
 *  분류·업무명 → 공문·공문번호 → 단계별 일정·할 일·안내 → 보고·정산 → 되돌아보기
 * ===================================================================== */
var wk = {
  tasks: [], broken: [], loaded: false, loading: false, error: '', seq: 0,
  view: 'todo', year: 0, cat: '', status: 'active', q: '',
  edit: null,   // 편집 창: { task, isNew, dirty, busy, marks, banner }
  ai: null      // 공문 읽기 창: { files, busy, fromEditor }
};
var WK_CATS = ['교무', '연구', '생활', '안전', '행정', '방과후', '정보', '기타'];
var WK_MONTHS = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2];

/* ---------- 작은 도구 ---------- */
function wkEl(id) { return document.getElementById(id); }
function wkServer(fn, args) {
  return new Promise(function (resolve, reject) {
    var runner = google.script.run.withSuccessHandler(resolve).withFailureHandler(reject);
    runner[fn].apply(runner, args || []);
  });
}
function wkErr(e) { return e && e.message ? e.message : String(e); }
function wkId(prefix) { return prefix + '-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2, 10); }
function wkSchoolYear(dateStr) { var p = String(dateStr || getTodayStr()).split('-'); return Number(p[1]) < 3 ? Number(p[0]) - 1 : Number(p[0]); }
function wkDiff(a, b) {
  function t(s) { var p = s.split('-').map(Number); return Date.UTC(p[0], p[1] - 1, p[2]); }
  return Math.round((t(a) - t(b)) / 86400000);
}
function wkShort(d) {
  if (!d) return '';
  var p = d.split('-'), day = ['일', '월', '화', '수', '목', '금', '토'][new Date(+p[0], +p[1] - 1, +p[2]).getDay()];
  return (+p[0] !== new Date().getFullYear() ? p[0] + '. ' : '') + (+p[1]) + '.' + (+p[2]) + '.(' + day + ')';
}
function wkRange(s, e) { return s && e && s !== e ? wkShort(s) + ' ~ ' + wkShort(e) : wkShort(e || s); }
function wkWon(n) { return Number(n || 0).toLocaleString('ko-KR') + '원'; }
function wkNum(v) { var n = Number(String(v === undefined || v === null ? '' : v).replace(/[,\s원]/g, '')); return isFinite(n) ? n : 0; }
function wkCite(d) {
  var date = '';
  if (d.docDate) { var p = d.docDate.split('-'); date = '(' + p[0] + '. ' + (+p[1]) + '. ' + (+p[2]) + '.)'; }
  return '관련: ' + (d.sender ? d.sender + ' ' : '') + d.number + date;
}
function wkCopy(text) {
  function done() { showStatus('📋 복사했습니다: ' + (text.length > 40 ? text.slice(0, 40) + '…' : text), 'green'); }
  function old() {
    var t = document.createElement('textarea'); t.value = text; t.style.position = 'fixed'; t.style.opacity = '0';
    document.body.appendChild(t); t.select();
    var ok = false; try { ok = document.execCommand('copy'); } catch (e) {}
    t.remove(); if (ok) done(); else prompt('아래 내용을 복사해 주세요.', text);
  }
  if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, old); else old();
}
function wkTask(id) { return wk.tasks.filter(function (t) { return t.id === id; })[0]; }
function wkPut(task) {
  var i = wk.tasks.map(function (t) { return t.id; }).indexOf(task.id);
  if (i === -1) wk.tasks.push(task); else wk.tasks[i] = task;
}

/* ---------- 불러오기 ---------- */
function wkApply(data) {
  if (!data) return;
  wk.tasks = data.tasks || []; wk.broken = data.broken || []; wk.loaded = true; wk.error = '';
  wkRender();
}
function wkLoad(force) {
  if (!force && wk.loaded) { wkRender(); return; }
  if (wk.loading) return;
  wk.loading = true; wk.error = '';
  var seq = wk.seq;
  wkRender();
  wkServer('getWorkData').then(function (d) {
    wk.loading = false;
    if (seq !== wk.seq) { wkLoad(true); return; } // 그 사이 저장한 것이 있으면 다시 읽음
    wkApply(d);
  }).catch(function (e) { wk.loading = false; wk.error = wkErr(e); wkRender(); showStatus('⚠️ 업무를 불러오지 못했습니다.', 'red'); });
}

/* ---------- 일정 항목 ---------- */
function wkItems(t) {
  var list = [];
  t.steps.forEach(function (s) { list.push({ task: t, kind: 'step', id: s.id, title: s.title, start: s.start, date: s.end || s.start, done: s.done, todo: s.todo, message: s.message }); });
  t.reports.forEach(function (r) { list.push({ task: t, kind: 'report', id: r.id, title: '📤 보고: ' + r.title, start: '', date: r.due, done: r.done, todo: r.to ? '제출: ' + r.to : '', message: '' }); });
  if (t.budget.settleDue) list.push({ task: t, kind: 'settle', id: 'settle', title: '💰 정산 마감', start: '', date: t.budget.settleDue, done: t.budget.settled, todo: t.budget.memo, message: '' });
  return list;
}
function wkAllItems() { return wk.tasks.reduce(function (a, t) { return t.done ? a : a.concat(wkItems(t)); }, []); }
function wkByDate(a, b) { return (a.date || '9999') < (b.date || '9999') ? -1 : (a.date || '9999') > (b.date || '9999') ? 1 : 0; }
function wkBadge(item, base) {
  if (item.done || !item.date) return '';
  var d = wkDiff(item.date, base);
  if (d < 0) return '<span class="wk-badge late">지연 ' + (-d) + '일</span>';
  return '<span class="wk-badge' + (d <= 3 ? ' soon' : '') + '">' + (d === 0 ? 'D-DAY' : 'D-' + d) + '</span>';
}
function wkRow(item, base) {
  var e = escapeHtml;
  return '<div class="wk-row' + (item.done ? ' done' : '') + '">' +
    '<input type="checkbox" aria-label="완료" data-act="check" data-id="' + e(item.task.id) + '" data-kind="' + item.kind + '" data-item="' + e(item.id) + '"' + (item.done ? ' checked' : '') + '>' +
    '<div class="wk-row-body"><span class="wk-row-title">' + e(item.title) + '</span>' + wkBadge(item, base) +
    '<div class="wk-row-sub">' + (item.date ? '<span>' + e(wkRange(item.start, item.date)) + '</span>' : '<span>날짜 미정</span>') +
    '<button type="button" class="wk-link" data-act="open" data-id="' + e(item.task.id) + '">' + e(item.task.name) + '</button>' +
    (item.message ? '<button type="button" class="btn-xs" data-act="copy-msg" data-id="' + e(item.task.id) + '" data-item="' + e(item.id) + '">💬 안내문 복사</button>' : '') +
    '</div></div></div>';
}

/* ---------- 업무 탭 ---------- */
function wkRender() { wkRenderView(); wkRenderToday(); }
function wkRenderView() {
  var body = wkEl('wkBody'); if (!body) return;
  if (!wk.year) wk.year = wkSchoolYear();
  document.querySelectorAll('#work-view [data-act="view"]').forEach(function (b) { b.classList.toggle('active', b.dataset.view === wk.view); });
  wkRenderFilters();
  if (!wk.loaded) {
    body.innerHTML = wk.error ? '<div class="wk-empty">⚠️ 업무를 불러오지 못했습니다.<br>' + escapeHtml(wk.error) + '<br><button type="button" class="btn-xs" data-act="reload">다시 시도</button></div>' : '<div class="wk-empty">업무를 불러오는 중입니다... ⏳</div>';
    return;
  }
  var warn = wk.broken.length ? '<div class="wk-msg error">⚠️ 저장 내용이 손상되어 표시하지 못한 업무: ' + escapeHtml(wk.broken.join(', ')) + '</div>' : '';
  body.innerHTML = warn + { todo: wkViewTodo, list: wkViewList, year: wkViewYear, docs: wkViewDocs }[wk.view]();
}
function wkRenderFilters() {
  var years = {}; years[wkSchoolYear()] = 1; years[wkSchoolYear() + 1] = 1; years[wk.year] = 1;
  var cats = WK_CATS.slice();
  wk.tasks.forEach(function (t) { years[t.year] = 1; if (cats.indexOf(t.category) < 0) cats.push(t.category); });
  wkEl('wkYear').innerHTML = Object.keys(years).sort().reverse().map(function (y) { return '<option value="' + y + '"' + (+y === wk.year ? ' selected' : '') + '>' + y + '학년도</option>'; }).join('');
  wkEl('wkCat').innerHTML = '<option value="">전체 분류</option>' + cats.map(function (c) { return '<option' + (c === wk.cat ? ' selected' : '') + '>' + escapeHtml(c) + '</option>'; }).join('');
  wkEl('wkStatus').value = wk.status;
  var show = { todo: [], list: ['wkYear', 'wkCat', 'wkStatus', 'wkSearch'], year: ['wkYear', 'wkCat'], docs: ['wkSearch'] }[wk.view];
  ['wkYear', 'wkCat', 'wkStatus', 'wkSearch'].forEach(function (id) { wkEl(id).style.display = show.indexOf(id) >= 0 ? '' : 'none'; });
  wkEl('wkSearch').placeholder = wk.view === 'docs' ? '공문번호 · 제목 · 발신처 · 업무명 검색' : '업무명 · 단계 · 공문 검색';
}
function wkViewTodo() {
  var today = getTodayStr(), items = wkAllItems().filter(function (i) { return !i.done; }).sort(wkByDate);
  if (!items.length) return '<div class="wk-empty">' + (wk.tasks.length ? '남아 있는 일정이 없습니다. 👏' : '아직 등록한 업무가 없습니다.<br><b>[+ 새 업무]</b>로 1년 계획을 세우거나, 공문이 오면 <b>[📎 공문 읽어 넣기]</b>를 눌러 시작하세요.') + '</div>';
  var groups = [
    { name: '⚠️ 마감이 지났어요', cls: 'late', test: function (i, d) { return d < 0; } },
    { name: '🔥 오늘 ~ 7일 안', test: function (i, d) { return d >= 0 && d <= 7; } },
    { name: '▶️ 기간이 진행 중', test: function (i, d) { return d > 7 && i.start && i.start <= today; } },
    { name: '📌 8일 ~ 30일 안', test: function (i, d) { return d > 7 && d <= 30; } }
  ];
  var used = [], html = '';
  groups.forEach(function (g) {
    var list = items.filter(function (i) { return i.date && used.indexOf(i) < 0 && g.test(i, wkDiff(i.date, today)); });
    used = used.concat(list);
    if (list.length) html += '<div class="wk-group ' + (g.cls || '') + '"><h4>' + g.name + ' (' + list.length + ')</h4>' + list.map(function (i) { return wkRow(i, today); }).join('') + '</div>';
  });
  var later = items.filter(function (i) { return i.date && used.indexOf(i) < 0; }).length;
  var undated = items.filter(function (i) { return !i.date; });
  if (undated.length) html += '<div class="wk-group"><h4>❔ 날짜 미정 (' + undated.length + ')</h4>' + undated.map(function (i) { return wkRow(i, today); }).join('') + '</div>';
  if (later) html += '<p class="wk-hint">30일 뒤의 일정 ' + later + '건은 [🗓️ 연간 계획]에서 볼 수 있습니다.</p>';
  return html || '<div class="wk-empty">30일 안에 예정된 일정이 없습니다.' + (later ? '<br>이후 일정 ' + later + '건은 [🗓️ 연간 계획]에서 볼 수 있습니다.' : '') + '</div>';
}
function wkText(t) {
  return [t.name, t.category, t.overview].concat(t.steps.map(function (s) { return s.title + ' ' + s.todo; }), t.reports.map(function (r) { return r.title + ' ' + r.outNumber; }), t.docs.map(function (d) { return d.title + ' ' + d.number + ' ' + d.recvNumber + ' ' + d.sender; })).join(' ').toLowerCase();
}
function wkViewList() {
  var today = getTodayStr(), q = wk.q.trim().toLowerCase();
  var list = wk.tasks.filter(function (t) {
    return t.year === wk.year && (!wk.cat || t.category === wk.cat) && (wk.status === 'all' || (wk.status === 'done') === !!t.done) && (!q || wkText(t).indexOf(q) >= 0);
  });
  if (!list.length) return '<div class="wk-empty">' + wk.year + '학년도에 조건에 맞는 업무가 없습니다.</div>';
  function next(t) { return t.done ? null : wkItems(t).filter(function (i) { return !i.done && i.date; }).sort(wkByDate)[0] || null; }
  list.sort(function (a, b) { var x = next(a), y = next(b); return wkByDate({ date: x && x.date }, { date: y && y.date }) || a.name.localeCompare(b.name, 'ko'); });
  return '<div class="wk-cards">' + list.map(function (t) {
    var items = wkItems(t), done = items.filter(function (i) { return i.done; }).length, n = next(t);
    var late = n && n.date < today;
    return '<button type="button" class="wk-card' + (t.done ? ' done' : late ? ' late' : '') + '" data-act="open" data-id="' + escapeHtml(t.id) + '">' +
      '<span class="wk-chip">' + escapeHtml(t.category) + '</span> <span class="wk-chip">' + t.period + '</span>' + (t.done ? ' <span class="wk-badge">마무리</span>' : '') +
      '<b>' + escapeHtml(t.name) + '</b>' + (t.start || t.end ? '<small>' + escapeHtml(wkRange(t.start, t.end)) + '</small>' : '') +
      (items.length ? '<span class="wk-bar"><i style="width:' + Math.round(done / items.length * 100) + '%"></i></span><small>진행 ' + done + ' / ' + items.length + '</small>' : '') +
      (n ? '<small>다음: ' + escapeHtml(n.title) + ' ' + wkBadge(n, today) + '</small>' : '') +
      '<small>공문 ' + t.docs.length + '건' + (t.budget.amount !== '' ? ' · 예산 ' + wkWon(t.budget.amount) : '') + '</small></button>';
  }).join('') + '</div>';
}
// 업무 기간에 해당하는 달인지
function wkMonthOn(t, month) {
  var y = month >= 3 ? t.year : t.year + 1, key = y + '-' + String(month).padStart(2, '0');
  if (t.start || t.end) return (t.start || t.end).slice(0, 7) <= key && key <= (t.end || t.start).slice(0, 7);
  if (t.period === '연간') return true;
  if (t.period === '1학기') return month >= 3 && month <= 8;
  if (t.period === '2학기') return month >= 9 || month <= 2;
  return false;
}
function wkViewYear() {
  var tasks = wk.tasks.filter(function (t) { return t.year === wk.year && (!wk.cat || t.category === wk.cat); })
    .sort(function (a, b) { return (a.start || '9999').localeCompare(b.start || '9999') || a.name.localeCompare(b.name, 'ko'); });
  if (!tasks.length) return '<div class="wk-empty">' + wk.year + '학년도 업무가 없습니다.<br>[+ 새 업무]로 추가하거나, 지난 업무를 열어 [📑 다른 학년도로 복사]를 누르세요.</div>';
  var today = getTodayStr();
  function key(m) { return (m >= 3 ? wk.year : wk.year + 1) + '-' + String(m).padStart(2, '0'); }
  var all = tasks.reduce(function (a, t) { return a.concat(wkItems(t)); }, []).sort(wkByDate);
  var table = '<div class="wk-scroll"><table class="wk-year-table"><thead><tr><th>업무</th>' + WK_MONTHS.map(function (m) { return '<th class="' + (key(m) === today.slice(0, 7) ? 'now' : '') + '">' + m + '월</th>'; }).join('') + '</tr></thead><tbody>' +
    tasks.map(function (t) {
      return '<tr><td><button type="button" class="wk-link" data-act="open" data-id="' + escapeHtml(t.id) + '">' + (t.done ? '✅ ' : '') + escapeHtml(t.name) + '</button></td>' + WK_MONTHS.map(function (m) {
        var list = all.filter(function (i) { return i.task === t && i.date && i.date.slice(0, 7) === key(m); });
        var done = list.every(function (i) { return i.done; });
        return '<td class="' + (wkMonthOn(t, m) ? 'on' : '') + '">' + (list.length ? '<span class="wk-dot' + (done ? ' all-done' : '') + '" title="' + escapeHtml(list.map(function (i) { return wkShort(i.date) + ' ' + i.title; }).join('\n')) + '">' + list.length + '</span>' : '') + '</td>';
      }).join('') + '</tr>';
    }).join('') + '</tbody></table></div>';
  var months = WK_MONTHS.map(function (m) {
    var list = all.filter(function (i) { return i.date && i.date.slice(0, 7) === key(m); });
    return list.length ? '<div class="wk-month"><h4>' + m + '월</h4>' + list.map(function (i) { return wkRow(i, today); }).join('') + '</div>' : '';
  }).join('');
  var outside = all.filter(function (i) { return i.date && !WK_MONTHS.some(function (m) { return key(m) === i.date.slice(0, 7); }); });
  if (outside.length) months += '<div class="wk-month"><h4>다른 학년도 날짜 (확인 필요)</h4>' + outside.map(function (i) { return wkRow(i, today); }).join('') + '</div>';
  return table + '<div class="wk-months">' + months + '</div>';
}
function wkViewDocs() {
  function flat(v) { return String(v).replace(/[\s\-]+/g, '').toLowerCase(); } // 띄어쓰기·붙임표를 몰라도 찾도록
  var q = flat(wk.q), list = [];
  wk.tasks.forEach(function (t) { t.docs.forEach(function (d) { if (!q || flat([d.number, d.recvNumber, d.title, d.sender, t.name].join('|')).indexOf(q) >= 0) list.push({ t: t, d: d }); }); });
  if (!list.length) return '<div class="wk-empty">' + (q ? '검색 결과가 없습니다.' : '업무에 넣은 공문이 여기에 모입니다.<br>공문을 쓸 때 번호를 바로 찾아 복사할 수 있습니다.') + '</div>';
  list.sort(function (a, b) { return (b.d.docDate || b.d.recvDate || '').localeCompare(a.d.docDate || a.d.recvDate || ''); });
  var e = escapeHtml;
  return list.map(function (x) {
    var d = x.d, ref = ' data-id="' + e(x.t.id) + '" data-item="' + e(d.id) + '"';
    return '<div class="wk-docrow"><div><span class="wk-num">' + e(d.number || '(번호 없음)') + '</span>' + e(d.docDate ? wkShort(d.docDate) : '') + '<div>' + e(d.title) + '</div>' +
      '<div class="wk-row-sub">' + (d.sender ? '<span>' + e(d.sender) + '</span>' : '') + (d.recvNumber ? '<span>접수 ' + e(d.recvNumber) + '</span>' : '') + '<button type="button" class="wk-link" data-act="open" data-id="' + e(x.t.id) + '">' + e(x.t.name) + '</button></div></div>' +
      (d.number ? '<div class="wk-btns"><button type="button" class="btn-xs" data-act="copy-num"' + ref + '>번호 복사</button><button type="button" class="btn-xs" data-act="copy-cite"' + ref + '>"관련" 문구 복사</button></div>' : '') + '</div>';
  }).join('');
}

/* ---------- 교무실의 업무 일정 ---------- */
function wkRenderToday() {
  var box = wkEl('wkToday'); if (!box) return;
  var date = (wkEl('dailyDate') && wkEl('dailyDate').value) || getTodayStr(), today = getTodayStr();
  if (!wk.loaded) {
    box.style.display = wk.error ? 'block' : 'none';
    box.innerHTML = wk.error ? '<button type="button" class="wk-alert" data-act="reload">⚠️ 업무 일정을 불러오지 못했습니다. 눌러서 다시 시도</button>' : '';
    return;
  }
  var items = wkAllItems().filter(function (i) { return i.date; }).sort(wkByDate);
  var now = items.filter(function (i) { return i.date === date || (i.start && i.start <= date && date <= i.date); });
  var soon = items.filter(function (i) { return !i.done && now.indexOf(i) < 0 && i.date > date && wkDiff(i.date, date) <= 7; });
  var late = items.filter(function (i) { return !i.done && i.date < today; }).length;
  box.style.display = now.length || soon.length || late ? 'block' : 'none';
  box.innerHTML = '<div class="wk-today-head"><span>📁 업무 일정</span><button type="button" class="btn-xs" data-act="go-work">업무 열기</button></div>' +
    (late ? '<button type="button" class="wk-alert" data-act="go-work">⚠️ 마감이 지난 업무 일정 ' + late + '건 — 눌러서 확인</button>' : '') +
    '<div class="wk-today-list">' + now.map(function (i) { return wkRow(i, date); }).join('') +
    (soon.length ? '<div class="wk-today-label">7일 안에 마감</div>' + soon.map(function (i) { return wkRow(i, date); }).join('') : '') + '</div>';
}

/* ---------- 편집 창 ---------- */
function wkBlank(year) {
  return { id: wkId('task'), year: year || wkSchoolYear(), category: '교무', name: '', period: '수시', start: '', end: '', overview: '', done: false, calendar: true,
    docs: [], steps: [], reports: [], budget: { amount: '', expenses: [], settleDue: '', settled: false, memo: '' }, review: { good: '', hard: '', next: '' }, prev: null, updatedAt: '' };
}
function wkOpen(task, isNew) {
  if (!wk.loaded) { alert('업무를 불러오는 중입니다. 잠시 후 다시 눌러 주세요.'); wkLoad(false); return false; }
  wk.edit = { task: JSON.parse(JSON.stringify(task || wkBlank(wk.view === 'todo' ? 0 : wk.year))), isNew: !task || !!isNew, dirty: false, busy: false, marks: {}, banner: '' };
  wkEl('wkModal').style.display = 'flex';
  wkRenderForm(); wkMsg('');
  wkEl('wkModal').querySelector('.modal-content').scrollTop = 0;
  return true;
}
function wkClose(force) {
  var ed = wk.edit;
  if (ed && ed.busy) return;
  if (!force && ed && ed.dirty && !confirm('저장하지 않은 내용이 있습니다. 저장하지 않고 닫을까요?')) return;
  wk.edit = null; wkEl('wkModal').style.display = 'none';
}
function wkMsg(text, isError, id) { var m = wkEl(id || 'wkMsg'); m.textContent = text || ''; m.classList.toggle('error', !!isError); }
function wkGet(obj, path) { return path.split('.').reduce(function (o, k) { return o == null ? o : o[k]; }, obj); }
function wkSet(obj, path, value) { var k = path.split('.'), last = k.pop(); (k.length ? wkGet(obj, k.join('.')) : obj)[last] = value; }

function wkField(label, path, opt) {
  opt = opt || {};
  var v = wkGet(wk.edit.task, path), e = escapeHtml;
  var attr = ' data-f="' + path + '"' + (opt.ph ? ' placeholder="' + e(opt.ph) + '"' : '') + (opt.max ? ' maxlength="' + opt.max + '"' : '');
  var input = opt.rows ? '<textarea rows="' + opt.rows + '"' + attr + '>' + e(v) + '</textarea>'
    : opt.options ? '<select' + attr + '>' + opt.options.map(function (o) { return '<option' + (o === v ? ' selected' : '') + '>' + e(o) + '</option>'; }).join('') + '</select>'
    : '<input type="' + (opt.type || 'text') + '"' + attr + ' value="' + e(v) + '"' + (opt.list ? ' list="' + opt.list + '"' : '') + (opt.mode ? ' inputmode="' + opt.mode + '"' : '') + '>';
  return '<label class="wk-field ' + (opt.cls || '') + (wk.edit.marks[path] ? ' wk-new' : '') + '"><span>' + e(label) + '</span>' + input + '</label>';
}
function wkCheck(label, path) { return '<label class="wk-check"><input type="checkbox" data-f="' + path + '"' + (wkGet(wk.edit.task, path) ? ' checked' : '') + '> ' + escapeHtml(label) + '</label>'; }
function wkRemoveBtn(list, i) { return '<button type="button" class="wk-x" data-act="remove" data-list="' + list + '" data-i="' + i + '" aria-label="삭제" title="삭제">✖</button>'; }
function wkItemClass(item) { return 'wk-item' + (wk.edit.marks[item.id] ? ' wk-new' : ''); }
function wkSection(n, title, buttons, body) { return '<section class="wk-sec" id="wkSec' + n + '"><div class="wk-sec-head"><h4>' + title + '</h4><div class="wk-btns">' + buttons + '</div></div>' + body + '</section>'; }
function wkAddBtn(list, label) { return '<button type="button" class="btn-xs" data-act="add" data-list="' + list + '">+ ' + label + '</button>'; }

function wkRenderForm() {
  var ed = wk.edit, t = ed.task, e = escapeHtml;
  var modal = wkEl('wkModal').querySelector('.modal-content'), top = modal.scrollTop;
  wkEl('wkModalTitle').textContent = ed.isNew ? '📁 새 업무' : '✏️ ' + t.name;
  wkEl('wkDelete').style.display = ed.isNew ? 'none' : '';
  wkEl('wkCopy').style.display = ed.isNew ? 'none' : '';
  var cats = WK_CATS.slice(); wk.tasks.forEach(function (x) { if (cats.indexOf(x.category) < 0) cats.push(x.category); });

  var s1 = '<datalist id="wkCats">' + cats.map(function (c) { return '<option value="' + e(c) + '"></option>'; }).join('') + '</datalist><div class="wk-grid">' +
    wkField('업무 분류 (직접 입력 가능)', 'category', { list: 'wkCats', max: 30 }) + wkField('업무명 (필수)', 'name', { cls: 'wide', max: 200, ph: '예: 학생 안전교육' }) + '</div><div class="wk-grid">' +
    wkField('학년도', 'year', { type: 'number', cls: 'half' }) + wkField('기간', 'period', { options: ['연간', '1학기', '2학기', '수시'], cls: 'half' }) +
    wkField('시작일', 'start', { type: 'date', cls: 'half' }) + wkField('종료일', 'end', { type: 'date', cls: 'half' }) + '</div>' +
    wkField('업무 개요 · 메모', 'overview', { rows: 2, max: 3000 }) + wkCheck('📅 단계·보고·정산 마감일을 구글 캘린더에도 넣기', 'calendar');

  var s2 = t.docs.length ? t.docs.map(function (d, i) {
    var p = 'docs.' + i + '.';
    return '<div class="' + wkItemClass(d) + '"><div class="wk-grid">' + wkField('공문번호 (시행)', p + 'number', { ph: '예: 안전교육과-1234', max: 100 }) + wkField('시행일', p + 'docDate', { type: 'date', cls: 'half' }) + wkField('발신 기관', p + 'sender', { cls: 'half', max: 100 }) + wkRemoveBtn('docs', i) + '</div>' +
      '<div class="wk-grid">' + wkField('공문명', p + 'title', { cls: 'full', max: 300 }) + wkField('접수번호', p + 'recvNumber', { cls: 'half', max: 100 }) + wkField('접수일', p + 'recvDate', { type: 'date', cls: 'half' }) + '</div>' +
      wkField('핵심 내용', p + 'summary', { rows: 2, max: 2000 }) +
      '<div class="wk-btns"><button type="button" class="btn-xs" data-act="edit-copy-num" data-i="' + i + '">번호 복사</button><button type="button" class="btn-xs" data-act="edit-copy-cite" data-i="' + i + '">"관련" 문구 복사</button></div></div>';
  }).join('') : '<p class="wk-hint">공문이 올 때마다 여기에 쌓입니다. 파일을 읽어 넣으면 번호·일정·할 일이 자동으로 채워집니다.</p>';

  var s3 = t.steps.length ? t.steps.map(function (s, i) {
    var p = 'steps.' + i + '.';
    return '<div class="' + wkItemClass(s) + '"><div class="wk-item-top"><input type="checkbox" aria-label="완료" title="완료" data-f="' + p + 'done"' + (s.done ? ' checked' : '') + '><input type="text" aria-label="단계 이름" data-f="' + p + 'title" value="' + e(s.title) + '" maxlength="200" placeholder="단계 이름 (예: 계획 수립)">' + wkRemoveBtn('steps', i) + '</div>' +
      '<div class="wk-grid">' + wkField('시작일', p + 'start', { type: 'date', cls: 'half' }) + wkField('마감일', p + 'end', { type: 'date', cls: 'half' }) + '</div>' +
      wkField('할 일', p + 'todo', { rows: 2, max: 2000 }) +
      '<details' + (s.message ? ' open' : '') + '><summary>💬 안내 메시지 (학생·학부모·교직원에게 보낼 글)</summary>' + wkField('안내 메시지', p + 'message', { rows: 3, max: 3000 }) + '<button type="button" class="btn-xs" data-act="edit-copy-msg" data-i="' + i + '">안내문 복사</button></details></div>';
  }).join('') : '<p class="wk-hint">할 일을 순서대로 적어 두세요. (예: 계획 수립 → 안내 → 실시 → 결과 정리) 마감일이 있어야 알림과 캘린더에 표시됩니다.</p>';

  var reports = t.reports.map(function (r, i) {
    var p = 'reports.' + i + '.';
    return '<div class="' + wkItemClass(r) + '"><div class="wk-item-top"><input type="checkbox" aria-label="보고 완료" title="보고 완료" data-f="' + p + 'done"' + (r.done ? ' checked' : '') + '><input type="text" aria-label="보고 이름" data-f="' + p + 'title" value="' + e(r.title) + '" maxlength="200" placeholder="보고 이름 (예: 계획서 제출)">' + wkRemoveBtn('reports', i) + '</div>' +
      '<div class="wk-grid">' + wkField('보고 기한', p + 'due', { type: 'date', cls: 'half' }) + wkField('제출처 · 방법', p + 'to', { cls: 'half', max: 200 }) + wkField('보낸 공문번호', p + 'outNumber', { max: 100 }) + '</div>' + wkField('메모', p + 'memo', { rows: 1, max: 1000 }) + '</div>';
  }).join('');
  var expenses = t.budget.expenses.map(function (x, i) {
    var p = 'budget.expenses.' + i + '.';
    return '<div class="wk-grid">' + wkField('집행일', p + 'date', { type: 'date', cls: 'half' }) + wkField('내용', p + 'content', { cls: 'wide', max: 200 }) + wkField('금액(원)', p + 'amount', { mode: 'numeric', cls: 'half' }) + wkRemoveBtn('budget.expenses', i) + '</div>';
  }).join('');
  var s4 = (reports || '<p class="wk-hint">교육청 등에 제출·보고할 것이 있으면 추가하세요.</p>') +
    '<div class="wk-sec-head" style="margin-top:12px;"><b>💰 정산</b><div class="wk-btns">' + wkAddBtn('budget.expenses', '집행 내역') + '</div></div>' +
    '<div class="wk-grid">' + wkField('예산액(원)', 'budget.amount', { mode: 'numeric', cls: 'half' }) + wkField('정산 기한', 'budget.settleDue', { type: 'date', cls: 'half' }) + '</div>' + expenses +
    '<div class="wk-sum" id="wkSum"></div>' + wkCheck('정산 완료', 'budget.settled') + wkField('정산 메모', 'budget.memo', { rows: 1, max: 2000 });

  var prev = '';
  if (t.prev) {
    var r = t.prev.review || {};
    prev = '<div class="wk-prev"><b>📜 ' + e(t.prev.year) + '학년도 기록 (참고)</b>' + (r.good ? '\n👍 잘된 점: ' + e(r.good) : '') + (r.hard ? '\n😥 어려웠던 점: ' + e(r.hard) : '') + (r.next ? '\n➡️ 다음에는: ' + e(r.next) : '') +
      (t.prev.docs || []).map(function (d) { return '\n📄 ' + e(d.number || '') + ' ' + e(d.title || ''); }).join('') + '</div>';
  }
  var s5 = prev + wkField('👍 잘된 점', 'review.good', { rows: 2, max: 4000 }) + wkField('😥 어려웠던 점', 'review.hard', { rows: 2, max: 4000 }) + wkField('➡️ 다음에 할 때', 'review.next', { rows: 2, max: 4000 }) + wkCheck('✅ 이 업무를 마무리했습니다 (다가오는 일정에서 숨김)', 'done');

  wkEl('wkForm').innerHTML = (ed.banner ? '<div class="wk-banner">' + ed.banner + '</div>' : '') +
    wkSection(1, '① 업무 분류 · 업무명', '', s1) +
    wkSection(2, '② 공문 · 공문번호', '<button type="button" class="btn-xs" data-act="ai-edit">📎 공문 파일 읽기</button>' + wkAddBtn('docs', '직접 입력'), s2) +
    wkSection(3, '③ 단계별 일정 · 할 일 · 안내 메시지', '<button type="button" class="btn-xs" data-act="sort">날짜순 정렬</button>' + wkAddBtn('steps', '단계'), s3) +
    wkSection(4, '④ 보고 · 정산', wkAddBtn('reports', '보고'), s4) +
    wkSection(5, '⑤ 업무 후 되돌아보기', '', s5);
  wkSum();
  modal.scrollTop = top;
}
function wkSum() {
  var box = wkEl('wkSum'); if (!box || !wk.edit) return;
  var b = wk.edit.task.budget, used = b.expenses.reduce(function (n, x) { return n + wkNum(x.amount); }, 0), left = wkNum(b.amount) - used;
  box.innerHTML = b.amount === '' && !b.expenses.length ? '' : '집행 합계 ' + wkWon(used) + ' · <span class="' + (left < 0 ? 'minus' : '') + '">잔액 ' + wkWon(left) + '</span>';
}
function wkNewItem(list) {
  var id = wkId('w');
  if (list === 'docs') return { id: id, title: '', number: '', docDate: '', sender: '', recvNumber: '', recvDate: '', summary: '' };
  if (list === 'steps') return { id: id, title: '', start: '', end: '', todo: '', message: '', done: false };
  if (list === 'reports') return { id: id, title: '', due: '', to: '', outNumber: '', memo: '', done: false };
  return { id: id, date: '', content: '', amount: '' };
}
function wkBusy(on) {
  wk.edit.busy = on;
  wkEl('wkModal').querySelector('.modal-content').classList.toggle('busy', on);
  wkEl('wkForm').inert = on;
  ['wkSave', 'wkDelete', 'wkCopy'].forEach(function (id) { wkEl(id).disabled = on; });
}
function wkRun(label, task, after) {
  var ed = wk.edit;
  wkBusy(true); wkMsg(label); wk.seq++;
  task().then(function (result) { wk.seq++; wkBusy(false); wkMsg(''); after(result); }).catch(function (e) { wkBusy(false); if (wk.edit === ed) wkMsg('⚠️ ' + wkErr(e), true); });
}
function wkSave() {
  var ed = wk.edit; if (!ed || ed.busy) return;
  if (!String(ed.task.name).trim()) { wkMsg('⚠️ 업무명을 입력해 주세요.', true); var n = wkEl('wkForm').querySelector('[data-f="name"]'); n.scrollIntoView({ block: 'center' }); n.focus(); return; }
  // 날짜를 덜 입력한 칸은 빈 값으로 저장되므로 미리 알려 줌
  var half = Array.prototype.filter.call(wkEl('wkForm').querySelectorAll('input[type=date]'), function (i) { return i.validity && i.validity.badInput; })[0];
  if (half) { wkMsg('⚠️ 날짜를 끝까지 입력해 주세요.', true); half.focus(); return; }
  wkRun('저장하는 중...', function () { return wkServer('saveWorkTask', [Object.assign({ isNew: ed.isNew }, ed.task)]); }, function (saved) {
    wkPut(saved); wk.year = saved.year; ed.dirty = false; wkClose(true); wkRender();
    showStatus('✅ 업무를 저장했습니다.', 'green');
  });
}
function wkDelete() {
  var ed = wk.edit;
  if (!ed || ed.busy || !confirm("'" + ed.task.name + "' 업무를 삭제할까요?\n공문번호·일정 기록이 모두 지워지고, 캘린더에 넣은 일정도 삭제됩니다. 되돌릴 수 없습니다.")) return;
  wkRun('삭제하는 중...', function () { return wkServer('deleteWorkTask', [ed.task.id]); }, function () {
    wk.tasks = wk.tasks.filter(function (t) { return t.id !== ed.task.id; }); wkClose(true); wkRender();
    showStatus('🗑️ 업무를 삭제했습니다.', 'green');
  });
}
function wkCopyYear() {
  var ed = wk.edit; if (!ed || ed.busy) return;
  if (ed.dirty) { alert('먼저 [저장]을 눌러 주세요.'); return; }
  var answer = prompt('어느 학년도의 계획으로 복사할까요?\n\n단계·안내문·예산액은 복사하고 날짜는 해를 바꿉니다.\n공문번호·완료 표시·집행 내역은 비웁니다.', String(ed.task.year + 1));
  if (answer === null) return;
  var year = parseInt(answer, 10);
  if (!(year >= 2000 && year <= 2100)) { alert('학년도를 4자리 숫자로 입력해 주세요.'); return; }
  if (wk.tasks.some(function (t) { return t.year === year && t.name === ed.task.name; }) && !confirm(year + '학년도에 같은 이름의 업무가 이미 있습니다. 하나 더 만들까요?')) return;
  wkRun('복사하는 중...', function () { return wkServer('copyWorkTask', [ed.task.id, year]); }, function (copy) {
    wkPut(copy); wk.year = copy.year; wkRender(); wkOpen(copy);
    wk.edit.banner = '<b>' + year + '학년도 계획으로 복사했습니다.</b><br>요일이 달라지므로 날짜를 확인해 주세요. 확인한 뒤 [구글 캘린더에도 넣기]를 켜고 저장하면 캘린더에 올라갑니다.';
    wkRenderForm();
  });
}

/* ---------- 공문 읽기 ---------- */
function wkAiOpen(fromEditor) {
  if (!wk.loaded) { alert('업무를 불러오는 중입니다. 잠시 후 다시 눌러 주세요.'); wkLoad(false); return; }
  wk.ai = { files: [], busy: false, fromEditor: !!fromEditor };
  wkEl('wkAiTargetBox').style.display = fromEditor ? 'none' : '';
  var list = wk.tasks.filter(function (t) { return !t.done && t.year >= wkSchoolYear() - 1; }).sort(function (a, b) { return b.year - a.year || a.name.localeCompare(b.name, 'ko'); });
  wkEl('wkAiTarget').innerHTML = '<option value="">➕ 새 업무 만들기</option>' + list.map(function (t) { return '<option value="' + escapeHtml(t.id) + '">' + t.year + ' · ' + escapeHtml(t.name) + '</option>'; }).join('');
  wkEl('wkAiText').value = ''; wkEl('wkAiOk').checked = false; wkMsg('', false, 'wkAiMsg'); wkAiFiles(); wkAiBusy(false);
  wkEl('wkAi').style.display = 'flex';
}
function wkAiClose() { if (wk.ai && wk.ai.busy && !confirm('분석 중입니다. 닫으면 결과를 버립니다. 닫을까요?')) return; wk.ai = null; wkEl('wkAi').style.display = 'none'; }
function wkAiBusy(on) {
  if (wk.ai) wk.ai.busy = on;
  wkEl('wkAi').querySelector('.modal-content').classList.toggle('busy', on);
  wkEl('wkAiRun').disabled = on; wkEl('wkAiLocal').disabled = on;
}
function wkAiAdd(list) {
  if (!wk.ai || wk.ai.busy) return;
  Array.prototype.forEach.call(list || [], function (f) { if (!wk.ai.files.some(function (x) { return x.name === f.name && x.size === f.size; })) wk.ai.files.push(f); });
  wkAiFiles();
}
function wkAiFiles() {
  wkEl('wkAiFiles').innerHTML = wk.ai.files.map(function (f, i) { return '<div class="wk-file"><span>📄 ' + escapeHtml(f.name) + '</span><button type="button" class="wk-x" data-act="ai-remove" data-i="' + i + '" aria-label="빼기">✖</button></div>'; }).join('');
}
// 파일과 붙여넣은 글을 읽어 { texts: [], files: [], warnings: [], info }
function wkAiRead() {
  var out = { texts: [], files: [], warnings: [], info: null };
  var pasted = wkEl('wkAiText').value.trim();
  if (pasted) out.texts.push({ name: '붙여넣은 내용', text: pasted });
  return wk.ai.files.reduce(function (p, file) {
    return p.then(function () {
      return HK.extract.read(file).then(function (r) {
        if (r.kind === 'text') { out.texts.push({ name: file.name, text: r.text }); if (r.warning) out.warnings.push(file.name + ': ' + r.warning); }
        else out.files.push({ name: file.name, mime: r.mime, b64: r.b64 });
      });
    });
  }, Promise.resolve()).then(function () {
    // 번호가 있는 첫 번째 글을 본문 공문으로 봄
    var infos = out.texts.map(function (t) { return HK.extract.officialInfo(t.text); });
    out.info = infos.filter(function (i) { return i.number; })[0] || infos[0] || null;
    return out;
  });
}
function wkAiAnalyze(useAi) {
  var ai = wk.ai; if (!ai || ai.busy) return;
  if (!ai.files.length && !wkEl('wkAiText').value.trim()) { wkMsg('⚠️ 파일을 올리거나 내용을 붙여넣어 주세요.', true, 'wkAiMsg'); return; }
  if (useAi && !wkEl('wkAiOk').checked) { wkMsg('⚠️ 개인정보·비공개 내용이 없는지 확인하고 체크해 주세요.', true, 'wkAiMsg'); return; }
  var targetId = ai.fromEditor ? '' : wkEl('wkAiTarget').value;
  var target = ai.fromEditor ? wk.edit.task : targetId ? wkTask(targetId) : null;
  wkAiBusy(true); wkMsg('파일을 읽는 중...', false, 'wkAiMsg');
  wkAiRead().then(function (read) {
    if (wk.ai !== ai) return null;
    var info = read.info;
    if (!useAi) {
      if (!read.texts.length) throw new Error('PDF·사진은 AI 없이 읽을 수 없습니다. 한글 파일을 올리거나 내용을 붙여넣어 주세요.');
      if (!info.number && !info.title) throw new Error('공문번호와 제목을 찾지 못했습니다. [AI로 분석]을 쓰거나 업무 화면에서 직접 입력해 주세요.');
      var notes = info.number ? [] : ['공문번호를 찾지 못했습니다. 직접 입력해 주세요.'];
      if (read.files.length) notes.push('PDF·사진 ' + read.files.length + '개는 AI 없이 읽을 수 없어 건너뛰었습니다.');
      return { result: { doc: Object.assign({ summary: '' }, info), task: {}, steps: [], reports: [], budget: {}, notes: notes }, read: read };
    }
    wkMsg('AI가 공문을 읽는 중입니다... (길면 1~2분)', false, 'wkAiMsg');
    var text = read.texts.map(function (t) { return '--- ' + t.name + ' ---\n' + t.text; }).join('\n\n');
    if (text.length > 60000) read.warnings.push('내용이 길어 앞의 6만 글자만 AI가 읽었습니다.');
    return wkServer('analyzeWorkDoc', [{ year: target ? target.year : wkSchoolYear(), today: getTodayStr(), taskName: target ? target.name : '', existingSteps: target ? target.steps.map(function (s) { return s.title + (s.end ? '(' + s.end + ')' : ''); }) : [], text: HK.extract.mask(text), files: read.files }]).then(function (res) {
      if (!res || !res.success) throw new Error((res && res.msg) || 'AI 분석에 실패했습니다.');
      var d = res.result.doc;
      // 글자에서 직접 찾은 번호·날짜가 있으면 그 값을 우선 (AI 가 숫자를 틀릴 수 있음)
      if (info) ['number', 'docDate', 'recvNumber', 'recvDate'].forEach(function (k) {
        if (!info[k]) return;
        if (d[k] && d[k] !== info[k]) res.result.notes.push('번호·날짜가 AI 결과(' + d[k] + ')와 달라 파일에서 직접 찾은 값(' + info[k] + ')을 넣었습니다.');
        d[k] = info[k];
      });
      return { result: res.result, read: read };
    });
  }).then(function (out) {
    if (!out || wk.ai !== ai) return;
    wk.ai = null; wkEl('wkAi').style.display = 'none';
    if (!ai.fromEditor && !wkOpen(target, !target)) return;
    wkMerge(out.result, out.read.warnings, !target, useAi);
  }).catch(function (e) { if (wk.ai !== ai) return; wkAiBusy(false); wkMsg('⚠️ ' + wkErr(e).replace(/^⚠️\s*/, ''), true, 'wkAiMsg'); });
}
// 읽은 결과를 편집 창에 채움 (저장은 사용자가 확인한 뒤)
function wkMerge(r, warnings, isNewTask, useAi) {
  var ed = wk.edit, t = ed.task, marks = ed.marks, notes = (warnings || []).concat(r.notes || []);
  var doc = r.doc || {}, info = r.task || {}, added = { steps: 0, reports: 0 };
  function fill(path, value) { if (value !== undefined && value !== '' && value !== null && !wkGet(t, path)) { wkSet(t, path, value); marks[path] = true; } }
  if (isNewTask && !t.name) {
    fill('name', info.name || doc.title);
    if (info.category) { t.category = info.category; marks.category = true; }
    if (info.period) { t.period = info.period; marks.period = true; }
    var ref = info.start || (r.steps && r.steps[0] && (r.steps[0].end || r.steps[0].start)) || doc.docDate;
    if (ref) { t.year = wkSchoolYear(ref); marks.year = true; }
  }
  fill('start', info.start); fill('end', info.end); fill('overview', info.overview);
  if (t.start && t.end && t.start > t.end) { t.end = ''; }
  if (doc.number || doc.title) {
    var flat = function (s) { return String(s || '').replace(/\s/g, ''); };
    var same = doc.number && t.docs.filter(function (d) { return flat(d.number) === flat(doc.number); })[0];
    if (same) {
      ['title', 'docDate', 'sender', 'recvNumber', 'recvDate', 'summary'].forEach(function (k) { if (!same[k] && doc[k]) same[k] = doc[k]; });
      marks[same.id] = true; notes.push('이미 넣은 공문번호(' + doc.number + ')라서 새로 추가하지 않고 빈 칸만 채웠습니다.');
    } else {
      var item = wkNewItem('docs'); Object.keys(item).forEach(function (k) { if (k !== 'id' && doc[k]) item[k] = doc[k]; });
      t.docs.push(item); marks[item.id] = true;
    }
    wk.tasks.forEach(function (o) { if (o.id !== t.id && doc.number && o.docs.some(function (d) { return flat(d.number) === flat(doc.number); })) notes.push("같은 공문번호가 '" + o.name + "' 업무에도 있습니다."); });
  }
  [['steps', 'end'], ['reports', 'due']].forEach(function (pair) {
    var list = pair[0], dateKey = pair[1];
    (r[list] || []).forEach(function (x) {
      if (t[list].some(function (o) { return o.title.replace(/\s/g, '') === x.title.replace(/\s/g, '') && o[dateKey] === x[dateKey]; })) return;
      var item = wkNewItem(list); Object.keys(item).forEach(function (k) { if (k !== 'id' && k !== 'done' && x[k]) item[k] = x[k]; });
      t[list].push(item); marks[item.id] = true; added[list]++;
    });
  });
  var b = r.budget || {};
  fill('budget.amount', b.amount); fill('budget.settleDue', b.settleDue); fill('budget.memo', b.memo);
  if (b.amount && t.budget.amount !== b.amount) notes.push('공문의 예산액(' + wkWon(b.amount) + ')이 입력된 예산액과 다릅니다.');
  ed.dirty = true;
  ed.banner = '<b>' + (useAi ? '✨ AI가' : '🔢 파일에서') + ' 읽은 내용(노란 칸)을 넣었습니다.</b> 공문번호와 날짜를 <b>원문과 대조한 뒤 [💾 저장]</b>을 누르세요.' +
    '<br>추가: 단계 ' + added.steps + '개 · 보고 ' + added.reports + '개' + (notes.length ? '<ul>' + notes.map(function (n) { return '<li>' + escapeHtml(n) + '</li>'; }).join('') + '</ul>' : '');
  wkRenderForm(); wkMsg('아직 저장하지 않았습니다.');
  wkEl('wkModal').querySelector('.modal-content').scrollTop = 0;
}

/* ---------- 누르기·입력 처리 ---------- */
function wkOnClick(ev) {
  var b = ev.target.closest('[data-act]'); if (!b || b.disabled) return;
  var act = b.dataset.act, d = b.dataset, ed = wk.edit, t, item;
  if (act === 'check') return; // change 에서 처리
  if (act === 'view') { wk.view = d.view; wk.q = ''; wkEl('wkSearch').value = ''; wkRenderView(); }
  else if (act === 'reload') wkLoad(true);
  else if (act === 'new') wkOpen(null);
  else if (act === 'open') { t = wkTask(d.id); if (t) wkOpen(t); }
  else if (act === 'go-work') { wk.view = 'todo'; switchTab('work'); }
  else if (act === 'ai-new') wkAiOpen(false);
  else if (act === 'ai-edit') wkAiOpen(true);
  else if (act === 'ai-close') wkAiClose();
  else if (act === 'ai-remove') { wk.ai.files.splice(+d.i, 1); wkAiFiles(); }
  else if (act === 'ai-run') wkAiAnalyze(true);
  else if (act === 'ai-local') wkAiAnalyze(false);
  else if (act === 'copy-msg' || act === 'copy-num' || act === 'copy-cite') {
    t = wkTask(d.id); if (!t) return;
    item = (act === 'copy-msg' ? t.steps : t.docs).filter(function (x) { return x.id === d.item; })[0];
    if (item) wkCopy(act === 'copy-msg' ? item.message : act === 'copy-num' ? item.number : wkCite(item));
  }
  else if (!ed) return;
  else if (act === 'close') wkClose(false);
  else if (act === 'save') wkSave();
  else if (act === 'delete') wkDelete();
  else if (act === 'copy-year') wkCopyYear();
  else if (act === 'jump') { var sec = wkEl('wkSec' + d.sec); if (sec) sec.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
  else if (act === 'edit-copy-msg') { item = ed.task.steps[+d.i]; if (item.message) wkCopy(item.message); else alert('안내 메시지가 비어 있습니다.'); }
  else if (act === 'edit-copy-num' || act === 'edit-copy-cite') { item = ed.task.docs[+d.i]; if (!item.number) alert('공문번호가 비어 있습니다.'); else wkCopy(act === 'edit-copy-num' ? item.number : wkCite(item)); }
  else if (act === 'add') {
    var list = wkGet(ed.task, d.list); list.push(wkNewItem(d.list)); ed.dirty = true; wkRenderForm();
    var first = wkEl('wkForm').querySelector('[data-f^="' + d.list + '.' + (list.length - 1) + '."]:not([type=checkbox])'); if (first) first.focus();
  }
  else if (act === 'remove') {
    var arr = wkGet(ed.task, d.list), x = arr[+d.i];
    var filled = Object.keys(x).some(function (k) { return k !== 'id' && x[k] !== '' && x[k] !== false; });
    if (filled && !confirm('이 항목을 지울까요?')) return;
    arr.splice(+d.i, 1); ed.dirty = true; wkRenderForm();
  }
  else if (act === 'sort') { ed.task.steps.sort(function (a, b2) { return wkByDate({ date: a.end || a.start }, { date: b2.end || b2.start }); }); ed.dirty = true; wkRenderForm(); }
}
function wkOnInput(ev) {
  var f = ev.target.dataset && ev.target.dataset.f;
  if (!f || !wk.edit) return;
  var v = ev.target.type === 'checkbox' ? ev.target.checked : ev.target.value;
  if (f === 'year') v = Number(v) || v;
  wkSet(wk.edit.task, f, v); wk.edit.dirty = true;
  if (!wk.edit.busy) wkMsg('');
  if (f.indexOf('budget.') === 0) wkSum();
}
function wkOnCheck(ev) {
  var c = ev.target; if (!c.dataset || c.dataset.act !== 'check') return;
  var done = c.checked; c.disabled = true; wk.seq++;
  wkServer('setWorkItemDone', [c.dataset.id, c.dataset.kind, c.dataset.item, done]).then(function (task) { wk.seq++; wkPut(task); wkRender(); showStatus(done ? '✅ 완료로 표시했습니다.' : '↩️ 완료 표시를 지웠습니다.', 'green'); })
    .catch(function (e) { c.checked = !done; c.disabled = false; alert('⚠️ ' + wkErr(e)); wkLoad(true); });
}

(function wkInit() {
  ['work-view', 'wkToday', 'wkModal', 'wkAi'].forEach(function (id) {
    var el = wkEl(id);
    el.addEventListener('click', wkOnClick);
    el.addEventListener('change', wkOnCheck);
  });
  wkEl('wkModal').addEventListener('input', wkOnInput);
  wkEl('wkModal').addEventListener('change', wkOnInput);
  wkEl('wkAiOk').addEventListener('change', function () { wkMsg('', false, 'wkAiMsg'); });
  wkEl('wkYear').addEventListener('change', function () { wk.year = Number(this.value); wkRenderView(); });
  wkEl('wkCat').addEventListener('change', function () { wk.cat = this.value; wkRenderView(); });
  wkEl('wkStatus').addEventListener('change', function () { wk.status = this.value; wkRenderView(); });
  wkEl('wkSearch').addEventListener('input', function () { wk.q = this.value; wkRenderView(); });
  var input = wkEl('wkAiInput'), zone = wkEl('wkAiDrop'), modal = wkEl('wkAi');
  input.addEventListener('change', function () { wkAiAdd(input.files); input.value = ''; });
  zone.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  function hasFiles(e) { return e.dataTransfer && Array.from(e.dataTransfer.types || []).indexOf('Files') !== -1; }
  // 창 어디에 놓아도 받고, 브라우저가 파일을 열어 화면이 바뀌는 것을 막음
  ['dragenter', 'dragover'].forEach(function (type) { modal.addEventListener(type, function (e) { if (!hasFiles(e)) return; e.preventDefault(); zone.classList.add('over'); }); });
  modal.addEventListener('dragleave', function (e) { if (!modal.contains(e.relatedTarget)) zone.classList.remove('over'); });
  modal.addEventListener('drop', function (e) { if (!hasFiles(e)) return; e.preventDefault(); zone.classList.remove('over'); wkAiAdd(e.dataTransfer.files); });
  window.addEventListener('beforeunload', function (e) { if (wk.edit && wk.edit.dirty) { e.preventDefault(); e.returnValue = ''; } });
})();
