/* =====================================================================
 * hk-server.js : 앱의 업무 처리 로직 (기존 Apps Script 코드를 그대로 사용)
 * 맨 아래쪽 '파이어베이스 버전에서 바꾸는 부분'만 새로 작성했습니다.
 * ===================================================================== */
(function (g) {
g.HK = g.HK || {};
g.HK.makeServer = function (hkServices) {
var SpreadsheetApp = hkServices.SpreadsheetApp;
var CacheService = hkServices.CacheService;
var LockService = hkServices.LockService;
var Session = hkServices.Session;
var Utilities = hkServices.Utilities;
var CalendarApp = hkServices.CalendarApp;
var PropertiesService = hkServices.PropertiesService;
var DriveApp = hkServices.DriveApp;
var UrlFetchApp = hkServices.UrlFetchApp;
var ScriptApp = hkServices.ScriptApp;
var HtmlService = hkServices.HtmlService;
var Logger = hkServices.Logger;

/** ==========================================
 * 하나로 학급경영 시스템 Backend (Code.gs)
 * ========================================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🏫 학급경영 (웹앱준비)')
    .addItem('⚙️ 학급 전용 캘린더 이름 설정', 'setupCustomCalendar')
    .addItem('🔄 학교행사 캘린더 동기화', 'syncEventsToCalendar')
    .addSeparator()
    .addItem('🧹 웹앱 임시저장(캐시) 비우기', 'clearAllCaches')
    .addToUi();
}

function getOrCreateClassCalendar() {
  var props = PropertiesService.getDocumentProperties();
  var calId = props.getProperty('CLASS_CALENDAR_ID');
  var calName = props.getProperty('CLASS_CALENDAR_NAME');

  if (calId) {
    try {
      var cal = CalendarApp.getCalendarById(calId);
      if (cal) return cal;
    } catch(e) {}
  }

  if (!calName) {
    calName = "하나로 학급경영 (" + new Date().getFullYear() + ")";
    props.setProperty('CLASS_CALENDAR_NAME', calName);
  }

  var calendars = CalendarApp.getCalendarsByName(calName);
  if (calendars.length > 0) {
    var existingCal = calendars[0];
    props.setProperty('CLASS_CALENDAR_ID', existingCal.getId());
    return existingCal;
  }

  var newCal = CalendarApp.createCalendar(calName, {
    summary: '하나로 학급경영 시스템에서 자동 생성된 학급 전용 캘린더입니다.',
    color: CalendarApp.Color.BLUE
  });
  props.setProperty('CLASS_CALENDAR_ID', newCal.getId());
  return newCal;
}

function setupCustomCalendar() {
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getDocumentProperties();
  var currentName = props.getProperty('CLASS_CALENDAR_NAME') || "하나로 학급경영 (" + new Date().getFullYear() + ")";
  
  var response = ui.prompt(
    '학급 전용 캘린더 설정',
    '이 구글 시트와 연동할 전용 캘린더의 이름을 입력하세요.\n(예: 2026학년도 6학년 1반)\n\n현재 설정된 캘린더 이름: ' + currentName,
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() == ui.Button.OK) {
    var newName = response.getResponseText().trim();
    if (newName) {
      props.setProperty('CLASS_CALENDAR_NAME', newName);
      props.deleteProperty('CLASS_CALENDAR_ID');
      getOrCreateClassCalendar(); 
      ui.alert('✅ 캘린더 연동 설정 완료!\n\n이제부터 이 시트의 모든 행사는 내 구글 캘린더의 [' + newName + '] 카테고리에만 안전하게 독립적으로 동기화됩니다.');
    }
  }
}

function sortEventSheet(sheet) {
  var lastRow = sheet.getLastRow();
  if (lastRow >= 3) {
    var dateRange = sheet.getRange(3, 1, lastRow - 2, 1);
    dateRange.setNumberFormat("yyyy. m. d. (ddd)"); 
    var range = sheet.getRange(3, 1, lastRow - 2, sheet.getLastColumn());
    range.sort({column: 1, ascending: true}); 
  }
}

function syncEventsToCalendarCore_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('학교행사');
  if (!sheet) return SpreadsheetApp.getUi().alert("⚠️ '학교행사' 탭이 없습니다.");

  var calendar = getOrCreateClassCalendar(); 
  var startRow = 3;
  var lastRow = sheet.getLastRow();
  
  if (lastRow < startRow) return SpreadsheetApp.getUi().alert("동기화할 데이터가 없습니다.");
  
  var data = sheet.getRange(startRow, 1, lastRow - startRow + 1, 8).getValues();
  var createCount = 0, updateCount = 0, deleteCount = 0, errorCount = 0;

  ss.toast("전용 캘린더 동기화를 시작합니다. 잠시만 기다려주세요...", "동기화 진행 중 ⏳", -1);

  for (var i = 0; i < data.length; i++) {
    var row = data[i], date = row[0], title = row[1], period = row[2], subject = row[3];
    var category = row[4], note = row[5], eventId = row[6];
    
    if (!date && !title && !eventId) continue;

    if ((!date || !title) && eventId) {
      try {
        var event = calendar.getEventById(eventId);
        if (event) event.deleteEvent();
        sheet.getRange(startRow + i, 7).clearContent();
        sheet.getRange(startRow + i, 8).setValue("삭제됨");
        deleteCount++;
      } catch(e) { sheet.getRange(startRow + i, 8).setValue("⚠️ 삭제 에러"); }
      continue;
    }

    var targetDate = new Date(date);
    if (isNaN(targetDate.getTime())) {
      sheet.getRange(startRow + i, 8).setValue("⚠️ 날짜 형식 오류");
      errorCount++; continue; 
    }
    
    var desc = [];
    if (category) desc.push("[구분] " + category);
    if (period || subject) desc.push("[교과] " + (period ? period + "교시 " : "") + (subject || ""));
    if (note) desc.push("[비고] " + note);
    var descString = desc.join("\n");
    
    try {
      if (eventId) {
        var event = calendar.getEventById(eventId);
        if (event) {
          event.setTitle(title); event.setAllDayDate(targetDate); event.setDescription(descString);
          sheet.getRange(startRow + i, 8).setValue("수정됨"); updateCount++;
        } else {
          var newEvent = calendar.createAllDayEvent(title, targetDate, {description: descString});
          sheet.getRange(startRow + i, 7).setValue(newEvent.getId()); 
          sheet.getRange(startRow + i, 8).setValue("재등록됨"); createCount++;
        }
      } else {
        var newEvent = calendar.createAllDayEvent(title, targetDate, {description: descString});
        sheet.getRange(startRow + i, 7).setValue(newEvent.getId()); 
        sheet.getRange(startRow + i, 8).setValue("O"); createCount++;
      }
    } catch (e) { 
      sheet.getRange(startRow + i, 8).setValue("⚠️ 에러: " + e.message.substring(0,15));
      errorCount++;
    }
  }
  
  sortEventSheet(sheet); 
  
  var msg = "🎉 동기화 완료!\n✅ 신규: " + createCount + "\n🔄 수정: " + updateCount + "\n🗑️ 삭제: " + deleteCount;
  if (errorCount > 0) msg += "\n⚠️ 에러: " + errorCount + "건";
  SpreadsheetApp.getUi().alert(msg);
}

// 📌 일정 등록 시 카테고리(일정구분) 함께 저장 (결합 완료)

function addSingleEvent(dateStr, title, category) {
  try {
    return withLock_(function () {
      var ss = SpreadsheetApp.getActiveSpreadsheet(); var sheet = ss.getSheetByName('학교행사');
      if (!sheet) return { success: false, msg: "탭 없음" };
      var targetDate = parseYmd(dateStr); var calendar = getOrCreateClassCalendar();
      var descString = category ? "[구분] " + category + "\n(웹앱등록)" : "(웹앱등록)";
      var newEvent = calendar.createAllDayEvent(title, targetDate, { description: descString });
      sheet.appendRow([targetDate, title, "", "", category || "", "웹앱등록", newEvent.getId(), "O"]);
      sortEventSheet(sheet);
      return { success: true, msg: "✅ 등록 완료!" };
    }, ['학교행사']);
  } catch (e) { return { success: false, msg: "⚠️ 에러: " + e.message }; }
}

// 📌 일정 수정 시 카테고리(일정구분) 함께 업데이트 (결합 완료)

// newDate 를 주면 날짜도 옮김 (행사 연기 등). 비우면 날짜는 그대로
function editSingleEvent(dateStr, oldTitle, newTitle, eventId, category, newDate) {
  try {
    return withLock_(function () {
      var ss = SpreadsheetApp.getActiveSpreadsheet(); var sheet = ss.getSheetByName('학교행사');
      if (!sheet) return { success: false, msg: "탭 없음" };
      var tz = Session.getScriptTimeZone();
      var data = sheet.getDataRange().getValues();
      var idx = findEventRow(data, tz, dateStr, oldTitle, eventId);
      if (idx === -1) return { success: false, msg: "⚠️ 못 찾음" };

      var moveTo = null;
      if (newDate && String(newDate) !== String(dateStr)) {
        moveTo = parseYmd(newDate);
        if (isNaN(moveTo.getTime())) return { success: false, msg: "⚠️ 날짜가 올바르지 않습니다." };
        sheet.getRange(idx + 1, 1).setValue(moveTo);
      }
      sheet.getRange(idx + 1, 2).setValue(newTitle);
      sheet.getRange(idx + 1, 5).setValue(category || "");
      sheet.getRange(idx + 1, 8).setValue("수정됨");

      var evId = data[idx][6] || eventId;
      if (evId) {
        try {
          var ev = getOrCreateClassCalendar().getEventById(evId);
          if (ev) {
            ev.setTitle(newTitle);
            if (moveTo) ev.setAllDayDate(moveTo);
            ev.setDescription(category ? "[구분] " + category + "\n(웹앱등록)" : "(웹앱등록)");
          }
        } catch (e) {}
      }
      sortEventSheet(sheet);
      return { success: true, msg: moveTo ? "📅 " + newDate + "(으)로 옮겼습니다!" : "✏️ 수정 완료!", movedTo: moveTo ? newDate : '' };
    }, ['학교행사']);
  } catch (e) { return { success: false, msg: e.message }; }
}

function deleteMonthlyEvent(dateStr, rawTitle, eventId) {
  try {
    return withLock_(function () {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName('학교행사');
      if (!sheet) return { success: false, msg: "탭 없음" };
      var tz = Session.getScriptTimeZone();
      var data = sheet.getDataRange().getValues();
      var idx = findEventRow(data, tz, dateStr, rawTitle, eventId);
      if (idx === -1) return { success: false, msg: "⚠️ 못 찾음" };

      var evId = data[idx][6] || eventId;
      sheet.deleteRow(idx + 1);
      if (evId) {
        try { var ev = getOrCreateClassCalendar().getEventById(evId); if (ev) ev.deleteEvent(); } catch (e) {}
      }
      return { success: true, msg: "🗑️ 삭제 완료!" };
    }, ['학교행사']);
  } catch (e) { return { success: false, msg: e.message }; }
}

/** ==========================================
 * [v11 공통 유틸] 날짜 파싱 / 공휴일 컨텍스트 / 행사 행 찾기
 * ========================================== */
var HOLIDAY_CAL_ID = 'ko.south_korea#holiday@group.v.calendar.google.com';

// 'yyyy-MM-dd' 문자열, Date, "2026. 10. 5. (월)" 같은 텍스트를 스크립트 시간대 기준 '로컬 자정' Date로 변환
function parseYmd(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  var m = String(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (!m) return new Date(NaN);
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

// 시트 셀 값(Date 또는 텍스트)을 'yyyy-MM-dd' 문자열로 통일. 변환 불가 시 ''
function toDateStr(v, tz) {
  if (v === '' || v === null || v === undefined) return '';
  tz = tz || Session.getScriptTimeZone();
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var m = String(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (!m) return '';
  return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

// 학교행사 제목이 '휴업일'을 뜻하는지 판정 ("공휴일 안전교육" 같은 제목은 제외)
function isClosedTitle(title) {
  title = String(title).trim();
  if (/휴업|휴무/.test(title)) return true;
  return /^(임시|대체)?\s*공휴일(\s*\(.*\))?$/.test(title);
}

// 지정 기간의 공휴일 캘린더 + 학교행사 시트를 '한 번만' 읽어 두는 컨텍스트
function buildHolidayContext(startDate, endDate) {
  var tz = Session.getScriptTimeZone();
  var ctx = { tz: tz, holidays: {}, labels: {}, realTitle: {}, closed: {}, vacStarts: [], vacEnds: [] };

  var calKey = CACHE_PREFIX + 'hol_' + Utilities.formatDate(startDate, tz, 'yyyyMMdd') + '_' + Utilities.formatDate(endDate, tz, 'yyyyMMdd');
  var cachedCal = cacheGetBig_(calKey);
  if (cachedCal) {
    ctx.holidays = cachedCal.holidays || {};
    ctx.labels = cachedCal.labels || {};
    ctx.realTitle = cachedCal.realTitle || {};
  } else {
    try {
      var cal = CalendarApp.getCalendarById(HOLIDAY_CAL_ID);
      if (cal) {
        var calTz = cal.getTimeZone() || tz;
        var evts = cal.getEvents(startDate, endDate);
        for (var e = 0; e < evts.length; e++) {
          var ev = evts[e];
          var title = ev.getTitle();
          var real = isRealHoliday(title, ev.getDescription ? ev.getDescription() : '');
          ctx.realTitle[title] = real;
          var startStr = Utilities.formatDate(ev.getStartTime(), calTz, 'yyyy-MM-dd');
          var endStr = ev.isAllDayEvent() ? Utilities.formatDate(ev.getEndTime(), calTz, 'yyyy-MM-dd') : startStr;
          var cur = parseYmd(startStr);
          var guard = 0;
          do {
            var ds = Utilities.formatDate(cur, tz, 'yyyy-MM-dd');
            if (!ctx.labels[ds]) ctx.labels[ds] = [];
            ctx.labels[ds].push(title);
            if (real) ctx.holidays[ds] = title;
            cur = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate() + 1);
            guard++;
          } while (Utilities.formatDate(cur, tz, 'yyyy-MM-dd') < endStr && guard < 31);
        }
        CacheService.getScriptCache().put(calKey + '_m', '1|h', 21600);
        CacheService.getScriptCache().put(calKey + '_h_0', JSON.stringify({ holidays: ctx.holidays, labels: ctx.labels, realTitle: ctx.realTitle }), 21600);
      }
    } catch (err) {}
  }

  var allEv = getSheetValues_('학교행사');
  if (allEv && allEv.length >= 3) {
    var rows = allEv.slice(2);
    for (var i = 0; i < rows.length; i++) {
      var dstr = toDateStr(rows[i][0], tz);
      if (!dstr) continue;
      var t = String(rows[i][1]);
      if (isClosedTitle(t)) ctx.closed[dstr] = true;
      var dt = parseYmd(dstr); dt.setHours(12, 0, 0, 0);
      if (t.indexOf('방학식') !== -1) ctx.vacStarts.push(dt);
      else if (t.indexOf('개학식') !== -1) ctx.vacEnds.push(dt);
    }
  }
  return ctx;
}

function isHolidayCtx(testDate, ctx) {
  var day = testDate.getDay();
  if (day === 0 || day === 6) return true;
  var ds = Utilities.formatDate(testDate, ctx.tz, 'yyyy-MM-dd');
  if (ctx.holidays[ds] || ctx.closed[ds]) return true;

  var check = new Date(testDate); check.setHours(12, 0, 0, 0);
  for (var k = 0; k < ctx.vacStarts.length; k++) {
    var vStart = ctx.vacStarts[k], vEnd = null, minDiff = Infinity;
    for (var m = 0; m < ctx.vacEnds.length; m++) {
      var tempEnd = ctx.vacEnds[m];
      if (tempEnd > vStart && (tempEnd - vStart) < minDiff) { vEnd = tempEnd; minDiff = tempEnd - vStart; }
    }
    if (vEnd && check > vStart && check < vEnd) return true;
  }
  return false;
}

// 학교행사 시트에서 수정/삭제할 행의 index(data 배열 기준)를 찾음. ID 우선, 없으면 날짜+제목
function findEventRow(data, tz, dateStr, title, eventId) {
  var i;
  if (eventId) {
    for (i = data.length - 1; i >= 2; i--) {
      if (String(data[i][6]) === String(eventId)) return i;
    }
  }
  for (i = data.length - 1; i >= 2; i--) {
    if (data[i][0] && toDateStr(data[i][0], tz) === dateStr && String(data[i][1]) === String(title)) return i;
  }
  return -1;
}

/** ==========================================
 * [v12 공통 유틸] 동시접근 락 / 캐시 / 설정 저장 / 일괄 로딩
 * ========================================== */
var CACHE_PREFIX = 'hk2_';
var CACHE_TTL_SEC = 300;        // 5분 (시트를 직접 고쳐도 최대 5분 뒤 반영, onEdit 로 즉시 반영되기도 함)
var CACHE_CHUNK = 30000;        // 한글(3바이트) 기준 100KB 제한을 넘지 않도록 조각 크기를 작게
var CACHE_MAX_CHARS = 400000;   // 이보다 큰 시트는 캐시하지 않고 매번 직접 읽음
var CACHED_SHEETS = ['주간/일일기록_DB', '알림장_DB', '학교행사', '교과차시', '학생명부', '할일_DB', '관찰일지_DB', '교무메모_DB', '출결_DB', '설정_DB', '기본시간표', '범용기록_DB', 'AI평가_DB', '예산장부_DB', '스마트메모_DB', '일일수업변경_DB', '안내_DB', '업무_DB'];
var SETTING_KEYS = ['hk_subj_colors', 'hk_theme_color', 'hk_theme_bg', 'hk_menu_title_color', 'hk_warehouse_url', 'hk_warehouse_links', 'hk_api_key', 'hk_uni_headers', 'hk_ai_cols', 'hk_ai_headers',
  'hk_timer_presets', 'hk_timer_groups', 'hk_timer_alarms', 'hk_timer_sound', 'hk_timer_cycle', 'hk_roster_cols', 'hk_tab_order', 'hk_body_font', 'hk_uni_coltypes', 'hk_period_memos', 'hk_years', 'hk_subj_folders', 'hk_period_links'];

/* ===== 📅 학년도 =====
 * hk_years 설정: { base: 2026, switch: { "2027": "2027-03-01" } }
 *  - base 학년도의 자료는 원래 시트 이름(학생명부·교과차시·기본시간표·AI평가_DB)을 그대로 씀
 *  - 다른 학년도는 '학생명부_2027' 처럼 뒤에 학년도를 붙인 시트
 *  - 학년도 Y는 switch[Y](기본 Y-03-01)부터 시작
 *  - 화면에서 withYear(y)로 부르면 CTX_YEAR_에 담겨 그 호출 동안 쓰임. 날짜가 있는 함수는 날짜의 학년도를 씀 */
var CTX_YEAR_ = null;
var YEAR_SHEETS_ = ['학생명부', '교과차시', '기본시간표', 'AI평가_DB'];
function hkSetCtxYear(y) { CTX_YEAR_ = (y && !isNaN(Number(y))) ? Number(y) : null; return CTX_YEAR_; }
function yearsConf_() {
  var c = {};
  try { c = JSON.parse(getSettings()['hk_years'] || '{}') || {}; } catch (e) { c = {}; }
  if (!c.switch || typeof c.switch !== 'object') c.switch = {};
  if (!c.base) {
    var t = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var y = Number(t.slice(0, 4)); c.base = t.slice(5) >= '03-01' ? y : y - 1;
  }
  c.base = Number(c.base);
  return c;
}
function yearSwitch_(y, conf) { conf = conf || yearsConf_(); return conf.switch[String(y)] || (y + '-03-01'); }
function schoolYearOf_(dateStr, conf) {
  conf = conf || yearsConf_();
  var d = toDateStr(dateStr) || String(dateStr || '');
  var y = Number(d.slice(0, 4));
  if (!y) return null;
  if (d >= yearSwitch_(y + 1, conf)) return y + 1;
  return d >= yearSwitch_(y, conf) ? y : y - 1;
}
function todayYear_() { return schoolYearOf_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')); }
function ctxYear_() { return CTX_YEAR_ || todayYear_(); }
function yearRange_(y) { var conf = yearsConf_(); return { start: yearSwitch_(y, conf), end: yearSwitch_(y + 1, conf) }; } // end는 포함하지 않음
function inCtxYear_(dateStr) { var d = toDateStr(dateStr) || String(dateStr || ''); if (!d) return true; var r = yearRange_(ctxYear_()); return d >= r.start && d < r.end; }
function ySheet_(base, year) {
  var y = Number(year || ctxYear_());
  return y === yearsConf_().base ? base : base + '_' + y;
}
// 날짜가 있는 함수: 그 날짜의 학년도로 실행
function atDateYear_(dateStr, fn) {
  var prev = CTX_YEAR_; var y = schoolYearOf_(dateStr);
  if (y) CTX_YEAR_ = y;
  try { return fn(); } finally { CTX_YEAR_ = prev; }
}

// 머리글만 있는(내용 없는) 시트인가
function yearSheetBlank_(sh, base) {
  if (!sh) return true;
  var lr = sh.getLastRow(), lc = sh.getLastColumn();
  if (lr < 1 || lc < 1) return true;
  var v = sh.getRange(1, 1, lr, lc).getValues();
  var from = base === '기본시간표' ? 1 : (base === '교과차시' ? 2 : 1);
  for (var r = from; r < v.length; r++) for (var c = (base === '기본시간표' ? 1 : 0); c < v[r].length; c++) if (String(v[r][c] === null || v[r][c] === undefined ? '' : v[r][c]).trim()) return false;
  return true;
}

// 학년도 목록: 자료가 있는 학년도 + 오늘 학년도 + 다음 학년도
function getYearsInfo() {
  var conf = yearsConf_(), ss = SpreadsheetApp.getActiveSpreadsheet(), set = {};
  set[conf.base] = true;
  ss.getSheets().forEach(function (sh) {
    var m = /^(학생명부|교과차시|기본시간표|AI평가_DB)_(\d{4})$/.exec(sh.getName());
    if (m) set[Number(m[2])] = true;
  });
  var ty = todayYear_(); set[ty] = true; set[ty + 1] = true;
  Object.keys(conf.switch).forEach(function (y) { set[Number(y)] = true; });
  var years = Object.keys(set).map(Number).sort();
  var made = {};
  years.forEach(function (y) {
    made[y] = y === conf.base || ['학생명부', '교과차시', '기본시간표'].some(function (b) { return !yearSheetBlank_(ss.getSheetByName(b + '_' + y), b); });
  });
  return { base: conf.base, today: ty, years: years, made: made,
           switches: years.reduce(function (o, y) { o[y] = yearSwitch_(y, conf); return o; }, {}) };
}

// 새 학년도 만들기: copy = { roster: bool, lessons: bool, timetable: bool }, from = 복사해 올 학년도
function createSchoolYear(year, switchDate, copy, from) {
  year = Number(year); from = Number(from || (year - 1)); copy = copy || {};
  if (!year || year < 2000 || year > 2100) throw new Error('학년도를 확인해 주세요.');
  var sw = toDateStr(switchDate) || (year + '-03-01');
  if (Number(sw.slice(0, 4)) !== year && Number(sw.slice(0, 4)) !== year - 1) throw new Error('넘어가는 날은 ' + (year - 1) + '년 또는 ' + year + '년 날짜여야 해요.');
  return withLock_(function () {
    var conf = yearsConf_();
    if (year === conf.base) throw new Error(year + '학년도는 이미 있어요.');
    var ss = SpreadsheetApp.getActiveSpreadsheet(), done = [];
    // 넘어가는 날 저장 (3월 1일이면 기본값이라 지움)
    if (sw === year + '-03-01') delete conf.switch[String(year)]; else conf.switch[String(year)] = sw;
    setSettingsRaw_({ hk_years: JSON.stringify({ base: conf.base, switch: conf.switch }) });
    var items = [['roster', '학생명부'], ['lessons', '교과차시'], ['timetable', '기본시간표']];
    items.forEach(function (it) {
      var target = ySheet_(it[1], year);
      var existing = ss.getSheetByName(target);
      if (existing && !yearSheetBlank_(existing, it[1])) { done.push(it[1] + ' (이미 입력됨)'); return; }
      if (existing) { if (!copy[it[0]]) { done.push(it[1] + ' 새로'); return; } ss.deleteSheet(existing); }
      if (copy[it[0]]) {
        var src = ss.getSheetByName(ySheet_(it[1], from));
        if (src) { var cp = src.copyTo(ss); cp.setName(target); done.push(it[1] + ' 복사'); return; }
      }
      // 새로(백지): 머리글만
      var sh = ss.insertSheet(target);
      if (it[0] === 'roster') {
        var srcR = ss.getSheetByName(ySheet_('학생명부', from));
        var head = (srcR && srcR.getLastColumn()) ? srcR.getRange(1, 1, 1, srcR.getLastColumn()).getValues()[0] : ['학년', '반', '번호', '이름', '성별'];
        sh.getRange(1, 1, 1, head.length).setValues([head]);
      } else if (it[0] === 'lessons') {
        var srcL = ss.getSheetByName(ySheet_('교과차시', from));
        var lh = (srcL && srcL.getLastColumn()) ? srcL.getRange(1, 1, 1, srcL.getLastColumn()).getValues()[0] : ['차시', '국어', '수학', '사회', '과학'];
        sh.getRange(1, 1, 2, lh.length).setValues([lh, lh.map(function () { return ''; })]);
      } else {
        sh.getRange('B1:F1').setValues([['월', '화', '수', '목', '금']]);
        sh.getRange('A2:A7').setValues([['1교시'], ['2교시'], ['3교시'], ['4교시'], ['5교시'], ['6교시']]);
      }
      done.push(it[1] + ' 새로');
    });
    return { success: true, done: done, info: getYearsInfo() };
  }, ['설정_DB', ySheet_('학생명부', year), ySheet_('교과차시', year), ySheet_('기본시간표', year)]);
}

// 쓰기 함수 공통 락. dropNames 에 적은 시트의 캐시는 쓰기 직후(락 해제 전) 비움
function withLock_(fn, dropNames) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.');
  try {
    return fn();
  } finally {
    try { SpreadsheetApp.flush(); } catch (e) {}
    (dropNames || []).forEach(function (n) { dropSheetCache_(n); });
    lock.releaseLock();
  }
}

// ---- 캐시 (큰 값을 조각으로 나눠 저장, 버전 토큰으로 조각이 섞이는 것을 방지) ----
function cacheGetBig_(key) {
  try {
    var c = CacheService.getScriptCache();
    var meta = c.get(key + '_m');
    if (!meta) return null;
    var p = meta.split('|'), n = Number(p[0]), token = p[1];
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + '_' + token + '_' + i);
    var parts = c.getAll(keys), s = '';
    for (var j = 0; j < n; j++) {
      var piece = parts[keys[j]];
      if (piece === undefined || piece === null) return null;
      s += piece;
    }
    return JSON.parse(s);
  } catch (e) { return null; }
}

function cacheVersion_(key) {
  try { return CacheService.getScriptCache().get(key + '_v') || ''; } catch (e) { return ''; }
}

function cachePutBig_(key, obj, versionBefore) {
  try {
    var s = JSON.stringify(obj);
    if (s.length > CACHE_MAX_CHARS) return;
    // 읽는 동안 다른 쪽에서 쓰기(캐시 비움)가 있었다면 오래된 데이터를 저장하지 않음
    if (cacheVersion_(key) !== (versionBefore || '')) return;
    var token = Utilities.getUuid().slice(0, 8);
    var n = Math.max(1, Math.ceil(s.length / CACHE_CHUNK));
    var map = {};
    for (var i = 0; i < n; i++) map[key + '_' + token + '_' + i] = s.substr(i * CACHE_CHUNK, CACHE_CHUNK);
    map[key + '_m'] = n + '|' + token;
    CacheService.getScriptCache().putAll(map, CACHE_TTL_SEC);
  } catch (e) {}
}

function cacheDrop_(key) {
  try {
    var c = CacheService.getScriptCache();
    var meta = c.get(key + '_m');
    var keys = [key + '_m'];
    if (meta) {
      var p = meta.split('|');
      for (var i = 0; i < Number(p[0]); i++) keys.push(key + '_' + p[1] + '_' + i);
    }
    c.removeAll(keys);
    c.put(key + '_v', Utilities.getUuid().slice(0, 8), 21600); // 버전 갱신
  } catch (e) {}
}

function dropSheetCache_(name) {
  cacheDrop_(CACHE_PREFIX + name);
  if (name === '기본시간표') cacheDrop_(CACHE_PREFIX + 'base');
  else if (/^기본시간표_\d{4}$/.test(name)) cacheDrop_(CACHE_PREFIX + 'base' + name.slice(5));
}

// 메뉴: 캐시 비우기
function clearAllCaches() {
  CACHED_SHEETS.forEach(dropSheetCache_);
  try { SpreadsheetApp.getActiveSpreadsheet().toast('웹앱 임시저장을 비웠습니다.', '완료', 3); } catch (e) {}
}

// 시트를 직접 수정하면 해당 시트 캐시를 즉시 비움 (단순 트리거, 별도 설치 불필요)
function onEdit(e) {
  try {
    var sh = e.range.getSheet();
    var name = sh.getName();
    // 체크리스트 시트에서 직접 새 줄을 입력하면 ID가 없어 웹앱에서 안 보이므로 자동으로 ID 부여
    if (name === '범용기록_DB') {
      var r0 = e.range.getRow(), nr = e.range.getNumRows();
      for (var r = Math.max(r0, 2); r < r0 + nr; r++) {
        if (!sh.getRange(r, 1).getValue() && String(sh.getRange(r, 3).getValue()).trim()) sh.getRange(r, 1).setValue(Utilities.getUuid());
      }
    } else if (name === '안내_DB' || name === '관찰일지_DB' || name === '할일_DB') {
      var r1 = e.range.getRow(), nr1 = e.range.getNumRows();
      for (var r2 = Math.max(r1, 2); r2 < r1 + nr1; r2++) {
        if (!sh.getRange(r2, 4).getValue() && (sh.getRange(r2, 1).getValue() || sh.getRange(r2, 2).getValue())) {
          sh.getRange(r2, 4).setValue(Utilities.getUuid());
        }
      }
    } else if (name === '교무메모_DB') {
      var r3 = e.range.getRow(), nr3 = e.range.getNumRows();
      for (var r4 = Math.max(r3, 2); r4 < r3 + nr3; r4++) {
        if (!sh.getRange(r4, 3).getValue() && (sh.getRange(r4, 1).getValue() || sh.getRange(r4, 2).getValue())) {
          sh.getRange(r4, 3).setValue(Utilities.getUuid());
        }
      }
    } else if (name === '일일수업변경_DB') {
      var r5 = e.range.getRow(), nr5 = e.range.getNumRows();
      for (var r6 = Math.max(r5, 2); r6 < r5 + nr5; r6++) {
        if (!sh.getRange(r6, 5).getValue() && (sh.getRange(r6, 1).getValue() || sh.getRange(r6, 2).getValue())) {
          sh.getRange(r6, 5).setValue(Utilities.getUuid());
        }
      }
    }
    dropSheetCache_(name);
  } catch (err) {}
}

function normalizeCell_(v, tz) {
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    var hms = Utilities.formatDate(v, tz, 'HH:mm:ss');
    return Utilities.formatDate(v, tz, hms === '00:00:00' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
  }
  return v;
}

// 시트 전체 값을 캐시를 거쳐 읽음. 날짜 셀은 'yyyy-MM-dd' 문자열로 통일됨. 시트가 없으면 null
function getSheetValues_(name) {
  var key = CACHE_PREFIX + name;
  var hit = cacheGetBig_(key);
  if (hit !== null) return hit;
  var ver = cacheVersion_(key);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) return null;
  var lr = sheet.getLastRow(), lc = sheet.getLastColumn();
  var rows = [];
  if (lr >= 1 && lc >= 1) {
    var tz = Session.getScriptTimeZone();
    rows = sheet.getRange(1, 1, lr, lc).getValues();
    for (var r = 0; r < rows.length; r++) {
      for (var c = 0; c < rows[r].length; c++) {
        if (rows[r][c] instanceof Date) rows[r][c] = normalizeCell_(rows[r][c], tz);
      }
    }
  }
  cachePutBig_(key, rows, ver);
  return rows;
}

// ID 열만 읽어서 시트 행 번호(1부터)를 찾음. 없으면 -1
function findRowById_(sheet, idCol, id) {
  var lr = sheet.getLastRow();
  if (lr < 2) return -1;
  var ids = sheet.getRange(2, idCol, lr - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(id)) return i + 2; }
  return -1;
}

// ---- 사용자 설정 (기기·브라우저가 바뀌어도 유지되도록 시트에 저장) ----
function initSettingsDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('설정_DB');
  if (!sheet) {
    try {
      sheet = ss.insertSheet('설정_DB');
      sheet.appendRow(['키', '값', '수정일']);
      sheet.getRange("A1:C1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      sheet.getRange("B:B").setNumberFormat('@');
    } catch (e) { sheet = ss.getSheetByName('설정_DB'); if (!sheet) throw e; }
  }
  return sheet;
}

function getSettings() {
  var out = {};
  try {
    var rows = getSheetValues_('설정_DB');
    if (!rows) return out;
    for (var i = 1; i < rows.length; i++) {
      var k = String(rows[i][0]);
      if (SETTING_KEYS.indexOf(k) !== -1) out[k] = (rows[i][1] === null || rows[i][1] === undefined) ? '' : String(rows[i][1]);
    }
  } catch (e) {}
  return out;
}

function saveSettingsBulk(obj) {
  return withLock_(function () { return saveSettingsBulkCore_(obj); }, ['설정_DB']);
}
function saveSettingsBulkCore_(obj) {
  {
    var sheet = initSettingsDB();
    var lr = sheet.getLastRow();
    var rows = lr >= 2 ? sheet.getRange(2, 1, lr - 1, 1).getValues() : [];
    var rowOf = {};
    for (var i = 0; i < rows.length; i++) rowOf[String(rows[i][0])] = i + 2;
    Object.keys(obj || {}).forEach(function (k) {
      if (SETTING_KEYS.indexOf(k) === -1) return;
      var v = (obj[k] === null || obj[k] === undefined) ? '' : String(obj[k]);
      if (v.length > 40000) throw new Error('설정값이 너무 깁니다: ' + k);
      if (k === 'hk_warehouse_url' && v !== '' && !/^https?:\/\//i.test(v)) throw new Error('올바른 주소(URL)가 아닙니다.');
      var r = rowOf[k];
      if (!r) { r = Math.max(sheet.getLastRow(), 1) + 1; rowOf[k] = r; sheet.getRange(r, 1).setValue(k); }
      // 텍스트 서식으로 저장해서 '=' 로 시작하는 값이 수식으로 실행되지 않게 함
      sheet.getRange(r, 2).setNumberFormat('@').setValue(v);
      sheet.getRange(r, 3).setValue(new Date());
    });
    dropSheetCache_('설정_DB');
    return true;
  }
}

function saveSetting(key, value) {
  var o = {}; o[key] = value;
  return saveSettingsBulk(o);
}

// 락 안에서 설정 몇 개 저장 (saveSettingsBulk의 본문을 락 없이 쓰기 위함)
function setSettingsRaw_(obj) { return saveSettingsBulkCore_(obj); }

// ---- 일괄 로딩: 서버 호출 횟수를 줄여 체감 속도 개선 ----
// 교과차시 전체를 한 번에 {과목명: [차시,...]} 로 반환
function getAllPeriods() {
  var out = {};
  try {
    var rows = getSheetValues_(ySheet_('교과차시'));
    if (!rows || rows.length < 1) return out;
    var header = rows[0];
    for (var c = 0; c < header.length; c++) {
      var name = header[c];
      if (name === '' || name === null || name === undefined) continue;
      var key = String(name).trim();
      if (!key || Object.prototype.hasOwnProperty.call(out, key)) continue; // 같은 이름이면 앞쪽 열 우선
      var list = [];
      for (var r = 2; r < rows.length; r++) { var v = String(rows[r][c] === null || rows[r][c] === undefined ? '' : rows[r][c]).trim(); if (v) list.push(v); }
      out[key] = list;
    }
  } catch (e) {}
  return out;
}

// 과목별 '가장 최근 저장된 차시 번호' 를 한 번에 반환
function getAllLastProgress() {
  var out = {};
  try {
    var data = getSheetValues_('주간/일일기록_DB');
    if (!data) return out;
    var periods = getAllPeriods();
    var yr = yearRange_(ctxYear_()), tzP = Session.getScriptTimeZone();
    for (var i = data.length - 1; i > 0; i--) {
      var subj = String(data[i][3] === null || data[i][3] === undefined ? '' : data[i][3]).trim();
      if (subj === '') continue;
      var dP = toDateStr(data[i][0], tzP);
      if (dP && (dP < yr.start || dP >= yr.end)) continue; // 진도는 학년도 안에서만
      if (Object.prototype.hasOwnProperty.call(out, subj)) continue;
      var idxStr = data[i][5];
      if (idxStr === 'custom' || idxStr === '') continue;
      var idx = Number(idxStr);
      if (!isNaN(idx)) out[subj] = matchLessonIndex_(periods[subj], data[i][4], idx);
    }
  } catch (e) {}
  return out;
}

// 저장해 둔 차시 내용과 같은 항목의 현재 위치. 못 찾으면 저장해 둔 번호를 그대로 사용
function matchLessonIndex_(list, content, savedIdx) {
  var text = String(content === null || content === undefined ? '' : content).trim();
  if (!list || !text || list[savedIdx] === text) return savedIdx;
  var best = -1;
  for (var i = 0; i < list.length; i++) {
    if (list[i] === text && (best === -1 || Math.abs(i - savedIdx) < Math.abs(best - savedIdx))) best = i;
  }
  return best === -1 ? savedIdx : best;
}

// 앱 시작 시 필요한 모든 기본 데이터를 한 번에
// 앱 시작 시 기본 데이터 + 이번 달 달력 + 오늘의 교무실 초기 데이터를 1번에 반환
function getInitData(year, month, todayStr) {
  var tz = Session.getScriptTimeZone();
  var now = new Date();
  year = year || now.getFullYear();
  month = month || (now.getMonth() + 1);
  todayStr = toDateStr(todayStr, tz) || Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  return {
    subjects: getSubjects(),
    baseTimetable: getBaseTimetable(),
    students: getStudents(),
    settings: getSettings(),
    periods: getAllPeriods(),
    monthly: getMonthlyData(year, month),
    monthlyKey: year + '-' + month,
    todayStr: todayStr,
    daily: getDashboardData(todayStr),
    todos: getTodos(todayStr),
    somedayTodos: getSomedayTodos(),
    notices: getNotices(),
    work: getWorkSafe_()
  };
}

// 나머지 탭 데이터를 '단 1번'의 호출로 묶어서 반환
function getPreloadBundle(mondayStr) {
  return {
    weekly: mondayStr ? getWeekBundle(mondayStr) : null,
    weeklyKey: mondayStr || '',
    attLogs: getAttendance(),
    obsLogs: getObservationLogs(),
    memos: getTeacherMemos(),
    notices: getNotices(),
    budgetData: getBudgetData(),
    editorContent: loadEditorContent(),
    universal: getUniversalData(),
    aiEval: getAiEvalData(),
    work: getWorkSafe_()
  };
}

// 주간 편성 화면에 필요한 데이터를 한 번에
function getWeekBundle(mondayStr) {
  return atDateYear_(mondayStr, function () { return {
    info: getWeekInfo(mondayStr),
    saved: getSavedWeeklyData(mondayStr),
    lastProgress: getAllLastProgress()
  }; });
}

// 메뉴 '학교행사 캘린더 동기화' : 락을 걸고 실행
function syncEventsToCalendar() {
  try {
    withLock_(function () { syncEventsToCalendarCore_(); }, ['학교행사']);
  } catch (e) {
    SpreadsheetApp.getUi().alert('⚠️ ' + e.message);
  }
}

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('🏫 스마트 학급경영').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getSubjects() {
  try {
    var rows = getSheetValues_(ySheet_('교과차시'));
    if (!rows || rows.length < 1) return [];
    return rows[0].slice(1).map(function (s) { return String(s).trim(); }).filter(String);
  } catch (e) { return []; }
}

function getPeriodsForSubject(subjectName) {
  try { return getAllPeriods()[subjectName] || []; } catch (e) { return []; }
}

function getBaseTimetable() {
  var emptyData = [];
  for (var i = 0; i < 6; i++) emptyData.push([{subj:"", isSpecial:false},{subj:"", isSpecial:false},{subj:"", isSpecial:false},{subj:"", isSpecial:false},{subj:"", isSpecial:false}]);
  try {
    var tName = ySheet_('기본시간표');
    var key = CACHE_PREFIX + 'base' + (tName === '기본시간표' ? '' : tName.slice(5));
    var hit = cacheGetBig_(key);
    if (hit !== null) return hit;
    var ver = cacheVersion_(key);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(tName);
    if (!sheet || sheet.getLastRow() < 7 || sheet.getLastColumn() < 6) return emptyData;
    var values = sheet.getRange(2, 2, 6, 5).getValues();
    var backgrounds = sheet.getRange(2, 2, 6, 5).getBackgrounds();
    var result = [];
    for (var r = 0; r < 6; r++) {
      var row = [];
      for (var c = 0; c < 5; c++) row.push({ subj: String(values[r][c] === null || values[r][c] === undefined ? '' : values[r][c]).trim(), isSpecial: (backgrounds[r][c] !== '#ffffff' && backgrounds[r][c] !== '#fff' && backgrounds[r][c] !== '') });
      result.push(row);
    }
    cachePutBig_(key, result, ver);
    return result;
  } catch (e) { return emptyData; }
}

function saveBaseTimetable(timetableData) {
  var tName = ySheet_('기본시간표');
  return withLock_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(tName);
    if (!sheet) {
      sheet = ss.insertSheet(tName);
      sheet.getRange("B1:F1").setValues([["월", "화", "수", "목", "금"]]).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      sheet.getRange("A2:A7").setValues([["1교시"],["2교시"],["3교시"],["4교시"],["5교시"],["6교시"]]).setBackground("#f3f3f3").setFontWeight("bold");
    }
    var values = [], colors = [];
    for (var r = 0; r < 6; r++) {
      var vRow = [], cRow = [];
      for (var c = 0; c < 5; c++) {
        vRow.push(timetableData[r][c].subj); cRow.push(timetableData[r][c].isSpecial ? '#e0e7ff' : '#ffffff');
      }
      values.push(vRow); colors.push(cRow);
    }
    sheet.getRange(2, 2, 6, 5).setValues(values).setBackgrounds(colors);
    return "기본 시간표 저장 완료!";
  }, [tName]);
}

function getLastProgress(subject) {
  try {
    var map = getAllLastProgress();
    return Object.prototype.hasOwnProperty.call(map, subject) ? map[subject] : -1;
  } catch (e) { return -1; }
}

function getSavedWeeklyData(mondayStr) {
  try {
    var data = getSheetValues_('주간/일일기록_DB');
    if (!data) return [];
    var tz = Session.getScriptTimeZone();
    var start = parseYmd(mondayStr);
    var targetDates = [];
    for (var i = 0; i < 5; i++) {
      targetDates.push(Utilities.formatDate(new Date(start.getFullYear(), start.getMonth(), start.getDate() + i), tz, "yyyy-MM-dd"));
    }
    var savedData = [];
    for (var r = 1; r < data.length; r++) {
      if (!data[r][0]) continue;
      var rowDateStr = toDateStr(data[r][0], tz);
      if (data[r][3] === 'notice' && rowDateStr === targetDates[0]) {
        savedData.push({ subject: 'notice', content: data[r][4] });
        continue;
      }
      var dateIdx = targetDates.indexOf(rowDateStr);
      if (dateIdx !== -1) {
        savedData.push({ dayIndex: dateIdx, period: data[r][2], subject: data[r][3], content: data[r][4], index: data[r][5] });
      }
    }
    return savedData;
  } catch (e) { return []; }
}

// options = { weekDate: 'yyyy-MM-dd'(월요일), dates: ['yyyy-MM-dd', ...](이번 주 수업일) }
function saveWeeklyData(weeklyData, options) {
  try {
    return withLock_(function () {
      var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('주간/일일기록_DB');
      if (!sheet) return "에러: 탭 없음";
      var tz = Session.getScriptTimeZone();
      if (!Array.isArray(weeklyData)) weeklyData = [];
      var hasOpts = !!(options && options.dates && options.dates.length);

      // 1) 새 데이터 준비 + 검증 (여기서 문제가 있으면 시트는 전혀 건드리지 않음)
      var newRows = [], replaceSet = {}, noticeSet = {};
      for (var i = 0; i < weeklyData.length; i++) {
        var d = weeklyData[i];
        var ds = toDateStr(d.date, tz);
        if (!ds) return "에러: 날짜 형식이 올바르지 않습니다. (" + d.date + ")";
        newRows.push([ds, d.day, d.period, d.subject, d.content, d.index]);
        if (hasOpts && d.subject === 'notice') noticeSet[ds] = true; else replaceSet[ds] = true;
      }
      if (hasOpts) options.dates.forEach(function (x) { var s = toDateStr(x, tz); if (s) replaceSet[s] = true; });
      if (options && options.weekDate) { var wd = toDateStr(options.weekDate, tz); if (wd) noticeSet[wd] = true; }

      function shouldRemove(row) {
        var rd = toDateStr(row[0], tz);
        if (!rd) return false;
        if (replaceSet[rd]) return true;
        return !!(noticeSet[rd] && row[3] === 'notice');
      }

      // 2) 기존 데이터에서 교체 대상 위치 찾기
      var lastRow = sheet.getLastRow();
      var old = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 6).getValues() : [];
      var firstRemoved = -1;
      for (var k = 0; k < old.length; k++) { if (shouldRemove(old[k])) { firstRemoved = k; break; } }

      var startRow, out;
      if (firstRemoved < 0) {
        startRow = Math.max(lastRow, 1) + 1; out = newRows;
      } else {
        startRow = 2 + firstRemoved;
        out = old.slice(firstRemoved).filter(function (r) { return !shouldRemove(r); }).concat(newRows);
      }

      // 3) 한 번에 쓰기 → 남는 꼬리 정리
      if (out.length > 0) sheet.getRange(startRow, 1, out.length, 6).setValues(out);
      var newEnd = startRow + out.length - 1;
      if (firstRemoved >= 0 && newEnd < lastRow) sheet.getRange(newEnd + 1, 1, lastRow - newEnd, 6).clearContent();
      return "🎉 주간 일정 저장 완료!";
    }, ['주간/일일기록_DB']);
  } catch (e) { return "에러: " + e.message; }
}

// 📌 10월 1일·크리스마스 이브 등 '쉬지 않는 기념일'을 공휴일로 잘못 판별하지 않기
// 구글 공휴일 캘린더는 일정 설명에 '공휴일' 또는 '기념일'을 적어 주므로 그것을 먼저 따르고,
// 설명이 없으면 이름 목록으로 판별해요.
function isRealHoliday(title, desc) {
  title = String(title || '');
  var kind = String(desc || '').split('\n')[0];
  if (/기념일|observance/i.test(kind)) return false;
  if (/공휴일|public holiday/i.test(kind)) return true;
  var falsePositives = ['크리스마스 이브', '크리스마스이브', '성탄절 전야', '밸런타인', '발렌타인', '화이트데이', '만우절', '빼빼로', '할로윈', '핼러윈', '동지', '칠석', '국군의 날', '국군의날', '제헌절', '식목일', '근로자의 날', '어버이날', '스승의 날', '정월대보름', '정월 대보름', '단오', '한식', '유엔일', '소방의 날', '농업인의 날', '무역의 날', '납세자의 날', '여성의 날', '장애인의 날', '과학의 날', '법의 날', '환경의 날', '철도의 날', '경찰의 날', '국악의 날', '노인의 날', '독도의 날', '소상공인의 날', '4·19', '5·18', '6·10', '6·25', '학생독립운동', '시민의 날', '도민의 날'];
  for (var i = 0; i < falsePositives.length; i++) {
    if (title.indexOf(falsePositives[i]) !== -1) return false; 
  }
  return true; 
}


function isHoliday(testDate) {
  var s = new Date(testDate.getFullYear(), testDate.getMonth(), testDate.getDate());
  var e = new Date(s.getFullYear(), s.getMonth(), s.getDate() + 1);
  return isHolidayCtx(testDate, buildHolidayContext(s, e));
}


function getWeekInfo(mondayStr) {
  return atDateYear_(mondayStr, function () { return getWeekInfoCore_(mondayStr); });
}
function getWeekInfoCore_(mondayStr) {
  var tz = Session.getScriptTimeZone();
  var start = parseYmd(mondayStr);
  var days = [], targetDates = [];
  for (var i = 0; i < 5; i++) {
    var d = new Date(start.getFullYear(), start.getMonth(), start.getDate() + i);
    days.push(d);
    targetDates.push(Utilities.formatDate(d, tz, "yyyy-MM-dd"));
  }
  var ctx = buildHolidayContext(start, new Date(start.getFullYear(), start.getMonth(), start.getDate() + 5));

  var info = { holidays: [false, false, false, false, false], events: [[], [], [], [], []] };
  for (var j = 0; j < 5; j++) {
    info.holidays[j] = isHolidayCtx(days[j], ctx);
    var labs = ctx.labels[targetDates[j]];
    if (labs) labs.forEach(function (t) { info.events[j].push("🚩 " + t); });
  }

  var data = getSheetValues_('학교행사');
  if (data) {
    for (var r = 2; r < data.length; r++) {
      if (data[r][0]) {
        var idx = targetDates.indexOf(toDateStr(data[r][0], tz));
        if (idx !== -1) {
          var category = data[r][4];
          var evTitle = data[r][1];
          info.events[idx].push(category ? "[" + category + "] " + evTitle : evTitle);
        }
      }
    }
  }
  return info;
}


function initDailyOverrideDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('일일수업변경_DB');
  if (!sheet) {
    sheet = ss.insertSheet('일일수업변경_DB');
    sheet.appendRow(['날짜', '교시', '과목', '내용', 'ID']);
    sheet.getRange("A1:E1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    sheet.getRange("A:A").setNumberFormat('@');
  }
  return sheet;
}

function getDailyOverridesMap_() {
  var data = getSheetValues_('일일수업변경_DB');
  if (data === null) { initDailyOverrideDB(); data = getSheetValues_('일일수업변경_DB') || []; }
  ensureRowIds_('일일수업변경_DB', 5);
  data = getSheetValues_('일일수업변경_DB') || [];
  var tz = Session.getScriptTimeZone();
  var map = {};
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    var ds = toDateStr(data[i][0], tz);
    var p = parseInt(data[i][1], 10);
    if (!ds || isNaN(p) || p < 1 || p > 6) continue;
    if (!map[ds]) map[ds] = [];
    map[ds].push({
      period: p,
      subject: String(data[i][2] === null || data[i][2] === undefined ? '' : data[i][2]).trim(),
      content: String(data[i][3] === null || data[i][3] === undefined ? '' : data[i][3]).trim(),
      id: String(data[i][4] || '')
    });
  }
  Object.keys(map).forEach(function (k) {
    map[k].sort(function (a, b) { return a.period - b.period; });
  });
  return map;
}

function getDailyOverride(dateStr) {
  var ds = toDateStr(dateStr);
  if (!ds) return [];
  var map = getDailyOverridesMap_();
  return map[ds] || [];
}

function saveDailyOverride(dateStr, items) {
  return withLock_(function () {
    var ds = toDateStr(dateStr);
    if (!ds) return { success: false, msg: '날짜 형식이 올바르지 않습니다.' };
    var sheet = initDailyOverrideDB();
    var lr = sheet.getLastRow();
    if (lr >= 2) {
      var dates = sheet.getRange(2, 1, lr - 1, 1).getValues();
      for (var i = dates.length - 1; i >= 0; i--) {
        if (toDateStr(dates[i][0]) === ds) sheet.deleteRow(i + 2);
      }
    }
    var rows = [];
    (items || []).forEach(function (it) {
      var p = parseInt(it.period, 10);
      if (isNaN(p) || p < 1 || p > 6) return;
      rows.push([ds, p, String(it.subject || '').trim(), String(it.content || '').trim(), Utilities.getUuid()]);
    });
    if (rows.length > 0) {
      var start = Math.max(sheet.getLastRow(), 1) + 1;
      sheet.getRange(start, 1, rows.length, 5).setValues(rows);
      sheet.getRange(start, 1, rows.length, 1).setNumberFormat('@');
    }
    return { success: true, msg: '✅ 해당 날짜 시간표만 변경 저장했습니다.' };
  }, ['일일수업변경_DB']);
}

function clearDailyOverride(dateStr) {
  return withLock_(function () {
    var ds = toDateStr(dateStr);
    if (!ds) return { success: false, msg: '날짜 형식이 올바르지 않습니다.' };
    var sheet = initDailyOverrideDB();
    var lr = sheet.getLastRow();
    var removed = 0;
    if (lr >= 2) {
      var dates = sheet.getRange(2, 1, lr - 1, 1).getValues();
      for (var i = dates.length - 1; i >= 0; i--) {
        if (toDateStr(dates[i][0]) === ds) { sheet.deleteRow(i + 2); removed++; }
      }
    }
    return { success: true, removed: removed, msg: '↩️ 원래 시간표로 되돌렸습니다.' };
  }, ['일일수업변경_DB']);
}

function resolveDaySchedule_(ds, overrideMap, weeklyMap, baseTimetable, isHol) {
  if (overrideMap && Object.prototype.hasOwnProperty.call(overrideMap, ds)) {
    var ov = overrideMap[ds].filter(function (s) { return s.subject !== ''; });
    return { items: ov, source: 'override', hasOverride: true };
  }
  if (weeklyMap && weeklyMap[ds] && weeklyMap[ds].length > 0) {
    return { items: weeklyMap[ds].slice(), source: 'weekly', hasOverride: false };
  }
  if (!isHol && baseTimetable && baseTimetable.length) {
    var dt = parseYmd(ds);
    var wd = dt.getDay();
    if (wd >= 1 && wd <= 5) {
      var dIdx = wd - 1;
      var baseItems = [];
      for (var p = 0; p < baseTimetable.length; p++) {
        var cell = baseTimetable[p] && baseTimetable[p][dIdx];
        if (cell && cell.subj) {
          baseItems.push({ period: p + 1, subject: cell.subj, content: '' });
        }
      }
      if (baseItems.length > 0) return { items: baseItems, source: 'base', hasOverride: false };
    }
  }
  return { items: [], source: 'none', hasOverride: false };
}

function getDashboardData(targetDateStr) {
  return atDateYear_(targetDateStr, function () { return getDashboardDataCore_(targetDateStr); });
}
function getDashboardDataCore_(targetDateStr) {
  var tz = Session.getScriptTimeZone();
  var targetDate = parseYmd(targetDateStr);
  var todayStr = Utilities.formatDate(targetDate, tz, "yyyy-MM-dd");

  var day = targetDate.getDay();
  var sunday = new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate() - day);
  var weekDates = [];
  var weekAllDates = [];
  var daysStrArr = ['일', '월', '화', '수', '목', '금', '토'];
  for (var i = 0; i < 7; i++) {
    var d = new Date(sunday.getFullYear(), sunday.getMonth(), sunday.getDate() + i);
    var dStr = Utilities.formatDate(d, tz, "yyyy-MM-dd");
    weekAllDates.push(dStr);
    if (i >= 1 && i <= 5) weekDates.push(dStr);
  }

  // 공휴일 캘린더/학교행사를 '한 번만' 읽고, 다음 등교일을 메모리에서 계산
  var ctx = buildHolidayContext(sunday, new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate() + 120));
  var nextSchoolDate = new Date(targetDate.getFullYear(), targetDate.getMonth(), targetDate.getDate());
  var guard = 0;
  do { nextSchoolDate.setDate(nextSchoolDate.getDate() + 1); guard++; } while (isHolidayCtx(nextSchoolDate, ctx) && guard < 120);
  var nextStr = Utilities.formatDate(nextSchoolDate, tz, "yyyy-MM-dd");

  var result = {
    weekEvents: [], nextEvents: [], nextGradeEvents: [],
    todaySchedule: [], tomorrowSchedule: [],
    todayOverride: false, tomorrowOverride: false,
    todayScheduleSource: 'none', tomorrowScheduleSource: 'none',
    nextDateStr: nextStr,
    weekMini: [],
    todayStudentNotices: [],
    todayAllNotices: [],
    alrimjangInputs: { hw1: '', hw2: '', hw3: '', materials: '', guide: '', student: '', extraNotice: '', finalText: '' }
  };

  var miniEvents = [[], [], [], [], [], [], []];
  for (var w = 0; w < 7; w++) {
    var labs = ctx.labels[weekAllDates[w]];
    if (labs) {
      labs.forEach(function (t) {
        miniEvents[w].push('🚩 ' + t);
        if (w >= 1 && w <= 5) result.weekEvents.push('[' + daysStrArr[w] + '] 🚩 ' + t);
      });
    }
  }
  var nextLabs = ctx.labels[nextStr];
  if (nextLabs) nextLabs.forEach(function (t) { result.nextEvents.push('🚩 ' + t); });

  var eventData = getSheetValues_('학교행사');
  if (eventData) {
    for (var j = 2; j < eventData.length; j++) {
      if (eventData[j][0]) {
        var rowDateStr = toDateStr(eventData[j][0], tz);
        if (!rowDateStr) continue;
        var category = eventData[j][4];
        var evTitle = eventData[j][1];
        var evText = category ? "[" + category + "] " + evTitle : evTitle;

        var wAllIdx = weekAllDates.indexOf(rowDateStr);
        if (wAllIdx !== -1) miniEvents[wAllIdx].push(evText);
        var wIdx = weekDates.indexOf(rowDateStr);
        if (wIdx !== -1) result.weekEvents.push('[' + daysStrArr[wAllIdx] + '] ' + evText);
        if (rowDateStr === nextStr) {
          result.nextEvents.push(evText);
          // 알림장 '다음 날 행사'에는 학년 행사만 (업무·학교·개인 제외)
          if (String(category || '').trim() === '학년' && String(evTitle || '').trim()) result.nextGradeEvents.push(String(evTitle).trim());
        }
      }
    }
  }

  var dbData = getSheetValues_('주간/일일기록_DB');
  var weeklyMap = {};
  if (dbData) {
    for (var k = 1; k < dbData.length; k++) {
      if (dbData[k][0]) {
        var dbDateStr = toDateStr(dbData[k][0], tz);
        var periodNum = Number(dbData[k][2]);
        if (dbDateStr && periodNum > 0) {
          if (!weeklyMap[dbDateStr]) weeklyMap[dbDateStr] = [];
          weeklyMap[dbDateStr].push({ period: periodNum, subject: String(dbData[k][3] || ''), content: String(dbData[k][4] || '') });
        }
      }
    }
    Object.keys(weeklyMap).forEach(function (dk) {
      weeklyMap[dk].sort(function (a, b) { return a.period - b.period; });
    });
  }

  var overrideMap = getDailyOverridesMap_();
  var baseTimetable = getBaseTimetable();

  var todayResolved = resolveDaySchedule_(todayStr, overrideMap, weeklyMap, baseTimetable, isHolidayCtx(targetDate, ctx));
  result.todaySchedule = todayResolved.items;
  result.todayOverride = todayResolved.hasOverride;
  result.todayScheduleSource = todayResolved.source;

  var nextResolved = resolveDaySchedule_(nextStr, overrideMap, weeklyMap, baseTimetable, isHolidayCtx(nextSchoolDate, ctx));
  result.tomorrowSchedule = nextResolved.items;
  result.tomorrowOverride = nextResolved.hasOverride;
  result.tomorrowScheduleSource = nextResolved.source;

  // 주간 미니 캘린더용 미완료 할 일 개수 계산
  var todoPendingMap = {};
  var todoData = getSheetValues_('할일_DB');
  if (todoData) {
    for (var t = 1; t < todoData.length; t++) {
      if (!todoData[t][0]) continue;
      var rawD = String(todoData[t][0]).trim();
      if (rawD.toUpperCase() === 'SOMEDAY') continue;
      var tds = toDateStr(todoData[t][0], tz);
      if (tds && todoData[t][2] !== true && String(todoData[t][2]).toUpperCase() !== 'TRUE') {
        todoPendingMap[tds] = (todoPendingMap[tds] || 0) + 1;
      }
    }
  }

  for (var mIdx = 0; mIdx < 7; mIdx++) {
    var mDate = new Date(sunday.getFullYear(), sunday.getMonth(), sunday.getDate() + mIdx);
    var mStr = weekAllDates[mIdx];
    var mHol = isHolidayCtx(mDate, ctx);
    var mSched = resolveDaySchedule_(mStr, overrideMap, weeklyMap, baseTimetable, mHol);
    result.weekMini.push({
      date: mStr,
      dayName: daysStrArr[mIdx],
      dayNum: mDate.getDate(),
      monthNum: mDate.getMonth() + 1,
      isWeekend: (mIdx === 0 || mIdx === 6),
      isHoliday: mHol,
      events: miniEvents[mIdx],
      subjects: mSched.items.map(function (s) { return s.subject; }),
      hasOverride: mSched.hasOverride,
      scheduleSource: mSched.source,
      todoPendingCount: todoPendingMap[mStr] || 0
    });
  }

  // 당일 구분별 안내 읽기 (스마트 알림장 학생안내 자동 반영용)
  var nData = getSheetValues_('안내_DB');
  if (nData === null) { initNoticeDB(); nData = getSheetValues_('안내_DB') || []; }
  for (var ni = 1; ni < nData.length; ni++) {
    if (!nData[ni][0]) continue;
    var nDate = toDateStr(nData[ni][0], tz);
    var nEnd = nData[ni][4] ? (toDateStr(nData[ni][4], tz) || String(nData[ni][4])) : '';
    if (nDate === todayStr || (nEnd && nEnd > nDate && nDate <= todayStr && todayStr <= nEnd)) {
      var nCat = String(nData[ni][1] || '').trim();
      var nContent = String(nData[ni][2] === null || nData[ni][2] === undefined ? '' : nData[ni][2]).trim();
      if (!nContent) continue;
      result.todayAllNotices.push({ id: String(nData[ni][3] || ''), date: nDate, endDate: nEnd, category: nCat, content: nContent });
      if (nCat === '학생안내' || nCat === '[학생안내]') {
        result.todayStudentNotices.push(nContent);
      }
    }
  }

  var aData = getSheetValues_('알림장_DB');
  if (aData) {
    for (var m = 1; m < aData.length; m++) {
      if (toDateStr(aData[m][0], tz) === todayStr) {
        result.alrimjangInputs = {
          hw1: aData[m][1] || '', hw2: aData[m][2] || '', hw3: aData[m][3] || '',
          materials: aData[m][4] || '', guide: aData[m][5] || '',
          student: aData[m][6] || '', extraNotice: aData[m][7] || '',
          finalText: aData[m][8] || ''
        };
        break;
      }
    }
  }
  return result;
}


function saveAlrimjangInputs(dateStr, obj) {
  return withLock_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('알림장_DB');
    // 저장 순서(rowData)와 1:1로 일치하는 헤더
    var HEADER = ['Date', '숙제1', '숙제2', '숙제3', '준비물', '안내', '해당학생안내', '기타안내', '최종알림장'];
    if (!sheet) sheet = ss.insertSheet('알림장_DB');
    // 기존 시트라도 헤더를 항상 올바른 이름으로 맞춰 둠 (데이터는 건드리지 않음)
    sheet.getRange(1, 1, 1, 9).setValues([HEADER]).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");

    var lr = sheet.getLastRow();
    var dates = lr >= 2 ? sheet.getRange(2, 1, lr - 1, 1).getValues() : [];
    var rowIndex = -1;
    for (var i = 0; i < dates.length; i++) {
      if (toDateStr(dates[i][0]) === dateStr) { rowIndex = i + 2; break; }
    }

    var rowData = [dateStr, obj.hw1, obj.hw2, obj.hw3, obj.materials, obj.guide, obj.student, obj.extraNotice, obj.finalText];
    if (rowIndex !== -1) sheet.getRange(rowIndex, 1, 1, 9).setValues([rowData]);
    else sheet.appendRow(rowData);
    return "알림장 내용 저장 완료!";
  }, ['알림장_DB']);
}

function initTodoDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('할일_DB');
  if (!sheet) {
    sheet = ss.insertSheet('할일_DB');
    sheet.appendRow(['Date', 'Task', 'IsDone', 'ID', '중요도', '태그']);
    sheet.getRange("A1:F1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    sheet.getRange("A:A").setNumberFormat('@');
  } else if (sheet.getLastColumn() < 6) {
    if (sheet.getLastColumn() < 5) sheet.getRange(1, 5).setValue('중요도').setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    if (sheet.getLastColumn() < 6) sheet.getRange(1, 6).setValue('태그').setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
  }
  return sheet;
}

function parseTodoPriority_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return Math.max(0, Math.min(3, Math.round(v)));
  var s = String(v).trim();
  if (s.indexOf('⭐') !== -1) return Math.min(3, s.split('⭐').length - 1);
  var n = parseInt(s, 10);
  return isNaN(n) ? 0 : Math.max(0, Math.min(3, n));
}

function getTodos(dateStr) {
  var data = getSheetValues_('할일_DB');
  if (data === null) { initTodoDB(); data = getSheetValues_('할일_DB') || []; }
  ensureRowIds_('할일_DB', 4);
  data = getSheetValues_('할일_DB') || [];
  var todos = [];
  var tz = Session.getScriptTimeZone();
  var targetDateObj = parseYmd(dateStr);
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (String(data[i][0]).trim().toUpperCase() === 'SOMEDAY') continue;
    var rDateStr = toDateStr(data[i][0], tz);
    if (!rDateStr) continue;
    var rDateObj = parseYmd(rDateStr);
    var isDone = (data[i][2] === true || String(data[i][2]).toUpperCase() === 'TRUE');
    if (rDateStr === dateStr || (rDateObj < targetDateObj && isDone === false)) {
      todos.push({
        id: data[i][3],
        task: data[i][1],
        isDone: isDone,
        date: rDateStr,
        priority: parseTodoPriority_(data[i][4]),
        tag: String(data[i][5] === null || data[i][5] === undefined ? '' : data[i][5]).trim()
      });
    }
  }
  return todos;
}

function getSomedayTodos() {
  var data = getSheetValues_('할일_DB');
  if (data === null) { initTodoDB(); data = getSheetValues_('할일_DB') || []; }
  ensureRowIds_('할일_DB', 4);
  data = getSheetValues_('할일_DB') || [];
  var todos = [];
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (String(data[i][0]).trim().toUpperCase() !== 'SOMEDAY') continue;
    var isDone = (data[i][2] === true || String(data[i][2]).toUpperCase() === 'TRUE');
    todos.push({
      id: data[i][3],
      task: data[i][1],
      isDone: isDone,
      date: 'SOMEDAY',
      priority: parseTodoPriority_(data[i][4]),
      tag: String(data[i][5] === null || data[i][5] === undefined ? '' : data[i][5]).trim()
    });
  }
  return todos;
}

function addTodo(dateStr, task, priority, tag) {
  return withLock_(function () {
    var sheet = initTodoDB();
    var newId = Utilities.getUuid();
    var isSomeday = String(dateStr || '').trim().toUpperCase() === 'SOMEDAY';
    var savedDate = isSomeday ? 'SOMEDAY' : (toDateStr(dateStr) || String(dateStr || ''));
    var prio = parseTodoPriority_(priority);
    var cleanTag = String(tag || '').trim().substring(0, 30);
    var rowIdx = Math.max(sheet.getLastRow(), 1) + 1;
    sheet.getRange(rowIdx, 1).setNumberFormat('@').setValue(savedDate);
    sheet.getRange(rowIdx, 2, 1, 5).setValues([[task, false, newId, prio, cleanTag]]);
    return { id: newId, task: task, isDone: false, date: savedDate, priority: prio, tag: cleanTag };
  }, ['할일_DB']);
}

function updateTodo(id, updates) {
  return withLock_(function () {
    var sheet = initTodoDB();
    var row = findRowById_(sheet, 4, id);
    if (row === -1) return { success: false, msg: '할 일을 찾지 못했습니다.' };
    updates = updates || {};
    if (Object.prototype.hasOwnProperty.call(updates, 'date')) {
      var isSomeday = String(updates.date || '').trim().toUpperCase() === 'SOMEDAY';
      var savedDate = isSomeday ? 'SOMEDAY' : (toDateStr(updates.date) || String(updates.date || ''));
      sheet.getRange(row, 1).setNumberFormat('@').setValue(savedDate);
    }
    if (Object.prototype.hasOwnProperty.call(updates, 'task')) {
      sheet.getRange(row, 2).setValue(String(updates.task || '').trim());
    }
    if (Object.prototype.hasOwnProperty.call(updates, 'isDone')) {
      sheet.getRange(row, 3).setValue(!!updates.isDone);
    }
    if (Object.prototype.hasOwnProperty.call(updates, 'priority')) {
      sheet.getRange(row, 5).setValue(parseTodoPriority_(updates.priority));
    }
    if (Object.prototype.hasOwnProperty.call(updates, 'tag')) {
      sheet.getRange(row, 6).setValue(String(updates.tag || '').trim().substring(0, 30));
    }
    return { success: true };
  }, ['할일_DB']);
}

function toggleTodoStatus(id, isDone) {
  withLock_(function () {
    var sheet = initTodoDB();
    var row = findRowById_(sheet, 4, id);
    if (row !== -1) sheet.getRange(row, 3).setValue(isDone);
  }, ['할일_DB']);
}

function deleteTodo(id) {
  withLock_(function () {
    var sheet = initTodoDB();
    var row = findRowById_(sheet, 4, id);
    if (row !== -1) sheet.deleteRow(row);
  }, ['할일_DB']);
}

// 📌 월간 일정 가져올 때 카테고리도 함께 반환 (+ 일일수업변경_DB 최우선 반영)

function getMonthlyData(year, month) {
  var tz = Session.getScriptTimeZone();
  var result = {};
  var prefix = year + '-' + ('0' + month).slice(-2) + '-';

  var ctx = buildHolidayContext(new Date(year, month - 1, 1), new Date(year, month, 1));
  for (var ds in ctx.labels) {
    if (ds.indexOf(prefix) !== 0) continue;
    if (!result[ds]) result[ds] = { events: [], subjects: [] };
    ctx.labels[ds].forEach(function (title) {
      result[ds].events.push({ display: "🚩 " + title, rawTitle: title, id: "", category: "", isHoliday: (title in ctx.realTitle) ? ctx.realTitle[title] : isRealHoliday(title) });
    });
  }

  var data = getSheetValues_('학교행사');
  if (data) {
    for (var i = 2; i < data.length; i++) {
      if (data[i][0]) {
        var dateStr = toDateStr(data[i][0], tz);
        if (dateStr.indexOf(prefix) !== 0) continue;
        if (!result[dateStr]) result[dateStr] = { events: [], subjects: [] };
        var category = data[i][4] || "";
        var rawTitle = data[i][1];
        var displayTitle = category ? "[" + category + "] " + rawTitle : rawTitle;
        result[dateStr].events.push({ display: displayTitle, rawTitle: rawTitle, id: data[i][6] || "", category: category, isHoliday: false });
      }
    }
  }

  var dbData = getSheetValues_('주간/일일기록_DB');
  if (dbData) {
    for (var j = 1; j < dbData.length; j++) {
      if (dbData[j][0]) {
        var rowDateStr = toDateStr(dbData[j][0], tz);
        if (rowDateStr.indexOf(prefix) === 0 && dbData[j][2] > 0) {
          if (!result[rowDateStr]) result[rowDateStr] = { events: [], subjects: [] };
          result[rowDateStr].subjects.push({ period: dbData[j][2], subj: dbData[j][3] });
        }
      }
    }
  }

  var overrideMap = getDailyOverridesMap_();
  Object.keys(overrideMap).forEach(function (ods) {
    if (ods.indexOf(prefix) !== 0) return;
    if (!result[ods]) result[ods] = { events: [], subjects: [] };
    result[ods].subjects = overrideMap[ods]
      .filter(function (s) { return s.subject !== ''; })
      .map(function (s) { return { period: s.period, subj: s.subject }; });
  });

  for (var key in result) {
    if (result[key].subjects.length > 0) {
      result[key].subjects.sort(function (a, b) { return a.period - b.period; });
      result[key].subjectStr = result[key].subjects.map(function (s) { return s.subj; }).join(' ');
    }
  }
  return result;
}

// 📌 학생 명단 불러올 때 'name', 'names', 빈칸 등 유령 학생 완벽 필터링 차단
function getStudents() {
  try {
    var rName = ySheet_('학생명부');
    var rows = getSheetValues_(rName);
    if (rows === null && rName !== '학생명부') return [];
    if (rows === null) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.insertSheet('학생명부');
      sheet.getRange("A1:E1").setValues([['학년', '반', '번호', '이름', '성별']]).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      var sampleStudents = [["강감찬"], ["김유신"], ["이순신"]];
      sheet.getRange(2, 4, sampleStudents.length, 1).setValues(sampleStudents);
      dropSheetCache_('학생명부');
      return ["강감찬", "김유신", "이순신"];
    }
    if (rows.length < 2) return [];
    var nameCol = resolveRosterCols_(rows[0]).name;
    return rows.slice(1).map(function (r) { return mdStr_(r[nameCol]).trim(); })
                  .filter(function (n) { return n !== '' && !rosterGhost_(n); });
  } catch (e) { return []; }
}

// 📌 성별 포함 학생 명단 불러올 때도 필터링 똑같이 엄격하게 적용
function getStudentsWithGender() {
  try {
    var data = getSheetValues_(ySheet_('학생명부'));
    if (!data || data.length < 2) return [];

    var cols = resolveRosterCols_(data[0]);
    var nameCol = cols.name, genderCol = cols.gender;

    var students = [];
    for (var r = 1; r < data.length; r++) {
      var rawName = data[r][nameCol];
      var name = rawName ? String(rawName).trim() : '';
      var gender = (genderCol !== -1 && data[r][genderCol]) ? String(data[r][genderCol]).trim() : '';
      var lower = name.toLowerCase();
      if (name !== '' && lower !== 'name' && lower !== 'names' && name !== '이름' && name !== '성명') {
        students.push({ name: name, gender: gender });
      }
    }
    return students;
  } catch (e) { return []; }
}

// ID가 비어 있거나 겹치는 행에 고유 ID를 채워 넣음 (예전에 쓴 기록은 ID가 없어 수정·삭제가 한 건에 몰리는 문제 방지)
function ensureRowIds_(sheetName, idCol) {
  var data = getSheetValues_(sheetName) || [];
  var seen = {}, need = false;
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0] && !data[i][1]) continue;
    var id = String(data[i][idCol - 1] === null || data[i][idCol - 1] === undefined ? '' : data[i][idCol - 1]);
    if (!id || seen[id]) { need = true; break; }
    seen[id] = 1;
  }
  if (!need) return;
  withLock_(function () {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sheet) return;
    var lr = sheet.getLastRow();
    if (lr < 2) return;
    var keys = sheet.getRange(2, 1, lr - 1, 2).getValues();
    var range = sheet.getRange(2, idCol, lr - 1, 1);
    var vals = range.getValues(), used = {}, changed = false;
    for (var r = 0; r < vals.length; r++) {
      if (!keys[r][0] && !keys[r][1] && !vals[r][0]) continue;
      var cur = String(vals[r][0] === null || vals[r][0] === undefined ? '' : vals[r][0]);
      if (!cur || used[cur]) { cur = Utilities.getUuid(); vals[r][0] = cur; changed = true; }
      used[cur] = 1;
    }
    if (changed) { range.setNumberFormat('@'); range.setValues(vals); }
  }, [sheetName]);
}

function initObservationDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('관찰일지_DB');
  if (!sheet) {
    sheet = ss.insertSheet('관찰일지_DB');
    sheet.appendRow(['날짜', '학생명', '관찰내용', 'ID']);
    sheet.getRange("A1:D1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
  }
  return sheet;
}

function getObservationLogs() {
  var data = getSheetValues_('관찰일지_DB');
  if (data === null) { initObservationDB(); data = getSheetValues_('관찰일지_DB') || []; }
  ensureRowIds_('관찰일지_DB', 4);
  data = getSheetValues_('관찰일지_DB') || [];
  var logs = [];
  for (var i = data.length - 1; i > 0; i--) {
    if (!data[i][0]) continue;
    logs.push({
      id: String(data[i][3] || ""),
      date: toDateStr(data[i][0]) || String(data[i][0]),
      student: String(data[i][1] || ""),
      content: String(data[i][2] === null || data[i][2] === undefined ? "" : data[i][2])
    });
  }
  return logs;
}

function addObservationLog(dateStr, student, content) {
  return withLock_(function () {
    var sheet = initObservationDB();
    var newId = Utilities.getUuid();
    sheet.appendRow([dateStr, student, content, newId]);
    return { id: newId, date: dateStr, student: student, content: content };
  }, ['관찰일지_DB']);
}

// 관찰일지 수정 (날짜 / 학생(여러 명은 쉼표로 연결) / 내용)
function updateObservationLog(id, dateStr, student, content) {
  return withLock_(function () {
    var sheet = initObservationDB();
    var row = findRowById_(sheet, 4, id);
    if (row === -1) return { success: false, msg: '수정할 관찰일지를 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.' };
    sheet.getRange(row, 1, 1, 3).setValues([[dateStr, student, content]]);
    return { success: true };
  }, ['관찰일지_DB']);
}

function deleteObservationLog(id) {
  withLock_(function () {
    var sheet = initObservationDB();
    var row = findRowById_(sheet, 4, id);
    if (row !== -1) sheet.deleteRow(row);
  }, ['관찰일지_DB']);
}

function initMemoDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('교무메모_DB');
  if (!sheet) {
    sheet = ss.insertSheet('교무메모_DB');
    sheet.appendRow(['날짜', '메모내용', 'ID']);
    sheet.getRange("A1:C1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
  }
  return sheet;
}

function getTeacherMemos() {
  var data = getSheetValues_('교무메모_DB');
  if (data === null) { initMemoDB(); data = getSheetValues_('교무메모_DB') || []; }
  ensureRowIds_('교무메모_DB', 3);
  data = getSheetValues_('교무메모_DB') || [];
  var memos = [];
  for (var i = data.length - 1; i > 0; i--) {
    memos.push({ id: data[i][2], date: toDateStr(data[i][0]) || String(data[i][0]), content: data[i][1] });
  }
  return memos;
}

function addTeacherMemo(dateStr, content) {
  return withLock_(function () {
    var sheet = initMemoDB();
    var newId = Utilities.getUuid();
    sheet.appendRow([dateStr, content, newId]);
    return { id: newId, date: dateStr, content: content };
  }, ['교무메모_DB']);
}

function updateTeacherMemo(id, dateStr, content) {
  return withLock_(function () {
    var sheet = initMemoDB();
    var row = findRowById_(sheet, 3, id);
    if (row === -1) return { success: false, msg: '수정할 메모를 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.' };
    sheet.getRange(row, 1, 1, 2).setValues([[dateStr, content]]);
    return { success: true };
  }, ['교무메모_DB']);
}

function deleteTeacherMemo(id) {
  withLock_(function () {
    var sheet = initMemoDB();
    var row = findRowById_(sheet, 3, id);
    if (row !== -1) sheet.deleteRow(row);
  }, ['교무메모_DB']);
}

function initNoticeDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('안내_DB');
  if (!sheet) {
    sheet = ss.insertSheet('안내_DB');
    sheet.appendRow(['날짜', '구분', '내용', 'ID', '종료일']);
    sheet.getRange("A1:E1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    sheet.getRange("A:A").setNumberFormat('@');
  }
  return sheet;
}

function normalizeNoticeCat_(cat) {
  var c = String(cat || '').replace(/[\[\]]/g, '').trim();
  if (c === '학생안내' || c === '학년안내' || c === '학교안내') return c;
  return '학생안내';
}

function getNotices() {
  var data = getSheetValues_('안내_DB');
  if (data === null) { initNoticeDB(); data = getSheetValues_('안내_DB') || []; }
  ensureRowIds_('안내_DB', 4);
  data = getSheetValues_('안내_DB') || [];
  var tz = Session.getScriptTimeZone();
  var notices = [];
  for (var i = data.length - 1; i > 0; i--) {
    if (!data[i][0] && !data[i][2]) continue;
    notices.push({
      id: String(data[i][3] || ''),
      date: toDateStr(data[i][0], tz) || String(data[i][0] || ''),
      endDate: data[i][4] ? (toDateStr(data[i][4], tz) || String(data[i][4])) : '',
      category: normalizeNoticeCat_(data[i][1]),
      content: String(data[i][2] === null || data[i][2] === undefined ? '' : data[i][2])
    });
  }
  return notices;
}

// 안내_DB 5열(종료일): 비어 있으면 하루짜리, 있으면 시작일~종료일 동안 날마다 보임
function noticeEndStr_(startStr, endStr) {
  var e = endStr ? (toDateStr(endStr) || String(endStr)) : '';
  return (e && e > startStr) ? e : '';
}
function ensureNoticeEndHeader_(sheet) {
  if (!String(sheet.getRange(1, 5).getValue() || '').trim()) sheet.getRange(1, 5).setValue('종료일');
}

function addNotice(dateStr, category, content, endDateStr) {
  return withLock_(function () {
    var sheet = initNoticeDB();
    ensureNoticeEndHeader_(sheet);
    var newId = Utilities.getUuid();
    var ds = toDateStr(dateStr) || String(dateStr || '');
    var cat = normalizeNoticeCat_(category);
    var txt = String(content || '').trim();
    var rowIdx = Math.max(sheet.getLastRow(), 1) + 1;
    sheet.getRange(rowIdx, 1).setNumberFormat('@').setValue(ds);
    sheet.getRange(rowIdx, 2, 1, 3).setValues([[cat, txt, newId]]);
    var es = noticeEndStr_(ds, endDateStr);
    sheet.getRange(rowIdx, 5).setNumberFormat('@').setValue(es);
    return { id: newId, date: ds, endDate: es, category: cat, content: txt };
  }, ['안내_DB']);
}

function updateNotice(id, dateStr, category, content, endDateStr) {
  return withLock_(function () {
    var sheet = initNoticeDB();
    ensureNoticeEndHeader_(sheet);
    var row = findRowById_(sheet, 4, id);
    if (row === -1) return { success: false, msg: '수정할 안내를 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.' };
    var ds = toDateStr(dateStr) || String(dateStr || '');
    var cat = normalizeNoticeCat_(category);
    var txt = String(content || '').trim();
    sheet.getRange(row, 1).setNumberFormat('@').setValue(ds);
    sheet.getRange(row, 2, 1, 2).setValues([[cat, txt]]);
    if (endDateStr !== undefined) sheet.getRange(row, 5).setNumberFormat('@').setValue(noticeEndStr_(ds, endDateStr));
    return { success: true };
  }, ['안내_DB']);
}

function deleteNotice(id) {
  return withLock_(function () {
    var sheet = initNoticeDB();
    var row = findRowById_(sheet, 4, id);
    if (row !== -1) { sheet.deleteRow(row); return true; }
    return false;
  }, ['안내_DB']);
}

function initEditorDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('스마트메모_DB');
  if (!sheet) {
    sheet = ss.insertSheet('스마트메모_DB');
    sheet.appendRow(['ID', 'Content', 'LastUpdated']);
    sheet.getRange("A1:C1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    sheet.appendRow(['memo_1', '', new Date()]);
  }
  return sheet;
}

function loadEditorContent() {
  var data = getSheetValues_('스마트메모_DB');
  if (data === null) { initEditorDB(); data = getSheetValues_('스마트메모_DB') || []; }
  return (data.length > 1) ? (data[1][1] || "") : "";
}

function saveEditorContent(content) {
  return withLock_(function () {
    var sheet = initEditorDB();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) sheet.appendRow(['memo_1', content, new Date()]);
    else { sheet.getRange(2, 2).setValue(content); sheet.getRange(2, 3).setValue(new Date()); }
    return true;
  }, ['스마트메모_DB']);
}

function initBudgetDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('예산장부_DB');
  if (!sheet) {
    sheet = ss.insertSheet('예산장부_DB');
    sheet.appendRow(['ID', '예산명', '총지급액', '사용일자', '분류', '사용내역', '구입처', '수량', '단가', '금액', '링크']);
    sheet.getRange("A1:K1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
  }
  return sheet;
}

function getBudgetData() {
  var data = getSheetValues_('예산장부_DB');
  if (data === null) { initBudgetDB(); data = getSheetValues_('예산장부_DB') || []; }
  var budgets = {};
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var id = row[0], bName = row[1], bTotal = row[2];
    var date = row[3], category = row[4], item = row[5], vendor = row[6];
    var qty = row[7], price = row[8], sum = row[9], link = row[10];
    if (bName) {
      if (!budgets[bName]) budgets[bName] = { total: bTotal, used: 0, entries: [] };
      // 예산 첫 줄(총지급액만 있는 줄)을 빼고, 한 칸이라도 적힌 줄은 모두 내역으로 봄 (시트처럼 빈칸 허용)
      if ([date, category, item, vendor, qty, price, sum, link].some(function (v) { return v !== '' && v !== null && v !== undefined; })) {
        var dateStr = date ? (toDateStr(date) || String(date)) : '';
        var entryObj = { id: id, date: dateStr, category: category, item: item, vendor: vendor, qty: qty, price: price, sum: sum, link: link };
        budgets[bName].used += Number(sum) || 0;
        budgets[bName].entries.push(entryObj);
      }
    }
  }
  return budgets;
}

function saveNewBudget(name, totalAmount) {
  return withLock_(function () {
    var sheet = initBudgetDB();
    sheet.appendRow([Utilities.getUuid(), name, totalAmount, '', '', '', '', '', '', '', '']);
    dropSheetCache_('예산장부_DB');
    return getBudgetData();
  }, ['예산장부_DB']);
}

function addBudgetEntry(bName, bTotal, entry) {
  return withLock_(function () {
    var sheet = initBudgetDB();
    // 화면(시트형 표)에서 만든 ID가 있으면 그대로 써서, 저장 직후 이어서 고칠 수 있게 함
    var newId = (entry && /^[\w-]{8,64}$/.test(String(entry.id || ''))) ? String(entry.id) : Utilities.getUuid();
    sheet.appendRow([newId, bName, bTotal, entry.date, entry.category, entry.item, entry.vendor, entry.qty, entry.price, entry.sum, entry.link]);
    dropSheetCache_('예산장부_DB');
    return getBudgetData();
  }, ['예산장부_DB']);
}

function editBudgetEntry(bName, entryId, entry) {
  return withLock_(function () {
    var sheet = initBudgetDB();
    var row = findRowById_(sheet, 1, entryId);
    if (row !== -1 && sheet.getRange(row, 2).getValue() === bName) {
      sheet.getRange(row, 4, 1, 8).setValues([[ entry.date, entry.category, entry.item, entry.vendor, entry.qty, entry.price, entry.sum, entry.link ]]);
    }
    dropSheetCache_('예산장부_DB');
    return getBudgetData();
  }, ['예산장부_DB']);
}

function deleteBudgetEntry(id) {
  return withLock_(function () {
    var sheet = initBudgetDB();
    var row = findRowById_(sheet, 1, id);
    if (row !== -1) sheet.deleteRow(row);
    dropSheetCache_('예산장부_DB');
    return getBudgetData();
  }, ['예산장부_DB']);
}

function deleteEntireBudget(bName) {
  return withLock_(function () {
    var sheet = initBudgetDB(), data = sheet.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) { if (data[i][1] === bName) { sheet.deleteRow(i + 1); } }
    dropSheetCache_('예산장부_DB');
    return getBudgetData();
  }, ['예산장부_DB']);
}

function getStudentPortfolio(studentName) {
  var portfolio = [];
  ensureRowIds_('관찰일지_DB', 4);

  var obsData = getSheetValues_('관찰일지_DB');
  if (obsData) {
    for (var i = 1; i < obsData.length; i++) {
      var obsNames = String(obsData[i][1] || "").split(',').map(function (x) { return x.trim(); });
      if (obsData[i][0] && obsNames.indexOf(studentName) !== -1) {
        portfolio.push({
          type: '🔍 관찰일지',
          id: String(obsData[i][3] || ""),
          student: String(obsData[i][1] || ""),
          date: toDateStr(obsData[i][0]) || String(obsData[i][0]),
          content: String(obsData[i][2] === null || obsData[i][2] === undefined ? "" : obsData[i][2])
        });
      }
    }
  }

  var alData = getSheetValues_('알림장_DB');
  if (alData) {
    for (var j = 1; j < alData.length; j++) {
      var studentNotice = String(alData[j][6] || "");
      if (studentNotice.indexOf(studentName) !== -1) {
        portfolio.push({ type: '📢 알림장(개별)', date: toDateStr(alData[j][0]) || String(alData[j][0]), content: studentNotice });
      }
    }
  }

  portfolio.sort(function (a, b) { return new Date(b.date) - new Date(a.date); });
  return portfolio;
}

function initAttendanceDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('출결_DB');
  if (!sheet) {
    sheet = ss.insertSheet('출결_DB');
    sheet.appendRow(['시작일', '학생명', '상태', '사유', '증빙서류', 'ID', '종료일', '결석일수']);
    sheet.getRange("A1:H1").setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
  } else {
    if (sheet.getLastColumn() < 7) {
      sheet.getRange(1, 7).setValue('종료일').setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      sheet.getRange(1, 8).setValue('결석일수').setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    }
  }
  return sheet;
}

// 📌 1. 웹앱 화면에서 최신 날짜가 위로 오도록 정렬하는 기능 추가
function getAttendance() {
  var data = getSheetValues_('출결_DB');
  if (data === null) { initAttendanceDB(); data = getSheetValues_('출결_DB') || []; }
  var records = [];
  for (var i = data.length - 1; i > 0; i--) {
    if (!data[i][0]) continue;
    var sDateStr = toDateStr(data[i][0]) || String(data[i][0]);
    var eDateStr = data[i][6] ? (toDateStr(data[i][6]) || String(data[i][6])) : sDateStr;
    records.push({
      id: data[i][5], date: sDateStr, endDate: data[i][6] ? eDateStr : "",
      days: data[i][7] || 1, student: data[i][1], status: data[i][2], reason: data[i][3], doc: data[i][4]
    });
  }
  records.sort(function(a, b) { return new Date(b.date) - new Date(a.date); });
  return records;
}
 // 📌 2. 구글 시트 원본 DB에서도 날짜순(오름차순)으로 깔끔하게 물리적 정렬 유지
function addAttendance(dateStr, endDateStr, days, student, status, reason, doc) {
  return withLock_(function () {
    var sheet = initAttendanceDB();
    var newId = Utilities.getUuid();
    sheet.appendRow([dateStr, student, status, reason, doc, newId, endDateStr, days]);
    
    // 💡 추가된 부분: 새로운 데이터가 추가될 때마다 시트를 시작일(A열) 기준 오름차순으로 정렬
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).sort({column: 1, ascending: true});
    }
    return true;
  }, ['출결_DB']);
}

function updateAttendanceDoc(id, newDocStatus) {
  return withLock_(function () {
    var sheet = initAttendanceDB();
    var row = findRowById_(sheet, 6, id);
    if (row === -1) return false;
    sheet.getRange(row, 5).setValue(newDocStatus);
    return true;
  }, ['출결_DB']);
}

function deleteAttendance(id) {
  return withLock_(function () {
    var sheet = initAttendanceDB();
    var row = findRowById_(sheet, 6, id);
    if (row === -1) return false;
    sheet.deleteRow(row);
    return true;
  }, ['출결_DB']);
}
// 📌 출결 기록 수정 기능 추가
function editAttendance(id, dateStr, endDateStr, days, student, status, reason, doc) {
  return withLock_(function () {
    var sheet = initAttendanceDB();
    var row = findRowById_(sheet, 6, id);
    if (row === -1) return false;
    sheet.getRange(row, 1, 1, 8).setValues([[dateStr, student, status, reason, doc, id, endDateStr, days]]);
    return true;
  }, ['출결_DB']);
}
/** ==========================================
 * [신규] 범용 기록 (체크리스트) DB 관리
 * 시트 열 구조: A ID | B 날짜 | C 주제 | D 번호 | E 이름 | F 체크(O) | G~ 자유 기록 칸(칸1~칸20) | 비고 | 칸수
 * 한 시트에 모든 체크리스트가 '주제' 열로 구분되어 쌓입니다. 체크리스트마다 화면에 보이는 칸 수(칸수 열)가 따로 저장됩니다.
 * 시트에서 직접 입력해도 웹앱에 반영됩니다.
 * ========================================== */
var UNI_SHEET = '범용기록_DB';
var UNI_MAX_COLS = 20;       // 자유 기록 칸을 최대 몇 개까지 늘릴 수 있는지
var UNI_DEFAULT_COLS = 5;    // 새 체크리스트의 처음 칸 수 (화면의 ➕/➖ 버튼으로 바꿈)
var UNI_CHECK_COL = 6;       // 체크 열
function uniNoteCol_() { return 7 + UNI_MAX_COLS; }
function uniCountCol_() { return 8 + UNI_MAX_COLS; }
function uniTotalCols_() { return 8 + UNI_MAX_COLS; }

function initUniversalDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(UNI_SHEET);

  // 열 구조가 다른 예전 시트는 지우지 않고 백업 이름으로 바꿔 둠
  if (sheet) {
    var lastHeader = sheet.getLastColumn() >= uniCountCol_() ? String(sheet.getRange(1, uniCountCol_()).getValue()).trim() : '';
    if (lastHeader !== '칸수') {
      var bk = UNI_SHEET + '_이전형식백업';
      if (ss.getSheetByName(bk)) bk += '_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMddHHmm');
      try { sheet.setName(bk); } catch (e) {}
      dropSheetCache_(UNI_SHEET);
      sheet = ss.getSheetByName(UNI_SHEET);
    }
  }

  if (!sheet) {
    try {
      sheet = ss.insertSheet(UNI_SHEET);
      var header = ['ID', '날짜', '주제', '번호', '이름', '체크'];
      for (var i = 1; i <= UNI_MAX_COLS; i++) header.push('칸' + i);
      header.push('비고');
      header.push('칸수');
      var total = header.length;
      if (sheet.getMaxColumns() < total) sheet.insertColumnsAfter(sheet.getMaxColumns(), total - sheet.getMaxColumns());
      sheet.getRange(1, 1, 1, total).setValues([header]).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 50);
      // 자유롭게 기록해도 날짜/수식으로 바뀌지 않도록 전체를 텍스트 서식으로
      sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), total).setNumberFormat('@');
    } catch (e) {
      sheet = ss.getSheetByName(UNI_SHEET);
      if (!sheet) throw e;
    }
  }
  return sheet;
}

function uniStr_(v) { return (v === null || v === undefined) ? '' : String(v); }
function uniIsChecked_(v) {
  var s = uniStr_(v).trim().toUpperCase();
  return s === 'O' || s === 'TRUE' || s === '1' || s === 'V' || s === '✔' || s === '✓' || s === 'ㅇ';
}
function uniClampCols_(v) {
  var n = parseInt(v, 10);
  if (isNaN(n) || n < 1) return UNI_DEFAULT_COLS;
  return Math.min(n, UNI_MAX_COLS);
}

// 1. 모든 데이터와 '주제' 목록 (시트에 쌓인 순서 그대로)
function getUniversalData() {
  var data = getSheetValues_(UNI_SHEET);
  if (data === null) { initUniversalDB(); data = getSheetValues_(UNI_SHEET) || []; }
  var max = UNI_MAX_COLS;
  var tz = Session.getScriptTimeZone();
  var headers = [];
  for (var h = 0; h < max; h++) {
    var hv = (data.length && data[0][6 + h] !== undefined) ? uniStr_(data[0][6 + h]).trim() : '';
    headers.push(hv || ('칸' + (h + 1)));
  }
  var records = [], topics = [], topicCols = {};
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    var topic = uniStr_(data[i][2]).trim();
    if (topic && topics.indexOf(topic) === -1) topics.push(topic);
    var cnt = uniStr_(data[i][7 + max]).trim();
    if (topic && cnt && !Object.prototype.hasOwnProperty.call(topicCols, topic)) topicCols[topic] = uniClampCols_(cnt);
    var cells = [];
    for (var c = 0; c < max; c++) cells.push(uniStr_(data[i][6 + c]));
    records.push({
      id: String(data[i][0]), date: toDateStr(data[i][1], tz) || uniStr_(data[i][1]),
      topic: topic, no: uniStr_(data[i][3]), student: uniStr_(data[i][4]),
      checked: uniIsChecked_(data[i][5]), cells: cells, note: uniStr_(data[i][6 + max])
    });
  }
  topics.forEach(function (t) { if (!Object.prototype.hasOwnProperty.call(topicCols, t)) topicCols[t] = UNI_DEFAULT_COLS; });
  return { topics: topics, records: records, headers: headers, topicCols: topicCols, maxCols: max };
}

// 2. 새 체크리스트: 학생명부의 모든 학생을 한 줄씩 만들어 단일 시트에 쌓음 (자유 기록 칸은 처음 5개)
function createChecklist(topic, dateStr) {
  return atDateYear_(dateStr || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'), function () { return createChecklistCore_(topic, dateStr); });
}
function createChecklistCore_(topic, dateStr) {
  return withLock_(function () {
    topic = String(topic || '').trim();
    if (!topic) throw new Error('주제 이름을 입력해 주세요.');
    if (topic.length > 60) throw new Error('주제 이름이 너무 깁니다. (60자 이내)');

    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    if (lr >= 2) {
      var tops = sheet.getRange(2, 3, lr - 1, 1).getValues();
      for (var i = 0; i < tops.length; i++) {
        if (String(tops[i][0]).trim() === topic) throw new Error('이미 같은 이름의 체크리스트가 있습니다.');
      }
    }

    var students = getStudents();
    if (!students.length) throw new Error('학생명부에 학생이 없습니다. 먼저 [데이터 관리] 탭에서 학생명부를 입력해 주세요.');

    var ds = toDateStr(dateStr) || toDateStr(new Date());
    var total = uniTotalCols_();
    var rows = students.map(function (name, idx) {
      var row = [Utilities.getUuid(), ds, topic, String(idx + 1), name, ''];
      for (var k = 0; k < UNI_MAX_COLS; k++) row.push('');
      row.push('');                          // 비고
      row.push(String(UNI_DEFAULT_COLS));    // 칸수
      return row;
    });
    var start = Math.max(lr, 1) + 1;
    sheet.getRange(start, 1, rows.length, total).setNumberFormat('@').setValues(rows);
    return rows.length;
  }, [UNI_SHEET]);
}

// 2-1. 학생명부에 새로 생긴 학생(전입생 등)을 체크리스트에 추가
function addChecklistStudents(topic, names) {
  return withLock_(function () {
    topic = String(topic || '').trim();
    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    var total = uniTotalCols_(), countIdx = uniCountCol_() - 1, tz = Session.getScriptTimeZone();
    var all = lr >= 2 ? sheet.getRange(2, 1, lr - 1, total).getValues() : [];
    var have = {}, date = '', cols = '';
    all.forEach(function (r) {
      if (String(r[2]).trim() !== topic) return;
      have[uniStr_(r[4]).trim()] = true;
      if (!date) date = toDateStr(r[1], tz) || uniStr_(r[1]);
      if (!cols) cols = uniStr_(r[countIdx]);
    });
    if (!date) throw new Error('체크리스트를 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.');
    var roster = atDateYear_(date, function () { return getStudents(); });
    var want = {}; (names || []).forEach(function (n) { want[String(n).trim()] = true; });
    var rows = [];
    roster.forEach(function (name, idx) {
      if (have[name] || !want[name]) return;
      var row = [Utilities.getUuid(), date, topic, String(idx + 1), name, ''];
      for (var k = 0; k < UNI_MAX_COLS; k++) row.push('');
      row.push(''); row.push(cols || String(UNI_DEFAULT_COLS));
      rows.push(row);
    });
    if (rows.length) sheet.getRange(Math.max(lr, 1) + 1, 1, rows.length, total).setNumberFormat('@').setValues(rows);
    return rows.length;
  }, [UNI_SHEET]);
}

// 3. 한 줄 체크/해제
function setChecklistChecked(id, checked) {
  return withLock_(function () {
    var sheet = initUniversalDB();
    var row = findRowById_(sheet, 1, id);
    if (row === -1) return false;
    sheet.getRange(row, UNI_CHECK_COL).setNumberFormat('@').setValue(checked ? 'O' : '');
    return true;
  }, [UNI_SHEET]);
}

// 4. 자유 기록 칸 / 비고 수정  (field: 'c1' ~ 'c20' 또는 'note')
function updateChecklistField(id, field, value) {
  return withLock_(function () {
    var col;
    if (field === 'note') col = uniNoteCol_();
    else {
      var m = /^c(\d+)$/.exec(String(field));
      var k = m ? Number(m[1]) : 0;
      if (k < 1 || k > UNI_MAX_COLS) throw new Error('잘못된 칸입니다.');
      col = UNI_CHECK_COL + k;
    }
    var sheet = initUniversalDB();
    var row = findRowById_(sheet, 1, id);
    if (row === -1) return false;
    sheet.getRange(row, col).setNumberFormat('@').setValue(String(value === null || value === undefined ? '' : value).substring(0, 500));
    return true;
  }, [UNI_SHEET]);
}

// 5. 한 체크리스트의 자유 기록 칸 수 변경 (줄여도 시트의 기록은 지워지지 않고 화면에서만 숨겨짐)
function setChecklistCols(topic, count) {
  return withLock_(function () {
    var n = parseInt(count, 10);
    if (isNaN(n) || n < 1 || n > UNI_MAX_COLS) throw new Error('칸 수는 1~' + UNI_MAX_COLS + ' 사이여야 합니다.');
    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    if (lr < 2) return 0;
    var tops = sheet.getRange(2, 3, lr - 1, 1).getValues();
    var rng = sheet.getRange(2, uniCountCol_(), lr - 1, 1);
    var vals = rng.getValues();
    var changed = 0;
    for (var i = 0; i < tops.length; i++) {
      if (String(tops[i][0]).trim() === topic) { vals[i][0] = String(n); changed++; }
    }
    rng.setNumberFormat('@').setValues(vals);
    return changed;
  }, [UNI_SHEET]);
}

// 6. 한 주제 전체 체크/해제
function setChecklistAll(topic, checked) {
  return withLock_(function () {
    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    if (lr < 2) return 0;
    var tops = sheet.getRange(2, 3, lr - 1, 1).getValues();
    var rng = sheet.getRange(2, UNI_CHECK_COL, lr - 1, 1);
    var vals = rng.getValues();
    var n = 0;
    for (var i = 0; i < tops.length; i++) {
      if (String(tops[i][0]).trim() === topic) { vals[i][0] = checked ? 'O' : ''; n++; }
    }
    rng.setValues(vals);
    return n;
  }, [UNI_SHEET]);
}

// 7. 체크리스트(주제) 통째로 삭제
function deleteChecklist(topic) {
  return withLock_(function () {
    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    if (lr < 2) return 0;
    var tops = sheet.getRange(2, 3, lr - 1, 1).getValues();
    var n = 0;
    for (var i = tops.length - 1; i >= 0; i--) {
      if (String(tops[i][0]).trim() === topic) { sheet.deleteRow(i + 2); n++; }
    }
    return n;
  }, [UNI_SHEET]);
}

// 8. 한 줄(학생) 삭제
function deleteUniversalRecord(id) {
  return withLock_(function () {
    var sheet = initUniversalDB();
    var row = findRowById_(sheet, 1, id);
    if (row !== -1) { sheet.deleteRow(row); return true; }
    return false;
  }, [UNI_SHEET]);
}


/** ==========================================
 * [추가] 월중계획표 사진 → 형광펜 일정 자동 인식
 * ▶ 기존 Code.gs 맨 아래에 이 내용 전체를 붙여넣으세요. (기존 코드는 수정하지 않습니다)
 * ▶ 키 종류 자동 판별: 'sk-' 로 시작하면 OpenAI, 그 외(AIza...)는 Gemini
 * ========================================== */
var AI_GEMINI_MODEL = 'gemini-3.8-flash';   // 실제 호출은 맨 아래 hkGemini_ (HK_GEMINI_MODELS 순서대로). 모델명이 바뀌면 그 목록을 수정
var AI_OPENAI_MODEL = 'gpt-4o-mini';
var SCAN_CATEGORIES = ['학교', '학년', '업무', '개인'];

// QR코드에 넣을 웹앱 주소
function getWebAppUrl() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

// 설치 점검: Apps Script 편집기에서 scanSelfCheck 를 선택해 ▶실행 → 아래 '실행 로그'를 확인
function scanSelfCheck() {
  var report = [];
  report.push((typeof doGet === 'function')
    ? 'OK  doGet 함수 있음'
    : 'NG  doGet 없음 → 원본 Code.gs 내용이 지워졌습니다. 원본 Code.gs를 복원한 뒤 이 추가 코드를 맨 아래에 붙이세요.');
  report.push((typeof analyzePlanImage === 'function')
    ? 'OK  사진 분석 함수 있음'
    : 'NG  사진 분석 함수 없음 → 추가 코드가 빠졌습니다.');
  var url = getWebAppUrl();
  report.push(url ? 'OK  웹앱 주소: ' + url : 'NG  웹앱 주소 없음 → 배포 후 다시 확인하세요.');
  var key = getApiKey_();
  report.push(key ? 'OK  API 키 저장됨 (' + (/^sk-/.test(key) ? 'OpenAI' : 'Gemini') + ')'
                  : 'NG  API 키 없음 → 웹앱 [환경 설정]에서 저장하세요.');
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('학교행사');
  report.push(sh ? 'OK  학교행사 시트 있음' : 'NG  학교행사 시트 없음');
  report.forEach(function (r) { Logger.log(r); });
  return report.join('\n');
}

// 외부 요청 권한 승인용: 편집기에서 실행해 권한을 허용하세요
function testExternalAccess() {
  var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });
  Logger.log('OK  외부 요청 가능 (응답 코드 ' + r.getResponseCode() + ')');
}

function getApiKey_() {
  var s = getSettings();
  return String(s['hk_api_key'] || '').trim();
}

// variant: 'A' = 형광펜 + [ ] / < >,  'B' = 형광펜 + 네모 상자,  'C' = ▷ 삼각형 + ([ ] / < > / 네모 상자) (형광펜 불필요)
function buildPlanPrompt_(year, month, variant) {
  var rules = {
    A: '2번 이미지는 형광펜(노란색 또는 초록색)으로 칠한 구간의 글씨만 남긴 것입니다. 칠한 구간의 앞뒤가 대괄호 [ ] 또는 꺾쇠 < > 로 묶여 있는 것만 대상입니다.',
    B: '2번 이미지는 형광펜으로 칠한 구간의 글씨와, 그 구간을 둘러싼 네모 상자 표시만 남긴 것입니다. 형광펜이 칠해지고 네모 상자로 둘러싸인 구간만 대상입니다.',
    C: '2번 이미지는 펜으로 그린 표시(▷ 삼각형, [ ], < >, 네모 상자)와 그 근처 글씨만 남긴 것입니다. 형광펜은 없을 수도 있습니다. 구간 앞에 ▷ 삼각형이 있고, 그 구간이 [ ], < >, 네모 상자 중 하나로 묶여 있는 것만 대상입니다.'
  };
  var v = rules[variant] ? variant : 'A';
  var lines = [
    '이미지가 2장 주어집니다.',
    '[1번 이미지] 초등학교 ' + year + '년 ' + month + '월 "월중 교육계획표" 원본입니다. 날짜(일)와 요일을 확인하는 용도입니다.',
    '[2번 이미지] 1번 표에서 표시된 부분의 글씨와 표시만 남긴 이미지입니다. ' + rules[v],
    '',
    '[해야 할 일]',
    '1. 2번 이미지에서 대상 구간을 모두 찾아 marks 목록에 하나씩 적습니다.',
    '2. 각 구간의 글씨를 옮겨 적습니다. 묶는 기호와 삼각형은 글씨에 넣지 않습니다.',
    '3. 각 구간의 글씨가 1번 이미지의 어느 행인지 찾아 그 행의 날짜(일)를 day로 정합니다.',
    '4. 대상이 아닌 글씨는 절대 포함하지 마세요. 1번 이미지에 글씨가 아무리 많아도 제외합니다.',
    '5. 구간 하나에 일정 하나입니다. 구간 개수보다 많은 일정을 만들지 마세요.',
    '6. 불분명하거나 확실하지 않은 글씨는 추측하지 말고 제외합니다.',
    '',
    '[규칙]',
    '- day: 날짜(일) 숫자 1~31.',
    '- title: 구간 안의 글씨를 최대한 그대로. 앞의 "- " 기호는 제거. 시간·장소 괄호는 유지.',
    '- category: "학교"(전교생·전체 교직원 행사), "학년"(특정 학년·반 활동), "업무"(교직원 회의·연수·출장·서류 제출 마감), "개인"(그 외 개인 일정). 기념일·절기 항목은 "".',
    '- source: 2번 이미지에서 읽은 구간 글씨 원문 그대로.',
    '',
    '[출력] 설명 없이 JSON만 출력하세요. 대상 구간이 하나도 없으면 marks와 events를 빈 배열로 두세요.',
    '{"marks":[{"symbol":"네모 상자","text":"기획회의(09:10, 교장실)"}],"events":[{"day":5,"title":"기획회의(09:10, 교장실)","category":"업무","source":"기획회의(09:10, 교장실)"}]}'
  ];
  return lines.join('\n');
}

function aiHttpError_(res) {
  var code = res.getResponseCode(), msg = '';
  try {
    var j = JSON.parse(res.getContentText());
    msg = (j.error && (j.error.message || j.error)) || '';
    if (typeof msg !== 'string') msg = JSON.stringify(msg);
  } catch (e) { msg = res.getContentText().substring(0, 150); }
  return new Error('AI 서버 오류(' + code + '): ' + String(msg).substring(0, 200));
}

// imgs: [{b64, mime}, ...]
function callGeminiVision_(key, prompt, imgs) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + AI_GEMINI_MODEL + ':generateContent';
  var parts = [{ text: prompt }];
  imgs.forEach(function (im) { parts.push({ inline_data: { mime_type: im.mime, data: im.b64 } }); });
  var payload = {
    contents: [{ parts: parts }],
    generationConfig: { temperature: 0, responseMimeType: 'application/json' }
  };
  var res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  var j = JSON.parse(res.getContentText());
  var cand = j.candidates && j.candidates[0];
  if (!cand || !cand.content || !cand.content.parts) throw new Error('AI가 결과를 돌려주지 않았습니다. (사진을 다시 찍어 보세요)');
  return cand.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
}

function callOpenAiVision_(key, prompt, imgs) {
  var content = [{ type: 'text', text: prompt }];
  imgs.forEach(function (im) {
    content.push({ type: 'image_url', image_url: { url: 'data:' + im.mime + ';base64,' + im.b64, detail: 'high' } });
  });
  var payload = {
    model: AI_OPENAI_MODEL, temperature: 0,
    response_format: { type: 'json_object' },
    messages: [{ role: 'user', content: content }]
  };
  var res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post', contentType: 'application/json',
    headers: { 'Authorization': 'Bearer ' + key },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  var j = JSON.parse(res.getContentText());
  return j.choices[0].message.content;
}

function parseAiJson_(text) {
  var t = String(text || '').replace(/^```(?:json)?\s*/i, '').replace(/```\s*$/, '').trim();
  var s = t.indexOf('{'), e = t.lastIndexOf('}');
  if (s === -1 || e === -1) throw new Error('AI 응답을 읽지 못했습니다. 다시 시도해 주세요.');
  return JSON.parse(t.substring(s, e + 1));
}

// 사진 1장 분석 → 미리보기용 일정 목록 반환 (아직 저장하지 않음)
// b64: 원본 사진, b64Hl: 형광펜 영역만 남긴 사진 (둘 다 base64 JPEG)
function analyzePlanImage(b64, b64Hl, mime, year, month, variant) {
  try {
    year = Number(year); month = Number(month);
    if (!year || !(month >= 1 && month <= 12)) return { success: false, msg: '연도/월이 올바르지 않습니다.' };
    if (!b64 || !b64Hl) return { success: false, msg: '사진 데이터가 없습니다.' };
    if (b64.length > 12000000 || b64Hl.length > 12000000) return { success: false, msg: '사진 용량이 너무 큽니다.' };
    var key = getApiKey_();
    if (!key) return { success: false, msg: '🔑 [환경 설정]에서 API 키를 먼저 저장해 주세요.' };
    mime = mime || 'image/jpeg';

    variant = ['A', 'B', 'C'].indexOf(variant) >= 0 ? variant : 'A';
    var prompt = buildPlanPrompt_(year, month, variant);
    var imgs = [{ b64: b64, mime: mime }, { b64: b64Hl, mime: mime }];
    var text = /^sk-/.test(key) ? callOpenAiVision_(key, prompt, imgs) : callGeminiVision_(key, prompt, imgs);
    var obj = parseAiJson_(text);

    var tz = Session.getScriptTimeZone();
    var existing = {};
    var rows = getSheetValues_('학교행사');
    if (rows && rows.length >= 3) {
      for (var i = 2; i < rows.length; i++) {
        var d = toDateStr(rows[i][0], tz);
        if (d) existing[d + '|' + String(rows[i][1]).trim()] = true;
      }
    }

    var daysInMonth = new Date(year, month, 0).getDate();
    var list = [], seen = {};
    (obj.events || []).forEach(function (ev) {
      var day = parseInt(ev.day, 10);
      var title = String(ev.title || '').replace(/^[\s\-•·]+/, '').trim().substring(0, 100);
      if (!title || isNaN(day) || day < 1 || day > daysInMonth) return;
      var cat = String(ev.category || '').trim();
      if (SCAN_CATEGORIES.indexOf(cat) === -1) cat = '';
      var ds = year + '-' + ('0' + month).slice(-2) + '-' + ('0' + day).slice(-2);
      var k = ds + '|' + title;
      if (seen[k]) return;
      seen[k] = true;
      list.push({ date: ds, title: title, category: cat, exists: !!existing[k] });
    });
    list.sort(function (a, b) { return a.date < b.date ? -1 : (a.date > b.date ? 1 : 0); });
    var markCount = Array.isArray(obj.marks) ? obj.marks.length : -1;
    var warn = '';
    if (markCount === 0 && list.length > 0) warn = '표시를 찾지 못했는데 일정이 추출되었습니다. 결과를 꼭 확인하세요.';
    else if (markCount >= 0 && list.length > markCount) warn = '표시는 ' + markCount + '개인데 일정이 ' + list.length + '개 추출되었습니다. 표시 없는 항목이 섞였을 수 있으니 확인하세요.';
    return { success: true, events: list, warn: warn, variant: variant };
  } catch (e) {
    return { success: false, msg: '⚠️ ' + e.message };
  }
}

// 미리보기에서 확인한 일정을 한 번에 시트 + 캘린더에 저장
function addEventsBatch(list) {
  try {
    return withLock_(function () {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName('학교행사');
      if (!sheet) return { success: false, msg: "'학교행사' 탭이 없습니다." };
      var tz = Session.getScriptTimeZone();
      var calendar = getOrCreateClassCalendar();

      var existing = {};
      var lr = sheet.getLastRow();
      if (lr >= 3) {
        var cur = sheet.getRange(3, 1, lr - 2, 2).getValues();
        for (var i = 0; i < cur.length; i++) {
          var d = toDateStr(cur[i][0], tz);
          if (d) existing[d + '|' + String(cur[i][1]).trim()] = true;
        }
      }

      var newRows = [], added = 0, skipped = 0;
      (list || []).forEach(function (ev) {
        var title = String(ev.title || '').trim();
        var ds = toDateStr(ev.date, tz);
        var cat = SCAN_CATEGORIES.indexOf(ev.category) !== -1 ? ev.category : '';
        if (!title || !ds) { skipped++; return; }
        var k = ds + '|' + title;
        if (existing[k]) { skipped++; return; }
        existing[k] = true;
        var targetDate = parseYmd(ds);
        var desc = (cat ? '[구분] ' + cat + '\n' : '') + '(사진인식등록)';
        var created = calendar.createAllDayEvent(title, targetDate, { description: desc });
        newRows.push([targetDate, title, '', '', cat, '사진인식등록', created.getId(), 'O']);
        added++;
      });

      if (newRows.length) {
        var start = Math.max(sheet.getLastRow(), 2) + 1;
        sheet.getRange(start, 1, newRows.length, 8).setValues(newRows);
        sortEventSheet(sheet);
      }
      return { success: true, added: added, skipped: skipped,
               msg: '✅ ' + added + '건 등록' + (skipped ? ' (중복·오류 ' + skipped + '건 제외)' : '') };
    }, ['학교행사']);
  } catch (e) { return { success: false, msg: '⚠️ ' + e.message }; }
}

/** ==========================================
 * [추가] AI 평가 (행동특성 및 종합의견)
 * 시트 AI평가_DB 열 구조: A 학생명 | B~K 교사 의견 1~10 | L 평어 | M 수정일
 * 의견 칸 제목/칸 수는 설정_DB(hk_ai_headers, hk_ai_cols)에 저장됩니다.
 * ========================================== */
var AI_SHEET_BASE = 'AI평가_DB';
function aiSheet_() { return ySheet_(AI_SHEET_BASE); }
var AI_MAX_OP = 10;

function initAiDB() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(aiSheet_());
  if (!sheet) {
    try {
      sheet = ss.insertSheet(aiSheet_());
      var header = ['학생명'];
      for (var i = 1; i <= AI_MAX_OP; i++) header.push('의견' + i);
      header.push('평어'); header.push('수정일');
      if (sheet.getMaxColumns() < header.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), header.length - sheet.getMaxColumns());
      sheet.getRange(1, 1, 1, header.length).setValues([header]).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
      sheet.setFrozenRows(1);
      sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), header.length).setNumberFormat('@');
    } catch (e) { sheet = ss.getSheetByName(aiSheet_()); if (!sheet) throw e; }
  }
  return sheet;
}

function aiStr_(v) { return (v === null || v === undefined) ? '' : String(v); }

// 학생명부 순서대로 {name, opinions[10], result}
function getAiEvalData() {
  var rows = getSheetValues_(aiSheet_());
  if (rows === null) { initAiDB(); rows = getSheetValues_(aiSheet_()) || []; }
  var students = getStudents();
  var map = {};
  for (var i = 1; i < rows.length; i++) { var n = aiStr_(rows[i][0]).trim(); if (n) map[n] = rows[i]; }
  var out = students.map(function (name) {
    var row = map[name], ops = [];
    for (var k = 0; k < AI_MAX_OP; k++) ops.push(row ? aiStr_(row[1 + k]) : '');
    return { name: name, opinions: ops, result: row ? aiStr_(row[1 + AI_MAX_OP]) : '' };
  });
  return { students: out };
}

function aiRowFor_(sheet, name) {
  var row = findRowById_(sheet, 1, name);
  if (row === -1) {
    row = Math.max(sheet.getLastRow(), 1) + 1;
    sheet.getRange(row, 1).setNumberFormat('@').setValue(name);
  }
  return row;
}

function saveAiOpinion(name, idx, value) {
  return withLock_(function () {
    idx = parseInt(idx, 10);
    if (isNaN(idx) || idx < 0 || idx >= AI_MAX_OP) throw new Error('잘못된 칸입니다.');
    name = String(name || '').trim();
    if (!name) throw new Error('학생 이름이 없습니다.');
    var sheet = initAiDB();
    var row = aiRowFor_(sheet, name);
    sheet.getRange(row, 2 + idx).setNumberFormat('@').setValue(aiStr_(value).substring(0, 2000));
    return true;
  }, [aiSheet_()]);
}

function saveAiResult(name, text) {
  return withLock_(function () {
    name = String(name || '').trim();
    if (!name) throw new Error('학생 이름이 없습니다.');
    var sheet = initAiDB();
    var row = aiRowFor_(sheet, name);
    sheet.getRange(row, 2 + AI_MAX_OP).setNumberFormat('@').setValue(aiStr_(text).substring(0, 5000));
    sheet.getRange(row, 3 + AI_MAX_OP).setNumberFormat('@').setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));
    return true;
  }, [aiSheet_()]);
}

// 학생 이름을 AI에 보내지 않도록 치환 (본인 → 이 학생, 다른 학생 → 다른 학생)
function aiAnonymize_(text, target, roster) {
  var names = roster.filter(function (n) { return n && n.length >= 2; });
  if (names.indexOf(target) === -1 && target.length >= 2) names.push(target);
  names.sort(function (a, b) { return b.length - a.length; });
  names.forEach(function (n) { text = text.split(n).join(n === target ? '이 학생' : '다른 학생'); });
  return text;
}

// 구글시트에 쌓인 자료를 학생 1명 기준으로 모아 글로 만듦
function buildAiSource_(name, opinions, headers) {
  var tz = Session.getScriptTimeZone();
  var settings = getSettings();
  var uniHeaders = {};
  try { uniHeaders = JSON.parse(settings['hk_uni_headers'] || '{}') || {}; } catch (e) { uniHeaders = {}; }
  var sections = [], hasData = false;

  // 1) 담임교사 의견
  var op = [];
  for (var k = 0; k < (opinions || []).length; k++) {
    var t = aiStr_(opinions[k]).trim();
    if (!t) continue;
    var h = aiStr_((headers || [])[k]).trim() || ('의견' + (k + 1));
    op.push('- ' + h + ': ' + t);
  }
  if (op.length) { sections.push('[담임교사 의견]\n' + op.join('\n')); hasData = true; }

  // 2) 출결
  var att = getSheetValues_('출결_DB') || [];
  var attLines = [], cnt = {};
  for (var i = 1; i < att.length; i++) {
    if (aiStr_(att[i][1]).trim() !== name) continue;
    if (!inCtxYear_(att[i][0])) continue; // 이 학년도 기록만
    var st = aiStr_(att[i][2]), days = Number(att[i][7]) || 1;
    var s1 = toDateStr(att[i][0], tz), s2 = att[i][6] ? toDateStr(att[i][6], tz) : '';
    cnt[st] = (cnt[st] || 0) + days;
    attLines.push('- ' + s1 + (s2 && s2 !== s1 ? '~' + s2 : '') + ' ' + st + ' ' + days + '일' + (att[i][3] ? ' (사유: ' + aiStr_(att[i][3]) + ')' : ''));
  }
  if (attLines.length) {
    var sum = Object.keys(cnt).map(function (s) { return s + ' ' + cnt[s] + '일'; }).join(', ');
    sections.push('[출결 기록] 합계: ' + sum + '\n' + attLines.join('\n'));
    hasData = true;
  } else {
    sections.push('[출결 기록] 결석·지각·조퇴 등 기록 없음');
  }

  // 3) 관찰일지 (여러 학생을 한 번에 기록한 경우 이름이 쉼표로 묶여 있음)
  var obs = getSheetValues_('관찰일지_DB') || [];
  var obsLines = [];
  for (var j = 1; j < obs.length; j++) {
    var who = aiStr_(obs[j][1]).split(',').map(function (x) { return x.trim(); });
    if (who.indexOf(name) === -1) continue;
    if (!inCtxYear_(obs[j][0])) continue;
    obsLines.push('- ' + (toDateStr(obs[j][0], tz) || aiStr_(obs[j][0])) + ': ' + aiStr_(obs[j][2]));
  }
  if (obsLines.length) { sections.push('[관찰일지]\n' + obsLines.join('\n')); hasData = true; }

  // 4) 체크리스트 (칸 제목은 체크리스트별로 사용자가 적은 제목 사용)
  var uni = getSheetValues_(UNI_SHEET) || [];
  var uniLines = [];
  for (var u = 1; u < uni.length; u++) {
    if (aiStr_(uni[u][4]).trim() !== name) continue;
    if (!inCtxYear_(uni[u][1])) continue;
    var topic = aiStr_(uni[u][2]).trim();
    var parts = ['체크: ' + (uniIsChecked_(uni[u][5]) ? '완료' : '미완료')];
    var hs = uniHeaders[topic] || [];
    for (var c = 0; c < UNI_MAX_COLS; c++) {
      var v = aiStr_(uni[u][6 + c]).trim();
      if (v) parts.push((aiStr_(hs[c]).trim() || ('칸' + (c + 1))) + ': ' + v);
    }
    var note = aiStr_(uni[u][6 + UNI_MAX_COLS]).trim();
    if (note) parts.push('비고: ' + note);
    uniLines.push('- [' + topic + '] ' + parts.join(' / '));
  }
  if (uniLines.length) { sections.push('[체크리스트 기록]\n' + uniLines.join('\n')); hasData = true; }

  var roster = getStudents();
  return { text: aiAnonymize_(sections.join('\n\n'), name, roster), hasData: hasData };
}

function callGeminiText_(key, prompt) {
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + AI_GEMINI_MODEL + ':generateContent';
  var payload = { contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.7, maxOutputTokens: 2048 } };
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(payload), muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  var j = JSON.parse(res.getContentText());
  var cand = j.candidates && j.candidates[0];
  if (!cand || !cand.content || !cand.content.parts) throw new Error('AI가 결과를 돌려주지 않았습니다. 다시 시도해 주세요.');
  return cand.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
}

function callOpenAiText_(key, prompt) {
  var payload = { model: AI_OPENAI_MODEL, temperature: 0.7, messages: [{ role: 'user', content: prompt }] };
  var res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', { method: 'post', contentType: 'application/json', headers: { 'Authorization': 'Bearer ' + key }, payload: JSON.stringify(payload), muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  return JSON.parse(res.getContentText()).choices[0].message.content;
}

// 학생 1명의 평어 작성 → 시트에 저장 후 반환
function generateAiComment(name, opinions, headers) {
  try {
    name = String(name || '').trim();
    if (!name) return { success: false, msg: '학생 이름이 없습니다.' };
    var key = getApiKey_();
    if (!key) return { success: false, msg: '🔑 [환경 설정]에서 API 키를 먼저 저장해 주세요.' };

    var src = buildAiSource_(name, opinions, headers);
    if (!src.hasData) return { success: false, msg: '이 학생의 자료(교사 의견·관찰일지·체크리스트·출결)가 아직 없습니다. 먼저 교사 의견을 적어 주세요.' };

    var prompt = [
      '당신은 대한민국 초등학교 담임교사의 생활기록부 작성을 돕는 보조자입니다.',
      '아래 자료를 종합하여 "행동특성 및 종합의견"을 작성하세요.',
      '',
      '[작성 원칙]',
      '- 담임교사 의견을 가장 우선으로 반영하고, 관찰일지·체크리스트·출결 자료로 뒷받침합니다.',
      '- 자료에 없는 사실, 상황, 수상 실적 등을 지어내지 않습니다.',
      '- 생활기록부 문체로 씁니다. 문장 끝은 "~함.", "~임.", "~보임.", "~할 수 있음." 등으로 맺습니다.',
      '- 하나의 문단으로 쓰고, 줄바꿈·번호·글머리표·따옴표·특수문자를 쓰지 않습니다.',
      '- 학생 이름이나 "이 학생"이라는 주어는 쓰지 않고 생략합니다.',
      '- 긍정적인 면과 성장 과정, 앞으로의 가능성을 중심으로 쓰고, 부족한 점은 순화하여 표현합니다.',
      '- 결석 사유, 질병, 가정 사정 등 민감한 정보는 쓰지 않습니다. 출결은 성실성을 뒷받침할 때만 간단히 언급합니다.',
      '- 공백 포함 450~500자로 쓰며 500자를 넘기지 않습니다.',
      '- 설명이나 머리말 없이 본문만 출력합니다.',
      '',
      '[자료]',
      src.text
    ].join('\n');

    var text = /^sk-/.test(key) ? callOpenAiText_(key, prompt) : callGeminiText_(key, prompt);
    text = String(text || '').replace(/[\r\n]+/g, ' ').replace(/^["'“”\s]+|["'“”\s]+$/g, '').replace(/\s{2,}/g, ' ').trim();
    if (!text) return { success: false, msg: 'AI가 빈 결과를 돌려주었습니다. 다시 시도해 주세요.' };

    saveAiResult(name, text);
    return { success: true, text: text, source: src.text };
  } catch (e) {
    return { success: false, msg: '⚠️ ' + e.message };
  }
}

/** ==========================================
 * [v13] 데이터 관리 : 학생명부 · 교과차시를 웹앱에서 입력/수정
 *  - 화면은 시트 모양을 모릅니다. {머리글, 행} 형태의 자료만 주고받으므로
 *    나중에 파이어베이스로 바꿀 때는 이 구역의 읽기/쓰기만 바꾸면 됩니다.
 * ========================================== */
var MASTER_TABLES = {
  roster:  { sheet: '학생명부', backup: '학생명부_백업', defaults: [['학년', '반', '번호', '이름', '성별']] },
  lessons: { sheet: '교과차시', backup: '교과차시_백업', defaults: [['차시', '국어', '수학', '사회', '과학'], ['', '', '', '', '']] }
};
var MASTER_MAX_COLS = 60;
var MASTER_MAX_ROWS = 2000;

function mdStr_(v) { return (v === null || v === undefined) ? '' : String(v); }

function rosterGhost_(name) {
  var lower = String(name).toLowerCase();
  return lower === 'name' || lower === 'names' || name === '이름' || name === '성명';
}

function getRosterColSetting_() {
  try { return JSON.parse(getSettings()['hk_roster_cols'] || '{}') || {}; } catch (e) { return {}; }
}

// 머리글을 보고 '이름 열'과 '성별 열'의 위치를 찾음 (0부터, 성별이 없으면 -1)
// 우선순위: 웹앱에서 지정한 머리글 → 이름처럼 보이는 머리글(D열 먼저) → 지정했던 위치 → D열
function resolveRosterCols_(headerRow) {
  var h = (headerRow || []).map(function (x) { return mdStr_(x).trim(); });
  var saved = getRosterColSetting_();

  function bySaved(label, idx) {
    if (!label) return -1;
    if (h[idx] === label) return idx;
    return h.indexOf(label);
  }
  function pick(test) {
    if (h[3] !== undefined && test(h[3])) return 3;
    for (var i = 0; i < h.length; i++) { if (test(h[i])) return i; }
    return -1;
  }

  var name = bySaved(saved.name, saved.nameIdx);
  if (name === -1) name = pick(function (s) { return /^(학생\s*)?(이름|성명)$|^학생명$|^names?$/i.test(s); });
  if (name === -1) name = pick(function (s) { return /이름|성명/.test(s) && !/보호자|부모|부친|모친|아버지|어머니|영문|담임|교사/.test(s); });
  if (name === -1) name = (typeof saved.nameIdx === 'number' && saved.nameIdx >= 0 && saved.nameIdx < h.length) ? saved.nameIdx : 3;

  var gender = -1;
  if (saved.gender !== '-') { // '-' : 성별 열을 쓰지 않겠다고 지정한 경우
    gender = bySaved(saved.gender, saved.genderIdx);
    if (gender === -1) gender = pick(function (s) { return s.indexOf('성별') !== -1; });
  }
  return { name: name, gender: gender };
}

function masterConf_(key) {
  if (!Object.prototype.hasOwnProperty.call(MASTER_TABLES, key)) throw new Error('알 수 없는 자료입니다: ' + key);
  var c = MASTER_TABLES[key];
  if (key !== 'roster' && key !== 'lessons') return c;
  var sh = ySheet_(c.sheet);
  if (sh === c.sheet) return c;
  return { sheet: sh, backup: c.backup + sh.slice(c.sheet.length), defaults: c.defaults };
}

function ensureMasterSheet_(key) {
  var conf = masterConf_(key);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(conf.sheet);
  if (!sheet) {
    sheet = ss.insertSheet(conf.sheet);
    var d = conf.defaults;
    sheet.getRange(1, 1, d.length, d[0].length).setValues(d);
    sheet.getRange(1, 1, 1, d[0].length).setBackground("#4a90e2").setFontColor("white").setFontWeight("bold");
    SpreadsheetApp.flush();
    dropSheetCache_(conf.sheet);
  }
  return sheet;
}

function masterDisplay_(sheet) {
  var lr = sheet.getLastRow(), lc = sheet.getLastColumn();
  if (lr < 1 || lc < 1) return [];
  return sheet.getRange(1, 1, lr, lc).getDisplayValues();
}

// 불러온 뒤에 시트가 바뀌었는지 확인하기 위한 지문
function masterVersion_(grid) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(grid), Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function masterHeaderRows_(key, grid) {
  if (key === 'lessons') return 2; // getAllPeriods 가 3행부터 차시로 읽음
  if (grid.length >= 2) {
    var cols = resolveRosterCols_(grid[0]);
    if (rosterGhost_(mdStr_(grid[1][cols.name]).trim())) return 2;
  }
  return 1;
}

// 1. 표 읽기 (화면에 보이는 값 그대로)
function getMasterTable(key) {
  var conf = masterConf_(key);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(conf.sheet);
  if (!sheet) sheet = withLock_(function () { return ensureMasterSheet_(key); }, [conf.sheet]);

  var grid = masterDisplay_(sheet);
  var version = masterVersion_(grid);
  if (!grid.length) grid = conf.defaults.map(function (r) { return r.slice(); });
  var width = grid[0].length;
  var headerRows = masterHeaderRows_(key, grid);
  while (grid.length < headerRows) {
    var blank = [];
    for (var i = 0; i < width; i++) blank.push('');
    grid.push(blank);
  }
  var out = {
    key: key, sheetName: conf.sheet, version: version, headerRows: headerRows,
    headers: grid[0], sub: headerRows === 2 ? grid[1] : null, rows: grid.slice(headerRows),
    hasBackup: !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(conf.backup)
  };
  if (key === 'roster') {
    var cols = resolveRosterCols_(grid[0]);
    out.nameCol = cols.name < width ? cols.name : -1;
    out.genderCol = cols.gender;
  }
  return out;
}

// 저장 직후 화면의 과목·학생 목록을 갱신하기 위한 자료
function getMasterBundle_() {
  return {
    subjects: getSubjects(), periods: getAllPeriods(), students: getStudents(),
    baseTimetable: getBaseTimetable(), rosterCols: getSettings()['hk_roster_cols'] || ''
  };
}

// 현재 시트를 숨김 탭으로 복사 (직전 1회분만 보관)
function makeMasterBackup_(ss, sheet, backupName) {
  var old = ss.getSheetByName(backupName);
  if (old) ss.deleteSheet(old);
  var copy = sheet.copyTo(ss);
  copy.setName(backupName);
  copy.hideSheet();
  return copy;
}

// source 시트의 내용·서식을 target 시트에 그대로 덮어씀
function overwriteSheet_(source, target) {
  var rows = source.getMaxRows(), cols = source.getMaxColumns();
  if (target.getMaxRows() < rows) target.insertRowsAfter(target.getMaxRows(), rows - target.getMaxRows());
  if (target.getMaxColumns() < cols) target.insertColumnsAfter(target.getMaxColumns(), cols - target.getMaxColumns());
  var all = target.getRange(1, 1, target.getMaxRows(), target.getMaxColumns());
  all.breakApart();
  all.clearDataValidations();
  all.clear();
  var lr = source.getLastRow(), lc = source.getLastColumn();
  if (lr >= 1 && lc >= 1) source.getRange(1, 1, lr, lc).copyTo(target.getRange(1, 1, lr, lc));
}

function validateMasterPayload_(key, p) {
  if (!p || !Array.isArray(p.headers) || !Array.isArray(p.rows) || !Array.isArray(p.colSrc) || !Array.isArray(p.rowSrc)) throw new Error('저장할 자료의 형식이 올바르지 않습니다.');
  var width = p.headers.length;
  if (width < 1 || width > MASTER_MAX_COLS) throw new Error('열은 1~' + MASTER_MAX_COLS + '개까지 저장할 수 있습니다.');
  if (p.rows.length > MASTER_MAX_ROWS) throw new Error('행은 ' + MASTER_MAX_ROWS + '개까지 저장할 수 있습니다.');
  if (p.colSrc.length !== width || p.rowSrc.length !== p.rows.length) throw new Error('저장할 자료의 형식이 올바르지 않습니다.');
  p.rows.forEach(function (r) { if (!Array.isArray(r) || r.length !== width) throw new Error('행마다 칸 수가 같아야 합니다.'); });
  if (key === 'lessons') {
    if (width < 2) throw new Error('교과차시에는 과목 열이 1개 이상 있어야 합니다.');
    if (p.headerRows !== 2 || !Array.isArray(p.sub) || p.sub.length !== width) throw new Error('교과차시의 2행 정보가 없습니다.');
    var seen = {};
    for (var c = 1; c < width; c++) {
      var n = mdStr_(p.headers[c]).trim();
      if (!n) continue;
      if (seen['$' + n]) throw new Error('같은 과목 이름이 두 번 있습니다: ' + n);
      seen['$' + n] = true;
    }
  } else {
    var nc = p.nameCol;
    if (!(nc >= 0 && nc < width) || !mdStr_(p.headers[nc]).trim()) throw new Error('이름 열을 지정하고 머리글을 입력해 주세요.');
  }
}

// 기본시간표에 적힌 과목 이름을 새 이름으로 바꿈
function renameBaseSubjects_(ss, renames) {
  var sheet = ss.getSheetByName(ySheet_('기본시간표'));
  if (!sheet || sheet.getLastRow() < 2) return 0;
  var range = sheet.getRange(2, 2, 6, 5);
  var values = range.getValues(), n = 0;
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) {
      var k = '$' + mdStr_(values[r][c]).trim();
      if (Object.prototype.hasOwnProperty.call(renames, k)) { values[r][c] = renames[k]; n++; }
    }
  }
  if (n) range.setValues(values);
  return n;
}

// 2. 표 저장
//  payload: { version, headerRows, headers, sub, rows, colSrc, rowSrc, nameCol, genderCol, applyRenames }
//  colSrc / rowSrc 는 '원래 몇 번째 열/행이었는지'(새로 만든 것은 -1). 손대지 않은 칸의 수식·날짜·서식을 지키는 데 사용
function saveMasterTable(key, payload) {
  var conf = masterConf_(key);
  var result = withLock_(function () {
    validateMasterPayload_(key, payload);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ensureMasterSheet_(key);
    var display = masterDisplay_(sheet);
    if (masterVersion_(display) !== payload.version) {
      return { success: false, conflict: true, msg: '불러온 뒤에 시트 내용이 바뀌었습니다. [다시 불러오기] 후 수정해 주세요.' };
    }

    var oldR = display.length, oldC = oldR ? display[0].length : 0;
    var values = [], formulas = [], formats = [];
    if (oldR && oldC) {
      var src = sheet.getRange(1, 1, oldR, oldC);
      values = src.getValues(); formulas = src.getFormulasR1C1(); formats = src.getNumberFormats();
    }

    var headerRows = payload.headerRows === 2 ? 2 : 1;
    var grid = [payload.headers], rowSrc = [0];
    if (headerRows === 2) { grid.push(payload.sub || payload.headers.map(function () { return ''; })); rowSrc.push(1); }
    for (var i = 0; i < payload.rows.length; i++) { grid.push(payload.rows[i]); rowSrc.push(payload.rowSrc[i]); }

    var newR = grid.length, newC = payload.headers.length;
    var outValues = [], outFormats = [], outFormulas = [];
    for (var r = 0; r < newR; r++) {
      var vRow = [], fRow = [];
      for (var c = 0; c < newC; c++) {
        var text = mdStr_(grid[r][c]);
        if (text.length > 5000) throw new Error('한 칸의 글자 수가 너무 많습니다.');
        var sr = Number(rowSrc[r]), sc = Number(payload.colSrc[c]);
        if (sr >= 0 && sr < oldR && sc >= 0 && sc < oldC && text === display[sr][sc]) {
          // 바뀌지 않은 칸: 원래 값(날짜·숫자·수식)과 표시 형식을 그대로 유지
          fRow.push(formats[sr][sc]);
          if (formulas[sr][sc]) { outFormulas.push([r + 1, c + 1, formulas[sr][sc]]); vRow.push(''); }
          else vRow.push(values[sr][sc]);
        } else if (/^(0|-?[1-9]\d{0,14})$/.test(text)) {
          fRow.push('0'); vRow.push(Number(text));
        } else {
          // 글자는 텍스트 서식 → '3-1' 이 날짜로 바뀌거나 '=' 로 시작하는 값이 수식이 되지 않게 함
          fRow.push('@'); vRow.push(text.charAt(0) === '=' ? "'" + text : text);
        }
      }
      outValues.push(vRow); outFormats.push(fRow);
    }

    var backup = makeMasterBackup_(ss, sheet, conf.backup);
    try {
      if (sheet.getMaxRows() < newR) sheet.insertRowsAfter(sheet.getMaxRows(), newR - sheet.getMaxRows());
      if (sheet.getMaxColumns() < newC) sheet.insertColumnsAfter(sheet.getMaxColumns(), newC - sheet.getMaxColumns());
      var moved = newC !== oldC
        || payload.colSrc.some(function (s, idx) { return Number(s) !== idx; })
        || rowSrc.some(function (s, idx) { return Number(s) >= 0 && Number(s) !== idx; });
      var target = sheet.getRange(1, 1, newR, newC);
      if (moved || oldR > newR || oldC > newC) {
        var whole = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns());
        whole.breakApart(); // 병합된 칸이 있으면 풀어야 오류 없이 저장됨
        if (moved) whole.clearDataValidations();
      }
      if (oldC >= 1 && newC > oldC) sheet.getRange(1, oldC, headerRows, 1).copyTo(sheet.getRange(1, oldC + 1, headerRows, newC - oldC), { formatOnly: true });
      target.setNumberFormats(outFormats);
      target.setValues(outValues);
      outFormulas.forEach(function (f) { sheet.getRange(f[0], f[1]).setFormulaR1C1(f[2]); });
      if (oldR > newR) sheet.getRange(newR + 1, 1, oldR - newR, Math.max(oldC, 1)).clearContent();
      if (oldC > newC) sheet.getRange(1, newC + 1, Math.max(oldR, newR), oldC - newC).clear();
      SpreadsheetApp.flush();
    } catch (e) {
      try { overwriteSheet_(backup, sheet); } catch (e2) {}
      throw new Error('저장 중 문제가 생겨 이전 내용으로 되돌렸습니다: ' + e.message);
    }

    var renamed = 0;
    if (key === 'lessons' && payload.applyRenames) {
      var map = {}, any = false;
      for (var k = 1; k < newC; k++) {
        var os = Number(payload.colSrc[k]);
        if (os < 1 || os >= oldC) continue;
        var from = mdStr_(display[0][os]).trim(), to = mdStr_(payload.headers[k]).trim();
        if (from && to && from !== to) { map['$' + from] = to; any = true; }
      }
      if (any) renamed = renameBaseSubjects_(ss, map);
    }
    return { success: true, renamed: renamed };
  }, [conf.sheet, ySheet_('기본시간표')]);

  if (!result.success) return result;

  if (key === 'roster') {
    var nc = payload.nameCol, gc = payload.genderCol;
    saveSetting('hk_roster_cols', JSON.stringify({
      name: mdStr_(payload.headers[nc]).trim(), nameIdx: nc,
      gender: (gc >= 0 && gc < payload.headers.length) ? mdStr_(payload.headers[gc]).trim() : '-', genderIdx: gc
    }));
  }
  result.table = getMasterTable(key);
  result.master = getMasterBundle_();
  return result;
}

// 3. 직전 저장 이전 상태로 되돌리기 (한 번 더 누르면 다시 원래대로)
function restoreMasterBackup(key) {
  var conf = masterConf_(key);
  withLock_(function () {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var backup = ss.getSheetByName(conf.backup);
    if (!backup) throw new Error('되돌릴 백업이 없습니다.');
    var sheet = ensureMasterSheet_(key);
    var tempName = conf.backup + '_임시';
    var temp = makeMasterBackup_(ss, sheet, tempName);
    overwriteSheet_(backup, sheet);
    ss.deleteSheet(backup);
    temp.setName(conf.backup);
  }, [conf.sheet]);
  return { success: true, table: getMasterTable(key), master: getMasterBundle_() };
}

/** ==========================================
 * [v13] 기존 체크리스트 수정 (주제·날짜·학생 목록)
 *  data: { topic, date, rows: [{id, no, name}], removedIds: [] }
 *  체크·기록 칸·비고는 시트의 최신 값을 ID 기준으로 그대로 가져감
 * ========================================== */
function updateChecklist(oldTopic, data) {
  withLock_(function () {
    oldTopic = String(oldTopic || '').trim();
    data = data || {};
    var newTopic = String(data.topic || '').trim();
    if (!newTopic) throw new Error('주제 이름을 입력해 주세요.');
    if (newTopic.length > 60) throw new Error('주제 이름이 너무 깁니다. (60자 이내)');

    var sheet = initUniversalDB();
    var lr = sheet.getLastRow();
    var total = uniTotalCols_(), countIdx = uniCountCol_() - 1;
    var all = lr >= 2 ? sheet.getRange(2, 1, lr - 1, total).getValues() : [];
    var tz = Session.getScriptTimeZone();
    var mine = [], byId = {}, cols = '';
    for (var i = 0; i < all.length; i++) {
      var t = String(all[i][2]).trim();
      if (newTopic !== oldTopic && t === newTopic) throw new Error('이미 같은 이름의 체크리스트가 있습니다.');
      if (t !== oldTopic) continue;
      var vals = all[i].map(function (v) { return v instanceof Date ? toDateStr(v, tz) : uniStr_(v); });
      mine.push({ row: i + 2, vals: vals });
      if (vals[0]) byId[vals[0]] = vals;
      if (!cols) cols = vals[countIdx];
    }
    if (!oldTopic || !mine.length) throw new Error('체크리스트를 찾지 못했습니다. 새로고침 후 다시 시도해 주세요.');

    var date = toDateStr(data.date, tz) || mine[0].vals[1];
    var removed = {}, used = {}, out = [];
    (data.removedIds || []).forEach(function (id) { removed[String(id)] = true; });

    function put(row, no, name) {
      row[1] = date; row[2] = newTopic;
      row[3] = String(no === null || no === undefined ? '' : no).trim().substring(0, 20);
      row[4] = String(name === null || name === undefined ? '' : name).trim().substring(0, 40);
      row[countIdx] = cols || String(UNI_DEFAULT_COLS);
      out.push(row);
    }

    (data.rows || []).forEach(function (item) {
      var id = String(item.id || '');
      if (id) {
        if (!byId[id]) throw new Error('그 사이 목록이 바뀌었습니다. 새로고침 후 다시 수정해 주세요.');
        if (used[id]) return;
        used[id] = true;
        put(byId[id].slice(), item.no, item.name);
      } else {
        if (!String(item.name || '').trim()) return;
        var row = [];
        for (var k = 0; k < total; k++) row.push('');
        row[0] = Utilities.getUuid();
        put(row, item.no, item.name);
      }
    });
    // 화면에 없던 줄(다른 기기에서 추가, 시트에서 직접 입력)은 지우지 않고 뒤에 유지
    mine.forEach(function (m) {
      var id = m.vals[0];
      if (id && (used[id] || removed[id])) return;
      var row = m.vals.slice();
      if (!row[0]) row[0] = Utilities.getUuid();
      put(row, row[3], row[4]);
    });
    if (!out.length) throw new Error('학생이 1명 이상 있어야 합니다. 전체를 지우려면 [이 체크리스트 삭제]를 사용하세요.');
    if (out.length > 500) throw new Error('한 체크리스트에는 500줄까지 만들 수 있습니다.');

    // 새 줄을 먼저 쓰고, 성공한 뒤에 예전 줄을 지움
    var last = mine[mine.length - 1].row;
    sheet.insertRowsAfter(last, out.length);
    sheet.getRange(last + 1, 1, out.length, total).setNumberFormat('@').setValues(out);
    for (var d = mine.length - 1; d >= 0; d--) sheet.deleteRow(mine[d].row);
  }, [UNI_SHEET]);
  return getUniversalData();
}


/* =====================================================================
 * 파이어베이스 버전에서 바꾸는 부분 (위의 원래 함수를 덮어씀)
 * ===================================================================== */

// 캘린더: 변경 내용을 '할 일 목록'에 적어 두면 구글 연결이 되어 있을 때 실제 캘린더에 반영
getOrCreateClassCalendar = function () {
  var props = PropertiesService.getDocumentProperties();
  if (!props.getProperty('CLASS_CALENDAR_NAME')) props.setProperty('CLASS_CALENDAR_NAME', '하나로 학급경영 (' + new Date().getFullYear() + ')');
  return CalendarApp.classCalendar;
};

// 처음 시작할 때, 꼭 있어야 하는 표를 만듦 (이미 있으면 그대로 둠)
function hkEnsureBase() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  function make(name, rows) {
    if (ss.getSheetByName(name)) return;
    var s = ss.insertSheet(name);
    s.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  }
  make('주간/일일기록_DB', [['날짜', '요일', '교시', '과목', '내용', '차시']]);
  make('학교행사', MASTER_TABLES.events.defaults);
  return true;
}

// 데이터 관리 화면에 '학교행사' 표 추가 (열 위치가 고정되어 있어 열은 바꿀 수 없음)
MASTER_TABLES.events = {
  sheet: '학교행사', backup: '학교행사_백업',
  defaults: [['날짜', '행사명', '교시', '과목', '일정구분', '비고', '캘린더ID', '동기화'], ['(연-월-일)', '', '', '', '', '', '(자동)', '(자동)']]
};

var hkBaseHeaderRows_ = masterHeaderRows_;
masterHeaderRows_ = function (key, grid) { return key === 'events' ? 2 : hkBaseHeaderRows_(key, grid); };

var hkBaseValidate_ = validateMasterPayload_;
validateMasterPayload_ = function (key, p) {
  if (key !== 'events') return hkBaseValidate_(key, p);
  if (!p || !Array.isArray(p.headers) || !Array.isArray(p.rows) || !Array.isArray(p.colSrc) || !Array.isArray(p.rowSrc)) throw new Error('저장할 자료의 형식이 올바르지 않습니다.');
  var width = p.headers.length;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('학교행사');
  var oldW = sheet ? sheet.getLastColumn() : 8;
  var movedCol = p.colSrc.some(function (s, i) { return Number(s) !== i && !(i >= oldW && Number(s) === -1); });
  if (width !== Math.max(oldW, 8) || p.colSrc.length !== width || movedCol) {
    throw new Error('학교행사 표는 열을 더하거나 옮길 수 없습니다. [다시 불러오기] 후 수정해 주세요.');
  }
  if (p.headerRows !== 2 || !Array.isArray(p.sub) || p.sub.length !== width) throw new Error('학교행사의 2행 정보가 없습니다.');
  if (p.rows.length > MASTER_MAX_ROWS) throw new Error('행은 ' + MASTER_MAX_ROWS + '개까지 저장할 수 있습니다.');
  if (p.rowSrc.length !== p.rows.length) throw new Error('저장할 자료의 형식이 올바르지 않습니다.');
  p.rows.forEach(function (r, i) {
    if (!Array.isArray(r) || r.length !== width) throw new Error('행마다 칸 수가 같아야 합니다.');
    var d = mdStr_(r[0]).trim();
    if (d && isNaN(parseYmd(d).getTime())) throw new Error((i + 1) + '번째 행의 날짜를 읽을 수 없습니다: ' + d + ' (예: 2026-03-02)');
  });
};

function hkEventRows_() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('학교행사');
  if (!sheet || sheet.getLastRow() < 3) return [];
  return sheet.getRange(3, 1, sheet.getLastRow() - 2, 8).getValues();
}

// 가져온 표의 열이 8개보다 적어도(캘린더ID·동기화 칸이 비어 있는 경우) 화면에는 8열로 보여 줌
var hkBaseGetMaster_ = getMasterTable;
getMasterTable = function (key) {
  var t = hkBaseGetMaster_(key);
  if (key !== 'events') return t;
  var d = MASTER_TABLES.events.defaults;
  for (var c = t.headers.length; c < 8; c++) {
    t.headers.push(d[0][c]); t.sub.push(d[1][c]);
    t.rows.forEach(function (r) { r.push(''); });
  }
  return t;
};

var hkBaseSaveMaster_ = saveMasterTable;
saveMasterTable = function (key, payload) {
  if (key !== 'events') return hkBaseSaveMaster_(key, payload);
  var before = hkEventRows_();
  var result = hkBaseSaveMaster_(key, payload);
  if (!result.success) return result;
  hkAfterEvents_(before);
  result.table = getMasterTable(key);
  return result;
};

var hkBaseRestoreMaster_ = restoreMasterBackup;
restoreMasterBackup = function (key) {
  var result = hkBaseRestoreMaster_(key);
  if (key === 'events') result.table = getMasterTable(key);
  return result;
};

// 학교행사 저장 후: 날짜 칸을 날짜 값으로 맞추고, 지운 행의 캘린더 일정을 삭제한 뒤 날짜순 정렬
function hkAfterEvents_(before) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('학교행사');
  var rows = hkEventRows_();
  var kept = {};
  rows.forEach(function (r, i) {
    if (r[6]) kept['$' + r[6]] = true;
    if (r[0] !== '' && !(r[0] instanceof Date)) {
      var d = parseYmd(r[0]);
      if (!isNaN(d.getTime())) sheet.getRange(i + 3, 1).setNumberFormat('yyyy. m. d. (ddd)').setValue(d);
    }
  });
  before.forEach(function (r) {
    if (r[6] && !kept['$' + r[6]]) { var ev = getOrCreateClassCalendar().getEventById(String(r[6])); if (ev) ev.deleteEvent(); }
  });
  sortEventSheet(sheet);
}

/* ----- 시트 메뉴를 대신하는 기능 ----- */
function hkCalendarInfo() {
  var p = PropertiesService.getDocumentProperties();
  return { name: p.getProperty('CLASS_CALENDAR_NAME') || ('하나로 학급경영 (' + new Date().getFullYear() + ')'), id: p.getProperty('CLASS_CALENDAR_ID') || '' };
}
function hkSetCalendarName(name) {
  name = String(name || '').trim().substring(0, 100);
  if (!name) throw new Error('캘린더 이름을 입력해 주세요.');
  var p = PropertiesService.getDocumentProperties();
  if (name !== p.getProperty('CLASS_CALENDAR_NAME')) { p.setProperty('CLASS_CALENDAR_NAME', name); p.deleteProperty('CLASS_CALENDAR_ID'); }
  return hkCalendarInfo();
}
function hkSetCalendarId(id, name) {
  var p = PropertiesService.getDocumentProperties();
  if (name !== p.getProperty('CLASS_CALENDAR_NAME')) return false; // 그 사이 이름이 바뀜
  p.setProperty('CLASS_CALENDAR_ID', id); return true;
}
function hkSetHolidays(json, stamp) {
  var p = PropertiesService.getDocumentProperties();
  p.setProperty('HOLIDAYS', json); p.setProperty('HOLIDAYS_AT', stamp); return true;
}
function hkHolidayStamp() { return PropertiesService.getDocumentProperties().getProperty('HOLIDAYS_AT') || ''; }

/* =====================================================================
 * 📁 업무 : 분류 → 업무명 → 공문&번호 → 단계별 일정·할 일·안내 → 보고&정산 → 되돌아보기
 * 업무_DB 한 줄 = 업무 1개. 세부 내용(JSON)은 길어질 수 있어 여러 칸에 나눠 저장
 * ===================================================================== */
var WORK_SHEET = '업무_DB';
var WORK_PARTS = 5;                 // 45,000자 × 5칸 (한글이어도 저장 문서 1개 한도 1MB 아래)
var WORK_PART_CHARS = 45000;
var WORK_HEADER = ['ID', '학년도', '분류', '업무명', '완료', '수정시각'];
for (var wkp = 1; wkp <= WORK_PARTS; wkp++) WORK_HEADER.push('내용' + wkp);
var WORK_PERIODS = ['연간', '1학기', '2학기', '수시'];
var WORK_MAX = { docs: 100, steps: 200, reports: 60, expenses: 200 };

function workSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(WORK_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(WORK_SHEET);
    sheet.getRange('A:K').setNumberFormat('@'); // 번호·날짜가 다른 값으로 바뀌지 않게
    sheet.getRange(1, 1, 1, WORK_HEADER.length).setValues([WORK_HEADER]).setBackground('#4a90e2').setFontColor('white').setFontWeight('bold');
  }
  return sheet;
}

function workStr_(v, max) { return String(v === null || v === undefined ? '' : v).replace(/\r\n?/g, '\n').trim().substring(0, max || 200); }
function workLine_(v, max) { return workStr_(v, max).replace(/\s*\n\s*/g, ' '); }
// 실제로 있는 날짜(yyyy-MM-dd)만 통과
function workDate_(v) {
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(String(v || '').trim());
  if (!m) return '';
  var y = +m[1], mo = +m[2], d = +m[3], t = new Date(y, mo - 1, d);
  if (y < 2000 || y > 2100 || t.getFullYear() !== y || t.getMonth() !== mo - 1 || t.getDate() !== d) return '';
  return y + '-' + ('0' + mo).slice(-2) + '-' + ('0' + d).slice(-2);
}
function workDateInput_(v, label) {
  var s = String(v || '').trim();
  if (!s) return '';
  var d = workDate_(s);
  if (!d) throw new Error(label + '의 날짜가 올바르지 않습니다: ' + s);
  return d;
}
function workMoney_(v) {
  if (v === '' || v === null || v === undefined) return '';
  var n = Number(String(v).replace(/[,\s원]/g, ''));
  if (!isFinite(n) || Math.abs(n) > 1e12) throw new Error('금액은 숫자로 입력해 주세요: ' + v);
  return Math.round(n);
}
function workYear_(v) {
  var y = parseInt(v, 10);
  if (y >= 2000 && y <= 2100) return y;
  var now = new Date();
  return now.getMonth() < 2 ? now.getFullYear() - 1 : now.getFullYear();
}

// 목록 정리: 빈 줄은 버리고, ID 를 채움
function workList_(list, max, label, make) {
  list = Array.isArray(list) ? list : [];
  var used = {}, out = [];
  list.forEach(function (x) {
    var item = make(x || {});
    if (!item) return;
    var id = workLine_((x || {}).id, 64);
    if (!/^[A-Za-z0-9-]{4,64}$/.test(id) || used[id]) id = Utilities.getUuid();
    used[id] = true; item.id = id; out.push(item);
  });
  if (out.length > max) throw new Error(label + '은(는) 업무 하나에 ' + max + '개까지 넣을 수 있습니다.');
  return out;
}

function workClean_(input) {
  var t = input || {};
  var name = workLine_(t.name, 200);
  if (!name) throw new Error('업무명을 입력해 주세요.');
  var out = {
    year: workYear_(t.year), category: workLine_(t.category, 30) || '기타', name: name,
    period: WORK_PERIODS.indexOf(t.period) >= 0 ? t.period : '수시',
    start: workDateInput_(t.start, '업무 시작'), end: workDateInput_(t.end, '업무 종료'),
    overview: workStr_(t.overview, 3000), done: t.done === true, calendar: t.calendar === true
  };
  if (out.start && out.end && out.start > out.end) throw new Error('업무 시작일이 종료일보다 늦습니다.');
  out.docs = workList_(t.docs, WORK_MAX.docs, '공문', function (d) {
    var x = {
      title: workLine_(d.title, 300), number: workLine_(d.number, 100), docDate: workDateInput_(d.docDate, '공문 시행일'),
      sender: workLine_(d.sender, 100), recvNumber: workLine_(d.recvNumber, 100), recvDate: workDateInput_(d.recvDate, '공문 접수일'),
      summary: workStr_(d.summary, 2000)
    };
    return (x.title || x.number || x.docDate || x.sender || x.recvNumber || x.recvDate || x.summary) ? x : null;
  });
  out.steps = workList_(t.steps, WORK_MAX.steps, '단계', function (s) {
    var title = workLine_(s.title, 200), todo = workStr_(s.todo, 2000), message = workStr_(s.message, 3000);
    var start = workDateInput_(s.start, "'" + (title || '단계') + "' 단계"), end = workDateInput_(s.end, "'" + (title || '단계') + "' 단계");
    if (!title && !todo && !message && !start && !end) return null;
    if (!title) throw new Error('단계 이름이 비어 있는 단계가 있습니다.');
    if (start && end && start > end) throw new Error("'" + title + "' 단계의 시작일이 마감일보다 늦습니다.");
    return { title: title, start: start, end: end, todo: todo, message: message, done: s.done === true };
  });
  out.reports = workList_(t.reports, WORK_MAX.reports, '보고', function (r) {
    var title = workLine_(r.title, 200), due = workDateInput_(r.due, "'" + (title || '보고') + "' 보고 기한");
    var x = { title: title, due: due, to: workLine_(r.to, 200), outNumber: workLine_(r.outNumber, 100), memo: workStr_(r.memo, 1000), done: r.done === true };
    if (!title && !due && !x.to && !x.outNumber && !x.memo) return null;
    if (!title) throw new Error('보고 이름이 비어 있는 항목이 있습니다.');
    return x;
  });
  var b = t.budget || {};
  out.budget = {
    amount: workMoney_(b.amount),
    expenses: workList_(b.expenses, WORK_MAX.expenses, '집행 내역', function (e) {
      var x = { date: workDateInput_(e.date, '집행일'), content: workLine_(e.content, 200), amount: workMoney_(e.amount) };
      return (x.date || x.content || x.amount !== '') ? x : null;
    }),
    settleDue: workDateInput_(b.settleDue, '정산 기한'), settled: b.settled === true, memo: workStr_(b.memo, 2000)
  };
  var r = t.review || {};
  out.review = { good: workStr_(r.good, 4000), hard: workStr_(r.hard, 4000), next: workStr_(r.next, 4000) };
  return out;
}

/* ----- 저장 형식 ----- */
function workSplit_(text) {
  var parts = [], i = 0;
  while (i < text.length) {
    var end = Math.min(i + WORK_PART_CHARS, text.length);
    var c = text.charCodeAt(end - 1);
    if (end < text.length && c >= 0xD800 && c <= 0xDBFF) end--; // 이모지가 반으로 잘리지 않게
    parts.push(text.substring(i, end)); i = end;
  }
  if (parts.length > WORK_PARTS) throw new Error('업무 하나의 내용이 너무 많습니다. 업무를 나눠 주세요.');
  while (parts.length < WORK_PARTS) parts.push('');
  return parts;
}
function workRow_(task) {
  var body = JSON.stringify(task);
  return [task.id, String(task.year), task.category, task.name, task.done ? 'O' : '', task.updatedAt].concat(workSplit_(body));
}
function workParse_(row) {
  var body = row.slice(6, 6 + WORK_PARTS).map(function (v) { return String(v === null || v === undefined ? '' : v); }).join('');
  try {
    var t = JSON.parse(body);
    if (t && t.id === String(row[0]) && t.budget && Array.isArray(t.steps)) return t;
  } catch (e) {}
  return null;
}
function workFind_(id) {
  var sheet = workSheet_();
  var row = id ? findRowById_(sheet, 1, id) : -1;
  if (row === -1) return null;
  var task = workParse_(sheet.getRange(row, 1, 1, WORK_HEADER.length).getValues()[0]);
  if (!task) throw new Error('이 업무의 저장 내용이 손상되어 바꿀 수 없습니다. 백업 파일을 확인해 주세요.');
  return { sheet: sheet, row: row, task: task };
}
function workWrite_(sheet, row, task) {
  sheet.getRange(row, 1, 1, WORK_HEADER.length).setNumberFormat('@').setValues([workRow_(task)]);
}

/* ----- 구글 캘린더 ----- */
function workEvents_(t) {
  var map = {};
  function add(key, date, label, done, desc) {
    if (date) map[key] = { date: date, title: (done || t.done ? '✅ ' : '') + '[' + t.name + '] ' + label, desc: desc };
  }
  t.steps.forEach(function (s) { add('s:' + s.id, s.end || s.start, s.title, s.done, (s.start && s.end && s.start !== s.end ? '기간: ' + s.start + ' ~ ' + s.end + '\n' : '') + s.todo); });
  t.reports.forEach(function (r) { add('r:' + r.id, r.due, '보고: ' + r.title, r.done, r.to ? '제출: ' + r.to : ''); });
  add('settle', t.budget.settleDue, '정산 마감', t.budget.settled, t.budget.memo);
  return map;
}
// 저장 전(old)과 비교해 바뀐 일정만 캘린더에 반영. task.cal 에 일정 ID 를 기억
function workSyncCalendar_(old, task) {
  var before = (old && old.cal) || {}, want = task && task.calendar ? workEvents_(task) : {}, cal = {};
  var calendar = null;
  function get() { return calendar || (calendar = getOrCreateClassCalendar()); }
  Object.keys(before).forEach(function (k) {
    if (!want[k]) { var ev = get().getEventById(before[k].e); if (ev) ev.deleteEvent(); }
  });
  Object.keys(want).forEach(function (k) {
    var w = want[k], sig = JSON.stringify([w.date, w.title, w.desc]), prev = before[k];
    if (prev && prev.sig === sig) { cal[k] = prev; return; }
    var ev = prev ? get().getEventById(prev.e) : null;
    if (ev) { ev.setTitle(w.title); ev.setAllDayDate(parseYmd(w.date)); ev.setDescription(w.desc); }
    else ev = get().createAllDayEvent(w.title, parseYmd(w.date), { description: w.desc });
    cal[k] = { e: ev.getId(), sig: sig };
  });
  if (task) task.cal = cal;
}

/* ----- 화면에서 부르는 기능 ----- */
function getWorkData() {
  var rows = getSheetValues_(WORK_SHEET) || [];
  var tasks = [], broken = [];
  for (var i = 1; i < rows.length; i++) {
    if (!rows[i][0]) continue;
    var t = workParse_(rows[i]);
    if (t) tasks.push(t); else broken.push(String(rows[i][3] || rows[i][0]));
  }
  return { tasks: tasks, broken: broken };
}
function getWorkSafe_() {
  try { return getWorkData(); } catch (e) { console.error('업무 읽기 실패: ' + e.message); return null; }
}

function saveWorkTask(input) {
  return withLock_(function () {
    var id = workLine_(input && input.id, 64);
    if (!/^[A-Za-z0-9-]{8,64}$/.test(id)) throw new Error('업무 ID 형식이 올바르지 않습니다. 새로고침 후 다시 시도해 주세요.');
    var found = workFind_(id);
    if (!found && !input.isNew) throw new Error('수정할 업무를 찾지 못했습니다. 이미 삭제되었을 수 있으니 새로고침해 주세요.');
    // 새 업무를 두 번 저장 요청한 경우(응답을 못 받고 다시 누름)는 같은 줄에 저장
    if (found && !input.isNew && input.updatedAt !== found.task.updatedAt) throw new Error('그 사이 다른 화면에서 이 업무가 바뀌었습니다. 창을 닫고 새로고침한 뒤 다시 수정해 주세요.');
    var task = workClean_(input);
    task.id = id;
    var old = found ? found.task : null;
    task.createdAt = old ? old.createdAt : new Date().toISOString();
    task.updatedAt = Utilities.getUuid();
    task.prev = old ? old.prev || null : null;
    workSyncCalendar_(old, task);
    var sheet = found ? found.sheet : workSheet_();
    workWrite_(sheet, found ? found.row : Math.max(sheet.getLastRow(), 1) + 1, task);
    return task;
  }, [WORK_SHEET]);
}

// kind: 'step' | 'report' | 'settle'
function setWorkItemDone(taskId, kind, itemId, done) {
  return withLock_(function () {
    var found = workFind_(taskId);
    if (!found) throw new Error('업무를 찾지 못했습니다. 새로고침해 주세요.');
    var t = found.task, old = JSON.parse(JSON.stringify(t));
    if (kind === 'settle') t.budget.settled = done === true;
    else {
      var list = kind === 'report' ? t.reports : t.steps;
      var item = list.filter(function (x) { return x.id === itemId; })[0];
      if (!item) throw new Error('항목을 찾지 못했습니다. 새로고침해 주세요.');
      item.done = done === true;
    }
    t.updatedAt = Utilities.getUuid();
    workSyncCalendar_(old, t);
    workWrite_(found.sheet, found.row, t);
    return t;
  }, [WORK_SHEET]);
}

function deleteWorkTask(id) {
  return withLock_(function () {
    var sheet = workSheet_();
    var row = id ? findRowById_(sheet, 1, id) : -1;
    if (row === -1) return true;
    var task = workParse_(sheet.getRange(row, 1, 1, WORK_HEADER.length).getValues()[0]);
    if (task) workSyncCalendar_(task, null);
    sheet.deleteRow(row);
    return true;
  }, [WORK_SHEET]);
}

function workShiftDate_(s, years) {
  if (!s) return '';
  var p = s.split('-'), y = +p[0] + years, m = +p[1], d = +p[2];
  var last = new Date(y, m, 0).getDate();
  return y + '-' + p[1] + '-' + ('0' + Math.min(d, last)).slice(-2);
}
// 지난 업무를 다른 학년도의 계획으로 복사. 공문번호·완료 표시·집행 내역은 비우고, 지난 기록은 참고용으로 남김
function copyWorkTask(id, year) {
  return withLock_(function () {
    var found = workFind_(id);
    if (!found) throw new Error('복사할 업무를 찾지 못했습니다. 새로고침해 주세요.');
    var src = found.task, target = parseInt(year, 10);
    if (!(target >= 2000 && target <= 2100)) throw new Error('학년도를 4자리 숫자로 입력해 주세요.');
    var diff = target - src.year;
    var task = workClean_({
      year: target, category: src.category, name: src.name, period: src.period, overview: src.overview,
      start: workShiftDate_(src.start, diff), end: workShiftDate_(src.end, diff),
      steps: src.steps.map(function (s) { return { title: s.title, todo: s.todo, message: s.message, start: workShiftDate_(s.start, diff), end: workShiftDate_(s.end, diff) }; }),
      reports: src.reports.map(function (r) { return { title: r.title, to: r.to, memo: r.memo, due: workShiftDate_(r.due, diff) }; }),
      budget: { amount: src.budget.amount, memo: src.budget.memo, settleDue: workShiftDate_(src.budget.settleDue, diff) }
    });
    task.id = Utilities.getUuid();
    task.createdAt = new Date().toISOString();
    task.updatedAt = Utilities.getUuid();
    task.cal = {};
    task.prev = {
      year: src.year, review: src.review,
      docs: src.docs.map(function (d) { return { title: d.title, number: d.number, docDate: d.docDate, sender: d.sender }; })
    };
    var sheet = found.sheet;
    workWrite_(sheet, Math.max(sheet.getLastRow(), 1) + 1, task);
    return task;
  }, [WORK_SHEET]);
}

/* ----- 공문을 AI 로 읽기 (파일은 저장하지 않음) ----- */
function workPrompt_(req) {
  var lines = [
    '당신은 대한민국 학교 교사의 업무를 돕는 보조자입니다. 아래에 주어지는 접수 공문(본문과 붙임)을 읽고 업무 계획에 필요한 정보를 뽑아 JSON 으로만 답하세요.',
    '',
    '[기준]',
    '- 오늘: ' + (workDate_(req.today) || '') + ' / 이 업무의 학년도: ' + workYear_(req.year) + ' (3월 ~ 다음 해 2월)',
    req.taskName ? '- 이미 있는 업무 "' + workLine_(req.taskName, 200) + '" 에 추가할 공문입니다.' : '- 새 업무를 만들 공문입니다.',
    req.existingSteps && req.existingSteps.length ? '- 이미 계획한 단계(같은 내용은 다시 만들지 않음): ' + req.existingSteps.slice(0, 60).map(function (s) { return workLine_(s, 100); }).join(' / ') : '',
    '',
    '[규칙]',
    '- 공문에 적힌 내용만 씁니다. 없는 값은 "" 로 두고 지어내지 않습니다. 특히 공문번호와 날짜는 글자 그대로 옮깁니다.',
    '- doc.number: 이 공문의 문서번호(보통 아래쪽 "시행" 뒤의 "부서명-숫자"). doc.docDate: 시행일. doc.recvNumber / doc.recvDate: "접수" 뒤의 번호와 날짜(있을 때만).',
    '- 붙임이나 본문의 "관련" 에 적힌 다른 공문번호를 doc.number 로 쓰지 않습니다.',
    '- 날짜는 yyyy-MM-dd. 연도가 생략되면 학년도에 맞춰 정합니다.',
    '- steps: 학교(담당 교사)가 해야 할 일을 날짜 순서로 1~10개. end 는 마감일. todo 에는 준비물·대상·방법 등 구체 내용.',
    '- steps[].message: 학생·학부모·교직원에게 알려야 하는 단계라면 바로 보낼 수 있는 짧고 정중한 안내문. 필요 없으면 "". 개인 이름·전화번호는 넣지 않습니다.',
    '- reports: 교육청 등에 제출·보고해야 하는 것. due 는 제출 기한, to 는 제출처와 방법. steps 와 같은 항목을 중복해 넣지 않습니다.',
    '- budget: 예산 교부·집행·정산 내용이 있을 때만. amount 는 원 단위 숫자, 없으면 null.',
    '- task.category: 교무, 연구, 생활, 안전, 행정, 방과후, 정보, 기타 중 하나. task.period: 연간, 1학기, 2학기, 수시 중 하나.',
    '- notes: 담당자가 원문에서 꼭 다시 확인해야 할 점(불분명한 날짜 등).',
    '',
    '[출력 형식]',
    '{"doc":{"title":"","number":"","docDate":"","sender":"","recvNumber":"","recvDate":"","summary":"3문장 이내"},' +
    '"task":{"name":"","category":"","period":"","start":"","end":"","overview":""},' +
    '"steps":[{"title":"","start":"","end":"","todo":"","message":""}],' +
    '"reports":[{"title":"","due":"","to":""}],' +
    '"budget":{"amount":null,"settleDue":"","memo":""},"notes":[""]}'
  ];
  return lines.filter(function (l, i) { return l !== '' || i > 0; }).join('\n');
}

// AI 답을 화면에 넣기 좋은 모양으로 정리 (형식이 어긋난 값은 버림)
function workAiClean_(o) {
  o = o || {};
  var d = o.doc || {}, t = o.task || {}, b = o.budget || {};
  function arr(a) { return Array.isArray(a) ? a.filter(function (x) { return x && typeof x === 'object'; }) : []; }
  var amount = Number(String(b.amount === null || b.amount === undefined ? '' : b.amount).replace(/[,\s원]/g, ''));
  return {
    doc: {
      title: workLine_(d.title, 300), number: workLine_(d.number, 100), docDate: workDate_(d.docDate), sender: workLine_(d.sender, 100),
      recvNumber: workLine_(d.recvNumber, 100), recvDate: workDate_(d.recvDate), summary: workStr_(d.summary, 2000)
    },
    task: {
      name: workLine_(t.name, 200), category: workLine_(t.category, 30), period: WORK_PERIODS.indexOf(t.period) >= 0 ? t.period : '',
      start: workDate_(t.start), end: workDate_(t.end), overview: workStr_(t.overview, 3000)
    },
    steps: arr(o.steps).slice(0, 30).map(function (s) {
      var start = workDate_(s.start), end = workDate_(s.end);
      if (start && end && start > end) start = '';
      return { title: workLine_(s.title, 200), start: start, end: end, todo: workStr_(s.todo, 2000), message: workStr_(s.message, 3000) };
    }).filter(function (s) { return s.title; }),
    reports: arr(o.reports).slice(0, 20).map(function (r) { return { title: workLine_(r.title, 200), due: workDate_(r.due), to: workLine_(r.to, 200) }; }).filter(function (r) { return r.title; }),
    budget: { amount: amount > 0 && amount < 1e12 ? Math.round(amount) : '', settleDue: workDate_(b.settleDue), memo: workStr_(b.memo, 2000) },
    notes: (Array.isArray(o.notes) ? o.notes : []).map(function (n) { return workLine_(n, 300); }).filter(String).slice(0, 10)
  };
}

// req: { year, today, taskName, existingSteps[], text, files: [{name, mime, b64}] }
function analyzeWorkDoc(req) {
  try {
    req = req || {};
    var key = getApiKey_();
    if (!key) return { success: false, msg: '🔑 [환경 설정]에서 AI API 키를 먼저 저장해 주세요. (키가 없어도 [번호만 찾기 (AI 없이)]는 쓸 수 있습니다)' };
    var text = workStr_(req.text, 60000);
    var files = (Array.isArray(req.files) ? req.files : []).filter(function (f) { return f && f.b64 && /^(application\/pdf|image\/(jpeg|png|webp))$/.test(f.mime); });
    if (!text && !files.length) return { success: false, msg: '읽을 공문 내용이 없습니다.' };
    if (files.length > 8) return { success: false, msg: '파일은 한 번에 8개까지 읽을 수 있습니다.' };
    var size = files.reduce(function (n, f) { return n + String(f.b64).length; }, 0);
    if (size > 19000000) return { success: false, msg: '파일 용량이 너무 큽니다(합쳐서 약 14MB까지). 필요한 파일만 골라 주세요.' };
    var prompt = workPrompt_(req);
    if (text) prompt += '\n\n[공문 글자 내용]\n' + text;
    var answer = /^sk-/.test(key) ? workOpenAi_(key, prompt, files) : hkGemini_(key, [{ text: prompt }].concat(files.map(function (f) { return { inline_data: { mime_type: f.mime, data: f.b64 } }; })), true);
    return { success: true, result: workAiClean_(parseAiJson_(answer)) };
  } catch (e) {
    return { success: false, msg: '⚠️ ' + e.message };
  }
}

function workOpenAi_(key, prompt, files) {
  var content = [{ type: 'text', text: prompt }];
  files.forEach(function (f, i) {
    var url = 'data:' + f.mime + ';base64,' + f.b64;
    content.push(f.mime === 'application/pdf'
      ? { type: 'file', file: { filename: 'document' + (i + 1) + '.pdf', file_data: url } }
      : { type: 'image_url', image_url: { url: url, detail: 'high' } });
  });
  var res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post', contentType: 'application/json', headers: { 'Authorization': 'Bearer ' + key }, muteHttpExceptions: true,
    payload: JSON.stringify({ model: AI_OPENAI_MODEL, temperature: 0, response_format: { type: 'json_object' }, messages: [{ role: 'user', content: content }] })
  });
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  return JSON.parse(res.getContentText()).choices[0].message.content;
}

/* ----- Gemini : 앞 모델이 없어졌거나(404) 한도·혼잡(429·503)이면 다음 모델로 ----- */
var HK_GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.8-flash'];
function hkGemini_(key, parts, wantJson) {
  var res = null;
  for (var i = 0; i < HK_GEMINI_MODELS.length; i++) {
    var payload = { contents: [{ parts: parts }] };
    if (wantJson) payload.generationConfig = { responseMimeType: 'application/json' };
    res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + HK_GEMINI_MODELS[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    if ([404, 429, 503].indexOf(res.getResponseCode()) < 0) break;
  }
  if (res.getResponseCode() !== 200) throw aiHttpError_(res);
  var j = JSON.parse(res.getContentText());
  var cand = j.candidates && j.candidates[0];
  if (!cand || !cand.content || !cand.content.parts) throw new Error('AI가 결과를 돌려주지 않았습니다. 다시 시도해 주세요.');
  return cand.content.parts.filter(function (p) { return !p.thought; }).map(function (p) { return p.text || ''; }).join('');
}
// 기존 AI 기능(사진 일정 인식, AI 평가)도 같은 방식으로 호출
callGeminiVision_ = function (key, prompt, imgs) {
  return hkGemini_(key, [{ text: prompt }].concat(imgs.map(function (im) { return { inline_data: { mime_type: im.mime, data: im.b64 } }; })), true);
};
callGeminiText_ = function (key, prompt) { return hkGemini_(key, [{ text: prompt }], false); };

return {
  hkSetCtxYear, getYearsInfo, createSchoolYear, addChecklistStudents, onOpen, getOrCreateClassCalendar, setupCustomCalendar, sortEventSheet, syncEventsToCalendarCore_, addSingleEvent, editSingleEvent, deleteMonthlyEvent, parseYmd, toDateStr, isClosedTitle, buildHolidayContext, isHolidayCtx, findEventRow, withLock_, cacheGetBig_, cacheVersion_, cachePutBig_, cacheDrop_, dropSheetCache_, clearAllCaches, onEdit, normalizeCell_, getSheetValues_, findRowById_, initSettingsDB, getSettings, saveSettingsBulk, saveSetting, getAllPeriods, getAllLastProgress, matchLessonIndex_, getInitData, getPreloadBundle, getWeekBundle, syncEventsToCalendar, doGet, getSubjects, getPeriodsForSubject, getBaseTimetable, saveBaseTimetable, getLastProgress, getSavedWeeklyData, saveWeeklyData, isRealHoliday, isHoliday, getWeekInfo, initDailyOverrideDB, getDailyOverridesMap_, getDailyOverride, saveDailyOverride, clearDailyOverride, resolveDaySchedule_, getDashboardData, saveAlrimjangInputs, initTodoDB, parseTodoPriority_, getTodos, getSomedayTodos, addTodo, updateTodo, toggleTodoStatus, deleteTodo, getMonthlyData, getStudents, getStudentsWithGender, ensureRowIds_, initObservationDB, getObservationLogs, addObservationLog, updateObservationLog, deleteObservationLog, initMemoDB, getTeacherMemos, addTeacherMemo, updateTeacherMemo, deleteTeacherMemo, initNoticeDB, normalizeNoticeCat_, getNotices, addNotice, updateNotice, deleteNotice, initEditorDB, loadEditorContent, saveEditorContent, initBudgetDB, getBudgetData, saveNewBudget, addBudgetEntry, editBudgetEntry, deleteBudgetEntry, deleteEntireBudget, getStudentPortfolio, initAttendanceDB, getAttendance, addAttendance, updateAttendanceDoc, deleteAttendance, editAttendance, uniNoteCol_, uniCountCol_, uniTotalCols_, initUniversalDB, uniStr_, uniIsChecked_, uniClampCols_, getUniversalData, createChecklist, setChecklistChecked, updateChecklistField, setChecklistCols, setChecklistAll, deleteChecklist, deleteUniversalRecord, getWebAppUrl, scanSelfCheck, testExternalAccess, getApiKey_, buildPlanPrompt_, aiHttpError_, callGeminiVision_, callOpenAiVision_, parseAiJson_, analyzePlanImage, addEventsBatch, initAiDB, aiStr_, getAiEvalData, aiRowFor_, saveAiOpinion, saveAiResult, aiAnonymize_, buildAiSource_, callGeminiText_, callOpenAiText_, generateAiComment, mdStr_, rosterGhost_, getRosterColSetting_, resolveRosterCols_, masterConf_, ensureMasterSheet_, masterDisplay_, masterVersion_, masterHeaderRows_, getMasterTable, getMasterBundle_, makeMasterBackup_, overwriteSheet_, validateMasterPayload_, renameBaseSubjects_, saveMasterTable, restoreMasterBackup, updateChecklist, hkEnsureBase, hkEventRows_, hkAfterEvents_, hkCalendarInfo, hkSetCalendarName, hkSetCalendarId, hkSetHolidays, hkHolidayStamp, workSheet_, workStr_, workLine_, workDate_, workDateInput_, workMoney_, workYear_, workList_, workClean_, workSplit_, workRow_, workParse_, workFind_, workWrite_, workEvents_, workSyncCalendar_, getWorkData, getWorkSafe_, saveWorkTask, setWorkItemDone, deleteWorkTask, workShiftDate_, copyWorkTask, workPrompt_, workAiClean_, analyzeWorkDoc, workOpenAi_, hkGemini_
};
};
})(typeof window !== 'undefined' ? window : globalThis);
