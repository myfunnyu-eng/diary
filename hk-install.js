/* =====================================================================
 * hk-install.js : 폰·PC 홈 화면(바탕화면)에 앱 바로가기 추가
 *  - 안드로이드 크롬·PC 크롬/엣지: [홈 화면에 추가] 버튼 → 설치 창
 *  - 아이폰·아이패드(사파리) 등 설치 창이 없는 브라우저: 따라 하기 안내
 *  - 이미 설치한 앱으로 열었으면 버튼을 숨김
 * ===================================================================== */
(function () {
  var deferred = null;
  var ua = navigator.userAgent || '';
  var isIOS = /iPhone|iPad|iPod/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  var isAndroid = /Android/i.test(ua);
  var inApp = /KAKAOTALK|NAVER\(inapp|Instagram|FBAN|FBAV|Line\//i.test(ua);
  var isSamsung = /SamsungBrowser/i.test(ua);

  function standalone() {
    return (window.matchMedia && window.matchMedia('(display-mode: standalone)').matches) || window.navigator.standalone === true;
  }
  function button() { return document.getElementById('btnInstallApp'); }
  function refresh() { var b = button(); if (b) b.style.display = standalone() ? 'none' : 'inline-block'; }

  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function (e) { console.warn('서비스워커:', e.message); }); });
  }
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); deferred = e; refresh(); });
  window.addEventListener('appinstalled', function () { deferred = null; refresh(); if (window.showStatus) showStatus('✅ 홈 화면에 추가되었어요!', 'green'); });
  document.addEventListener('DOMContentLoaded', refresh);

  function steps() {
    if (inApp) return '<p>카카오톡 같은 앱 안의 브라우저에서는 추가할 수 없어요.</p><ol class="install-steps"><li>화면 오른쪽 위(또는 아래) <b>⋮ 메뉴</b>를 눌러요.</li><li><b>다른 브라우저로 열기</b>를 골라 크롬(아이폰은 사파리)으로 열어요.</li><li>다시 <b>📲 홈 화면에 추가</b>를 눌러요.</li></ol>';
    if (isIOS) return '<p>아이폰·아이패드는 <b>사파리</b>에서 이렇게 해요.</p><ol class="install-steps"><li>아래(아이패드는 위) 가운데의 <b>공유 버튼(□↑)</b>을 눌러요.</li><li>목록을 내려서 <b>홈 화면에 추가</b>를 눌러요.</li><li>오른쪽 위 <b>추가</b>를 누르면 끝!</li></ol>';
    if (isSamsung) return '<ol class="install-steps"><li>아래쪽 <b>≡ 메뉴</b>를 눌러요.</li><li><b>현재 페이지 추가 → 홈 화면</b>을 골라요.</li></ol>';
    if (isAndroid) return '<ol class="install-steps"><li>크롬 오른쪽 위 <b>⋮ 메뉴</b>를 눌러요.</li><li><b>홈 화면에 추가</b> 또는 <b>앱 설치</b>를 골라요.</li><li><b>설치(추가)</b>를 누르면 끝!</li></ol>';
    return '<ol class="install-steps"><li>크롬·엣지 주소창 오른쪽의 <b>설치 아이콘(⊕ 또는 🖥️)</b>을 눌러요.</li><li>안 보이면 <b>⋮ 메뉴 → 전송, 저장, 공유 → 바로가기 만들기</b> (엣지: <b>앱 → 이 사이트를 앱으로 설치</b>)를 골라요.</li></ol>';
  }

  window.hkInstallApp = function () {
    if (deferred) {
      var ev = deferred; deferred = null;
      ev.prompt();
      (ev.userChoice || Promise.resolve({})).then(refresh); // 같은 설치 창은 한 번만 띄울 수 있음
      return;
    }
    document.getElementById('installSteps').innerHTML = steps();
    document.getElementById('installModal').style.display = 'flex';
  };
})();
