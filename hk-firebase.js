/* =====================================================================
 * hk-firebase.js : 파이어베이스 로그인과 저장소 연결
 * ===================================================================== */
import { initializeApp } from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-app.js';
import { getAuth, GoogleAuthProvider, signInWithPopup, reauthenticateWithPopup, signOut, onAuthStateChanged } from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-auth.js';
import { getFirestore, doc, getDocFromServer, runTransaction, writeBatch, onSnapshot } from 'https://www.gstatic.com/firebasejs/13.4.0/firebase-firestore.js';

const HK = window.HK;
const gate = (message, button, onClick) => HK.ui.showGate({ message, button, onClick, fromAuth: true });
const SCOPES = ['https://www.googleapis.com/auth/calendar'];
const TOKEN_KEY = 'hk_gtoken';

const config = window.HK_CONFIG || {};
const owner = String(config.ownerEmail || '').trim().toLowerCase();

if (!config.firebase || !config.firebase.apiKey || /여기에/.test(config.firebase.apiKey + config.firebase.projectId + owner) || (owner && owner.indexOf('@') === -1)) {
  gate('설정이 아직 끝나지 않았습니다.\nconfig.js 파일에 파이어베이스 설정값을 입력해 주세요. (설치 안내서 참고)');
} else if (/KAKAOTALK|NAVER\(inapp|Instagram|FBAN|FBAV|Line\//i.test(navigator.userAgent)) {
  gate('카카오톡 같은 앱 안의 브라우저에서는 구글 로그인이 되지 않습니다.\n오른쪽 위(또는 아래) 메뉴에서 [다른 브라우저로 열기]를 선택해 크롬이나 사파리에서 열어 주세요.');
} else {
  main();
}

function main() {
  const firebaseApp = initializeApp(config.firebase);
  const auth = getAuth(firebaseApp);
  const db = getFirestore(firebaseApp);
  auth.languageCode = 'ko';

  // 실제 접근 제한은 Firestore 보안 규칙이 담당. ownerEmail 을 적어 두면 화면에서도 다른 계정을 바로 돌려보냄
  function allowed(user) { return !!user.emailVerified && (!owner || String(user.email || '').toLowerCase() === owner); }

  /* ----- 구글 캘린더용 임시 출입증(약 1시간) ----- */
  let token = null;
  try { token = JSON.parse(sessionStorage.getItem(TOKEN_KEY) || 'null'); } catch (e) {}
  const saveToken = (result) => {
    const cred = GoogleAuthProvider.credentialFromResult(result);
    if (!cred || !cred.accessToken || !allowed(result.user)) return;
    token = { t: cred.accessToken, exp: Date.now() + 55 * 60 * 1000, uid: result.user.uid };
    try { sessionStorage.setItem(TOKEN_KEY, JSON.stringify(token)); } catch (e) {}
  };
  const getToken = () => (token && auth.currentUser && token.uid === auth.currentUser.uid && token.exp > Date.now() ? token.t : null);
  const dropToken = () => { token = null; try { sessionStorage.removeItem(TOKEN_KEY); } catch (e) {} HK.ui.refresh(); };
  const provider = () => {
    const p = new GoogleAuthProvider();
    SCOPES.forEach((s) => p.addScope(s));
    p.setCustomParameters(owner ? { login_hint: owner } : { prompt: 'select_account' });
    return p;
  };

  let loginDone = Promise.resolve(), started = false, rejected = '';
  const login = () => {
    rejected = '';
    loginDone = signInWithPopup(auth, provider()).then(saveToken).catch((e) => {
      if (!auth.currentUser) showLogin('로그인하지 못했습니다.\n' + loginError(e));
    });
  };
  const showLogin = (message) => gate(message || '지정된 구글 계정으로 로그인해 주세요.\n로그인 창에서 캘린더 권한을 선택해야 일정 연동과 공휴일 표시가 됩니다.', 'Google 계정으로 로그인', login);
  function loginError(e) {
    const code = (e && e.code) || '';
    if (code === 'auth/popup-blocked') return '팝업이 차단되었습니다. 브라우저의 팝업 차단을 해제한 뒤 다시 눌러 주세요.';
    if (code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request') return '로그인 창이 닫혔습니다.';
    if (code === 'auth/unauthorized-domain') return '파이어베이스 콘솔의 Authentication → 설정 → 승인된 도메인에 ' + location.hostname + ' 을 추가해 주세요.';
    if (code === 'auth/operation-not-allowed') return '파이어베이스 콘솔의 Authentication → 로그인 방법에서 Google 을 사용 설정해 주세요.';
    return (e && e.message) || String(e);
  }

  /* ----- Firestore 저장소 ----- */
  function adapter(uid) {
    const metaRef = doc(db, 'users', uid, 'book', 'meta');
    const chunkRef = (id) => doc(db, 'users', uid, 'chunks', id);
    const batches = async (items, apply) => {
      let batch = writeBatch(db), count = 0, size = 0;
      for (const item of items) {
        const len = Array.isArray(item) ? item[1].length : 0;
        if (count && (count >= 300 || size + len > 1500000)) { await batch.commit(); batch = writeBatch(db); count = 0; size = 0; }
        apply(batch, item); count++; size += len;
      }
      if (count) await batch.commit();
    };
    return {
      metaRef,
      getMeta: () => getDocFromServer(metaRef).then((s) => (s.exists() ? s.data() : null)),
      getChunk: (id) => getDocFromServer(chunkRef(id)).then((s) => (s.exists() ? s.data().d : undefined)),
      writeChunks: (entries) => batches(entries, (b, e) => b.set(chunkRef(e[0]), { d: e[1] })),
      deleteChunks: (ids) => batches(ids, (b, id) => b.delete(chunkRef(id))),
      transaction: (fn) => runTransaction(db, (tx) => fn({
        getMeta: () => tx.get(metaRef).then((s) => (s.exists() ? s.data() : null)),
        setMeta: (meta) => tx.set(metaRef, meta),
        setChunk: (id, d) => tx.set(chunkRef(id), { d }),
        deleteChunk: (id) => tx.delete(chunkRef(id))
      }))
    };
  }

  async function start(user) {
    gate('자료를 불러오는 중입니다...');
    await loginDone;
    const store = adapter(user.uid);
    const runtime = HK.createRuntime({ backend: HK.createStore(store), makeServer: HK.makeServer, externalFetch: HK.externalFetch, appUrl: location.origin + location.pathname });
    await runtime.start();
    await runtime.call('hkEnsureBase', []);
    const google = HK.createGoogle({ runtime, getToken, expireToken: dropToken, onStatus: () => HK.ui.refresh() });
    // 공휴일: 저장해 둔 것이 있으면 기다리지 않고 뒤에서 갱신. 처음 한 번만 화면에 보이도록 기다림 (최대 8초)
    const hadHolidays = await runtime.call('hkHolidayStamp', []);
    const holidays = google.refreshHolidays().catch((e) => console.warn('공휴일:', e.message));
    if (!hadHolidays) await Promise.race([holidays, new Promise((r) => setTimeout(r, 8000))]);
    HK.ui.attach({
      runtime, google,
      auth: {
        email: user.email,
        hasToken: () => !!getToken(),
        connect: () => reauthenticateWithPopup(auth.currentUser, provider()).then((r) => { saveToken(r); if (!getToken()) throw new Error('구글 연결 정보를 받지 못했습니다.'); }, (e) => { throw new Error(loginError(e)); }),
        logout: () => { dropToken(); signOut(auth); }
      }
    });
    HK.setRuntime(runtime);
    HK.ui.showGate(null);
    google.flush();
    // 다른 기기에서 저장하면 다음 작업 때 새로 읽음
    onSnapshot(store.metaRef, (snap) => { if (snap.exists() && !snap.metadata.hasPendingWrites) runtime.markStale(snap.data().rev); }, (e) => console.warn('변경 감지:', e.message));
  }

  onAuthStateChanged(auth, (user) => {
    if (!user) {
      if (started) { location.reload(); return; }
      showLogin(rejected);
      return;
    }
    if (!allowed(user)) {
      rejected = '이 앱을 사용할 수 없는 계정입니다: ' + user.email + '\n지정된 계정으로 로그인해 주세요.';
      dropTokenQuietly(); signOut(auth);
      return;
    }
    if (started) return;
    started = true;
    start(user).catch((e) => {
      console.error(e);
      const denied = e && /permission|insufficient/i.test((e.code || '') + ' ' + e.message);
      if (denied) gate('저장소 접근이 거부되었습니다: ' + user.email + '\n이 계정이 맞다면 Firestore 보안 규칙에 같은 이메일을 적고 [게시]했는지 확인한 뒤 다시 로그인해 주세요.', '로그아웃하고 다시 로그인', () => { dropTokenQuietly(); signOut(auth); });
      else gate('자료를 불러오지 못했습니다.\n' + (e.message || e), '다시 시도', () => location.reload());
    });
  });
  function dropTokenQuietly() { token = null; try { sessionStorage.removeItem(TOKEN_KEY); } catch (e) {} }
}
