/* 홈 화면 앱(설치)용 서비스워커
 * - 이 앱의 파일은 항상 인터넷에서 최신 버전을 먼저 받고, 안 될 때만 저장해 둔 버전을 씀
 * - 로그인·데이터(파이어베이스, 구글) 요청은 건드리지 않음 */
const CACHE = 'hk-diary-v1';
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;
  e.respondWith(
    fetch(req).then((res) => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); }
      return res;
    }).catch(() => caches.match(req).then((hit) => hit || caches.match('./')))
  );
});
