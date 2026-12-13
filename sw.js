// 서비스 워커: 홈 화면 설치 + 인터넷 없이도 열리게 (학습 기록은 여기 아닌 브라우저 저장소와 구글 시트에 있음)
const CACHE = 'study-v1';
const SHELL = ['./', './index.html', './manifest.webmanifest', './icons/apple-touch-icon.png', './icons/favicon.png', './icons/icon-192.png', './icons/icon-512.png', './icons/icon-maskable-512.png'];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  // 같은 사이트의 다른 앱(건강차트 등) 캐시는 건드리지 않고 study- 로 시작하는 옛 캐시만 지움
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('study-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin || !url.pathname.startsWith('/study/')) return;   // 구글 스크립트 요청은 그대로 통과
  // 인터넷 먼저(새 버전 바로 반영), 안 되면 저장본
  e.respondWith(fetch(req).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(req, copy)); }
    return res;
  }).catch(() => caches.match(req, { ignoreSearch: true }).then(hit => hit || (req.mode === 'navigate' ? caches.match('./index.html') : Response.error()))));
});
