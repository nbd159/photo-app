// 오프라인(터널)에서도 앱이 열리도록 앱 파일을 캐시
const CACHE = 'photo-app-v3.3';
const FILES = ['./', './index.html', './ledger.js', './manifest.json', './icon-192-v2.png', './icon-512-v2.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin) return; // 업로드 요청은 건드리지 않음
  // 인터넷 되면 최신 파일, 안 되면 캐시
  e.respondWith(
    fetch(e.request.url, { cache: 'no-cache' })
      .then(res => { const copy = res.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); return res; })
      .catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
  );
});
