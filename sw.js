// 오프라인 사용을 위한 캐시. 앱을 고치면 VERSION 숫자를 올리세요.
const VERSION = 'wr-v13';
const FILES = ['./', './index.html', './logo.png', './docx.js', './fflate.min.js', './weldlog_form.docx', './coupon_form.docx', './config.js', './xl.js', './twjh_template.json', './exceljs.min.js', './isoparse.js', './invparse.js', './pdf.min.js', './pdf.worker.min.js', './manifest.webmanifest', './icon-192.png', './icon-512.png', './icon-180.png'];

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
// 캐시에서 바로 열고(현장 신호가 약해도 빠르게), 뒤에서 최신판을 받아 다음 실행 때 반영
self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;
  // 서버 주소(config.js)는 항상 최신판 우선
  if (new URL(e.request.url).pathname.endsWith('/config.js')) {
    e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(VERSION).then(x => x.put(e.request, c)); return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
    return;
  }
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then(hit => {
    const net = fetch(e.request).then(r => {
      if (r.ok) { const copy = r.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); }
      return r;
    });
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net.catch(() => caches.match('./index.html'));
  }));
});
