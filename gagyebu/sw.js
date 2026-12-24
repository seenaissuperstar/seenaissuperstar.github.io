// 실시간 가계부 — 설치형 앱의 서비스 워커
// 화면(껍데기)을 기기에 담아 두어 인터넷이 없어도 켜지게 해요. 가계부 데이터와 구글 서버 요청은 건드리지 않아요
// (같은 주소의 GET 만 다룸). 화면이 바뀌면 아래 이름이 바뀌어서 새것으로 통째로 갈아 끼워요.
const CACHE = 'mt-app-9521688d267b';
const FONT = 'mt-font-1';   // 글꼴 조각. 화면이 바뀌어도 그대로라 따로 담아 둬요
const SHELL = ['./', 'engine.js', 'fonts/pretendard.css', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];

self.addEventListener('install', (e) => {
  // 브라우저에 남은 옛 사본이 아니라 서버의 새 파일을 받아 담아요
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(SHELL.map((u) => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys()
    .then((keys) => Promise.all(keys.filter((k) => k.indexOf('mt-app-') === 0 && k !== CACHE).map((k) => caches.delete(k))))
    .then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return; // 구글 서버 요청은 그대로 보냄
  if (req.mode === 'navigate') {
    // 앱 첫 화면(이 폴더의 주소 그 자체)만 담아 둔 화면으로 열어요. 폴더 안의 다른 쪽은 건드리지 않고 그대로 인터넷에서
    const home = new URL('./', self.location).pathname;
    if (url.pathname !== home && url.pathname !== home + 'index.html') return;
    e.respondWith(caches.match('./', { ignoreSearch: true }).then((r) => r || fetch(req)));
    return;
  }
  // 종목 이름 목록: 새 목록이 올라오면 바로 쓰게 인터넷에서 먼저 받고(바뀌지 않았으면 브라우저가 가진 사본을 써요), 인터넷이 안 되면 담아 둔 것으로
  if (/\/names\.json$/.test(url.pathname)) {
    e.respondWith(fetch(req).then((r) => {
      if (r.ok) { const copy = r.clone(); caches.open(CACHE).then((c) => c.put(req, copy)).catch(() => {}); }
      return r;
    }).catch(() => caches.match(req).then((r) => r || Response.error())));
    return;
  }
  // 글꼴 조각: 한 번 받은 것은 담아 두고 써요(내용이 바뀌지 않는 파일이에요)
  if (/\/fonts\/[^/]+\.woff2$/.test(url.pathname)) {
    e.respondWith(caches.match(req).then((r) => r || fetch(req).then((n) => {
      if (n.ok) { const copy = n.clone(); caches.open(FONT).then((c) => c.put(req, copy)).catch(() => {}); }
      return n;
    })));
    return;
  }
  // 아이콘·설치 정보: 담아 둔 것이 있으면 바로, 없으면 인터넷에서
  e.respondWith(caches.match(req).then((r) => r || fetch(req)));
});
