/* 헬로 모모 아일랜드 앱
   그림·소리(assets-….js)는 커서 한 번 받아 두고, 게임이 바뀌어도 그림이 그대로면 다시 받지 않아요.
   index.html을 새로 올릴 때는 아래 번호를 하나 올려 주세요 (예: v2 → v3). 그래야 학생 휴대폰도 새 버전을 받아요. */
const CACHE = 'momo-app-v29';
const ASSET_CACHE = 'momo-assets';
const SHELL = ['index.html', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'icon-maskable-512.png', 'apple-touch-icon.png'];
const isAsset = p => /\/assets-[0-9a-f]+\.js$/.test(p);

/* 그림·소리 파일은 따로 보관해요. 새 파일을 받으면 옛 파일은 지워요. */
function asset(url) {
  return caches.open(ASSET_CACHE).then(c => c.match(url).then(hit => hit || fetch(url).then(r => {
    if (r && r.ok) return c.put(url, r.clone()).then(() => c.keys()).then(ks => Promise.all(ks.filter(k => k.url !== url).map(k => c.delete(k)))).then(() => r).catch(() => r);
    return r;
  })));
}
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' }))).then(() => c.match('index.html')).then(r => r.text()).then(t => {
    const m = t.match(/src="(assets-[0-9a-f]+\.js)"/);
    return m ? asset(new URL(m[1], location.href).href).catch(() => {}) : null;
  })).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== ASSET_CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const req = e.request, u = new URL(req.url);
  if (req.method !== 'GET' || u.origin !== location.origin) return;   // 구글 서버로 가는 기록 요청은 건드리지 않아요
  if (u.pathname.endsWith('/sw.js')) return;
  if (u.pathname.indexOf('/hub/') >= 0) return;   // 통합 입구(hub)는 건드리지 않아요
  if (isAsset(u.pathname)) { e.respondWith(asset(u.href)); return; }
  const isPage = req.mode === 'navigate' || u.pathname.endsWith('/') || u.pathname.endsWith('index.html');
  // 저장해 둔 것을 먼저 쓰고, 없으면 인터넷에서 받아 저장
  e.respondWith(
    caches.open(CACHE).then(c => c.match(isPage ? 'index.html' : req, { ignoreSearch: true }).then(hit => hit || fetch(req).then(r => {
      if (r && r.ok && !isPage) c.put(req, r.clone());
      if (r && r.ok && isPage && u.search === '') c.put('index.html', r.clone());
      return r;
    })))
  );
});
