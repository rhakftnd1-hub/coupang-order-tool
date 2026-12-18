// 두 번째부터 사이트가 빨리 켜지도록 프로그램 파일(vendor/)을 브라우저에 저장해 둠.
// 발주 파일이나 결과 파일은 저장하지 않음. index.html·tool/ 은 항상 새로 받음.
const CACHE = 'vendor-v1';   // vendor/ 를 바꾸면 이 이름을 바꿀 것 (예: vendor-v2)
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (k !== CACHE) await caches.delete(k);
  await self.clients.claim();
})()));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin || !u.pathname.includes('/vendor/')) return;
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    const hit = await c.match(e.request);
    if (hit) return hit;
    const r = await fetch(e.request);
    if (r.ok) c.put(e.request, r.clone());
    return r;
  })());
});
