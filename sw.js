// 우리집 가계부 — 홈 화면 앱용 서비스 워커
// 인터넷이 되면 항상 최신 파일을 받아 쓰고(네트워크 우선), 안 되면 저장해 둔 파일로 화면을 열어요.
// Firebase(데이터·로그인) 요청은 건드리지 않아요.
const CACHE = "gagyebu-v12";
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (e) => e.waitUntil(
  caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())
));
self.addEventListener("fetch", (e) => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== "GET" || url.origin !== location.origin) return;
  e.respondWith(
    fetch(req).then((res) => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then((c) => c.put(req, copy)); } return res; })
      .catch(() => caches.match(req).then((r) => r || (req.mode === "navigate" ? caches.match("./") || caches.match("index.html") : undefined)))
  );
});
