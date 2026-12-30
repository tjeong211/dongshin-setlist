// 인터넷이 없어도 앱이 열리게 화면 파일을 기기에 저장해 둡니다. 새 파일로 바꾸는 일은 app.js의 update가 합니다.
// 알림을 받는 파일(push/)과는 따로 움직입니다.
const FILES = ["./", "style.css", "config.js", "sample-data.js", "data.js", "app.js", "manifest.webmanifest", "icons/icon.svg", "icons/icon-32.png", "icons/icon-192.png", "icons/apple-touch-icon.png"];
const HOME = new URL("./", location).pathname;

self.addEventListener("install", (e) => e.waitUntil(caches.open("app").then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: "reload" })))).then(() => self.skipWaiting())));
self.addEventListener("activate", (e) => e.waitUntil(self.clients.claim()));
self.addEventListener("fetch", (e) => {
  const r = e.request, u = new URL(r.url), open = r.mode === "navigate";
  if (r.method !== "GET") return;
  if (u.origin === location.origin) {
    if (open ? ![HOME, HOME + "index.html"].includes(u.pathname) : !FILES.includes(u.pathname.slice(HOME.length) || "./")) return;
    if (!open && r.cache === "no-cache") return; // 새 파일이 있는지 보는 요청
    e.respondWith(caches.open("app").then((c) => c.match(open ? HOME : r, { ignoreSearch: true })).then((hit) => hit || fetch(r)));
  } else if (u.href.startsWith("https://cdn.jsdelivr.net/npm/pretendard@")) {
    e.respondWith(caches.open("font").then(async (c) => {
      const hit = await c.match(u.href);
      if (hit) return hit;
      const res = await fetch(u.href, { credentials: "omit" });
      if (res.ok) c.put(u.href, res.clone()).catch(() => {});
      return res;
    }));
  }
});
