// Keeps the app on the phone so it opens even with no internet.
// Pages: newest from the internet first (so updates show at once); the saved copy only when offline or very slow.
const CACHE = "quiz-app-v15";
const SHELL = ["./app/", "./app/manifest.json", "./dr/", "./dr/manifest.json", "./icon-192.png", "./icon-512.png", "./teacher-192.png", "./teacher-512.png"];
self.addEventListener("install", e => { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).catch(() => {})); });
self.addEventListener("activate", e => e.waitUntil(
  caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())
));
self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET" || new URL(req.url).origin !== location.origin) return;  // the Google Sheet API is never cached here
  e.respondWith(caches.open(CACHE).then(async c => {
    const key = req.mode === "navigate" ? new URL(req.url).pathname.replace(/\/index\.html$/, "/") : req;
    const hit = await c.match(key, {ignoreSearch: true});
    const net = fetch(req, {cache: "no-cache"}).then(r => { if (r.ok) c.put(key, r.clone()); return r; });
    const offline = () => new Response("<h2 style='font-family:sans-serif;padding:24px'>No internet connection. Connect and open the app again.</h2>", {headers: {"Content-Type": "text/html"}});
    if (req.mode === "navigate") {
      /* newest page first; fall back to the saved copy after 4 seconds or when offline */
      const slow = new Promise(r => setTimeout(() => r(null), 4000));
      const first = await Promise.race([net.catch(() => null), hit ? slow : new Promise(() => {})]);
      if (first) return first;
      e.waitUntil(net.catch(() => {}));
      return hit || net.catch(offline);
    }
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net.catch(offline);
  }));
});
