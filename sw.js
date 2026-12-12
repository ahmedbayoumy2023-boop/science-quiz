// Keeps the app on the phone so it opens at once, even with weak or no internet.
// Shows the saved copy first and quietly downloads the newest version for next time.
const CACHE = "quiz-app-v12";
const SHELL = ["./", "./index.html", "./manifest.json", "./doctor/", "./doctor/index.html", "./doctor/manifest.json", "./icon-192.png", "./icon-512.png", "./teacher-192.png", "./teacher-512.png"];
self.addEventListener("install", e => { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).catch(() => {})); });
self.addEventListener("activate", e => e.waitUntil(
  caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())
));
self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET" || new URL(req.url).origin !== location.origin) return;  // the Google Sheet API is never cached here
  e.respondWith(caches.open(CACHE).then(async c => {
    const key = req.mode === "navigate" ? new URL(req.url).pathname.replace(/\/$/, "/index.html") : req;
    const hit = await c.match(key, {ignoreSearch: true});
    const net = fetch(req).then(r => { if (r.ok) c.put(key, r.clone()); return r; });
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net.catch(() => new Response("<h2 style='font-family:sans-serif;padding:24px'>No internet connection. Connect and open the app again.</h2>", {headers: {"Content-Type": "text/html"}}));
  }));
});
