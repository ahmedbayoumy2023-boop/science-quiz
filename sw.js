// Minimal service worker so the quiz can be installed as an app.
// Always uses the network, so students get new quizzes right away.
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", e => e.waitUntil(self.clients.claim()));
self.addEventListener("fetch", e => {
  if (e.request.mode === "navigate") {
    e.respondWith(fetch(e.request).catch(() => new Response("<h2 style='font-family:sans-serif;padding:24px'>No internet connection. Connect and open the app again.</h2>", {headers: {"Content-Type": "text/html"}})));
  }
});
