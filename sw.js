/* Sporto Lyga 2027 – service worker: programėlė veikia kaip įdiegta, o atnaujinimai pasiekia iškart */
const CACHE = "sl27-v60";
const SHELL = ["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png", "./apple-touch-icon.png", "./favicon.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== "GET" || url.origin !== location.origin) return;   // Google duomenys – visada tiesiai iš tinklo
  if (req.mode === "navigate" || url.pathname.endsWith(".html") || url.pathname.endsWith("/")) {
    // Puslapis: pirmiausia tinklas (naujausia versija), be ryšio – iš talpyklos
    e.respondWith(fetch(req, {cache: "no-store"}).then(r => { const c = r.clone(); caches.open(CACHE).then(k => k.put("./index.html", c)); return r; })
      .catch(() => caches.match("./index.html")));
    return;
  }
  e.respondWith(caches.match(req).then(hit => hit || fetch(req)));
});

/* Priminimai telefone: Firebase žinutė parodoma kaip pranešimas */
function zinutes(n) { const a = n % 10, b = n % 100; return (a === 1 && b !== 11) ? "nauja žinutė" : (a >= 2 && a <= 9 && (b < 12 || b > 19)) ? "naujos žinutės" : "naujų žinučių"; }
self.addEventListener("push", e => {
  let d = {};
  try { const j = e.data ? e.data.json() : {}; d = j.data || j.notification || j || {}; } catch (_) {}
  if (d.kind === "chat") { e.waitUntil(showChat(d)); return; }
  const title = d.title || "Sporto Lyga";
  e.waitUntil(self.registration.showNotification(title, {
    body: d.body || "", icon: "icon-192.png", tag: d.tag || "sl27", renotify: true, data: { url: d.url || "./" }
  }));
});
/* Pokalbių žinutės: kol neperskaityta, naujos prijungiamos prie ankstesnio pranešimo („💬 5 naujos žinutės“) */
async function showChat(d) {
  let lines = [];
  try { lines = JSON.parse(d.lines || "[]"); } catch (_) {}
  const n = Math.max(1, Number(d.n) || lines.length);
  const prev = (await self.registration.getNotifications({ tag: "chat" }))[0];
  const pd = (prev && prev.data) || {};
  const total = (Number(pd.n) || 0) + n;
  const all = (pd.lines || []).concat(lines).slice(-6);
  const title = total === 1 ? "💬 " + (d.who || "Pokalbiai") : "💬 " + total + " " + zinutes(total);
  const body = total === 1 ? (d.text || "") : all.join("\n");
  return self.registration.showNotification(title, {
    body: body, icon: "icon-192.png", tag: "chat", renotify: true, data: { url: "./#chat", n: total, lines: all }
  });
}
self.addEventListener("notificationclick", e => {
  e.notification.close();
  const url = new URL((e.notification.data && e.notification.data.url) || "./", self.registration.scope).href;
  const chat = e.notification.tag === "chat";
  e.waitUntil(clients.matchAll({ type: "window", includeUncontrolled: true }).then(ws => {
    for (const w of ws) {
      if (w.url.startsWith(self.registration.scope) && "focus" in w) { if (chat) w.postMessage({ go: "chat" }); return w.focus(); }
    }
    return clients.openWindow(url);
  }));
});
