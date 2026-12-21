// Garde l'appli disponible même sans réseau ; prend toujours la dernière version quand le réseau répond.
const CACHE = "kit-poste-v30";
const FICHIERS = ["./", "./index.html", "./data.js", "./ref.js", "./manifest.webmanifest", "./icone-192.png", "./icone-512.png", "./logo_cyclamen.png", "./poppins-400.woff2", "./poppins-600.woff2", "./poppins-700.woff2", "./msal-browser.min.js"];
self.addEventListener("install", e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHIERS))); self.skipWaiting(); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== "GET") return;   // SharePoint et la connexion Microsoft ne passent jamais par le cache
  e.respondWith(fetch(e.request).then(r => { const c = r.clone(); caches.open(CACHE).then(ca => ca.put(e.request, c)); return r; }).catch(() => caches.match(e.request, {ignoreSearch: true})));
});
