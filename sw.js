// Garde l'appli disponible même sans réseau ; prend toujours la dernière version quand le réseau répond.
const CACHE = "kit-poste-v63";
const FICHIERS = ["./", "./index.html", "./data.js", "./lieux.js", "./planning.html", "./ref.js", "./manifest.webmanifest", "./icone-192.png", "./icone-512.png", "./logo_cyclamen.png", "./poppins-400.woff2", "./poppins-600.woff2", "./poppins-700.woff2", "./msal-browser.min.js"];
self.addEventListener("install", e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FICHIERS))); self.skipWaiting(); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE).map(k => caches.delete(k))))); self.clients.claim(); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin || e.request.method !== "GET") return;   // SharePoint et la connexion Microsoft ne passent jamais par le cache
  const reseau = fetch(e.request).then(r => { if (r.ok) { const c = r.clone(); caches.open(CACHE).then(ca => ca.put(e.request, c)); } return r; });
  const garde = () => caches.match(e.request, {ignoreSearch: true});
  // sans réseau ou réseau trop faible (4 s) : la version gardée dans la tablette
  e.respondWith(Promise.race([reseau, new Promise((_, non) => setTimeout(non, 4000))]).catch(() => garde().then(r => r || reseau)));
});
