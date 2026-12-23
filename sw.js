// Service worker minimal (fichiers du chargeur seulement).
// Chargeur 13 (2026-12-23) : la copie gardée d'abord, sans attendre GitHub (avant : réseau d'abord, jusqu'à 4 s d'attente).
// Une nouvelle version arrive en bloc : quand CE fichier change (nom du cache), le navigateur retélécharge toute la liste en
// arrière-plan, et elle sert au lancement suivant. Donc : À CHAQUE CHANGEMENT DU CHARGEUR, MONTER LE NUMÉRO DE CACHE,
// sinon les appareils ne verront jamais le changement. Ne met jamais en cache les réponses de Microsoft ni de OneDrive.
const CACHE = "vv-chargeur-13";
// pdf.js (jsDelivr) : gardé dans « vv-cdn » pour lire les PDF hors ligne (versions fixes : le cache d'abord).
const CDN = "vv-cdn";
const FICHIERS = ["./", "index.html", "loader.js", "graphfs.js", "config.js", "essai.html", "essai.js", "lib/msal-browser.min.js", "manifest.webmanifest", "icons/icon-180.png", "icons/icon-192.png", "icons/icon-512.png"];

self.addEventListener("install", (e) => {
  // cache: "reload" : jamais une vieille copie du cache HTTP (GitHub Pages : 10 min).
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FICHIERS.map((f) => new Request(f, { cache: "reload" })))).then(() => self.skipWaiting()));
});
self.addEventListener("activate", (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE && k !== CDN).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", (e) => {
  const url = new URL(e.request.url);
  if (e.request.method === "GET" && url.origin === "https://cdn.jsdelivr.net" && url.pathname.startsWith("/npm/pdfjs-dist@")) {
    e.respondWith(caches.open(CDN).then(async (c) => (await c.match(e.request.url)) || fetch(e.request).then((r) => { if (r.ok) c.put(e.request.url, r.clone()); return r; })));
    return;
  }
  if (e.request.method !== "GET" || url.origin !== self.location.origin) return;
  // Le cache de cette version seulement ; ce qui n'y est pas (ex. yt.html) vient du réseau, sans être gardé.
  e.respondWith(caches.open(CACHE).then((c) => c.match(e.request, { ignoreSearch: true })).then((r) => r || fetch(e.request)));
});
