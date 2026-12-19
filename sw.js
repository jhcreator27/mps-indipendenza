/* Service worker del sito M.P.S.: rende il sito installabile e consultabile senza rete. */
const VERSIONE = "mps-v2";
const BASE = ["./", "index.html", "content.json", "manifest.webmanifest", "assets/logo.jpg", "assets/favicon.png", "assets/icon-192.png", "assets/icon-512.png", "assets/qrcode.js"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(VERSIONE).then(c => c.addAll(BASE)).then(() => self.skipWaiting()));
});
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== VERSIONE).map(n => caches.delete(n)))).then(() => self.clients.claim()));
});

// prima la rete (contenuti sempre aggiornati), la copia salvata solo se offline o se la rete è troppo lenta
function primaRete(req, chiave) {
  return caches.open(VERSIONE).then(cache => new Promise(resolve => {
    let fatto = false;
    const daCache = () => cache.match(chiave || req).then(r => r || cache.match("index.html")).then(r => { if (!fatto) { fatto = true; resolve(r || Response.error()); } });
    const t = setTimeout(daCache, 5000);
    fetch(req).then(r => {
      clearTimeout(t);
      if (r.ok) cache.put(chiave || req, r.clone());
      if (!fatto) { fatto = true; resolve(r); }
    }).catch(() => { clearTimeout(t); daCache(); });
  }));
}
// prima la copia salvata (veloce), intanto aggiorna in sottofondo
function primaCache(req) {
  return caches.open(VERSIONE).then(cache => cache.match(req).then(salvata => {
    const rete = fetch(req).then(r => { if (r.ok || r.type === "opaque") cache.put(req, r.clone()); return r; }).catch(() => salvata);
    return salvata || rete;
  }));
}

self.addEventListener("fetch", e => {
  const req = e.request, url = new URL(req.url);
  if (req.method !== "GET") return;
  const stesso = url.origin === self.location.origin;
  if (stesso && /\/(admin\.html|apps-script\/)/.test(url.pathname)) return; // il pannello lavora sempre dal vivo
  if (stesso && req.mode === "navigate") return e.respondWith(primaRete(req, "index.html"));
  if (stesso && url.pathname.endsWith("/content.json")) return e.respondWith(primaRete(req, "content.json"));
  if (stesso || /^(fonts\.googleapis\.com|fonts\.gstatic\.com)$/.test(url.hostname)) return e.respondWith(primaCache(req));
});
