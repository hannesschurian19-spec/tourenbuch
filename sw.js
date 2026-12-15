// Service Worker: App offline verfügbar machen
const VERSION = 'tb-v19';
const SHELL = ['./', 'index.html', 'style.css', 'scales.js', 'seed.js', 'app.js', 'lawinenregionen.js', 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png',
  ...['stufe-1', 'stufe-2', 'stufe-3', 'stufe-4-5', 'new_snow', 'wind_slab', 'persistent_weak_layers', 'wet_snow', 'gliding_snow', 'cornices', 'no_distinct_avalanche_problem'].map(n => `symbole/${n}.svg`)];
const XLSX_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';

self.addEventListener('install', e => {
  e.waitUntil(caches.open(VERSION).then(c => Promise.all([
    c.addAll(SHELL.map(u => new Request(u, { cache: 'no-cache' }))),
    fetch(XLSX_CDN, { mode: 'no-cors' }).then(r => c.put(XLSX_CDN, r)),
  ])));
  self.skipWaiting();
});

self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))));
  self.clients.claim();
});

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const url = new URL(e.request.url);
  if (url.href === XLSX_CDN) {
    e.respondWith(caches.match(XLSX_CDN).then(r => r || fetch(e.request)));
    return;
  }
  if (url.origin !== location.origin) return;
  // Netzwerk zuerst (für Updates), bei schwachem Netz nach 3 s den Cache nehmen
  const net = fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(e.request, copy)); }
    return res;
  });
  const fromCache = () => caches.match(e.request, { ignoreSearch: true })
    .then(r => r || (e.request.mode === 'navigate' ? caches.match('./') : undefined));
  e.respondWith(new Promise(resolve => {
    let done = false;
    const finish = r => { if (!done && r) { done = true; resolve(r); } };
    const timer = setTimeout(() => fromCache().then(finish), 3000);
    net.then(r => { clearTimeout(timer); finish(r); })
      .catch(() => { clearTimeout(timer); fromCache().then(r => r ? finish(r) : finish(Response.error())); });
  }));
});
