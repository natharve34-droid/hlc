/* Service worker: lets the app open with no signal (data comes from the device).
 * Network-first for the app's own files, so updates pushed to GitHub show up on
 * the next load; the cached copy is used only when offline.
 * Never touches Microsoft sign-in or Graph traffic. */
const CACHE = 'rbe-loopcheck-v1';
const SHELL = [
  './', './index.html', './css/app.css', './manifest.webmanifest', './icons/icon.svg', './icons/icon-192.png',
  './vendor/msal-browser.min.js', './vendor/exceljs.min.js', './vendor/xlsx.full.min.js', './vendor/jszip.min.js',
  './js/config.js', './js/util.js', './js/model.js', './js/store.js', './js/auth.js', './js/graph.js',
  './js/workbook.js', './js/ioimport.js', './js/docx.js', './js/sync.js', './js/ui.js', './js/app.js'
];
self.addEventListener('install', e => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return;   // Graph, login, downloads: untouched
  e.respondWith(
    fetch(e.request).then(res => {
      if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(e.request, copy)); }
      return res;
    }).catch(() => caches.match(e.request, { ignoreSearch: true }).then(r => r || caches.match('./index.html')))
  );
});
