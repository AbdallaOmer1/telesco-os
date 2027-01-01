const CACHE_NAME = 'telesco-os-v4';
const SHELL = ['./', './index.html', './manifest.json?v=4', './icon-192.png?v=4', './icon-512.png?v=4', './icon-maskable-512.png?v=4', './apple-touch-icon.png?v=4'];

self.addEventListener('install', (e) => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(SHELL).catch(() => {})));
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (e) => {
  const url = e.request.url;
  // Always network-first for live Google Sheets JSONP & HTML
  if (url.includes('docs.google.com') || e.request.mode === 'navigate') {
    e.respondWith(fetch(e.request).catch(() => caches.match(e.request)));
    return;
  }
  e.respondWith(caches.match(e.request).then((r) => r || fetch(e.request)));
});
