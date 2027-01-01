/* NewtOffice AI Service Worker (v27b) */
const CACHE_NAME = 'newtoffice-v27b';
const APP_SHELL = [
  './',
  './index.html',
  './draft.html',
  './slides.html',
  './style.css?v=20270101v27',
  './mobile.css?v=20270101v27',
  './draft-planner.css?v=20270101v27',
  './pdf-studio.css?v=20270101v27',
  './html-slides.css?v=20270101v27b',
  './xlsx-style.js?v=20270101v27',
  './docx-style.js?v=20270101v27',
  './app.js?v=20270101v27',
  './draft-planner.js?v=20270101v27',
  './pdf-studio.js?v=20270101v27',
  './html-slides-catalog.js?v=20270101v27',
  './html-slides-renderer.js?v=20270101v27',
  './html-slides.js?v=20270101v27b',
  './office-ai.js?v=20270101v27',
  './manifest.json',
  './icon.svg',
  './icon-192.png',
  './icon-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(APP_SHELL)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k.startsWith('newtoffice-') && k !== CACHE_NAME)
          .map((k) => caches.delete(k))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  let url;
  try {
    url = new URL(req.url);
  } catch {
    return;
  }

  // Never cache API calls (auth, AI commands, cloud sync)
  if (url.pathname.includes('/api/')) {
    return;
  }

  // CDN libraries (HyperFormula, SheetJS, Mammoth, JSZip, PptxGenJS): cache-first with background refresh
  if (url.hostname === 'cdn.jsdelivr.net') {
    event.respondWith(
      caches.open(CACHE_NAME).then((cache) =>
        cache.match(req).then((cached) => {
          const networkFetch = fetch(req)
            .then((res) => {
              if (res && res.ok) {
                cache.put(req, res.clone());
              }
              return res;
            })
            .catch(() => cached);
          return cached || networkFetch;
        })
      )
    );
    return;
  }

  // Same-origin app shell: network-first (no-store for HTML navigation so PWAs never stick on old shells)
  if (url.origin === self.location.origin) {
    const isNav = req.mode === 'navigate' || url.pathname.endsWith('/office/') || url.pathname.endsWith('.html');
    const fetchPromise = isNav ? fetch(req, { cache: 'no-store' }) : fetch(req);
    event.respondWith(
      fetchPromise
        .then((res) => {
          if (res && res.ok) {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((cache) => cache.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(() => caches.match(req).then((cached) => cached || caches.match('./index.html')))
    );
  }
});
