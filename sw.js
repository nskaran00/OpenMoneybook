/*
 * OpenMoneybook Service Worker (v1.37)
 * -------------------------------------------------------------------------
 * Enables offline app-shell startup on Android/iOS and zero-touch automatic
 * updates whenever a new commit is pushed to GitHub `main`.
 * GitHub Actions automatically stamps BUILD_STAMP with the commit SHA.
 */
const APP_VERSION = '1.37';
const BUILD_STAMP = '__BUILD_SHA__';
const CACHE_NAME = 'openmoneybook-shell-' + APP_VERSION + '-' + BUILD_STAMP;

const CORE_ASSETS = [
  './',
  './index.html',
  './manifest.json',
  './pwa-config.js',
  './sheets-api.js',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/icon-maskable-512.png'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS)).catch(() => {})
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k.startsWith('openmoneybook-shell-') && k !== CACHE_NAME)
          .map((k) => caches.delete(k))
      )
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('message', (event) => {
  if (event.data && event.data.type === 'SKIP_WAITING') {
    self.skipWaiting();
  }
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  let url;
  try { url = new URL(req.url); } catch (e) { return; }

  // Never intercept Google OAuth, Sheets API, Drive API, or Apps Script traffic
  if (
    url.hostname.endsWith('googleapis.com') ||
    url.hostname.endsWith('google.com') ||
    url.hostname.endsWith('gstatic.com') ||
    url.hostname.endsWith('googleusercontent.com')
  ) {
    return;
  }

  // Same-origin app shell: Network-First so online users always receive fresh code,
  // with instant offline cache fallback when disconnected.
  if (url.origin === self.location.origin) {
    event.respondWith(
      fetch(req)
        .then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(() => caches.match(req).then((hit) => hit || caches.match('./index.html')))
    );
    return;
  }

  // Third-party SRI-pinned CDN assets (Chart.js, FontAwesome, jsPDF, SheetJS):
  // Cache-First with background refresh so installed mobile apps launch offline cleanly.
  event.respondWith(
    caches.match(req).then((cached) => {
      const netFetch = fetch(req)
        .then((res) => {
          if (res && (res.status === 200 || res.type === 'opaque')) {
            const copy = res.clone();
            caches.open(CACHE_NAME).then((c) => c.put(req, copy)).catch(() => {});
          }
          return res;
        })
        .catch(() => cached);
      return cached || netFetch;
    })
  );
});
