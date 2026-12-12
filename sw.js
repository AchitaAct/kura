// Kura v3.1.0 Optimized Service Worker
const CACHE_NAME = 'kura-v3.1.0-opt2-cache';
const CDN_CACHE = 'kura-cdn-v1';
const CORE_ASSETS = ['./', './index.html', './manifest.json', './icon-192.png', './icon-512.png', './favicon.png', './apple-touch-icon.png'];
const CDN_HOSTS = ['cdn.tailwindcss.com', 'unpkg.com', 'fonts.googleapis.com', 'fonts.gstatic.com', 'cdn.jsdelivr.net'];

function isCdnAsset(url) {
  if (CDN_HOSTS.some((h) => url.hostname === h || url.hostname.endsWith('.' + h))) return true;
  if (url.hostname === 'www.gstatic.com' && url.pathname.startsWith('/firebasejs/')) return true;
  return false;
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(CORE_ASSETS)).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME && k !== CDN_CACHE).map((k) => caches.delete(k)))
    ).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);

  // Never cache live API / Auth / Firestore traffic
  if (
    url.hostname.includes('script.google.com') ||
    url.hostname.includes('firestore.googleapis.com') ||
    url.hostname.includes('identitytoolkit.googleapis.com') ||
    url.hostname.includes('securetoken.googleapis.com') ||
    url.hostname.includes('firebaseio.com')
  ) {
    return;
  }

  // Stale-While-Revalidate for static CDN libraries & fonts (instant repeat loads)
  if (isCdnAsset(url)) {
    event.respondWith(
      caches.open(CDN_CACHE).then((cache) =>
        cache.match(req).then((cached) => {
          const netFetch = fetch(req).then((res) => {
            if (res && (res.ok || res.type === 'opaque')) cache.put(req, res.clone());
            return res;
          }).catch(() => cached);
          return cached || netFetch;
        })
      )
    );
    return;
  }

  // Network-First with 2.5s timeout fallback for HTML navigation
  if (req.mode === 'navigate') {
    event.respondWith(
      new Promise((resolve) => {
        let settled = false;
        const timer = setTimeout(() => {
          caches.match('./index.html').then((cached) => {
            if (!settled && cached) { settled = true; resolve(cached); }
          });
        }, 2500);
        fetch(req).then((res) => {
          clearTimeout(timer);
          if (res && res.ok) {
            const clone = res.clone();
            caches.open(CACHE_NAME).then((c) => c.put('./index.html', clone));
          }
          if (!settled) { settled = true; resolve(res); }
        }).catch(() => {
          clearTimeout(timer);
          if (!settled) {
            settled = true;
            caches.match('./index.html').then((cached) => resolve(cached || Response.error()));
          }
        });
      })
    );
    return;
  }

  // Cache-First for local static assets (icons, manifest)
  event.respondWith(
    caches.match(req).then((cached) => cached || fetch(req))
  );
});
