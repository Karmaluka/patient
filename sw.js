const CACHE_NAME = 'patient-registry-v8';
const APP_SHELL = [
  './',
  './index.html',
  './styles.css?v=8',
  './manifest.json',
  './icon.svg',
  './js/utils.js?v=8',
  './js/crypto.js?v=8',
  './js/excel.js?v=8',
  './js/sync.js?v=8',
  './js/app.js?v=8',
  'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => {
      return Promise.allSettled(APP_SHELL.map((url) => cache.add(url)));
    }).then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) => {
      return Promise.all(
        keys
          .filter((key) => key !== CACHE_NAME)
          .map((key) => caches.delete(key))
      );
    }).then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  let url;
  try {
    url = new URL(req.url);
  } catch (err) {
    return;
  }

  // Ніколи не кешувати запити до GitHub API / Gist (приватні зашифровані дані)
  if (
    url.hostname === 'api.github.com' ||
    url.hostname === 'gist.githubusercontent.com' ||
    url.hostname.endsWith('.githubusercontent.com')
  ) {
    event.respondWith(fetch(req));
    return;
  }

  // Для локальних файлів сайту: Network-first (завжди свіжа версія з GitHub Pages)
  if (url.origin === self.location.origin) {
    event.respondWith(
      fetch(req).then((res) => {
        if (res && res.status === 200) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
        }
        return res;
      }).catch(() => {
        return caches.match(req).then((cached) => {
          return cached || caches.match('./index.html');
        });
      })
    );
    return;
  }

  // Для сторонніх CDN (SheetJS, шрифти): Cache-first
  event.respondWith(
    caches.match(req).then((cached) => {
      if (cached) return cached;
      return fetch(req).then((res) => {
        if (res && (res.status === 200 || res.type === 'opaque')) {
          const copy = res.clone();
          caches.open(CACHE_NAME).then((cache) => cache.put(req, copy));
        }
        return res;
      });
    })
  );
});
