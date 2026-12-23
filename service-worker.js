/* service-worker.js — cache offline cho TNhan Gỡ Khóa Sửa Office.
   Mọi đường dẫn đều tương đối (./) để chạy đúng trên GitHub Pages ở subpath. */

const CACHE = 'tnhan-office-v20';

const ASSETS = [
  './',
  './index.html',
  './css/style.css',
  './js/theme-init.js',
  './js/cfb-reader.js',
  './js/office-crypto.js',
  './js/decrypt-worker.js',
  './js/recovery-worker.js',
  './js/office-inspect.js',
  './js/office-optimize.js',
  './js/office-unlock.js',
  './js/office-repair.js',
  './js/office-sanitize.js',
  './js/office-diff.js',
  './js/office-merge.js',
  './js/office-batch.js',
  './js/vn-encoding.js',
  './js/app.js',
  './vendor/jszip.min.js',
  './manifest.webmanifest',
  './icons/icon.svg'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE)
      .then((cache) => cache.addAll(ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((key) => key !== CACHE).map((key) => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const request = event.request;
  if (request.method !== 'GET' || !request.url.startsWith('http')) return;

  const url = new URL(request.url);
  if (url.origin !== self.location.origin) return;

  if (request.mode === 'navigate') {
    event.respondWith(
      fetch(request).catch(() => caches.match('./index.html'))
    );
    return;
  }

  event.respondWith(
    caches.match(request).then((cached) => {
      if (cached) return cached;
      return fetch(request).then((response) => {
        if (response && response.ok && response.type === 'basic') {
          const copy = response.clone();
          caches.open(CACHE).then((cache) => cache.put(request, copy));
        }
        return response;
      });
    })
  );
});
