const CACHE_NAME = 'ti-norms-pwa-v1';
const ASSETS = [
  './',
  './index.html',
  './style.css',
  './data.js',
  './app.js',
  './xlsx.full.min.js',
  './manifest.json',
  './assets/logo.png',
  './assets/mat_1.jpg',
  './assets/mat_2.jpg',
  './assets/mat_3_1.jpg',
  './assets/mat_3_2.jpg',
  './assets/mat_3_3.jpg',
  './assets/mat_3_4.jpg',
  './assets/mat_3_5.jpg',
  './assets/mat_4.jpg',
  './assets/mat_5.jpg',
  './assets/mat_6.jpg',
  './assets/mat_7.jpg',
  './assets/mat_8.jpg',
  './assets/mat_9.jpg',
  './assets/mat_10.jpg',
  './assets/mat_11.jpg',
  './assets/mat_12_1.jpg',
  './assets/mat_12_2.jpg'
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((cache) => cache.addAll(ASSETS)).catch(() => {}));
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(
    caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k))))
  );
  self.clients.claim();
});

self.addEventListener('fetch', (e) => {
  e.respondWith(
    caches.match(e.request).then((cached) => cached || fetch(e.request))
  );
});
