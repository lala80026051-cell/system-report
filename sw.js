'use strict';
const CACHE = "system-report-1.0.0-1797089189415";
const FILES = ["./","app.js","bridge.js","core-worker.js","icon-180.png","icon-192.png","icon-512.png","icon.svg","index.html","manifest.webmanifest","ocr/core/tesseract-core-lstm.wasm.js","ocr/core/tesseract-core-simd-lstm.wasm.js","ocr/lang/eng.traineddata.gz","ocr/tesseract.min.js","ocr/worker.min.js","styles.css"];
self.addEventListener('install', (e) => { e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  e.respondWith(caches.match(e.request, { ignoreSearch: true }).then((hit) => hit || fetch(e.request)));
});
