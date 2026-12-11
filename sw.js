const CACHE_NAME = 'coordcheck-v1';
const FILES_TO_CACHE = [
  './CoordCheck.html',
  './manifest.json',
  './icon.png'
];

// Cache files when the app is first opened
self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(FILES_TO_CACHE))
  );
  self.skipWaiting();
});

// Clean up old caches when you update CACHE_NAME
self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

// Serve cached files if offline or if Wi-Fi takes longer than 3 seconds
self.addEventListener('fetch', (event) => {
  const timeoutPromise = new Promise((_, reject) =>
    setTimeout(() => reject(new Error('Network timeout')), 3000)
  );

  event.respondWith(
    Promise.race([fetch(event.request), timeoutPromise])
      .then((response) => {
        const copy = response.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(event.request, copy));
        return response;
      })
      .catch(() => caches.match(event.request))
  );
});
