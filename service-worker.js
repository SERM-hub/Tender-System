const CACHE_NAME = 'tender-pipeline-v1';
const APP_SHELL = ['./', './index.html', './manifest.json', './icon.svg'];

self.addEventListener('install', (event) => {
    event.waitUntil(
        caches.open(CACHE_NAME)
            .then((cache) => cache.addAll(APP_SHELL))
            .catch(() => { /* fine if a shell file 404s in dev */ })
    );
    self.skipWaiting();
});

self.addEventListener('activate', (event) => {
    event.waitUntil(
        caches.keys().then((keys) =>
            Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
        )
    );
    self.clients.claim();
});

// Only intercept same-origin GET requests for the app shell itself.
// Everything else — Microsoft sign-in redirects, Microsoft Graph calls,
// the XLSX/MSAL CDN scripts — passes straight through to the network
// untouched. Caching or intercepting those would break sign-in and
// would also mean this offline cache can never show live OneDrive data;
// this app needs a live connection to load or save tenders regardless.
self.addEventListener('fetch', (event) => {
    const url = new URL(event.request.url);
    if (event.request.method !== 'GET' || url.origin !== self.location.origin) return;
    event.respondWith(
        caches.match(event.request).then((cached) => cached || fetch(event.request))
    );
});
