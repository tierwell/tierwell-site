// Tierwell EXP service worker — deliberately minimal. It only caches the app
// shell (this page) so it can open even on a flaky connection, and it is
// what lets a phone treat this as an installable app. It never intercepts
// API calls to Apps Script, Google Maps, fonts, or the React/Tailwind CDN
// scripts — those always go straight to the network untouched, so expense
// and purchase order data is never served stale from a cache.
const CACHE_NAME = 'tierwell-exp-shell-v1';
const SHELL_URL = './';

self.addEventListener('install', event => {
  event.waitUntil(
    caches.open(CACHE_NAME).then(cache => cache.add(SHELL_URL)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', event => {
  event.waitUntil(
    caches.keys().then(keys => Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k))))
  );
  self.clients.claim();
});

self.addEventListener('fetch', event => {
  const req = event.request;
  // Only handle top-level page loads of this app's own shell. Everything
  // else (API calls, Maps, fonts, CDN scripts, receipt uploads) is left
  // completely alone and passes straight to the network.
  if (req.mode !== 'navigate') return;
  event.respondWith(
    fetch(req)
      .then(response => {
        caches.open(CACHE_NAME).then(cache => cache.put(SHELL_URL, response.clone())).catch(() => {});
        return response;
      })
      .catch(() => caches.match(SHELL_URL))
  );
});
