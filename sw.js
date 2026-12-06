/*
 * sw.js: keeps the app's own files on the phone so it opens offline.
 * It never stores anything from Microsoft or OneDrive: your plan copy lives in the app's own storage.
 * When you change any file, bump CACHE (and the ?v= numbers in index.html) so phones get the new version.
 */
var CACHE = 'my-week-v7';
var FILES = ['./', './index.html', './styles.css?v=7', './config.js?v=7', './i18n.js?v=7', './plan.js?v=7', './app.js?v=7',
  './guide.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(FILES); }));
  self.skipWaiting();
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }));
  self.clients.claim();
});
self.addEventListener('fetch', function (e) {
  var url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== self.location.origin) return; // Microsoft/OneDrive: straight to the network
  // Coming back from Microsoft sign-in (?code=...): always load the real page.
  if (url.search.indexOf('code=') >= 0 || url.search.indexOf('error=') >= 0) return;
  e.respondWith(
    caches.match(e.request).then(function (hit) {
      return hit || fetch(e.request).then(function (res) {
        if (res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(e.request, copy); }); }
        return res;
      }).catch(function () { return caches.match('./index.html'); });
    })
  );
});
