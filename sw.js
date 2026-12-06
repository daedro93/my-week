/*
 * sw.js: keeps the app's own files on the phone so it opens offline.
 * It never stores anything from Microsoft or OneDrive: your plan copy lives in the app's own storage.
 * The page itself always loads fresh when you are online (so updates show up right away);
 * the saved copy is only used when there is no internet.
 * When you change any file, bump CACHE (and the ?v= numbers in index.html) so phones get the new version.
 */
var CACHE = 'my-week-v22';
var FILES = ['./', './styles.css?v=22', './config.js?v=22', './i18n.js?v=22', './plan.js?v=22', './app.js?v=22',
  './guide.html', './manifest.webmanifest', './icon-192.png', './icon-512.png'];

self.addEventListener('install', function (e) {
  // cache: 'reload' skips the browser's own short-term cache, so an old copy is never saved.
  e.waitUntil(caches.open(CACHE).then(function (c) {
    return c.addAll(FILES.map(function (f) { return new Request(f, { cache: 'reload' }); }));
  }));
  self.skipWaiting();
});
self.addEventListener('activate', function (e) {
  e.waitUntil(caches.keys().then(function (keys) {
    return Promise.all(keys.filter(function (k) { return k !== CACHE; }).map(function (k) { return caches.delete(k); }));
  }));
  self.clients.claim();
});
self.addEventListener('fetch', function (e) {
  var req = e.request, url = new URL(req.url);
  if (req.method !== 'GET' || url.origin !== self.location.origin) return; // Microsoft/OneDrive: straight to the network
  // Coming back from Microsoft sign-in (?code=...): always load the real page.
  if (url.search.indexOf('code=') >= 0 || url.search.indexOf('error=') >= 0) return;

  // The page (and the guide): network first, saved copy only when offline.
  if (req.mode === 'navigate') {
    var key = /guide\.html$/.test(url.pathname) ? './guide.html' : './';
    e.respondWith(
      fetch(req, { cache: 'no-cache' }).then(function (res) {
        if (res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(key, copy); }); }
        return res;
      }).catch(function () { return caches.match(key); })
    );
    return;
  }
  // Scripts, styles, icons: they carry ?v= numbers, so the saved copy is always the right one.
  e.respondWith(
    caches.match(req).then(function (hit) {
      return hit || fetch(req).then(function (res) {
        if (res.ok) { var copy = res.clone(); caches.open(CACHE).then(function (c) { c.put(req, copy); }); }
        return res;
      });
    })
  );
});
