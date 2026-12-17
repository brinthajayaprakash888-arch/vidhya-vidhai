// Keeps the page itself available on a weak connection. Data requests are never cached.
const SHELL = ['/', '/style.css', '/app.js'];
self.addEventListener('install', e => e.waitUntil(caches.open('shell').then(c => c.addAll(SHELL))));
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method !== 'GET' || url.origin !== location.origin || !SHELL.includes(url.pathname)) return;
  e.respondWith(fetch(e.request).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open('shell').then(c => c.put(e.request, copy)); }
    return res;
  }).catch(() => caches.match(e.request)));
});
