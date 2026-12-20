// Keeps the app's own files on the device so it opens without internet.
// Always tries the network first, so a new version is picked up when online.
// Notes and works are not handled here; the app keeps them in IndexedDB.
// Also shows phone notifications sent by the notification relay (worker/relay.js).
const CACHE = 'hh-notes-works-v11';
const FILES = ['./', 'index.html', 'app.js', 'config.js', 'manifest.webmanifest',
  'icons/icon-192.png', 'icons/icon-512.png', 'icons/icon-maskable-512.png', 'icons/apple-touch-icon.png'];

self.addEventListener('install', event => {
  // 'reload' skips the browser's own short-term copy, so the saved files are all from the same version.
  event.waitUntil(caches.open(CACHE).then(cache => cache.addAll(FILES.map(file => new Request(file, {cache: 'reload'})))).then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(caches.keys()
    .then(keys => Promise.all(keys.filter(key => key !== CACHE).map(key => caches.delete(key))))
    .then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const request = event.request;
  const url = new URL(request.url);
  if (request.method !== 'GET' || url.origin !== location.origin) return;
  const scope = new URL(self.registration.scope);
  const path = url.pathname.startsWith(scope.pathname) ? url.pathname.slice(scope.pathname.length) : null;
  const isPage = request.mode === 'navigate';
  if (!isPage && (path === null || !FILES.includes(path))) return;
  const key = isPage ? './' : path;
  event.respondWith((async () => {
    const cache = await caches.open(CACHE);
    try {
      // 'no-cache' asks GitHub whether the file changed, instead of using a copy up to 10 minutes old.
      // A page that redirects (for example the address without the last /) is handed back for the
      // browser to follow itself; a page this worker followed would be refused.
      const response = await fetch(url.href, {cache: 'no-cache', credentials: 'same-origin', redirect: isPage ? 'manual' : 'follow'});
      if (response.ok) await cache.put(key, response.clone());
      return response;
    } catch {
      return (await cache.match(key)) || Response.error();
    }
  })());
});

// A notification from the relay: show it, and tell an open app to fetch the change.
self.addEventListener('push', event => {
  let message = {};
  try { message = event.data ? event.data.json() : {}; } catch {}
  event.waitUntil((async () => {
    await self.registration.showNotification(message.title || 'HH Notes & Works', {
      body: message.body || 'Something new was added.', tag: message.tag || undefined, renotify: Boolean(message.tag),
      icon: new URL('icons/icon-192.png', self.registration.scope).href, data: {view: message.view || ''}});
    for (const client of await self.clients.matchAll({type: 'window', includeUncontrolled: true})) client.postMessage({type: 'push'});
  })());
});

// Tapping it opens the app on the tab it is about.
self.addEventListener('notificationclick', event => {
  event.notification.close();
  const view = event.notification.data?.view || '';
  event.waitUntil((async () => {
    const windows = await self.clients.matchAll({type: 'window', includeUncontrolled: true});
    const open = windows.find(client => client.url.startsWith(self.registration.scope));
    if (open) {
      open.postMessage({type: 'open', view});
      return open.focus();
    }
    return self.clients.openWindow(new URL(view ? './?view=' + view : './', self.registration.scope).href);
  })());
});
