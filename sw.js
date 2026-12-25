// Keeps the app working offline. Change the version when you update the app.
const CACHE = 'csi-devakottai-v74';
const FILES = ['./', './index.html', './songs.json', './manifest.json', './icon.svg', './icon-192.png', './icon-512.png', './icon-maskable-512.png', './apple-touch-icon.png', './church.jpg'];
// Church photos and fonts have their own store, so they stay on the phone when the app is updated.
const MEDIA = 'csi-devakottai-media', MEDIA_MAX = 150;
// The Bible books a person opens are kept by the page itself (see BIBC in index.html), so they also stay when the app is updated.
const BIBLE = 'csi-bible-';
const SLOW = 4000; // on a very slow network, open the saved copy after 4 seconds

self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'no-cache' }))))); self.skipWaiting(); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CACHE && k !== MEDIA && !k.startsWith(BIBLE)).map(k => caches.delete(k))))); self.clients.claim(); });

// The app's own files: newest from the server; the saved copy if there is no internet or it is too slow.
async function own(e) {
  const cache = await caches.open(CACHE), nav = e.request.mode === 'navigate';
  const saved = () => cache.match(e.request, { ignoreSearch: true }).then(r => r || (nav ? cache.match('./index.html') : undefined));
  // "no-cache" asks the server for the newest copy (skips the browser's 10-minute cache)
  const net = fetch(new Request(e.request.url, { cache: 'no-cache', credentials: 'same-origin' })).then(async r => { if (r.ok) await cache.put(e.request, r.clone()); return r; });
  e.waitUntil(net.catch(() => {}));
  const slow = new Promise(res => setTimeout(() => res(null), SLOW));
  try {
    const r = await Promise.race([net, slow]);
    if (r && (r.ok || r.status === 404)) return r;
    return (await saved()) || r || (await net);
  } catch (err) { return (await saved()) || Response.error(); }
}

// Photos and fonts: show the saved copy at once and refresh it in the background.
async function media(e) {
  const cache = await caches.open(MEDIA), have = await cache.match(e.request);
  const net = fetch(e.request).then(async r => {
    if (r.ok || r.type === 'opaque') {
      await cache.put(e.request, r.clone());
      const ks = await cache.keys();
      if (ks.length > MEDIA_MAX) await Promise.all(ks.slice(0, ks.length - MEDIA_MAX).map(k => cache.delete(k)));
    }
    return r;
  });
  if (have) { e.waitUntil(net.catch(() => {})); return have; }
  return net;
}

self.addEventListener('fetch', e => {
  if (e.request.method !== 'GET') return;
  const u = new URL(e.request.url);
  if (u.origin === location.origin && u.pathname.includes('/bible/')) return;
  if (u.origin === location.origin) e.respondWith(own(e));
  else if (e.request.destination === 'image' || /^fonts\.(googleapis|gstatic)\.com$/.test(u.hostname)) e.respondWith(media(e));
  // Everything else (the church sheet, with the admin password and prayer requests) goes straight to the internet and is never stored here.
});

// Phone notifications sent by church admins (Firebase Cloud Messaging).
self.addEventListener('push', e => {
  let p = {};
  try { p = e.data ? e.data.json() : {}; } catch (err) { p = { notification: { body: e.data && e.data.text() } }; }
  const n = p.notification || {}, d = p.data || {};
  const title = n.title || d.title || 'CSI Church, Devakottai';
  e.waitUntil(self.registration.showNotification(title, {
    body: n.body || d.body || '', icon: 'icon-192.png', badge: 'icon-192.png',
    data: { link: d.link || './' }, tag: d.tag || undefined
  }));
});
self.addEventListener('notificationclick', e => {
  e.notification.close();
  const url = new URL(e.notification.data && e.notification.data.link || './', self.registration.scope).href;
  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(cs => {
    for (const c of cs) if (c.url.startsWith(self.registration.scope)) { c.navigate(url); return c.focus(); }
    return self.clients.openWindow(url);
  }));
});
