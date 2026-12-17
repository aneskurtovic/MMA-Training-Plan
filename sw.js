const prefix = 'sylar-mma-';
const cacheName = prefix + 'v3';
const root = self.registration.scope;
const shell = [
  'index.html', 'camp.html', 'planner/app.js', 'planner/model.js', 'planner/style.css',
  'planner/strings.js', 'planner/catalog.js', 'planner/illustrations.js', 'planner/timer.js',
  'planner/serialization.js', 'planner/reconcile.js',
  'PLAN-EXCHANGE.md', 'overview.md', 'bos/overview.md',
].map(path => new URL(path, root).href);

self.addEventListener('install', event => {
  event.waitUntil(caches.open(cacheName).then(cache => cache.addAll(shell)).then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys
    .filter(key => key.startsWith(prefix) && key !== cacheName)
    .map(key => caches.delete(key)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const request = event.request;
  const url = new URL(request.url);
  if (request.method !== 'GET' || !url.href.startsWith(root)) return;
  const asset = new URL(url.pathname, url.origin).href;
  // The precached files are a versioned set, so modules and their HTML remain compatible offline.
  if (shell.includes(asset) || (asset === root && request.mode === 'navigate')) {
    const key = asset === root ? shell[0] : asset;
    event.respondWith(caches.open(cacheName).then(async cache => await cache.match(key) ?? fetch(request)));
  }
});
