import {assets as staticFiles, immutable, prerendered} from '$app/manifest';
import {version} from '$app/env';

const cacheName = 'sylar-account-' + version;
const assets = new Set([...immutable, ...staticFiles, ...prerendered]
  .map(({path}) => new URL(path, self.location.origin).pathname));
assets.add('/');

self.addEventListener('install', event => {
  event.waitUntil(caches.open(cacheName).then(cache => cache.addAll([...assets])).then(() => self.skipWaiting()));
});

self.addEventListener('activate', event => {
  event.waitUntil(caches.keys().then(keys => Promise.all(keys
    .filter(key => key.startsWith('sylar-account-') && key !== cacheName)
    .map(key => caches.delete(key)))).then(() => self.clients.claim()));
});

self.addEventListener('fetch', event => {
  const {request} = event;
  const url = new URL(request.url);
  if (request.method !== 'GET' || url.origin !== self.location.origin || url.pathname.startsWith('/api/')) return;
  if (request.mode === 'navigate' && url.pathname === '/') {
    const isCallback = url.searchParams.has('signin');
    if (isCallback) return;
    event.respondWith(caches.open(cacheName).then(async cache => (await cache.match('/')) ?? fetch(request)));
    return;
  }
  if (!assets.has(url.pathname)) return;
  event.respondWith(caches.open(cacheName).then(async cache => (await cache.match(url.pathname)) ?? fetch(request)));
});
