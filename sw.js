/* Opens the app with no signal. The newest version wins whenever the network answers within 3 seconds.
   Calendar data is never cached here: index.html keeps its own copy of the last sync. */
const CACHE = 'outlook-v1', PAGE = new URL('./', self.location).href;

self.addEventListener('install', e => { self.skipWaiting(); e.waitUntil(caches.open(CACHE).then(c => c.add(PAGE))); });
self.addEventListener('activate', e => e.waitUntil(
  caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('outlook-') && k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())
));

self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET') return;
  if (r.mode === 'navigate' && (u.origin + u.pathname === PAGE || u.origin + u.pathname === PAGE + 'index.html')) {
    const live = fetch(r).then(res => { if (res.ok) { const copy = res.clone(); caches.open(CACHE).then(c => c.put(PAGE, copy)); } return res; });
    e.waitUntil(live.catch(() => {}));
    const wait = new Promise(ok => setTimeout(ok, 3000)).then(() => caches.match(PAGE)).then(c => c || live);
    e.respondWith(Promise.race([live, wait]).catch(() => caches.match(PAGE).then(c => c || Response.error())));
  } else if (/^fonts\.(googleapis|gstatic)\.com$/.test(u.hostname)) {
    e.respondWith(caches.match(r).then(c => c || fetch(r).then(res => { if (res.ok || res.type === 'opaque') { const copy = res.clone(); caches.open(CACHE).then(x => x.put(r, copy)); } return res; })));
  }
});
