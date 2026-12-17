// Service worker: funciona sin internet y recibe archivos compartidos desde otras apps (Bluetooth, Quick Share…)
const V = 'inventario-v1';
const FILES = ['./', 'index.html', 'styles.css', 'app.js', 'manifest.webmanifest', 'icon.svg', 'icon-192.png', 'icon-512.png', 'vendor/xlsx.full.min.js', 'vendor/zxing.min.js'];
self.addEventListener('install', e => { e.waitUntil(caches.open(V).then(c => c.addAll(FILES)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== V && k !== 'recibidos').map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/recibir')) {
    e.respondWith((async () => {
      const data = await e.request.formData();
      const c = await caches.open('recibidos');
      let n = 0;
      for (const f of data.getAll('file')) {
        if (!(f instanceof File)) continue;
        await c.put(`./recibido-${Date.now()}-${n++}`, new Response(f, {headers: {'content-type': f.type || 'application/octet-stream', 'x-name': encodeURIComponent(f.name)}}));
      }
      return Response.redirect('./?recibido=1#datos', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET' || url.origin !== location.origin) return;
  // red primero para tener siempre la última versión; caché si no hay internet
  e.respondWith(fetch(e.request).then(r => { if (r.ok) { const cp = r.clone(); caches.open(V).then(c => c.put(e.request, cp)); } return r; })
    .catch(() => caches.match(e.request, {ignoreSearch: true}).then(r => r || caches.match('index.html'))));
});
