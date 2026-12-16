const CACHE = 'conferencia-v4';
const ARQS = ['./', 'index.html', 'app.css', 'app.js', 'calculator.js', 'vencimento.js', 'template.js', 'jszip.min.js', 'manifest.json', 'icon-192.png', 'icon-512.png'];
self.addEventListener('install', e => e.waitUntil(caches.open(CACHE).then(c => c.addAll(ARQS))));
// rede primeiro (pega atualizações); sem internet usa o cache
self.addEventListener('fetch', e => e.respondWith(
  fetch(e.request).then(r => {
    if (r.ok) { const copia = r.clone(); caches.open(CACHE).then(c => c.put(e.request, copia)); }
    return r;
  }).catch(() => caches.match(e.request))
));
