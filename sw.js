// Service worker: funciona sin conexión y recibe PDF compartidos desde otras apps (WhatsApp, Drive, correo).
const VERSION = 'v1';
const CACHE = 'biblioteca-' + VERSION;
const APP = ['./', 'index.html', 'app.css', 'app.js', 'manifest.webmanifest', 'icono.svg', 'icono-192.png', 'icono-512.png'];
const CDN = [
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
  'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
];

self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then(async (c) => {
    await c.addAll(APP);
    await Promise.all(CDN.map((u) => c.add(new Request(u, { mode: 'cors' })).catch(() => {})));
  }));
  self.skipWaiting();
});

self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then((ks) => Promise.all(ks.filter((k) => k.startsWith('biblioteca-') && k !== CACHE).map((k) => caches.delete(k)))));
  self.clients.claim();
});

// ---- PDF compartidos: se guardan en IndexedDB y la app los sube a "00 Nuevos"
function idb() {
  return new Promise((ok, mal) => {
    const r = indexedDB.open('biblioteca', 1);
    r.onupgradeneeded = () => { for (const s of ['pdfs', 'kv', 'entrantes']) if (!r.result.objectStoreNames.contains(s)) r.result.createObjectStore(s); };
    r.onsuccess = () => ok(r.result); r.onerror = () => mal(r.error);
  });
}
async function guardarEntrantes(files) {
  const db = await idb();
  await new Promise((ok, mal) => {
    const tx = db.transaction('entrantes', 'readwrite');
    for (const f of files) tx.objectStore('entrantes').put({ nombre: f.name, blob: f, fecha: Date.now() }, Date.now() + '-' + Math.random().toString(36).slice(2) + '-' + f.name);
    tx.oncomplete = ok; tx.onerror = () => mal(tx.error);
  });
}

self.addEventListener('fetch', (e) => {
  const url = new URL(e.request.url);
  if (e.request.method === 'POST' && url.pathname.endsWith('/compartir')) {
    e.respondWith((async () => {
      try {
        const fd = await e.request.formData();
        const files = fd.getAll('archivos').filter((f) => f && f.size !== undefined);
        if (files.length) await guardarEntrantes(files);
      } catch (err) { /* se ignora: la app mostrará que no llegó nada */ }
      return Response.redirect('./?compartido=1', 303);
    })());
    return;
  }
  if (e.request.method !== 'GET') return;
  const propio = url.origin === location.origin;
  const cdn = CDN.includes(url.href);
  if (!propio && !cdn) return; // Graph, OneDrive y Microsoft: siempre a la red
  if (propio && url.pathname.match(/\/(api|pdf)\b/)) return; // modo local (gestor de PC)
  // la app: primero la red (para recibir mejoras), si no hay conexión, la copia guardada
  e.respondWith((async () => {
    const c = await caches.open(CACHE);
    if (cdn) {
      const hit = await c.match(e.request);
      if (hit) return hit;
    }
    try {
      const r = await fetch(e.request);
      if (r.ok) c.put(e.request, r.clone());
      return r;
    } catch (err) {
      return (await c.match(e.request, { ignoreSearch: true })) || (await c.match('index.html')) || Response.error();
    }
  })());
});
