// Service worker minimal agar aplikasi bisa diinstal. Data selalu diambil dari jaringan.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', e => e.waitUntil(self.clients.claim()));
self.addEventListener('fetch', e => {
  if (e.request.mode !== 'navigate') return;
  e.respondWith(fetch(e.request).catch(() => new Response('<meta charset="utf-8"><p>Tidak ada internet. Sambungkan lalu buka ulang.</p>', { headers: { 'Content-Type': 'text/html' } })));
});