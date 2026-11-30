const CACHE_NAME = 'mamma-mia-scena-v3';
const SHELL_ASSETS = [
  './',
  './index.html',
  './manifest.webmanifest',
  './icons/icon-192.png',
  './icons/icon-512.png',
  './icons/apple-touch-icon.png'
];
const PAGE_ASSETS = ["./pages/p01.webp", "./pages/p02.webp", "./pages/p03.webp", "./pages/p04.webp", "./pages/p05.webp", "./pages/p06.webp", "./pages/p07.webp", "./pages/p08.webp", "./pages/p09.webp", "./pages/p10.webp", "./pages/p11.webp", "./pages/p12.webp", "./pages/p13.webp", "./pages/p14.webp", "./pages/p15.webp", "./pages/p16.webp", "./pages/p17.webp", "./pages/p18.webp", "./pages/p19.webp", "./pages/p20.webp", "./pages/p21.webp", "./pages/p22.webp", "./pages/p23.webp", "./pages/p24.webp", "./pages/p25.webp", "./pages/p26.webp", "./pages/p27.webp", "./pages/p28.webp", "./pages/p29.webp", "./pages/p30.webp", "./pages/p31.webp", "./pages/p32.webp", "./pages/p33.webp", "./pages/p34.webp", "./pages/p35.webp", "./pages/p36.webp", "./pages/p37.webp", "./pages/p38.webp", "./pages/p39.webp", "./pages/p40.webp", "./pages/p41.webp", "./pages/p42.webp", "./pages/p43.webp", "./pages/p44.webp", "./pages/p45.webp", "./pages/p46.webp", "./pages/p47.webp", "./pages/p48.webp", "./pages/p49.webp", "./pages/p50.webp", "./pages/p51.webp", "./pages/p52.webp", "./pages/p53.webp", "./pages/p54.webp", "./pages/p55.webp", "./pages/p56.webp", "./pages/p57.webp", "./pages/p58.webp", "./pages/p59.webp", "./pages/p60.webp", "./pages/p61.webp", "./pages/p62.webp", "./pages/p63.webp", "./pages/p64.webp", "./pages/p65.webp", "./pages/p66.webp", "./pages/p67.webp", "./pages/p68.webp", "./pages/p69.webp", "./pages/p70.webp", "./pages/p71.webp", "./pages/p72.webp", "./pages/p73.webp"];

async function broadcastProgress(done, total) {
  const clients = await self.clients.matchAll({ includeUncontrolled: true });
  clients.forEach(c => c.postMessage({ type: 'CACHE_PROGRESS', done, total }));
}

async function cacheAllPages() {
  const cache = await caches.open(CACHE_NAME);
  let done = 0;
  const total = PAGE_ASSETS.length;
  const batchSize = 6;
  for (let i = 0; i < total; i += batchSize) {
    const batch = PAGE_ASSETS.slice(i, i + batchSize);
    await Promise.all(batch.map(async (url) => {
      const hit = await cache.match(url);
      if (!hit) {
        try {
          const resp = await fetch(url);
          if (resp && resp.ok) await cache.put(url, resp);
        } catch (_) {}
      }
      done++;
    }));
    await broadcastProgress(done, total);
  }
}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then(cache => cache.addAll(SHELL_ASSETS))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil((async () => {
    const keys = await caches.keys();
    await Promise.all(keys.filter(k => k !== CACHE_NAME).map(k => caches.delete(k)));
    await self.clients.claim();
    cacheAllPages();
  })());
});

self.addEventListener('message', async (event) => {
  if (event.data && event.data.type === 'GET_STATUS') {
    const cache = await caches.open(CACHE_NAME);
    let done = 0;
    for (const url of PAGE_ASSETS) {
      if (await cache.match(url)) done++;
    }
    if (done < PAGE_ASSETS.length) {
      cacheAllPages();
    } else {
      broadcastProgress(done, PAGE_ASSETS.length);
    }
  }
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const reqUrl = new URL(event.request.url);
  const isNavOrHtml = event.request.mode === 'navigate' || reqUrl.pathname.endsWith('/') || reqUrl.pathname.endsWith('.html') || reqUrl.pathname.endsWith('.webmanifest');

  // Network-first for HTML so phone PWA always picks up latest updates when online (falls back to cache offline!)
  if (isNavOrHtml) {
    event.respondWith(
      fetch(event.request).then(resp => {
        if (resp && resp.ok) {
          const clone = resp.clone();
          caches.open(CACHE_NAME).then(c => c.put(event.request, clone));
        }
        return resp;
      }).catch(() => caches.match(event.request, { ignoreSearch: true }).then(c => c || caches.match('./index.html')))
    );
    return;
  }

  // Cache-first for all 73 WebP pages & icons -> instantaneous & 100% offline!
  event.respondWith(
    caches.match(event.request, { ignoreSearch: true }).then(cached => {
      if (cached) return cached;
      return fetch(event.request).then(resp => {
        if (resp && resp.ok && event.request.url.startsWith(self.location.origin)) {
          const clone = resp.clone();
          caches.open(CACHE_NAME).then(c => c.put(event.request, clone));
        }
        return resp;
      });
    })
  );
});
