/* Scrittoio service worker: keeps the app on the device so it opens without internet. */
const CACHE = 'scrittoio-5b6368465b';
const SHELL = ["./", "index.html", "fonts.css", "manifest.webmanifest", "lib/mammoth.browser.min.js", "lib/docx.iife.js", "lib/pdfmake.min.js", "icon-192.png", "icon-512.png", "apple-touch-icon.png", "favicon.png", "app.dd1cb392d1.js", "core.7637a0cb9b.js", "stylemap.ca4cbdfd90.js", "fonts/f267d5ef5.woff2", "fonts/f2c893931.woff2", "fonts/f71d517d3.woff2", "fonts/f8eff34b5.woff2", "fonts/f904ac685.woff2", "fonts/f988aaad3.woff2", "pdffonts/LiberationSans-Bold.ttf", "pdffonts/LiberationSans-BoldItalic.ttf", "pdffonts/LiberationSans-Italic.ttf", "pdffonts/LiberationSans-Regular.ttf", "pdffonts/LiberationSerif-Bold.ttf", "pdffonts/LiberationSerif-BoldItalic.ttf", "pdffonts/LiberationSerif-Italic.ttf", "pdffonts/LiberationSerif-Regular.ttf"];
const KEEP = [CACHE, 'scrittoio-thes-1', 'scrittoio-fonts-1'];
self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE).then(c => c.addAll(SHELL.map(u => new Request(u, { cache: 'reload' })))).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k.startsWith('scrittoio-') && !KEEP.includes(k)).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', (e) => {
  const req = e.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  // Fonts chosen in Settings come from Google Fonts: keep a copy for offline use.
  if (url.hostname === 'fonts.googleapis.com' || url.hostname === 'fonts.gstatic.com') {
    e.respondWith(caches.open('scrittoio-fonts-1').then(async c => {
      const hit = await c.match(req);
      if (hit) return hit;
      const r = await fetch(req); if (r.ok || r.type === 'opaque') c.put(req, r.clone()); return r;
    }));
    return;
  }
  if (url.origin !== self.location.origin) return; // DOI lookups and anything else go straight to the network
  // The page itself: newest copy when online, the copy kept at install when offline (it matches the kept scripts).
  if (req.mode === 'navigate') {
    e.respondWith((async () => {
      try {
        const ctl = new AbortController(); const t = setTimeout(() => ctl.abort(), 4000);
        const r = await fetch(req, { signal: ctl.signal }); clearTimeout(t);
        return r;
      } catch (err) {
        return (await caches.match('index.html', { cacheName: CACHE })) || (await caches.match('index.html')) || Response.error();
      }
    })());
    return;
  }
  e.respondWith(caches.match(req, { ignoreSearch: true }).then(hit => hit || fetch(req).then(r => {
    if (r.ok && /\/thes\/[a-z]\.json$/.test(url.pathname)) { const cp = r.clone(); caches.open('scrittoio-thes-1').then(c => c.put(req, cp)); }
    return r;
  })));
});
