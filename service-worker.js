/*
 * DEFICEAT – Service Worker
 *
 * Cél: az app mindig megnyíljon, akkor is, ha a telefonon épp nincs
 * internetkapcsolat. Ehhez az app "vázát" (index.html, manifest.json,
 * ikonok) a telefon tárolja, és onnan szolgálja ki, ha a hálózat nem
 * elérhető.
 *
 * FONTOS: az élő adatokat (Open Food Facts termékkeresés és vonalkód)
 * ez a fájl szándékosan nem érinti — azok továbbra is csak internettel
 * működnek, és mindig a friss választ adják, soha nem gyorsítótárból.
 *
 * Ha módosítod az app vázát adó fájlok listáját (APP_SHELL) vagy azok
 * tartalmát jelentősen átalakítod, érdemes a CACHE_VERSION értékét
 * megváltoztatni, hogy a telefonok biztosan letöltsék az új verziót.
 */

const CACHE_VERSION = 'deficeat-shell-v8';

const APP_SHELL = [
  './',
  './index.html',
  './manifest.json',
  './icon-192.png?v=4',
  './icon-512.png?v=4',
  './apple-touch-icon.png?v=4',
  './logo-animated.gif?v=1',
  './recipes-data.js?v=2'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_VERSION)
      .then((cache) => cache.addAll(APP_SHELL))
      .then(() => self.skipWaiting())
  );
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(
        keys.filter((key) => key !== CACHE_VERSION).map((key) => caches.delete(key))
      ))
      .then(() => self.clients.claim())
  );
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;

  const url = new URL(req.url);

  // Open Food Facts (termékkeresés, vonalkód): mindig a hálózatról,
  // soha nem gyorsítótárból — ez élő, folyton változó adat.
  if (url.hostname.endsWith('openfoodfacts.org')) {
    return;
  }

  // Az app megnyitása (navigáció): elsőként a hálózatról próbáljuk,
  // hogy mindig a legfrissebb verziót kapja a felhasználó, ha van net.
  // Ha nincs net, a korábban elmentett index.html nyílik meg helyette —
  // így az app internet nélkül is biztosan elindul.
  if (req.mode === 'navigate') {
    event.respondWith(
      fetch(req, { cache: 'no-store' })
        .then((res) => {
          const copy = res.clone();
          caches.open(CACHE_VERSION).then((cache) => cache.put('./index.html', copy));
          return res;
        })
        .catch(() => caches.match('./index.html').then((cached) => cached || caches.match('./')))
    );
    return;
  }

  // Minden más (app-ikonok, manifest, Chart.js, vonalkód-ponyfill):
  // gyorsítótárból azonnal, a háttérben pedig frissítve a következő
  // alkalomra, ha van internet.
  event.respondWith(
    caches.match(req).then((cached) => {
      const network = fetch(req)
        .then((res) => {
          if (res && res.status === 200) {
            const copy = res.clone();
            caches.open(CACHE_VERSION).then((cache) => cache.put(req, copy));
          }
          return res;
        })
        .catch(() => cached);
      return cached || network;
    })
  );
});
