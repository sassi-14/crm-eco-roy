/* Garde l'application sur le téléphone pour qu'elle s'ouvre sans réseau. Les données passent toujours par le serveur.
   Le même fichier sert à toutes les sociétés : tous les chemins partent du dossier où l'écran est installé. */
const ICI = self.registration.scope;                 // adresse du dossier où l'écran est installé (elle finit par « / »)
const CACHE = 'crm:' + ICI + ':v6';                  // une réserve par installation : sur un site partagé, on n'efface pas celle des autres
const BASE = ['./', 'index.html', 'societe.js', 'manifest.webmanifest', 'icon-192.png', 'icon-512.png', 'apple-touch-icon.png', 'favicon.svg', 'favicon-32.png'].map(u => new URL(u, ICI).href);
const PAGE = new URL('index.html', ICI).href;
const SOCIETE = new URL('societe.js', ICI).href;
/* à effacer : les versions d'avant de cette installation, et l'ancien nom de réserve (« ges-crm-v5 » et avant) */
const perimee = k => (k.indexOf('crm:' + ICI + ':') === 0 && k !== CACHE) || /^ges-crm-v\d+$/.test(k);
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(BASE)).then(() => self.skipWaiting())); });
self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(k => Promise.all(k.filter(perimee).map(x => caches.delete(x)))).then(() => self.clients.claim())); });
self.addEventListener('fetch', e => {
  const r = e.request, u = new URL(r.url);
  if (r.method !== 'GET' || u.origin !== location.origin) return;
  if (r.mode === 'navigate' || u.href === SOCIETE) {
    // la page et les réglages de la société : d'abord le réseau (version à jour), sinon la copie gardée
    const cle = r.mode === 'navigate' ? PAGE : SOCIETE;
    e.respondWith(fetch(r).then(rep => { if (rep.ok) { const c = rep.clone(); caches.open(CACHE).then(x => x.put(cle, c)); } return rep; }).catch(() => caches.match(cle)));
    return;
  }
  e.respondWith(caches.match(r).then(m => m || fetch(r).then(rep => { if (rep.ok) { const c = rep.clone(); caches.open(CACHE).then(x => x.put(r, c)); } return rep; })));
});
