// Service worker de Bon Appétit: permite instalar la app y abrirla sin internet.
// La página intenta traer la versión más nueva, pero si la señal tarda más de 3 segundos
// abre la guardada (y la nueva queda lista para la próxima vez). Íconos y manifiesto salen de la copia guardada.
const CACHE = "bonapetit-v2";
const FILES = ["./", "./index.html", "./manifest.webmanifest", "./icon-192.png", "./icon-512.png", "./icon-maskable-512.png", "./apple-touch-icon.png"];
const WAIT_MS = 3000;

self.addEventListener("install", (e) => {
  self.skipWaiting();
  e.waitUntil(caches.open(CACHE).then((c) => c.addAll(FILES.map((f) => new Request(f, { cache: "reload" })))));
});

self.addEventListener("activate", (e) => {
  e.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
      .then(() => self.clients.claim())
  );
});

function fromNetwork(req) {
  return fetch(req).then((r) => {
    if (r && r.ok) {
      const copy = r.clone();
      caches.open(CACHE).then((c) => c.put(req, copy));
    }
    return r;
  });
}

function fromCache(req) {
  return caches.match(req, { ignoreSearch: true }).then((r) => r || caches.match("./index.html"));
}

self.addEventListener("fetch", (e) => {
  const req = e.request;
  // Solo lo de la propia app; lo demás (por ejemplo Google Sheets) pasa directo.
  if (req.method !== "GET" || new URL(req.url).origin !== self.location.origin) return;

  if (req.mode === "navigate") {
    const net = fromNetwork(req);
    e.waitUntil(net.catch(() => {}));
    e.respondWith(new Promise((resolve) => {
      let done = false;
      const finish = (r) => { if (!done && r) { done = true; resolve(r); } };
      const useCache = () => fromCache(req).then((r) => { finish(r); return r; });
      const timer = setTimeout(useCache, WAIT_MS);
      net.then(
        (r) => { clearTimeout(timer); finish(r); },
        () => { clearTimeout(timer); useCache().then((r) => { if (!r) finish(Response.error()); }); }
      );
    }));
    return;
  }

  e.respondWith(caches.match(req, { ignoreSearch: true }).then((r) => r || fromNetwork(req)));
});
