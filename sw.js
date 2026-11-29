/* Service worker da app Maneira Vaidosa.
   Vai sempre primeiro à internet (para mostrar logo as fotos e o Excel mais recentes);
   só usa a cópia guardada quando não há rede. */
const CACHE = "mv-v1";

self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (e) => e.waitUntil(self.clients.claim()));

self.addEventListener("fetch", (e) => {
  const pedido = e.request;
  if (pedido.method !== "GET" || new URL(pedido.url).origin !== location.origin) return;
  e.respondWith(
    fetch(pedido)
      .then((resp) => {
        if (resp.ok) {
          const copia = resp.clone();
          caches.open(CACHE).then((c) => c.put(pedido, copia));
        }
        return resp;
      })
      .catch(() => caches.match(pedido, { ignoreSearch: true }).then((r) => r || caches.match("./")))
  );
});
