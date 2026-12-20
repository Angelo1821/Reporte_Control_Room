// Service worker: guarda la página para que abra rápido y funcione sin señal.
// Siempre intenta traer la versión nueva primero; si no hay internet, usa la guardada.
// Nunca guarda los datos de Microsoft (solo los archivos de la página).
var CACHE = "flota-v4";
var ARCHIVOS = ["./", "index.html", "estilos.css", "config.js", "calculo.js", "app.js", "manifest.json",
  "libs/xlsx.full.min.js", "libs/msal-browser.min.js", "iconos/icono-192.png", "iconos/icono-512.png"];

self.addEventListener("install", function (e) {
  e.waitUntil(caches.open(CACHE).then(function (c) { return c.addAll(ARCHIVOS); }));
  self.skipWaiting();
});
self.addEventListener("activate", function (e) { e.waitUntil(self.clients.claim()); });
self.addEventListener("fetch", function (e) {
  if (e.request.method !== "GET" || new URL(e.request.url).origin !== location.origin) return;
  e.respondWith(
    fetch(e.request, { cache: "no-cache" }).then(function (r) {
      var copia = r.clone();
      caches.open(CACHE).then(function (c) { c.put(e.request, copia); });
      return r;
    }).catch(function () { return caches.match(e.request, { ignoreSearch: true }); })
  );
});
