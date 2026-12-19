const CACHE_NAME = "challenge-admin-shell-v1";
const SHELL_FILES = [
  "./admin.html",
  "./manifest.webmanifest",
  "./admin-icons/admin-192.png",
  "./admin-icons/admin-512.png"
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(SHELL_FILES))
  );
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys().then((keys) => Promise.all(
      keys.filter((key) => key.startsWith("challenge-admin-shell-") && key !== CACHE_NAME)
        .map((key) => caches.delete(key))
    ))
  );
  self.clients.claim();
});

self.addEventListener("fetch", (event) => {
  const request = event.request;
  if (request.method !== "GET" || new URL(request.url).origin !== self.location.origin) return;

  const url = new URL(request.url);
  const scope = new URL(self.registration.scope);
  const relativePath = url.pathname.slice(scope.pathname.length);
  const allowed = new Set([
    "admin.html",
    "manifest.webmanifest",
    "admin-icons/admin-192.png",
    "admin-icons/admin-512.png"
  ]);
  if (!allowed.has(relativePath)) return;

  event.respondWith(
    fetch(request).then((response) => {
      if (response.ok) {
        const copy = response.clone();
        caches.open(CACHE_NAME).then((cache) => cache.put(request, copy));
      }
      return response;
    }).catch(() => caches.match(request))
  );
});
