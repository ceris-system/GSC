const CACHE_NAME = "madam-dashboard-pwa-v163";
const APP_SHELL = [
  "./",
  "./index.html",
  "./manifest.webmanifest",
  "./styles.css?v=pwa-v473",
  "./app.js?v=pwa-v493",
  "./pwa.js",
  "./supabase-config.js",
  "./supabase-client.js",
  "./auth-guard.js",
  "./login.html",
  "./login.js?v=login-v10",
  "./admin.html",
  "./admin.js?v=admin-v23",
  "./privacy.html",
  "./login-background.svg",
  "./icons/madam-192.png",
  "./icons/madam-512.png",
];

self.addEventListener("install", (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(APP_SHELL))
      .then(() => self.skipWaiting()),
  );
});

self.addEventListener("activate", (event) => {
  event.waitUntil(
    caches.keys()
      .then((cacheNames) =>
        Promise.all(
          cacheNames
            .filter((name) =>
              name.startsWith("madam-dashboard-pwa-") && name !== CACHE_NAME
            )
            .map((name) => caches.delete(name)),
        )
      )
      .then(() => self.clients.claim()),
  );
});

self.addEventListener("fetch", (event) => {
  const request = event.request;
  const requestUrl = new URL(request.url);
  if (request.method !== "GET" || requestUrl.origin !== self.location.origin) {
    return;
  }

  event.respondWith(
    fetch(request)
      .then((response) => {
        if (response.ok) {
          const responseToCache = response.clone();
          caches.open(CACHE_NAME)
            .then((cache) => cache.put(request, responseToCache))
            .catch((error) => {
              console.error("Could not cache a MADAM app resource.", error);
            });
        }
        return response;
      })
      .catch(async () =>
        await caches.match(request) ||
        (request.mode === "navigate" ? await caches.match("./index.html") : null) ||
        Response.error()
      ),
  );
});
