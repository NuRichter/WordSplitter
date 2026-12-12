// Keeps WordSplitter working without a connection once it has been opened.
// The network comes first, so a new version arrives at once. When there is no
// network, or it is too slow, the copy from the last visit is used.
"use strict";

const CACHE = "wordsplitter";
const FILES = ["./", "manifest.webmanifest", "icon-192.png", "icon-512.png", "icon-maskable-512.png", "apple-touch-icon.png"];

self.addEventListener("install", (event) => {
  event.waitUntil(caches.open(CACHE).then((cache) => cache.addAll(FILES)).then(() => self.skipWaiting()));
});

self.addEventListener("activate", (event) => event.waitUntil(self.clients.claim()));

self.addEventListener("fetch", (event) => {
  if (event.request.method !== "GET" || !event.request.url.startsWith(self.registration.scope)) return;
  const stored = () => caches.match(event.request, { ignoreSearch: true }).then((hit) => hit || caches.match("./"));
  const fresh = fetch(event.request).then(async (response) => {
    if (response.ok) await (await caches.open(CACHE)).put(event.request, response.clone());
    return response;
  });
  const slow = new Promise((done) => setTimeout(done, 4000)).then(stored);
  event.respondWith(Promise.race([fresh, slow]).then((answer) => answer || fresh).catch(stored));
  event.waitUntil(fresh.catch(() => {})); // the copy is renewed even when the old one was shown
});
