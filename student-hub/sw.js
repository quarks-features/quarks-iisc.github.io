// Student Hub service worker.
//
// This file MUST stay inside /student-hub/: a service worker can only control
// pages at or below its own folder, and GitHub Pages cannot send the
// "Service-Worker-Allowed" header that would let it live elsewhere. That is
// also what keeps the rest of the site (stories, poems, ...) outside the app.
//
// For now it does the bare minimum the browser wants before offering "Install":
// it exists, and it has a fetch handler. It deliberately does NOT cache
// anything. The hub is behind a sign-in, so a cache could keep showing private
// content to someone who has signed out, or an old version after a deploy.
//
// Push notifications (a later stage) will add "push" and "notificationclick"
// handlers here.

self.addEventListener('install', () => {
  // Take over as soon as it is downloaded, without waiting for old tabs to close.
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(self.clients.claim());
});

// Having a fetch handler satisfies the browser's install check. Not calling
// event.respondWith() means every request simply goes to the network as usual.
self.addEventListener('fetch', () => {});
