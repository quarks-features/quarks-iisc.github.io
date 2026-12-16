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
// Push notifications: the "push" and "notificationclick" handlers at the bottom
// show a message sent by the server and open the hub when it is tapped.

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

// ---- Push notifications -------------------------------------------------
//
// The server sends a small JSON message: { "title": "...", "body": "...",
// "url": "...", "tag": "..." }. Every field is optional. "url" may only point
// inside the hub; anything else is replaced by the hub's start page, so a
// notification can never send a student to another site.

const SCOPE_URL = new URL(self.registration.scope);
const HUB_URL = SCOPE_URL.href;
const ICON_URL = new URL('../assets/images/pwa/icon-192.png', HUB_URL).href;

function readMessage(event) {
  if (!event.data) return {};
  try {
    const data = event.data.json();
    return data && typeof data === 'object' ? data : { body: String(data) };
  } catch (err) {
    // Not JSON: treat the whole thing as the message text.
    return { body: event.data.text() };
  }
}

function hubOnly(url) {
  if (typeof url !== 'string' || !url) return HUB_URL; // no link, or not text
  try {
    const target = new URL(url, HUB_URL);
    if (target.origin === SCOPE_URL.origin && target.pathname.startsWith(SCOPE_URL.pathname)) {
      return target.href;
    }
  } catch (err) { /* fall through to the hub's start page */ }
  return HUB_URL;
}

self.addEventListener('push', (event) => {
  const message = readMessage(event);
  const title = typeof message.title === 'string' && message.title ? message.title : 'Quarks Student Hub';
  const options = {
    body: typeof message.body === 'string' ? message.body : '',
    icon: ICON_URL,
    data: { url: hubOnly(message.url) },
  };
  // Same tag = the newer message replaces the older one instead of stacking up.
  if (typeof message.tag === 'string' && message.tag) options.tag = message.tag;
  // Chrome requires every push to show something, so this always runs.
  event.waitUntil(self.registration.showNotification(title, options));
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const target = hubOnly(event.notification.data && event.notification.data.url);
  event.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((windows) => {
      // Reuse a hub window that is already open; otherwise open one.
      const open = windows.find((w) => w.url.startsWith(HUB_URL));
      if (open) {
        // focus() can be refused on some phones; carry on regardless. navigate()
        // only works on windows this worker controls, so fall back to a new window.
        return open.focus()
          .catch(() => open)
          .then((w) => {
            const win = w || open;
            return win.url !== target && 'navigate' in win ? win.navigate(target) : win;
          })
          .catch(() => self.clients.openWindow(target));
      }
      return self.clients.openWindow(target);
    })
  );
});
