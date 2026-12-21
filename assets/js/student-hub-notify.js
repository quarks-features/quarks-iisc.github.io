// Student Hub app: the bell in the top bar that turns notifications on and off. It shows its
// own state as text next to the icon (On / Off / Disabled). A popup appears only if something
// goes wrong; on an error the bell simply stays Off.
//
// What it does, in order:
//   1. Shows the bell only when notifications can really work: a student is signed
//      in (the hub page calls init() then), the page runs as the installed app
//      (iPhone needs that), the phone supports push, and a push key is set in
//      _config.yml (student_hub.push_public_key).
//   2. When the student taps it, asks the phone for permission (never on page
//      load) and creates this phone's push subscription. Tapping again turns it off.
//   3. Tells the server (the push-subscribe Supabase function) about this phone, so the
//      sender knows where to send. Turning On must reach the server: if it cannot, the
//      phone's subscription is undone, the bell stays Off and an error popup explains.
//      Turning Off is best effort: the phone is unsubscribed either way, and a leftover
//      server entry is cleaned up the next time a notification is sent.
//      While the app is open and the bell is On, the subscription is saved again once
//      per opening, quietly, in case the phone's address changed or the entry was lost.
//
// Showing a notification and opening the hub when it is tapped is done by
// student-hub/sw.js.
(function () {
  var button;
  var ready = Promise.resolve(); // settles once the bell has read the phone's setting
  var getToken = null; // () => Promise<Microsoft ID token or null>; set by init()
  var subscribeUrl = ""; // the push-subscribe function; set by init()

  // ---- Talking to the server ----------------------------------------------
  // `subscription` is the standard push subscription; subscription.toJSON()
  // gives { endpoint, keys: { p256dh, auth } }, which is what the sender needs.
  // Resolves to false when there is nobody to talk to (no address configured, or the
  // local ?preview where nobody is signed in); rejects when the server says no.
  function userError(text) {
    var err = new Error(text);
    err.userMessage = text;
    return err;
  }
  function callServer(body) {
    if (!subscribeUrl || !getToken) return Promise.resolve(false);
    return getToken()
      .then(function (token) {
        if (!token) throw userError("Your sign-in has expired. Please sign out, sign in again and try once more.");
        body.token = token;
        return fetch(subscribeUrl, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(body),
        });
      })
      .then(function (response) {
        if (response.status === 401) throw userError("Your sign-in has expired. Please sign out, sign in again and try once more.");
        if (!response.ok) throw new Error("push-subscribe returned HTTP " + response.status);
        return true;
      });
  }
  function saveSubscription(subscription) {
    return callServer({ action: "subscribe", subscription: subscription.toJSON() }).then(function () {
      // Also announce it, so the page (and the tests) can see it happened.
      document.dispatchEvent(new CustomEvent("studenthub:push-subscribed", { detail: subscription.toJSON() }));
    });
  }
  function forgetSubscription(subscription) {
    return callServer({ action: "unsubscribe", endpoint: subscription.endpoint })
      .catch(function (err) { console.warn("student-hub-notify: could not tell the server (it will clean up later)", err); })
      .then(function () {
        document.dispatchEvent(new CustomEvent("studenthub:push-unsubscribed", { detail: { endpoint: subscription.endpoint } }));
      });
  }
  // On open: say again that this phone is subscribed. Never shows anything.
  function resync() {
    if (!button || button.dataset.state !== "on") return Promise.resolve();
    return currentSubscription()
      .then(function (sub) { return sub ? callServer({ action: "subscribe", subscription: sub.toJSON() }) : false; })
      .catch(function (err) { console.warn("student-hub-notify: quiet re-save failed", err); });
  }

  // ---- Helpers -------------------------------------------------------------
  function isApp() {
    return !!(window.StudentHubApp && window.StudentHubApp.isStandalone());
  }
  function phoneCanPush() {
    return "serviceWorker" in navigator && "PushManager" in window && "Notification" in window;
  }
  // The push key is stored as URL-safe base64 text; the browser wants raw bytes.
  function keyToBytes(text) {
    var padded = (text + "====".slice(text.length % 4 || 4)).replace(/-/g, "+").replace(/_/g, "/");
    var raw = atob(padded);
    var bytes = new Uint8Array(raw.length);
    for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
    return bytes;
  }
  // Error popup (SweetAlert2, loaded by the page). Quietly does nothing if it is missing.
  function tellError(text) {
    if (window.StudentHubAlert) window.StudentHubAlert.show("error", "Notifications could not be changed", text);
  }
  // Plain information popup (SweetAlert2, loaded by the page).
  function tellInfo(title, text) {
    if (window.StudentHubAlert) window.StudentHubAlert.show("info", title, text);
  }
  function currentSubscription() {
    return navigator.serviceWorker.ready.then(function (reg) { return reg.pushManager.getSubscription(); });
  }
  // ---- Showing the right icon ---------------------------------------------
  var STATES = {
    off: { icon: "far fa-bell", text: "Off", pressed: "false", label: "Notifications off. Tap to turn on" },
    on: { icon: "fas fa-bell", text: "On", pressed: "true", label: "Notifications on. Tap to turn off" },
    disabled: { icon: "fas fa-bell-slash", text: "Disabled", pressed: "false",
      label: "Notifications are disabled. Allow them for this app in your phone's settings" },
    busy: { icon: "far fa-bell", text: "...", pressed: "false", label: "Please wait" },
  };
  function render(state) {
    var s = STATES[state];
    button.dataset.state = state;
    button.disabled = state === "busy";
    button.setAttribute("aria-pressed", s.pressed);
    button.setAttribute("aria-label", s.label);
    button.title = s.label;
    button.innerHTML = '<i class="' + s.icon + '" aria-hidden="true"></i><span class="hub-bell-text">' + s.text + "</span>";
  }
  // Reads the phone's notification setting. This is checked when the app opens and after
  // each tap; it is NOT watched while the app stays open (reopen the app to pick up a
  // change made in the phone's settings).
  function refresh() {
    if (window.Notification.permission === "denied") return Promise.resolve(render("disabled"));
    return currentSubscription().then(function (sub) { render(sub ? "on" : "off"); });
  }

  // ---- The tap --------------------------------------------------------------
  function onTap(key) {
    if (button.dataset.state === "disabled") return; // only the phone's settings can fix this
    render("busy");
    currentSubscription()
      .then(function (existing) {
        if (existing) {
          // Turn off.
          return existing.unsubscribe().then(function () { return forgetSubscription(existing); });
        }
        // Turn on: permission first (the phone shows its own question).
        return window.Notification.requestPermission().then(function (permission) {
          if (permission !== "granted") return null; // refresh() below shows "Disabled"
          return navigator.serviceWorker.ready
            .then(function (reg) {
              return reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: keyToBytes(key) });
            })
            .then(function (subscription) {
              // The server must know about this phone, or nothing could ever be sent to it.
              // If it cannot be told, undo the phone's subscription so the bell stays truthfully Off.
              return saveSubscription(subscription).catch(function (err) {
                return subscription.unsubscribe().catch(function () {}).then(function () { throw err; });
              });
            });
        });
      })
      .then(refresh)
      .catch(function (err) {
        console.error("student-hub-notify: could not change notifications", err);
        // Back to what is really true (Off, or On if it was already on), then say what happened.
        return refresh().then(function () {
          tellError((err && err.userMessage) || "Something went wrong. Please try again.");
        });
      });
  }
  // Once per opening of the app (and after signing in again): if the phone has
  // notifications turned off for this app, explain it. Waits for any popup that is
  // already on screen (such as "Signed in") to go away first, so neither covers the other.
  function explainIfDisabled() {
    return ready.then(function () {
      if (!button || button.hidden || button.dataset.state !== "disabled") return;
      (function showWhenQuiet(tries) {
        if (window.Swal && window.Swal.isVisible && window.Swal.isVisible() && tries < 25) {
          setTimeout(function () { showWhenQuiet(tries + 1); }, 400);
          return;
        }
        tellInfo(
          "Notifications are turned off",
          "Notifications for this app are turned off in your phone's settings, so you will not be told about new events. " +
            "To get them, allow notifications for this app in your phone's settings, then reopen the app."
        );
      })(0);
    });
  }

  // ---- Start ---------------------------------------------------------------
  // The hub page calls init() once a student is signed in. `options` exists so
  // tests can try other situations.
  function init(options) {
    options = options || {};
    button = document.getElementById("hub-notify-btn");
    if (!button) return;

    var key = options.key !== undefined ? options.key : (window.STUDENT_HUB || {}).pushPublicKey;
    var show = !!key && isApp() && phoneCanPush();
    button.hidden = !show;
    if (!show) return;

    if (!button.dataset.wired) {
      button.dataset.wired = "1";
      button.addEventListener("click", function () { onTap(button.dataset.key); });
    }
    button.dataset.key = key;
    // The page passes getToken (the signed-in Microsoft token) once a real sign-in exists.
    getToken = typeof options.getToken === "function" ? options.getToken : null;
    subscribeUrl = options.subscribeUrl !== undefined ? options.subscribeUrl : (window.STUDENT_HUB || {}).pushSubscribeUrl || "";
    render("busy");
    ready = refresh().then(resync).catch(function () { button.hidden = true; });
  }

  window.StudentHubNotify = { init: init, explainIfDisabled: explainIfDisabled };
})();
