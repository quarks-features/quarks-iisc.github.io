// Student Hub app support: registers the service worker and runs the
// "Install app" button. Loaded only on the hub page.
//
//   Android / desktop Chrome & Edge: the browser fires "beforeinstallprompt".
//     We keep that event, show the button, and call prompt() when it is tapped.
//   iPhone / iPad (Safari has no install event): the button shows the manual
//     "Share > Add to Home Screen" steps instead.
//   Already running as the installed app: the button stays hidden.
//
// Reads window.STUDENT_HUB.hubPath (set in _layouts/default.html), e.g. "/student-hub/".
(function () {
  var config = window.STUDENT_HUB || {};
  var hubPath = config.hubPath || "/student-hub/";

  // ---- 1. Service worker --------------------------------------------------
  if ("serviceWorker" in navigator) {
    navigator.serviceWorker
      .register(hubPath + "sw.js", { scope: hubPath })
      .catch(function (err) { console.warn("student-hub-pwa: service worker not registered", err); });
  }

  // True when the hub was opened from the home-screen icon (the installed app)
  // rather than in a normal browser tab. The hub page also uses this to show a
  // sign-in screen inside the app instead of bouncing out to the public site.
  function isStandalone() {
    return (
      window.navigator.standalone === true ||
      (window.matchMedia && window.matchMedia("(display-mode: standalone)").matches)
    );
  }
  window.StudentHubApp = { isStandalone: isStandalone };

  // In the installed app the logo would lead to the public home page, which is
  // outside the app. Point it at the hub instead.
  if (isStandalone()) {
    var brand = document.querySelector(".navbar-brand");
    if (brand) {
      brand.setAttribute("href", hubPath);
      brand.setAttribute("title", "Student Hub");
    }
  }

  // ---- 2. Install button --------------------------------------------------
  var banner = document.getElementById("hub-install");
  if (!banner) return;
  var button = document.getElementById("hub-install-btn");
  var help = document.getElementById("hub-install-help");

  function isIos() {
    var ua = window.navigator.userAgent || "";
    // iPadOS reports itself as a Mac, but a Mac has no touch screen.
    return /iPhone|iPad|iPod/i.test(ua) || (/Macintosh/i.test(ua) && window.navigator.maxTouchPoints > 1);
  }

  // Phones and tablets only.
  function isMobile() {
    var ua = window.navigator.userAgent || "";
    var hint = window.navigator.userAgentData;
    return (hint && hint.mobile === true) || /Android|iPhone|iPad|iPod/i.test(ua) || isIos();
  }

  function hide() { banner.hidden = true; }
  function show() { if (!isStandalone()) banner.hidden = false; }

  if (isStandalone()) return; // already the installed app

  // On a computer we do not show the bar. The browser's own install icon in the
  // address bar is still available for anyone who wants it, and we leave the
  // install event alone so that keeps working.
  if (!isMobile()) return;

  var deferredPrompt = null;

  window.addEventListener("beforeinstallprompt", function (event) {
    event.preventDefault(); // stop the browser's own mini-bar; we offer our button
    deferredPrompt = event;
    help.hidden = true;
    show();
  });

  window.addEventListener("appinstalled", function () {
    deferredPrompt = null;
    hide();
  });

  button.addEventListener("click", function () {
    if (deferredPrompt) {
      var promptEvent = deferredPrompt;
      deferredPrompt = null; // a prompt event can only be used once
      promptEvent.prompt();
      // Accepted or dismissed, the used-up event is gone. Hide the button; if the
      // user dismissed, the browser may fire a fresh event later and show it again.
      Promise.resolve(promptEvent.userChoice).then(hide, hide);
    } else if (isIos()) {
      help.hidden = !help.hidden; // toggle the Add to Home Screen steps
    }
  });

  // iOS never sends beforeinstallprompt, so offer the button straight away.
  if (isIos()) show();
})();
