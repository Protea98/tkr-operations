// Opens the app straight from the phone (fast, works with no signal) and fetches any update in the
// background; the update shows the next time the app is opened. Bump VERSION when the app files change.
// Firebase traffic (other websites) is never touched here; Firebase keeps its own offline copy.
const VERSION = "v445";
const FILES = ["./", "index.html", "install.html", "style.css", "manifest.webmanifest",
  "icons/icon-192.png", "icons/icon-512.png", "icons/maskable-192.png", "icons/maskable-512.png", "icons/logo-96.png",
  "lib/xlsx.full.min.js", "lib/jszip.min.js", "lib/firebase.js", "lib/exceljs.min.js", "lib/deliver.js", "lib/oct2026.js", "lib/jspdf.umd.min.js", "lib/jspdf.plugin.autotable.min.js", "lib/nav.js", "lib/ui.js", "lib/fleet.css",
  "get/", "get/index.html", "get/style.css", "get/app.js",
  "tasks/", "tasks/index.html", "tasks/tasks.css", "tasks/app.js",
  "forecast/", "forecast/index.html", "forecast/fc.css", "forecast/app.js", "forecast/drill.js", "lib/sharepoint.js", "lib/msal-browser.min.js", "auth.html",
  "attendance/", "attendance/index.html", "attendance/att.css", "attendance/app.js", "attendance/clock.js", "lib/face/face-api.js", "lib/face/models/tiny_face_detector_model-weights_manifest.json", "lib/face/models/tiny_face_detector_model.bin", "lib/face/models/face_landmark_68_model-weights_manifest.json", "lib/face/models/face_landmark_68_model.bin", "lib/face/models/face_recognition_model-weights_manifest.json", "lib/face/models/face_recognition_model.bin",
  "stores/", "stores/index.html", "stores/st.css", "stores/app.js",
  "hr/", "hr/index.html", "hr/hr.css", "hr/app.js",
  "training/", "training/index.html", "training/tr.css", "training/app.js",
  "metres/", "metres/index.html", "metres/m.css", "metres/app.js", "lib/metres-xlsx.js", "lib/metres-chart.js", "lib/pptxgen.bundle.js", "lib/nov2026.js",
  "control/", "control/index.html", "control/cc.css", "control/app.js", "maintenance/", "maintenance/index.html", "lib/pdf-lib.min.js",
  "finance/", "finance/index.html", "finance/fin.css", "finance/app.js", "finance/books.js", "finance/req.js"];

self.addEventListener("install", e => { e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: "reload" }))))); self.skipWaiting(); });
self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(keys => Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim()));
});
self.addEventListener("fetch", e => {
  if (e.request.method !== "GET" || new URL(e.request.url).origin !== self.location.origin) return;
  if (new URL(e.request.url).pathname.endsWith(".bin") && !new URL(e.request.url).pathname.includes("/lib/face/models/")) return; // encrypted evidence: never kept in the phone cache
  // with signal: the newest files first (so an update shows at once); no signal or slow (over 4 s): the saved copy
  e.respondWith(caches.open(VERSION).then(async c => {
    const hit = await c.match(e.request, { ignoreSearch: true });
    const fresh = fetch(e.request, { cache: "no-cache" }).then(r => { if (r.ok) c.put(e.request, r.clone()); return r; });
    if (!hit) return fresh.catch(() => c.match("index.html"));
    e.waitUntil(fresh.catch(() => {}));
    return Promise.race([fresh.then(r => r.ok ? r : hit).catch(() => hit), new Promise(res => setTimeout(() => res(hit), 4000))]);
  }));
});
