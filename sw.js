// Bộ nhớ đệm để app mở được cả khi mất mạng. Đổi VERSION mỗi lần cập nhật code.
const VERSION = "tvtl-v1.9.3";
const SHELL = ["./", "index.html", "styles.css", "manifest.webmanifest",
  "js/app.js", "js/tree.js", "js/report-xlsx.js", "js/version.js", "vendor/exceljs.min.js", "js/store.js", "js/config.js", "js/categories.js", "js/util.js", "js/analysis.js", "js/importer.js", "js/report.js", "js/sample.js",
  "vendor/xlsx.full.min.js", "vendor/chart.umd.min.js", "vendor/jspdf.umd.min.js", "vendor/jspdf.plugin.autotable.min.js", "vendor/pdf.min.js", "vendor/pdf.worker.min.js",
  "fonts/EBGaramond-Regular.ttf", "fonts/EBGaramond-SemiBold.ttf", "fonts/EBGaramond-Bold.ttf",
  "icons/book-icon-192.png", "icons/book-icon-512.png", "icons/book-apple-touch-icon.png"];
self.addEventListener("message", e => { if (e.data === "skipWaiting") self.skipWaiting(); });
self.addEventListener("install", e => { e.waitUntil(caches.open(VERSION).then(c => c.addAll(SHELL)).then(() => self.skipWaiting())); });
self.addEventListener("activate", e => { e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== VERSION).map(k => caches.delete(k)))).then(() => self.clients.claim())); });
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url);
  if (e.request.method !== "GET") return;
  if (u.origin === location.origin) {
    // code của app: mạng trước (luôn lấy bản mới), mất mạng thì dùng bản đệm
    // luôn hỏi lại máy chủ (bỏ qua bộ nhớ đệm HTTP) để có bản mới ngay
    e.respondWith(fetch(e.request.url, { cache: "no-cache", credentials: "same-origin" }).then(r => { const cp = r.clone(); caches.open(VERSION).then(c => c.put(e.request, cp)); return r; }).catch(() => caches.match(e.request, { ignoreSearch: true })));
  } else if (u.hostname === "www.gstatic.com") {
    e.respondWith(caches.match(e.request).then(m => m || fetch(e.request).then(r => { const cp = r.clone(); caches.open(VERSION).then(c => c.put(e.request, cp)); return r; })));
  }
});
