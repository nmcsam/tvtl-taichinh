import { state, subscribe, initStore, api, can, ROLES } from "./store.js";
import { actual, plan, planIncomes, openBefore, variance, alerts, periodOf, balanceAfter, yearSeries, bumpCache, catName, openingOf } from "./analysis.js";
import { readExcel, readPdf, rowsToItems, classify, autoMap, FIELD_LABELS } from "./importer.js";
import { buildReport } from "./report.js";
import { exportReportXlsx } from "./report-xlsx.js";
import { makeRows, htmlTable, enableDrag, lineSpec, GUT } from "./tree.js";
import { circLetter, circNum, $, $$, esc, norm, money, moneyD, signed, pct, pctStr, todayStr, ymOf, addMonths, monthLabel, monthShort, dmy, monthsBetween, uid, toast, compressImage, download, parseAmount } from "./util.js";
import { makeSample } from "./sample.js";
import { APP_VERSION } from "./version.js";

// ---------- biểu tượng ----------
const I = {
  home: '<path d="M3 11l9-7 9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/>',
  list: '<path d="M8 6h13M8 12h13M8 18h13"/><circle cx="4" cy="6" r="1"/><circle cx="4" cy="12" r="1"/><circle cx="4" cy="18" r="1"/>',
  upload: '<path d="M12 16V4"/><path d="M7 9l5-5 5 5"/><path d="M4 16v4h16v-4"/>',
  chart: '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
  wallet: '<rect x="3" y="6" width="18" height="14" rx="2"/><path d="M16 13h2"/><path d="M3 10h18"/><path d="M6 6l9-3 2 3"/>',
  file: '<path d="M14 3H6v18h12V7z"/><path d="M14 3v4h4"/><path d="M9 13h6M9 17h6"/>',
  gear: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>',
  more: '<circle cx="5" cy="12" r="1.3"/><circle cx="12" cy="12" r="1.3"/><circle cx="19" cy="12" r="1.3"/>',
  left: '<path d="M15 6l-6 6 6 6"/>', right: '<path d="M9 6l6 6-6 6"/>',
  plus: '<path d="M12 5v14M5 12h14"/>', download: '<path d="M12 4v12"/><path d="M7 11l5 5 5-5"/><path d="M4 20h16"/>',
};
const circ = id => esc(circLetter(id));
const svg = (k, cls = "") => `<svg viewBox="0 0 24 24" class="${cls}" aria-hidden="true">${I[k]}</svg>`;

const NAV = [
  { id: "tong-quan", label: "Tổng quan", icon: "home" },
  { id: "giao-dich", label: "Giao dịch", icon: "list" },
  { id: "bien-dong", label: "Biến động", icon: "chart" },
  { id: "ngan-sach", label: "Ngân sách", icon: "wallet" },
  { id: "bao-cao", label: "Báo cáo", icon: "file" },
  { id: "cai-dat", label: "Cài đặt", icon: "gear" },
];
const BOTTOM = ["tong-quan", "giao-dich", "bien-dong", "bao-cao", "khac"];

const ui = { ym: ymOf(todayStr()), pkind: "thang", f: { type: "", cat: "", status: "", q: "" }, sel: new Set(), imp: null, charts: [], mobile: matchMedia("(max-width: 820px)").matches };
// số tiền gõ tay (đồng, không có phần thập phân): chỉ lấy chữ số
const vnd = x => Number(String(x ?? "").replace(/\D/g, "")) || 0;
const role = () => state.me?.role || "xem";


// ---------- giao diện: cỡ chữ, màu, nền (lưu trên từng máy) + cỡ chữ riêng từng trang (Aa) ----------
const PREF_KEY = "tvtl-ui-v1";
export const UI_SIZES = { nho: ["Nhỏ", 0.9], vua: ["Vừa", 1], lon: ["Lớn", 1.12], ratlon: ["Rất lớn", 1.25] };
export const UI_ACCENTS = { nghe: ["Nghệ", "#b8651b", "#8f4c12", "#f6e6d3"], go: ["Nâu gỗ", "#7a4e2d", "#5c3a20", "#efe4da"], la: ["Xanh lá", "#2e7d4f", "#215c3a", "#e1f0e7"], bien: ["Xanh biển", "#2f6f8f", "#22536b", "#e0edf3"], tim: ["Tím", "#6a4c93", "#4f386e", "#ece6f4"] };
export const UI_BGS = { kem: ["Giấy kem", "#f6f1e7", "#fffdf8", "#e4d9c6", "#efe7d8"], trang: ["Trắng", "#f3f3f3", "#ffffff", "#e2e2e2", "#eeeeee"], xam: ["Xám nhạt", "#e8eaed", "#fafbfc", "#d5d9de", "#e7eaee"], xanh: ["Xanh nhạt", "#edf3f0", "#fbfdfc", "#d3e2da", "#e5eee9"] };
const prefs = (() => { try { return { size: "vua", accent: "nghe", bg: "kem", page: {}, ...JSON.parse(localStorage.getItem(PREF_KEY) || "{}") }; } catch (e) { return { size: "vua", accent: "nghe", bg: "kem", page: {} }; } })();
function savePrefs() { try { localStorage.setItem(PREF_KEY, JSON.stringify(prefs)); } catch (e) {} applyPrefs(); }
function pageScale() { const r = (location.hash.replace(/^#\/?/, "") || "tong-quan").split("?")[0]; return prefs.page[r] || 1; }
function applyPrefs() {
  const st = document.documentElement.style;
  const a = UI_ACCENTS[prefs.accent] || UI_ACCENTS.nghe, b = UI_BGS[prefs.bg] || UI_BGS.kem;
  st.setProperty("--accent", a[1]); st.setProperty("--accent-ink", a[2]); st.setProperty("--accent-soft", a[3]);
  st.setProperty("--bg", b[1]); st.setProperty("--surface", b[2]); st.setProperty("--line", b[3]); st.setProperty("--line2", b[4]);
  const base = (ui.mobile ? 16 : 17) * (UI_SIZES[prefs.size] || UI_SIZES.vua)[1] * pageScale();
  st.fontSize = base.toFixed(2) + "px";
  document.querySelector('meta[name="theme-color"]')?.setAttribute("content", a[1]);
}

// ---------- khởi động ----------
let deferredInstall = null;
addEventListener("beforeinstallprompt", e => { e.preventDefault(); deferredInstall = e; });
let swReg = null;
if ("serviceWorker" in navigator && location.protocol !== "file:") {
  const hadController = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register("sw.js", { updateViaCache: "none" }).then(r => { swReg = r; r.update().catch(() => {}); }).catch(() => {});
  // có bản mới → tự tải lại một lần
  let reloaded = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => { if (hadController && !reloaded) { reloaded = true; flushNow(); setTimeout(() => location.reload(), 300); } });
}
async function checkUpdate() {
  try {
    if (swReg) await swReg.update();
    const t = await (await fetch("js/version.js?x=" + Date.now(), { cache: "no-store" })).text();
    const v = (t.match(/APP_VERSION = "([^"]+)"/) || [])[1];
    if (v && v !== APP_VERSION) { flushNow(); toast(`Đang cập nhật lên phiên bản ${v}…`); setTimeout(() => location.reload(), 800); }
    else toast(`Đang dùng bản mới nhất (${APP_VERSION})`);
  } catch (e) { toast("Không kiểm tra được (mất mạng?)"); }
}
matchMedia("(max-width: 820px)").addEventListener("change", e => { ui.mobile = e.matches; render(); });
addEventListener("hashchange", () => render());
// Tự lưu (1.9.1): trang đang mở đăng ký ui.flush (ghi ngay số đang gõ dở) và ui.onLeave (hỏi khi rời trang).
// Gọi khi chuyển trang / đổi tháng (trong render), ẩn app, đóng tab, tải lại để cập nhật.
const flushNow = () => { try { ui.flush && ui.flush(); } catch (e) { console.error(e); } };
addEventListener("pagehide", flushNow);
document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") flushNow(); });
addEventListener("beforeunload", e => { flushNow(); if (ui.catDirty) { e.preventDefault(); e.returnValue = ""; } });

let started = false;
window.addEventListener("DOMContentLoaded", start);
if (document.readyState !== "loading") start();
async function start() {
  if (started) return; started = true;
  applyPrefs();
  try {
    await initStore(me => { if (!me) renderAuth(); else if (me.role === "cho") renderWaiting(); else render(); });
  } catch (e) { $("#app").innerHTML = `<div class="boot">Không khởi động được: ${esc(e.message)}</div>`; }
  subscribe(() => { bumpCache(); if (state.me && state.me.role !== "cho" && livePage()) render(true); });
}
const route = () => (location.hash.replace(/^#\/?/, "") || "tong-quan").split("?")[0];
function livePage() { return ["tong-quan", "giao-dich", "bien-dong", "khac"].includes(route()) && !$(".modal-bg"); }

// ---------- khung ----------
function shell(title, tools, body, actions = "") {
  const r = route();
  const navHtml = NAV.map(n => `<a class="nav-item ${r === n.id ? "active" : ""}" href="#/${n.id}">${svg(n.icon)}<span>${n.label}</span></a>`).join("");
  const bottom = BOTTOM.map(id => {
    const n = id === "khac" ? { id, label: "Khác", icon: "more" } : NAV.find(x => x.id === id);
    const act = r === id || (id === "khac" && ["ngan-sach", "cai-dat", "khac"].includes(r));
    return `<a class="nav-item ${act ? "active" : ""}" href="#/${n.id}">${svg(n.icon)}<span>${n.label}</span></a>`;
  }).join("");
  return `<div class="shell">
    <nav class="side"><div class="brand"><img src="icons/book-icon-192.png" alt=""><div><b>Tài chính TVTL</b><span>${esc(state.settings.org)}</span></div></div>
      ${navHtml}<div class="spacer"></div><div class="who">${esc(state.me?.name || "")}<br>${esc(ROLES[role()] || "")}<br><button class="ver-link" data-ver>Phiên bản ${APP_VERSION}</button></div></nav>
    <main class="main">
      ${state.mode === "local" ? `<div class="demo-banner">Chế độ dùng thử: dữ liệu chỉ lưu trên trình duyệt của máy này. Cấu hình Firebase để dùng chung nhiều người (xem HUONG-DAN).</div>` : ""}
      <div class="topbar">${ui.back && route() !== ui.back.route ? `<button class="btn back-btn" id="go-back">${svg("left")}Quay lại ${esc((NAV.find(n => n.id === ui.back.route) || {}).label || "")}</button>` : ""}<h1>${title}</h1>${tools || ""}<span class="tb-spacer"></span>${actions ? `<div class="tb-actions">${actions}</div>` : ""}<div class="aa-wrap"><button class="btn icon aa-btn" id="aa" title="Cỡ chữ trang này" aria-label="Cỡ chữ trang này">Aa</button><div class="aa-pop hidden" id="aa-pop"><span class="small muted">Cỡ chữ trang này</span><div class="aa-row"><button class="btn" data-aa="-1">A−</button><button class="btn" data-aa="0">${Math.round(pageScale() * 100)}%</button><button class="btn" data-aa="1">A+</button></div></div></div></div>
      ${body}
    </main>
    <nav class="bottom-nav">${bottom}</nav></div>`;
}
function monthPicker() {
  return `<div class="month-pick"><button data-mp="-1" aria-label="Tháng trước">${svg("left", "ico")}</button>
    <label class="label">${["bien-dong", "bao-cao"].includes(route()) ? periodOf(ui.pkind, ui.ym).label : monthLabel(ui.ym)}<input type="month" value="${ui.ym}" data-mp-input></label>
    <button data-mp="1" aria-label="Tháng sau">${svg("right", "ico")}</button></div>`;
}
function bindMonthPicker(root) {
  $$("[data-mp]", root).forEach(b => b.onclick = () => {
    const step = route() === "bien-dong" || route() === "bao-cao" ? { thang: 1, quy: 3, nam: 12 }[ui.pkind] : 1;
    setYm(addMonths(ui.ym, Number(b.dataset.mp) * step));
  });
  const inp = $("[data-mp-input]", root);
  if (inp) { inp.onchange = () => inp.value && setYm(inp.value); inp.parentElement.onclick = e => { e.preventDefault(); try { inp.showPicker(); } catch (_) { inp.focus(); } }; }
}
async function setYm(v) { ui.ym = v; await api.ensureYear(Number(v.slice(0, 4)) - 1); render(); }

function render(live = false) {
  if (!state.me || state.me.role === "cho") return;
  ui.charts.forEach(c => c.destroy()); ui.charts = [];
  applyPrefs();
  const r = route();
  if (ui.back && r !== "giao-dich" && r !== ui.back.route) ui.back = null;
  const page = PAGES[r === "nhap-lieu" ? "giao-dich" : r] || PAGES["tong-quan"];
  const y = live ? scrollY : 0;
  const keepFocus = live && document.activeElement && document.activeElement.id;
  // ghi ngay số đang gõ dở trước khi dựng lại trang; rời trang thì hỏi việc chưa lưu (Danh mục)
  const leave = ui.onLeave; flushNow(); ui.flush = null; ui.onLeave = null;
  if (!live && leave) { try { leave(); } catch (e) { console.error(e); } }
  if (!live) ui.catDirty = false;
  $("#app").innerHTML = page.html();
  bindMonthPicker($("#app"));
  bindAa($("#app"));
  const gb = $("#go-back"); if (gb) gb.onclick = () => { const b = ui.back; ui.back = null; ui.f.cat = ""; ui.restoreY = b.y || 0; location.hash = "#/" + b.route; };
  $$("[data-ver]").forEach(b => b.onclick = checkUpdate);
  page.bind && page.bind($("#app"));
  if (live) { scrollTo(0, y); if (keepFocus && $("#" + keepFocus)) { const el = $("#" + keepFocus); el.focus(); if (el.setSelectionRange && el.value) el.setSelectionRange(el.value.length, el.value.length); } }
  else if (ui.restoreY != null) { const ry = ui.restoreY; ui.restoreY = null; requestAnimationFrame(() => scrollTo(0, ry)); }
  else scrollTo(0, 0);
}

function bindAa(root) {
  const b = $("#aa", root), pop = $("#aa-pop", root); if (!b) return;
  b.onclick = e => { e.stopPropagation(); pop.classList.toggle("hidden"); };
  pop.onclick = e => e.stopPropagation();
  document.onclick = () => pop.classList.add("hidden");
  $$("[data-aa]", pop).forEach(x => x.onclick = () => {
    const d = Number(x.dataset.aa), cur = pageScale();
    const next = d === 0 ? 1 : Math.min(1.6, Math.max(0.7, Math.round((cur + d * 0.1) * 10) / 10));
    if (next === 1) delete prefs.page[route()]; else prefs.page[route()] = next;
    savePrefs(); $("[data-aa=\"0\"]", pop).textContent = Math.round(next * 100) + "%";
  });
}

// ================= TỔNG QUAN =================
const PAGES = {};
PAGES["tong-quan"] = {
  html() {
    const P = periodOf("thang", ui.ym);
    const a = actual([ui.ym]), p = actual([addMonths(ui.ym, -1)]), pl = plan([ui.ym]);
    const net = a.thu - a.chi, pnet = p.thu - p.chi, bal = balanceAfter(ui.ym);
    const y = ui.ym.slice(0, 4);
    const lk = actual(monthsBetween(`${y}-01`, ui.ym));
    const al = alerts(P);
    const pending = [...state.tx.values()].filter(t => ymOf(t.date) <= ui.ym && t.status === "cho").length;
    const delta = (c, b) => { const d = pct(c, b); return d === null ? "" : `${pctStr(d)} so với tháng trước`; };
    const stat = (lbl, val, sub, cls = "") => `<div class="card stat"><div class="lbl">${lbl}</div><div class="val ${cls}">${val}</div><div class="sub">${sub}</div></div>`;
    // chi theo nhóm
    const s = state.settings;
    const gsum = s.groups.map(g => ({ g, v: s.cats.filter(c => c.g === g.id).reduce((x, c) => x + (a.cat[c.id] || 0), 0) }));
    const gmax = Math.max(1, ...gsum.map(x => x.v));
    return shell("Tổng quan", monthPicker(), `
      <div class="grid k4">
        ${stat("Thu trong tháng", money(a.thu), [delta(a.thu, p.thu), pl.has ? `KH ${money(pl.thu)}` : ""].filter(Boolean).join(" · ") || "&nbsp;")}
        ${stat("Chi trong tháng", money(a.chi), [delta(a.chi, p.chi), pl.has ? `KH ${money(pl.chi)}` : ""].filter(Boolean).join(" · ") || "&nbsp;")}
        ${stat(`Cân đối tháng <span class="badge ${net >= 0 ? "pos" : "neg"}">${net >= 0 ? "DƯ" : "THÂM"}</span>`, signed(net), `Tháng trước ${signed(pnet)}`, net >= 0 ? "pos" : "neg")}
        ${stat("Số dư quỹ cuối tháng", money(bal), `Lũy kế năm ${y}: ${signed(lk.thu - lk.chi)}`, bal >= 0 ? "" : "neg")}
      </div>
      <div class="grid k2" style="margin-top:var(--gap)">
        <div class="card"><div class="card-head"><h2>Thu chi năm ${y}</h2></div>
          <div class="legend"><span><i style="background:var(--thu)"></i>Thu</span><span><i style="background:var(--chi)"></i>Chi</span><span><i class="line" style="background:var(--bal)"></i>Cân đối</span></div>
          <div class="chart-box"><canvas id="c-year" aria-label="Biểu đồ thu chi theo tháng"></canvas></div></div>
        <div class="card"><div class="card-head"><h2>Cảnh báo ${monthLabel(ui.ym).toLowerCase()}</h2><a href="#/bien-dong">Xem biến động</a></div>
          ${alertsHtml(al.slice(0, 6))}${al.length > 6 ? `<p class="muted small">… và ${al.length - 6} cảnh báo khác.</p>` : ""}</div>
      </div>
      <div class="grid k2" style="margin-top:var(--gap)">
        <div class="card"><h2>Chi theo nhóm</h2><div class="bars">
          ${gsum.map(x => `<div class="bar-row"><span>${circLetter(x.g.id)} ${esc(x.g.name)}</span><div class="track"><div class="fill" style="width:${x.v / gmax * 100}%"></div></div><span class="right">${money(x.v)}</span></div>`).join("")}
        </div></div>
        <div class="card"><h2>Cần xử lý</h2>
          ${pending ? `<p><span class="badge warn">${pending}</span> giao dịch đang chờ duyệt hoặc chưa phân loại.</p><a class="btn" href="#/giao-dich?status=cho">Xem và duyệt</a>` : `<p class="muted">Không có giao dịch nào chờ duyệt.</p>`}
          ${!pl.has ? `<p class="muted">Tháng này chưa có ngân sách kế hoạch. <a href="#/ngan-sach">Lập ngân sách</a></p>` : ""}
        </div>
      </div>`);
  },
  bind() {
    const ser = yearSeries(ui.ym.slice(0, 4));
    const ctx = $("#c-year"); if (!ctx || !window.Chart) return;
    const css = getComputedStyle(document.documentElement);
    const c = v => css.getPropertyValue(v).trim();
    ui.charts.push(new Chart(ctx, {
      data: {
        labels: ser.map(x => "T" + Number(x.m.slice(5))),
        datasets: [
          { type: "bar", label: "Thu", data: ser.map(x => x.thu), backgroundColor: c("--thu"), borderRadius: 4, borderSkipped: "bottom", categoryPercentage: .72, barPercentage: .9 },
          { type: "bar", label: "Chi", data: ser.map(x => x.chi), backgroundColor: c("--chi"), borderRadius: 4, borderSkipped: "bottom", categoryPercentage: .72, barPercentage: .9 },
          { type: "line", label: "Cân đối", data: ser.map(x => x.net), borderColor: c("--bal"), backgroundColor: c("--bal"), borderWidth: 2, pointRadius: 4, pointHoverRadius: 6, tension: .25 },
        ],
      },
      options: {
        maintainAspectRatio: false, animation: { duration: 300 }, interaction: { mode: "index", intersect: false },
        plugins: { legend: { display: false }, tooltip: { callbacks: { label: i => `${i.dataset.label}: ${money(i.raw)} đ` } } },
        scales: {
          x: { grid: { display: false }, ticks: { font: { family: "EBG", size: 13 } } },
          y: { grid: { color: "#efe7d8" }, border: { display: false }, ticks: { font: { family: "EBG", size: 12 }, callback: v => (v / 1e6).toLocaleString("vi-VN") + " tr" } },
        },
      },
    }));
  },
};
function alertsHtml(al) {
  if (!al.length) return `<p class="muted">Không có biến động bất thường.</p>`;
  return `<div class="alerts">${al.map(a => `<div class="alert ${a.level === "neg" ? "neg" : ""}"><span class="ico">!</span><div><b>${esc(a.title)}</b>: ${esc(a.text)}</div></div>`).join("")}</div>`;
}

// ================= GIAO DỊCH =================
PAGES["giao-dich"] = {
  html() {
    const qs = new URLSearchParams(location.hash.split("?")[1] || "");
    if (qs.get("status")) { ui.f.status = qs.get("status"); history.replaceState(null, "", "#/giao-dich"); }
    if (qs.get("cat")) { ui.f.cat = qs.get("cat"); ui.f.type = ""; history.replaceState(null, "", "#/giao-dich"); }
    const list = filtered();
    const tt = list.filter(t => t.type === "thu").reduce((a, t) => a + t.amount, 0), tc = list.filter(t => t.type === "chi").reduce((a, t) => a + t.amount, 0);
    const s = state.settings;
    const catOpts = `<option value="">Tất cả mục</option><optgroup label="Thu">${s.incomeCats.map(c => `<option value="${c.id}" ${ui.f.cat === c.id ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</optgroup>` +
      s.groups.map(g => `<optgroup label="${circLetter(g.id)} ${esc(g.name)}">${s.cats.filter(c => c.g === g.id).map(c => `<option value="${c.id}" ${ui.f.cat === c.id ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</optgroup>`).join("") +
      `<option value="chuyen" ${ui.f.cat === "chuyen" ? "selected" : ""}>Chuyển quỹ</option>`;
    const tools = monthPicker();
    const actions = can.write(role()) ? `<label class="btn" for="bank-file">${svg("upload")}Nhập sao kê</label><input type="file" id="bank-file" accept=".xlsx,.xls,.csv,.pdf,application/pdf" hidden><button class="btn primary" id="new-tx">${svg("plus")}Lập phiếu</button>` : "";
    const bulk = can.approve(role()) ? `<div class="preview-tools" id="bulk" ${ui.sel.size ? "" : 'style="display:none"'}><b>${ui.sel.size} đã chọn</b><select class="select" id="bulk-cat" style="width:260px"><option value="">Gán vào mục…</option>${s.groups.map(g => `<optgroup label="${circLetter(g.id)} ${esc(g.name)}">${s.cats.filter(c => c.g === g.id && c.active !== false).map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join("")}</optgroup>`).join("")}</select><button class="btn" id="bulk-apply">Gán mục</button><button class="btn" id="bulk-ok">Duyệt</button><button class="btn ghost" id="bulk-clear">Bỏ chọn</button></div>` : "";
    const body = !list.length ? `<div class="empty">Không có giao dịch nào phù hợp.</div>` : ui.mobile ?
      `<div class="tx-list">${list.map(t => `<div class="tx" data-id="${t.id}"><div class="d">${dmy(t.date)} · ${esc(catName(t.cat, t.type))}</div><div class="amt ${t.type === "thu" ? "pos" : t.type === "chi" ? "" : "muted"}">${t.type === "thu" ? "+" : t.type === "chi" ? "−" : ""}${money(t.amount)}</div><div class="desc">${esc(t.desc || "(không có nội dung)")}</div><div class="meta">${t.status === "cho" ? '<span class="badge warn">Chờ duyệt</span>' : ""}${t.hasReceipt ? '<span class="badge">Có chứng từ</span>' : ""}</div></div>`).join("")}</div>` :
      `<div class="table-wrap"><table class="t"><thead><tr>${can.approve(role()) ? '<th style="width:36px"><input type="checkbox" id="sel-all"></th>' : ""}<th>Ngày</th><th>Nội dung</th><th>Mục</th><th class="num">Thu (đ)</th><th class="num">Chi (đ)</th><th>Trạng thái</th></tr></thead><tbody>
        ${list.map(t => `<tr class="click" data-id="${t.id}">${can.approve(role()) ? `<td><input type="checkbox" class="sel" data-sel="${t.id}" ${ui.sel.has(t.id) ? "checked" : ""}></td>` : ""}<td class="nowrap">${dmy(t.date)}</td><td class="desc-cell" title="${esc(t.desc || "")}">${t.hasReceipt ? '<span class="badge">CT</span> ' : ""}${esc(t.desc || "")}</td><td>${esc(catName(t.cat, t.type))}</td><td class="num pos">${t.type === "thu" ? money(t.amount) : ""}</td><td class="num">${t.type === "chi" ? money(t.amount) : t.type === "chuyen" ? `<span class="muted">${money(t.amount)}</span>` : ""}</td><td>${t.status === "cho" ? '<span class="badge warn">Chờ duyệt</span>' : '<span class="badge pos">Đã duyệt</span>'}</td></tr>`).join("")}
      </tbody></table></div>`;
    return shell("Giao dịch", tools, `${ui.imp ? importPreview() : ""}
      <div class="card" ${ui.imp ? 'style="margin-top:var(--gap)"' : ""}>
        <div class="row wrap">
          <div class="seg" id="f-type">${[["", "Tất cả"], ["thu", "Thu"], ["chi", "Chi"], ["chuyen", "Chuyển quỹ"]].map(([v, l]) => `<button data-v="${v}" class="${ui.f.type === v ? "on" : ""}">${l}</button>`).join("")}</div>
          <select class="select" id="f-cat">${catOpts}</select>
          <select class="select" id="f-status"><option value="">Mọi trạng thái</option><option value="cho" ${ui.f.status === "cho" ? "selected" : ""}>Chờ duyệt</option><option value="duyet" ${ui.f.status === "duyet" ? "selected" : ""}>Đã duyệt</option></select>
          <input class="input" id="f-q" placeholder="Tìm nội dung, số tiền…" value="${esc(ui.f.q)}">
        </div>
        <div class="sumrow">
          <div><span>Số giao dịch</span><b>${list.length}</b></div>
          <div><span>Tổng thu (đồng)</span><b class="pos">${money(tt)}</b></div>
          <div><span>Tổng chi (đồng)</span><b>${money(tc)}</b></div>
          <div><span>Thu − Chi (đồng)</span><b class="${tt - tc < 0 ? "neg" : "pos"}">${signed(tt - tc)}</b></div>
        </div>${ui.f.status === "cho" ? '<p class="muted small" style="margin:6px 0 0">Đang lọc: chờ duyệt (mọi tháng)</p>' : ""}
        ${bulk}
        <div style="margin-top:12px">${body}</div>
      </div>`, actions);
  },
  bind(root) {
    $$("#f-type button", root).forEach(b => b.onclick = () => { ui.f.type = b.dataset.v; render(); });
    $("#f-cat", root).onchange = e => { ui.f.cat = e.target.value; render(); };
    $("#f-status", root).onchange = e => { ui.f.status = e.target.value; render(); };
    let qt; $("#f-q", root).oninput = e => { clearTimeout(qt); qt = setTimeout(() => { ui.f.q = e.target.value; render(true); }, 250); };
    $("#new-tx", root) && ($("#new-tx", root).onclick = () => txModal(null));
    const bf = $("#bank-file", root); if (bf) bf.onchange = () => { if (bf.files[0]) loadBank(bf.files[0]); bf.value = ""; };
    bindImport(root);
    $$("[data-id]", root).forEach(el => el.onclick = e => { if (e.target.closest("input")) return; txModal(state.tx.get(el.dataset.id)); });
    $$(".sel", root).forEach(c => c.onchange = () => { c.checked ? ui.sel.add(c.dataset.sel) : ui.sel.delete(c.dataset.sel); render(true); });
    const all = $("#sel-all", root);
    if (all) all.onchange = () => { filtered().forEach(t => all.checked ? ui.sel.add(t.id) : ui.sel.delete(t.id)); render(true); };
    if ($("#bulk", root)) {
      $("#bulk-clear", root).onclick = () => { ui.sel.clear(); render(true); };
      $("#bulk-ok", root).onclick = async () => { await api.batchTx([], [...ui.sel].map(id => [id, { status: "duyet" }])); toast(`Đã duyệt ${ui.sel.size} giao dịch`); ui.sel.clear(); };
      $("#bulk-apply", root).onclick = async () => {
        const c = $("#bulk-cat", root).value; if (!c) return toast("Chọn mục trước");
        const ids = [...ui.sel].filter(id => state.tx.get(id)?.type === "chi");
        await api.batchTx([], ids.map(id => [id, { cat: c, status: "duyet" }])); toast(`Đã gán ${ids.length} giao dịch chi`); ui.sel.clear();
      };
    }
  },
};
function filtered() {
  const q = norm(ui.f.q), qn = ui.f.q.replace(/\D/g, "");
  return [...state.tx.values()].filter(t => {
    if (ui.f.status !== "cho" && ymOf(t.date) !== ui.ym) return false;
    if (ui.f.status && t.status !== ui.f.status) return false;
    if (ui.f.type && t.type !== ui.f.type) return false;
    if (ui.f.cat && (ui.f.cat === "chuyen" ? t.type !== "chuyen" : t.cat !== ui.f.cat)) return false;
    if (q && !norm(t.desc + " " + (t.party || "") + " " + catName(t.cat, t.type)).includes(q) && !(qn.length >= 3 && String(t.amount).includes(qn))) return false;
    return true;
  }).sort((a, b) => b.date.localeCompare(a.date) || (b.createdAt || 0) - (a.createdAt || 0));
}

// ---------- hộp thoại phiếu thu/chi ----------
function catSelect(type, val, id = "m-cat") {
  const s = state.settings;
  if (type === "chuyen") return `<select class="select" id="${id}"><option value="chuyen">Chuyển quỹ (rút / nộp tiền mặt)</option></select>`;
  if (type === "thu") return `<select class="select" id="${id}">${s.incomeCats.filter(c => c.active !== false || c.id === val).map(c => `<option value="${c.id}" ${c.id === val ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</select>`;
  return `<select class="select" id="${id}">${s.groups.map(g => `<optgroup label="${circLetter(g.id)} ${esc(g.name)}">${s.cats.filter(c => c.g === g.id && (c.active !== false || c.id === val)).map(c => `<option value="${c.id}" ${c.id === val ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</optgroup>`).join("")}</select>`;
}
function txModal(t, presetType = "chi") {
  const isNew = !t;
  const ro = !can.write(role()) || (!isNew && role() === "thuquy" && t.status !== "cho");
  t = t || { date: todayStr(), type: presetType, amount: "", cat: presetType === "thu" ? "cung_duong" : "vat_thuc", method: "tm", desc: "", party: "", status: "cho", source: "phieu" };
  let type = t.type, receiptData = null;
  const root = $("#modal-root");
  const draw = () => {
    root.innerHTML = `<div class="modal-bg"><div class="modal" role="dialog" aria-modal="true">
      <div class="modal-head"><h2>${isNew ? "Lập phiếu" : t.source === "saoke" ? "Giao dịch từ sao kê" : "Phiếu " + (t.type === "thu" ? "thu" : "chi")}</h2><button class="btn icon modal-x" id="m-x" aria-label="Đóng">×</button></div>
      <div class="stack" style="gap:12px">
        <div class="seg" id="m-type">${[["chi", "Chi"], ["thu", "Thu"], ["chuyen", "Chuyển quỹ"]].map(([v, l]) => `<button type="button" data-v="${v}" class="${type === v ? "on" : ""}" ${ro ? "disabled" : ""}>${l}</button>`).join("")}</div>
        <div class="row"><div class="field"><label>Ngày</label><input class="input" type="date" id="m-date" value="${t.date}" ${ro ? "disabled" : ""}></div>
          <div class="field"><label>Số tiền (đ)</label><input class="input" id="m-amt" inputmode="numeric" value="${t.amount ? money(t.amount) : ""}" ${ro || t.source === "saoke" ? "disabled" : ""}></div></div>
        <div class="field"><label>Mục</label>${catSelect(type, t.cat)}</div>
        <div class="row"><div class="field"><label>Hình thức</label><select class="select" id="m-method" ${ro || t.source === "saoke" ? "disabled" : ""}><option value="tm" ${t.method === "tm" ? "selected" : ""}>Tiền mặt</option><option value="ck" ${t.method === "ck" ? "selected" : ""}>Chuyển khoản</option></select></div>
          <div class="field"><label>${type === "thu" ? "Người nộp" : "Người nhận"}</label><input class="input" id="m-party" value="${esc(t.party || "")}" ${ro ? "disabled" : ""}></div></div>
        <div class="field"><label>Nội dung</label><textarea class="input" id="m-desc" ${ro ? "disabled" : ""}>${esc(t.desc || "")}</textarea></div>
        ${t.ref ? `<p class="muted small" style="margin:0">Số tham chiếu: ${esc(t.ref)}${t.bankKey && t.source === "phieu" ? " · đã khớp sao kê" : ""}</p>` : ""}
        <div class="field"><label>Ảnh chứng từ / hóa đơn</label>
          <div id="m-rc">${t.hasReceipt ? '<span class="muted small">Đang tải ảnh…</span>' : ""}</div>
          ${ro ? "" : `<input class="input" type="file" accept="image/*" capture="environment" id="m-file" style="padding-top:9px">`}</div>
        ${can.approve(role()) ? `<label class="small"><input type="checkbox" id="m-ok" ${t.status === "duyet" || isNew ? "checked" : ""}> Đã duyệt</label>` : ""}
      </div>
      <div class="actions">
        ${!isNew && can.del(role()) ? `<button class="btn danger" id="m-del">Xóa</button>` : ""}
        <button class="btn" id="m-cancel">${ro ? "Đóng" : "Hủy"}</button>
        ${ro ? "" : `<button class="btn primary" id="m-save">Lưu</button>`}
      </div></div></div>`;
    $$("#m-type button").forEach(b => b.onclick = () => { snapshot(); type = b.dataset.v; t.cat = type === "thu" ? "cung_duong" : type === "chuyen" ? "chuyen" : (t.cat && state.settings.cats.some(c => c.id === t.cat) ? t.cat : "vat_thuc"); draw(); });
    const amt = $("#m-amt"); amt.oninput = () => { const v = vnd(amt.value); amt.value = v ? money(v) : ""; };
    $("#m-cancel").onclick = close; $("#m-x").onclick = close;
    $(".modal-bg").onclick = e => { if (e.target.classList.contains("modal-bg")) close(); };
    if (t.hasReceipt && !receiptData) api.getReceipt(t.id).then(d => { if (d && $("#m-rc")) $("#m-rc").innerHTML = `<img class="receipt-img" src="${d}" alt="Chứng từ">`; });
    if (receiptData) $("#m-rc").innerHTML = `<img class="receipt-img" src="${receiptData}" alt="Chứng từ">`;
    $("#m-file") && ($("#m-file").onchange = async e => { const f = e.target.files[0]; if (!f) return; receiptData = await compressImage(f); $("#m-rc").innerHTML = `<img class="receipt-img" src="${receiptData}" alt="Chứng từ">`; });
    $("#m-del") && ($("#m-del").onclick = async () => { if (!confirm("Xóa giao dịch này?")) return; await api.deleteTx(t.id); close(); toast("Đã xóa"); });
    $("#m-save") && ($("#m-save").onclick = save);
  };
  const snapshot = () => { t.date = $("#m-date").value; t.amount = vnd($("#m-amt").value); t.cat = $("#m-cat").value; t.method = $("#m-method").value; t.party = $("#m-party").value; t.desc = $("#m-desc").value; };
  const close = () => { root.innerHTML = ""; if (livePage()) render(true); };
  async function save() {
    snapshot();
    if (!t.date) return toast("Chưa nhập ngày");
    if (!t.amount) return toast("Chưa nhập số tiền");
    const rec = { date: t.date, type, amount: t.amount, cat: type === "chuyen" ? "chuyen" : t.cat, method: t.method, party: t.party.trim(), desc: t.desc.trim(),
      status: can.approve(role()) ? ($("#m-ok")?.checked ? "duyet" : "cho") : "cho" };
    try {
      $("#m-save").disabled = true;
      let id = t.id;
      if (isNew) id = await api.addTx({ ...rec, source: "phieu", hasReceipt: !!receiptData, id: uid() });
      else await api.updateTx(id, { ...rec, ...(receiptData ? { hasReceipt: true } : {}) });
      if (receiptData) await api.putReceipt(id, receiptData);
      close(); toast(isNew ? "Đã lập phiếu" : "Đã lưu");
    } catch (e) { toast("Lỗi: " + e.message, 5000); $("#m-save").disabled = false; }
  }
  draw();
}

// ================= NHẬP LIỆU =================
function importPreview() {
    const imp = ui.imp;
    let pv = "";
    if (imp) {
      const sel = imp.rows.filter(r => r.include);
      const st = sel.reduce((a, r) => (a[r.type] = (a[r.type] || 0) + r.amount, a), {});
      const months = [...new Set(imp.rows.map(r => ymOf(r.date)))].sort();
      const mapUi = imp.kind === "excel" ? `<details ${imp.rows.length ? "" : "open"}><summary class="small" style="cursor:pointer;margin-bottom:10px">Cột đã nhận diện (bấm để sửa nếu đọc sai)</summary><div class="map-row">${Object.entries(FIELD_LABELS).map(([f, l]) => `<div class="field"><label>${l}</label><select class="select" data-map="${f}"><option value="">—</option>${imp.headers.map((h, i) => `<option value="${i}" ${imp.map[f] === i ? "selected" : ""}>${esc(h || "Cột " + (i + 1))}</option>`).join("")}</select></div>`).join("")}</div></details>`
        : `<p class="muted small">${imp.headerFound ? "Đã nhận diện tiêu đề cột trong PDF." : "Không thấy tiêu đề cột: thu/chi được đoán theo dấu ± hoặc biến động số dư. Hãy kiểm tra cột Loại."} Kiểm tra kỹ từng dòng trước khi lưu.</p>`;
      pv = `<div class="card">
        <div class="card-head"><h2>Xem trước: ${esc(imp.name)}</h2><span class="badge acc">${imp.kind === "pdf" ? "PDF" : "Excel/CSV"}</span></div>
        ${mapUi}
        <p>${imp.rows.length} dòng · ${months.map(monthLabel).join(", ") || "—"} · Đã chọn ${sel.length}: thu <b class="pos">${money(st.thu || 0)}</b>, chi <b>${money(st.chi || 0)}</b>${st.chuyen ? `, chuyển quỹ ${money(st.chuyen)}` : ""}${imp.rows.some(r => r.dup) ? ` · <span class="badge">${imp.rows.filter(r => r.dup).length} dòng đã có, tự bỏ chọn</span>` : ""}</p>
        <div class="preview-tools"><button class="btn" id="pv-all">Chọn tất cả</button><button class="btn" id="pv-none">Bỏ chọn</button><span class="spacer"></span><button class="btn" id="pv-cancel">Hủy</button><button class="btn primary" id="pv-save" ${sel.length ? "" : "disabled"}>Lưu ${sel.length} giao dịch</button></div>
        <div class="table-wrap" style="max-height:65vh"><table class="t pv"><thead><tr><th></th><th>Ngày</th><th>Nội dung</th><th>Loại</th><th class="num">Số tiền</th><th>Mục</th><th>Ghi chú</th></tr></thead><tbody>
        ${imp.rows.map((r, i) => `<tr class="${r.dup ? "dup" : ""}"><td><input type="checkbox" data-inc="${i}" ${r.include ? "checked" : ""}></td><td class="nowrap">${dmy(r.date)}</td><td class="desc-cell" title="${esc(r.desc)}">${esc(r.desc)}</td>
          <td><select class="select" data-type="${i}" style="min-width:110px"><option value="thu" ${r.type === "thu" ? "selected" : ""}>Thu</option><option value="chi" ${r.type === "chi" ? "selected" : ""}>Chi</option><option value="chuyen" ${r.type === "chuyen" ? "selected" : ""}>Chuyển quỹ</option></select></td>
          <td class="num ${r.type === "thu" ? "pos" : ""}">${money(r.amount)}</td><td>${catSelect(r.type, r.cat, "pc" + i).replace('class="select"', `class="select" data-cat="${i}"`)}</td>
          <td class="small">${r.matchId ? `<span class="badge pos">${esc(r.note)}</span>` : r.dup ? '<span class="badge">Đã có</span>' : r.type === "chi" && !r.auto ? '<span class="badge warn">Chưa rõ mục</span>' : ""}</td></tr>`).join("")}
        </tbody></table></div></div>`;
    }
    return pv;
}
function bindImport(root) {
    if (!ui.imp || !$("#pv-save", root)) return;
    const imp = ui.imp;
    $$("[data-map]", root).forEach(s => s.onchange = () => {
      const f = s.dataset.map; if (s.value === "") delete imp.map[f]; else imp.map[f] = Number(s.value);
      imp.rows = classify(rowsToItems(imp.raw, imp.hi, imp.map)); render();
    });
    $$("[data-inc]", root).forEach(c => c.onchange = () => { imp.rows[c.dataset.inc].include = c.checked; render(true); });
    $$("[data-type]", root).forEach(s => s.onchange = () => { const r = imp.rows[s.dataset.type]; r.type = s.value; r.cat = s.value === "thu" ? "cung_duong" : s.value === "chuyen" ? "chuyen" : "khac"; r.matchId = null; render(true); });
    $$("[data-cat]", root).forEach(s => s.onchange = () => { const r = imp.rows[s.dataset.cat]; r.cat = s.value; r.auto = true; });
    $("#pv-all", root).onclick = () => { imp.rows.forEach(r => r.include = true); render(true); };
    $("#pv-none", root).onclick = () => { imp.rows.forEach(r => r.include = false); render(true); };
    $("#pv-cancel", root).onclick = () => { ui.imp = null; render(); };
    $("#pv-save", root).onclick = saveImport;
}

async function loadBank(file) {
  toast("Đang đọc file…", 1500);
  try {
    const isPdf = /\.pdf$/i.test(file.name) || file.type === "application/pdf";
    const res = isPdf ? await readPdf(file) : await readExcel(file);
    if (!res.items.length) throw new Error("Không tìm thấy dòng giao dịch nào.");
    ui.imp = { name: file.name, kind: res.kind, headers: res.headers, map: res.map, raw: res.rows, hi: res.hi, headerFound: res.headerFound, rows: classify(res.items) };
    if (route() !== "giao-dich") location.hash = "#/giao-dich"; else render(); toast(`Đã đọc ${res.items.length} giao dịch`);
  } catch (e) { console.error(e); toast("Không đọc được: " + e.message, 6000); }
}
async function saveImport() {
  const imp = ui.imp, ok = can.approve(role());
  const sel = imp.rows.filter(r => r.include);
  const adds = [], patches = [];
  for (const r of sel) {
    if (r.matchId && r.type === "chi") { patches.push([r.matchId, { bankKey: r.bankKey, ref: r.ref || "", bankDate: r.date, cat: r.cat }]); continue; }
    adds.push({ id: uid(), date: r.date, type: r.type, amount: r.amount, cat: r.type === "chuyen" ? "chuyen" : r.cat, desc: r.desc, ref: r.ref || "", bankKey: r.bankKey, source: "saoke", method: "ck",
      status: ok && (r.type !== "chi" || r.auto) ? "duyet" : "cho" });
  }
  try {
    $("#pv-save").disabled = true;
    await api.batchTx(adds, patches);
    toast(`Đã lưu ${adds.length} giao dịch${patches.length ? `, khớp ${patches.length} phiếu chi` : ""}`, 4000);
    ui.imp = null; if (adds[0]) ui.ym = ymOf(adds[adds.length - 1].date); if (route() === "giao-dich") render(); else location.hash = "#/giao-dich";
  } catch (e) { toast("Lỗi khi lưu: " + e.message, 6000); $("#pv-save").disabled = false; }
}

// ================= BIẾN ĐỘNG =================
PAGES["bien-dong"] = {
  html() {
    const P = periodOf(ui.pkind, ui.ym);
    const V = variance(P), al = alerts(P);
    const u = { thang: "Tháng", quy: "Quý", nam: "Năm" }[ui.pkind];
    const cell = (v, fl, bold) => `<td class="num ${fl === "neg" ? "hl-neg" : fl === "pos" ? "hl-pos" : ""}">${bold ? `<b>${v}</b>` : v}</td>`;
    const vals = (r, tot) => {
      const n = v => v < 0 ? `<span class="neg">${signed(v)}</span>` : r.kind === "bal" ? signed(v) : money(v);
      if (r.noPct) return `${cell(n(r.prev), null, true)}${cell(n(r.cur), null, true)}${cell("")}${cell(n(r.next), null, true)}${cell(n(r.lkPlan), null, true)}${cell(n(r.lkAct), null, true)}${cell("")}`;
      return `${cell(n(r.prev))}${cell(n(r.cur), null, true)}${cell(pctStr(r.dPct), r.flagCur)}${cell(n(r.next))}${cell(n(r.lkPlan))}${cell(n(r.lkAct))}${cell(r.lkPct === null ? "—" : pctStr(r.lkPct), r.flagLk)}`;
    };
    const table = htmlTable(varianceTree(V), ["Mục", `${u} trước`, `${u} này`, "±%", `${u} sau (KH)`, "Lũy kế KH", "Lũy kế TT", "±% LK"], vals,
      { attrs: r => r.t === "item" && ui.pkind === "thang" ? `data-cat="${r.id}"` : "", drag: can.settings(role()) });
    const tools = `<div class="seg" id="pk" style="width:240px">${[["thang", "Tháng"], ["quy", "Quý"], ["nam", "Năm"]].map(([v, l]) => `<button data-v="${v}" class="${ui.pkind === v ? "on" : ""}">${l}</button>`).join("")}</div>${monthPicker()}`;
    return shell("Biến động thu chi", tools, `
      <div class="card"><h2>Cảnh báo bất thường · ${P.label}</h2>${alertsHtml(al)}</div>
      <div class="card" style="margin-top:var(--gap)">
        <div class="card-head"><h2>Bảng biến động · ${P.label}</h2><span class="muted small">Đơn vị: đồng · lũy kế từ đầu năm · ngưỡng ±${state.settings.threshold}%</span></div>
        <div class="btns" style="margin-bottom:10px"><button class="btn sm" id="bd-out">${svg("download")}Xuất Excel</button>${can.settings(role()) ? `<label class="btn sm" for="bd-in">${svg("upload")}Nhập Excel</label><input type="file" id="bd-in" accept=".xlsx,.xls" hidden>` : ""}</div>
        ${!V.hasPlan ? `<p class="muted small">Chưa có ngân sách kế hoạch nên các cột KH để trống. <a href="#/ngan-sach">Lập ngân sách</a></p>` : ""}
        <div class="table-wrap">${table}</div>
        <p class="muted small">Ô đỏ: biến động bất lợi vượt ngưỡng (chi tăng, thu giảm) hoặc vượt hạn mức. Ô xanh: biến động có lợi. ${ui.pkind === "thang" ? "Bấm vào một mục để xem giao dịch." : ""}</p>
      </div>`);
  },
  bind(root) {
    $$("#pk button", root).forEach(b => b.onclick = () => { ui.pkind = b.dataset.v; render(); });
    $("#bd-out", root).onclick = () => exportScreen(periodOf(ui.pkind, ui.ym));
    const bi = $("#bd-in", root); bi && (bi.onchange = async () => { const f = bi.files[0]; bi.value = ""; if (f) await importCats(f); });
    enableDrag($("table.tree", root), reorderCats);
    $$("tr[data-cat]", root).forEach(tr => tr.onclick = () => { ui.f = { type: "", cat: tr.dataset.cat, status: "", q: "" }; ui.back = { route: "bien-dong", y: scrollY }; location.hash = "#/giao-dich"; });
  },
};

// ---------- bảng kiểu sổ sách nhiều tầng ----------
const CIRC = circLetter;
function varianceTree(V) {
  const thuItems = [], groups = []; let g = null, thuTotal, chiTotal, bal;
  for (const r of V.rows) {
    if (r.kind === "grp2") { g = { id: r.g, name: r.gname, items: [] }; groups.push(g); }
    else if (r.kind === "cat" && r.type === "thu") thuItems.push({ id: r.id, name: r.name, row: r });
    else if (r.kind === "cat") g.items.push({ id: r.id, name: r.name, row: r });
    else if (r.kind === "sub") g.total = r;
    else if (r.id === "_thu") thuTotal = r;
    else if (r.id === "_chi") chiTotal = r;
    else if (r.kind === "bal") bal = r;
  }
  return withFund(makeRows({ thuItems, thuTotal, groups, chiTotal, bal }), V.open, V.close);
}
// 2 dòng tồn quỹ dưới "Cân đối" (1.9.2): kẻ đôi ngăn cách, dòng cuối là dòng chốt
function withFund(rows, open, close, labels = {}) {
  rows.forEach(r => { r.final = false; });
  rows.push({ t: "total", d: 0, label: labels.open || open.name, row: open, code: "S", double: true, fund: true });
  rows.push({ t: "total", d: 0, label: labels.close || close.name, row: close, code: "S", final: true, fund: true });
  return rows;
}
// kéo thả: lưu thứ tự mới của các mục trong một nhóm
async function reorderCats(grp, ids) {
  const s = state.settings;
  if (grp === "THU") {
    const rest = s.incomeCats.filter(c => !ids.includes(c.id));
    putSettings({ incomeCats: [...ids.map(id => s.incomeCats.find(c => c.id === id)).filter(Boolean), ...rest] }).catch(warnErr("thứ tự"));
  } else {
    const order = ids.map(id => s.cats.find(c => c.id === id)).filter(Boolean);
    let i = 0;
    const cats = s.cats.map(c => (c.g === grp && ids.includes(c.id) ? order[i++] : c));
    putSettings({ cats }).catch(warnErr("thứ tự"));
  }
  toast("Đã đổi thứ tự");
}

// ================= NGÂN SÁCH =================
// 1.9.1 (anh Sam 01/12/2026): tự lưu khi gõ (không còn nút Lưu); thêm / bỏ dòng ngay trên bảng;
// phần Thu lập kế hoạch theo từng nguồn thu (budgets.incomes), `income` vẫn giữ = tổng thu cho bản cũ.
const hhmm = () => new Date().toTimeString().slice(0, 5);
// ghi vào state ngay (dựng lại trang thấy số mới cả khi mạng chậm) rồi gửi lên máy chủ
function putSettings(patch) { state.settings = { ...state.settings, ...patch }; bumpCache(); return Promise.resolve(api.saveSettings(patch)); }
function putBudgets(map) { Object.assign(state.budgets, map); return Promise.resolve(api.setBudgets(map)); }
const warnErr = what => e => { console.error(e); toast(`Chưa lưu được ${what}: ${e.message}`, 6000); };

PAGES["ngan-sach"] = {
  html() {
    const s = state.settings, b = state.budgets[ui.ym] || {}, bi = planIncomes(b), bc = b.cats || {};
    const ed = can.budget(role()), edCat = ed && can.settings(role());
    const a = actual([ui.ym]), p3 = actual([1, 2, 3].map(k => addMonths(ui.ym, -k)));
    const has = v => Number(v) > 0, on = x => x.active !== false;
    // mục đã ẩn nhưng tháng này còn số kế hoạch thì vẫn hiện (ghi "đã ẩn") để tổng không lệch
    const incList = s.incomeCats.filter(c => on(c) || has(bi[c.id]));
    const groups = s.groups.map(g => ({ g, items: s.cats.filter(c => c.g === g.id && ((on(g) && on(c)) || has(bc[c.id]))) })).filter(x => on(x.g) || x.items.length);
    const lbl = (c, g) => c.name + (on(c) && (!g || on(g)) ? "" : " (đã ẩn)");
    const sumKH = { thu: incList.reduce((x, c) => x + (Number(bi[c.id]) || 0), 0), chi: 0 };
    groups.forEach(({ g, items }) => { sumKH[g.id] = items.reduce((x, c) => x + (Number(bc[c.id]) || 0), 0); sumKH.chi += sumKH[g.id]; });
    sumKH.bal = sumKH.thu - sumKH.chi;
    const avg3 = { thu: p3.thu / 3, chi: p3.chi / 3, cat: Object.fromEntries(Object.entries(p3.cat).map(([x, y]) => [x, y / 3])) };
    const tt = (k, src) => k === "thu" ? src.thu : k === "chi" ? src.chi : k === "bal" ? src.thu - src.chi : (groups.find(x => x.g.id === k)?.items || []).reduce((x, c) => x + (src.cat[c.id] || 0), 0);
    const sv = v => v < 0 ? `<span class="neg">${signed(v)}</span>` : money(v);
    const inp = r => `<td class="num inp"><input class="input right" inputmode="numeric" data-b="${r.key}" data-k="${r.kind}" ${r.g ? `data-g="${r.g}"` : ""} value="${r.v ? money(r.v) : ""}" aria-label="Kế hoạch ${esc(r.name)}" ${ed ? "" : "disabled"}></td>`;
    const o0 = openBefore(ui.ym);
    const vals = r => {
      if (r.fund === "open") return `<td class="num"><b>${sv(o0)}</b></td><td class="num"><b>${sv(o0)}</b></td><td class="num"></td>`;
      if (r.fund === "close") return `<td class="num" data-sum="close" data-open="${o0}"><b>${sv(o0 + sumKH.bal)}</b></td><td class="num"><b>${sv(balanceAfter(ui.ym))}</b></td><td class="num"></td>`;
      if (r.key) {
        const isInc = r.kind === "inc";
        return inp(r) + `<td class="num">${money(isInc ? a.inc[r.key] || 0 : a.cat[r.key] || 0)}</td><td class="num">${money(isInc ? (p3.inc[r.key] || 0) / 3 : (p3.cat[r.key] || 0) / 3)}</td>`;
      }
      const k = r.sum;
      return `<td class="num" data-sum="${k}"><b>${sv(sumKH[k] || 0)}</b></td><td class="num"><b>${sv(tt(k, a))}</b></td><td class="num"><b>${sv(tt(k, avg3))}</b></td>`;
    };
    const tools = ed ? `<div class="btns${edCat ? " btns-4" : ""}" style="margin-bottom:12px"><button class="btn" id="b-copy">Chép từ tháng trước</button><button class="btn" id="b-avg">Theo thực tế TB 3 tháng</button><button class="btn" id="b-year">Áp dụng đến hết năm</button>${edCat ? `<button class="btn" id="b-gadd">${svg("plus")}Thêm nhóm</button>` : ""}</div>` : "";
    return shell("Ngân sách kế hoạch", monthPicker(), `
      <div class="card">
        <div class="card-head"><h2>${monthLabel(ui.ym)}</h2><span class="muted small">${ed ? `<span class="save-state" id="b-state">${state.budgets[ui.ym] ? "Đã lưu" : "Tự động lưu khi gõ"}</span> · ` : ""}Đơn vị: đồng</span></div>
        ${tools}
        ${edCat ? `<p class="muted small" style="margin:0 0 8px">Bấm đúp vào tên mục hoặc tên nhóm để đổi tên (đổi ở mọi trang, mọi tháng).</p>` : ""}
        <div class="table-wrap">${htmlTable(withFund(makeRows({
          thuItems: incList.map(c => ({ id: c.id, name: lbl(c), row: { key: c.id, kind: "inc", v: bi[c.id], name: c.name } })), thuTotal: { sum: "thu" },
          groups: groups.map(({ g, items }) => ({ id: g.id, name: g.name + (on(g) ? "" : " (đã ẩn)"), items: items.map(c => ({ id: c.id, name: lbl(c, g), row: { key: c.id, kind: "cat", g: g.id, v: bc[c.id], name: c.name } })), total: { sum: g.id } })),
          chiTotal: { sum: "chi" }, bal: { sum: "bal" }, balLabel: "Dự kiến cân đối (① − ②)", addRows: edCat }),
          { fund: "open" }, { fund: "close" }, { open: "Tồn quỹ đầu tháng (tháng trước chuyển sang)", close: "Tồn quỹ cuối tháng (đầu tháng + ① − ②)" }),
          ["Mục", "Kế hoạch tháng", "Thực tế tháng này", "TB 3 tháng trước"], vals, { drag: edCat, del: edCat })}</div></div>`);
  },
  bind(root) {
    const ym = ui.ym, st = $("#b-state", root), s = state.settings;
    const setState = (t, err = false) => { if (st) { st.textContent = t; st.classList.toggle("err", err); } };
    const inputs = () => $$("[data-b]", root);
    const recalc = () => {
      const fmt = x => x < 0 ? `<span class="neg">${signed(x)}</span>` : money(x);
      const sum = sel => $$(sel, root).reduce((x, e) => x + vnd(e.value), 0);
      const thu = sum('[data-k="inc"]'), chi = sum('[data-k="cat"]');
      $$("[data-sum]", root).forEach(td => {
        const k = td.dataset.sum, x = k === "thu" ? thu : k === "chi" ? chi : k === "bal" ? thu - chi : k === "close" ? Number(td.dataset.open) + thu - chi : sum(`[data-g="${k}"]`);
        td.innerHTML = `<b>${fmt(x)}</b>`;
      });
    };
    // đọc bảng; mục không có ô trên màn hình (vd đã xoá khỏi danh mục) thì giữ nguyên số cũ, không làm mất
    const read = () => {
      const old = state.budgets[ym] || {}, shown = new Set(inputs().map(i => i.dataset.k + ":" + i.dataset.b));
      const out = { income: 0, incomes: {}, cats: {} };
      Object.entries(planIncomes(old)).forEach(([k, v]) => { if (!shown.has("inc:" + k) && v) out.incomes[k] = Number(v) || 0; });
      Object.entries(old.cats || {}).forEach(([k, v]) => { if (!shown.has("cat:" + k) && v) out.cats[k] = Number(v) || 0; });
      inputs().forEach(i => { const v = vnd(i.value); if (!v) return; if (i.dataset.k === "inc") out.incomes[i.dataset.b] = v; else out.cats[i.dataset.b] = v; });
      out.income = Object.values(out.incomes).reduce((x, v) => x + v, 0);
      return out;
    };
    // ---- tự lưu ----
    let timer = null, dirty = false, seq = 0;
    const save = () => {
      clearTimeout(timer); timer = null;
      if (!dirty) return;
      dirty = false;
      const d = read(), my = ++seq;
      state.budgets[ym] = d;
      setState("Đang lưu…");
      Promise.resolve(api.setBudget(ym, d))
        .then(() => { if (my === seq) setState("Đã lưu lúc " + hhmm()); })
        .catch(e => { if (my === seq) { dirty = true; setState("Chưa lưu được — kiểm tra mạng", true); } warnErr("ngân sách")(e); });
      if (!navigator.onLine) setState("Đã lưu trên máy, sẽ gửi khi có mạng");
    };
    const later = () => { dirty = true; setState("Đang gõ…"); clearTimeout(timer); timer = setTimeout(save, 800); };
    ui.flush = save;
    inputs().forEach(i => {
      i.oninput = () => { const v = vnd(i.value); i.value = v ? money(v) : ""; recalc(); later(); };
      i.addEventListener("blur", () => { if (dirty) save(); });
      i.addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); const all = inputs(), k = all.indexOf(i); (all[k + 1] || i).focus(); } });
    });
    enableDrag($("table.tree", root), (grp, ids) => reorderCats(grp, ids));
    if (!st) return;   // chỉ xem
    const fill = d => {
      const di = planIncomes(d), dc = d.cats || {};
      inputs().forEach(i => { const v = i.dataset.k === "inc" ? di[i.dataset.b] : dc[i.dataset.b]; i.value = v ? money(Math.round(v / 1000) * 1000) : ""; });
      recalc();
    };
    const fillSave = (d, msg) => {
      if (inputs().some(i => vnd(i.value)) && !confirm(`${monthLabel(ym)} đã có số kế hoạch. Ghi đè bằng số mới?`)) return;
      fill(d); dirty = true; save(); toast(msg);
    };
    $("#b-copy", root).onclick = () => { const p = state.budgets[addMonths(ym, -1)]; if (!p) return toast("Tháng trước chưa có ngân sách"); fillSave(p, "Đã chép ngân sách tháng trước và lưu"); };
    $("#b-avg", root).onclick = () => {
      const p3 = actual([1, 2, 3].map(k => addMonths(ym, -k))), div = o => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, v / 3]));
      fillSave({ incomes: div(p3.inc), cats: div(p3.cat) }, "Đã điền theo thực tế TB 3 tháng và lưu");
    };
    $("#b-year", root).onclick = () => {
      const d = read(), y = ym.slice(0, 4), map = {};
      monthsBetween(ym, `${y}-12`).forEach(m => map[m] = d);
      if (!confirm(`Ghi ngân sách này cho ${Object.keys(map).length} tháng, từ ${monthLabel(ym)} đến hết năm ${y}?`)) return;
      clearTimeout(timer); dirty = false;
      putBudgets(map).then(() => setState("Đã lưu lúc " + hhmm())).catch(warnErr("ngân sách"));
      toast("Đã áp dụng đến hết năm"); render(true);
    };
    // ---- thêm / bỏ dòng ----
    const gName = id => id === "THU" ? `Thu ${circNum(1)}` : `nhóm ${circLetter(id)} ${(s.groups.find(g => g.id === id) || {}).name || ""}`;
    $$("[data-add]", root).forEach(btn => btn.onclick = () => {
      const grp = btn.dataset.add, isThu = grp === "THU";
      const name = (prompt(`Tên mục mới trong ${gName(grp)}:`) || "").trim(); if (!name) return;
      save();
      const list = (isThu ? s.incomeCats : s.cats).map(c => ({ ...c }));
      const same = list.find(c => (isThu || c.g === grp) && norm(c.name) === norm(name));
      if (same && same.active !== false) return toast(`Đã có mục "${same.name}"`);
      let id;
      if (same) { same.active = true; id = same.id; }
      else { id = (isThu ? "i_" : "c_") + uid(); list.push(isThu ? { id, name, kw: [], active: true } : { id, g: grp, name, kw: [], active: true }); }
      putSettings(isThu ? { incomeCats: list } : { cats: list }).catch(warnErr("danh mục"));
      toast(same ? `Đã hiện lại mục "${same.name}"` : `Đã thêm mục "${name}"`);
      render(true);
      const ni = $(`[data-b="${id}"]`); if (ni) { ni.focus(); ni.scrollIntoView({ block: "nearest" }); }
    });
    $$("[data-del]", root).forEach(btn => btn.onclick = () => {
      const k = btn.dataset.del.indexOf(":"), grp = btn.dataset.del.slice(0, k), id = btn.dataset.del.slice(k + 1), isThu = grp === "THU";
      const c = (isThu ? s.incomeCats : s.cats).find(x => x.id === id); if (!c) return;
      save();
      const act = (isThu ? actual([ym]).inc : actual([ym]).cat)[id] || 0;
      const valOf = bud => Number(isThu ? planIncomes(bud)[id] : (bud.cats || {})[id]) || 0;
      const months = Object.keys(state.budgets).filter(m => m >= ym && valOf(state.budgets[m])).sort();
      const wasOn = c.active !== false;
      const msg = [`Bỏ dòng "${c.name}"?`, "", ...[
        wasOn ? "• Mục được ẩn, không xoá: không còn hiện ở Ngân sách, Lập phiếu và tự gán sao kê." : "• Mục này đã ẩn từ trước.",
        "• Giao dịch cũ của mục vẫn giữ; số liệu các tháng trước không đổi.",
        act ? `• Lưu ý: ${monthLabel(ym)} đã có ${money(act)} đ thực tế ở mục này — vẫn tính trong Biến động và Báo cáo.` : "",
        months.length ? `• Bỏ số kế hoạch của mục từ ${monthLabel(ym)} trở đi (${months.length} tháng).` : "",
        "• Muốn dùng lại: bấm \"＋ Thêm mục\" và gõ đúng tên này, hoặc vào Cài đặt › Danh mục."].filter(Boolean)].join("\n");
      if (!confirm(msg)) return;
      if (months.length) {
        const map = {};
        months.forEach(m => {
          const o = state.budgets[m], inc = { ...planIncomes(o) }, cats = { ...(o.cats || {}) };
          if (isThu) delete inc[id]; else delete cats[id];
          map[m] = { ...o, incomes: inc, cats, income: Object.values(inc).reduce((x, v) => x + (Number(v) || 0), 0) };
        });
        putBudgets(map).catch(warnErr("ngân sách"));
      }
      if (wasOn) {
        const list = (isThu ? s.incomeCats : s.cats).map(x => x.id === id ? { ...x, active: false } : x);
        putSettings(isThu ? { incomeCats: list } : { cats: list }).catch(warnErr("danh mục"));
      }
      toast(`Đã bỏ dòng "${c.name}"`);
      render(true);
    });
    // đổi tên mục / nhóm bằng bấm đúp vào tên (1.9.3) — có hộp xác nhận
    const tb = $("table.tree", root);
    tb && tb.querySelector(".row-del, .add-row") && tb.addEventListener("dblclick", e => {
      if (e.target.closest("input, button, .drag")) return;
      const td = e.target.closest("td.nm"), tr = td && td.closest("tr"); if (!tr) return;
      let kind, list, obj, where;
      if (tr.dataset.gid) { kind = "groups"; list = s.groups.map(x => ({ ...x })); obj = list.find(x => x.id === tr.dataset.gid); where = `nhóm ${circLetter(tr.dataset.gid)}`; }
      else if (tr.dataset.grp === "THU") { kind = "incomeCats"; list = s.incomeCats.map(x => ({ ...x })); obj = list.find(x => x.id === tr.dataset.id); where = "mục thu"; }
      else if (tr.dataset.grp) { kind = "cats"; list = s.cats.map(x => ({ ...x })); obj = list.find(x => x.id === tr.dataset.id); where = `mục trong nhóm ${circLetter(tr.dataset.grp)}`; }
      if (!obj) return;
      e.preventDefault(); getSelection && getSelection().removeAllRanges();
      const name = (prompt(`Tên mới cho ${where} "${obj.name}":`, obj.name) || "").trim();
      if (!name || name === obj.name) return;
      const peers = kind === "cats" ? list.filter(x => x.g === obj.g) : list;
      if (peers.some(x => x !== obj && norm(x.name) === norm(name))) return toast(`Đã có "${name}" trong ${kind === "groups" ? "danh sách nhóm" : where.replace("mục ", "")}`, 4000);
      if (!confirm(`Đổi tên "${obj.name}" thành "${name}"?\n\nTên mới hiện ở mọi trang (Giao dịch, Lập phiếu, Biến động, Báo cáo) và mọi tháng, kể cả tháng cũ. Số liệu vẫn giữ nguyên, gắn đúng mục.`)) return;
      save();
      const old = obj.name; obj.name = name;
      putSettings({ [kind]: list }).catch(warnErr("danh mục"));
      toast(`Đã đổi "${old}" thành "${name}"`);
      render(true);
    });
    // bỏ cả nhóm (1.9.2): ẩn nhóm như "Ẩn nhóm" ở Cài đặt, bỏ số KH các mục của nhóm từ tháng này trở đi
    $$("[data-gdel]", root).forEach(btn => btn.onclick = () => {
      const gid = btn.dataset.gdel, g = s.groups.find(x => x.id === gid); if (!g) return;
      save();
      const ids = s.cats.filter(c => c.g === gid).map(c => c.id);
      const a0 = actual([ym]), act = ids.reduce((x, k) => x + (a0.cat[k] || 0), 0);
      const months = Object.keys(state.budgets).filter(m => m >= ym && ids.some(k => Number((state.budgets[m].cats || {})[k]))).sort();
      const wasOn = g.active !== false;
      const msg = [`Bỏ cả nhóm ${circLetter(gid)} ${g.name} (${ids.length} mục)?`, "", ...[
        wasOn ? "• Nhóm được ẩn, không xoá: nhóm và các mục trong nhóm không còn hiện ở Ngân sách, Lập phiếu và tự gán sao kê." : "• Nhóm này đã ẩn từ trước.",
        "• Giao dịch cũ của các mục vẫn giữ; số liệu các tháng trước không đổi.",
        act ? `• Lưu ý: ${monthLabel(ym)} nhóm này đã có ${money(act)} đ thực tế — vẫn tính trong Biến động và Báo cáo.` : "",
        months.length ? `• Bỏ số kế hoạch của cả nhóm từ ${monthLabel(ym)} trở đi (${months.length} tháng).` : "",
        "• Muốn dùng lại: bấm \"＋ Thêm nhóm\" và gõ đúng tên nhóm này, hoặc vào Cài đặt › Danh mục."].filter(Boolean)].join("\n");
      if (!confirm(msg)) return;
      if (months.length) {
        const map = {};
        months.forEach(m => { const o = state.budgets[m], cats = { ...(o.cats || {}) }; ids.forEach(k => delete cats[k]); map[m] = { ...o, cats }; });
        putBudgets(map).catch(warnErr("ngân sách"));
      }
      if (wasOn) putSettings({ groups: s.groups.map(x => x.id === gid ? { ...x, active: false } : x) }).catch(warnErr("danh mục"));
      toast(`Đã bỏ nhóm ${circLetter(gid)} ${g.name}`);
      render(true);
    });
    $("#b-gadd", root) && ($("#b-gadd", root).onclick = () => {
      const name = (prompt("Tên nhóm (đầu mục chính) mới:") || "").trim(); if (!name) return;
      save();
      const groups = s.groups.map(g => ({ ...g })), used = new Set(groups.map(g => g.id));
      const same = groups.find(g => norm(g.name) === norm(name));
      if (same && same.active !== false) return toast(`Đã có nhóm ${circLetter(same.id)} ${same.name}`);
      let id;
      if (same) { same.active = true; id = same.id; }
      else { id = "A"; while (used.has(id)) id = String.fromCharCode(id.charCodeAt(0) + 1); groups.push({ id, name, active: true }); }
      putSettings({ groups }).catch(warnErr("danh mục"));
      toast(same ? `Đã hiện lại nhóm ${circLetter(id)} ${same.name}` : `Đã thêm nhóm ${circLetter(id)} ${name} — bấm "＋ Thêm mục vào ${circLetter(id)}" để thêm dòng`);
      render(true);
      const nb = $(`[data-add="${id}"]`); if (nb) nb.scrollIntoView({ block: "center" });
    });
  },
};


// ================= BÁO CÁO =================
PAGES["bao-cao"] = {
  html() {
    const P = periodOf(ui.pkind, ui.ym), a = actual(P.months);
    return shell("Báo cáo thu chi", "", `
      <div class="card" style="max-width:760px">
        <h2>Chọn kỳ báo cáo</h2>
        <div class="toolrow" style="margin-bottom:12px"><div class="seg" id="pk" style="width:240px">${[["thang", "Tháng"], ["quy", "Quý"], ["nam", "Năm"]].map(([v, l]) => `<button data-v="${v}" class="${ui.pkind === v ? "on" : ""}">${l}</button>`).join("")}</div>${monthPicker()}</div>
        <p>Kỳ: <b>${P.label}</b> · Thu <b class="pos">${money(a.thu)}</b> · Chi <b>${money(a.chi)}</b> · Cân đối <b class="${a.thu - a.chi < 0 ? "neg" : "pos"}">${signed(a.thu - a.chi)}</b> · ${a.n} giao dịch</p>
        <label class="small" style="display:block;margin-bottom:14px"><input type="checkbox" id="r-detail"> Kèm bảng kê chi tiết từng giao dịch</label>
        <div class="btns btns-3"><button class="btn primary" id="r-xl2">${svg("download")}Báo cáo nội bộ (Excel)</button><button class="btn" id="r-pdf">${svg("download")}Xuất báo cáo PDF</button><button class="btn" id="r-xlsx">${svg("download")}Xuất sổ giao dịch Excel</button></div>
        <p class="muted small" style="margin-bottom:0">Báo cáo khổ A4 ngang theo mẫu: Kế hoạch, Thực tế, Chênh lệch (kèm % trên tổng thu) của kỳ và lũy kế từ đầu năm; biểu đồ thu và cân đối 12 tháng; cảnh báo bất thường và phần ký duyệt.</p>
      </div>`);
  },
  bind(root) {
    $$("#pk button", root).forEach(b => b.onclick = () => { ui.pkind = b.dataset.v; render(); });
    $("#r-pdf", root).onclick = async () => {
      const P = periodOf(ui.pkind, ui.ym);
      try { toast("Đang tạo PDF…", 1500); const doc = await buildReport(P, { detail: $("#r-detail").checked }); download(`Bao-cao-thu-chi-${P.short.replace("/", "-")}.pdf`, doc.output("blob")); }
      catch (e) { console.error(e); toast("Lỗi tạo PDF: " + e.message, 6000); }
    };
    $("#r-xlsx", root).onclick = () => exportXlsx(periodOf(ui.pkind, ui.ym));
    $("#r-xl2", root).onclick = async () => {
      const P = periodOf(ui.pkind, ui.ym);
      try { toast("Đang tạo báo cáo Excel…", 1500); download(`Bao-cao-noi-bo-TVTL-${P.short.replace("/", "-")}.xlsx`, await exportReportXlsx(P, loadExcelJS)); }
      catch (e) { console.error(e); toast("Lỗi tạo báo cáo: " + e.message, 6000); }
    };
  },
};
function exportXlsx(P) {
  const set = new Set(P.months);
  const list = [...state.tx.values()].filter(t => set.has(ymOf(t.date))).sort((a, b) => a.date.localeCompare(b.date));
  const rows = list.map(t => ({ "Ngày": dmy(t.date), "Loại": { thu: "Thu", chi: "Chi", chuyen: "Chuyển quỹ" }[t.type], "Mục": catName(t.cat, t.type), "Nội dung": t.desc || "", "Người nộp/nhận": t.party || "", "Thu": t.type === "thu" ? t.amount : "", "Chi": t.type === "chi" ? t.amount : "", "Hình thức": t.method === "tm" ? "Tiền mặt" : "Chuyển khoản", "Nguồn": t.source === "saoke" ? "Sao kê" : "Phiếu", "Số tham chiếu": t.ref || "", "Trạng thái": t.status === "cho" ? "Chờ duyệt" : "Đã duyệt" }));
  const ws = XLSX.utils.json_to_sheet(rows); ws["!cols"] = [10, 10, 28, 50, 20, 14, 14, 12, 8, 18, 10].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Giao dich");
  XLSX.writeFile(wb, `So-giao-dich-${P.short.replace("/", "-")}.xlsx`);
}

// ================= KHÁC (điện thoại) =================
PAGES["khac"] = {
  html() {
    return shell("Khác", "", `<div class="menu-list">${["ngan-sach", "cai-dat"].map(id => { const n = NAV.find(x => x.id === id); return `<a class="nav-item" href="#/${id}">${svg(n.icon)}<span>${n.label}</span></a>`; }).join("")}</div><p class="center muted small" style="margin-top:20px"><button class="ver-link" data-ver>Phiên bản ${APP_VERSION} · kiểm tra cập nhật</button></p>`);
  },
};

// ================= CÀI ĐẶT =================
PAGES["cai-dat"] = {
  html() {
    const s = state.settings, ed = can.settings(role()), y = ui.ym.slice(0, 4);
    const dis = ed ? "" : "disabled";
    const gOpts = sel => s.groups.map(g => `<option value="${g.id}" ${g.id === sel ? "selected" : ""}>Nhóm ${circLetter(g.id)}</option>`).join("");
    const cats = s.groups.map(g => {
      const n = s.cats.filter(c => c.g === g.id).length;
      return `<div class="grp-row"><label class="grp-name"><b>${circLetter(g.id)}</b><input data-gn="${g.id}" value="${esc(g.name)}" aria-label="Tên nhóm ${g.id}" ${dis}></label><button class="btn" data-gadd="${g.id}" ${dis}>${svg("plus")}Thêm mục</button><select class="select" data-ga="${g.id}" ${dis}><option value="1">Đang dùng</option><option value="0" ${g.active === false ? "selected" : ""}>Ẩn nhóm</option></select><button class="btn icon danger" data-gdel="${g.id}" title="${n ? "Chỉ xóa được nhóm không còn mục" : "Xóa nhóm"}" ${ed && !n ? "" : "disabled"}>×</button></div>` +
        s.cats.filter(c => c.g === g.id).map(c => `<div class="cat-row"><input class="input" data-cn="${c.id}" value="${esc(c.name)}" ${dis}><select class="select" data-cg="${c.id}" title="Chuyển sang nhóm khác" ${dis}>${gOpts(g.id)}</select><select class="select" data-ca="${c.id}" ${dis}><option value="1">Đang dùng</option><option value="0" ${c.active === false ? "selected" : ""}>Ẩn</option></select><button class="btn icon" data-kw="${c.id}" title="Từ khóa tự gán" ${dis}>${svg("gear")}</button></div>`).join("");
    }).join("");
    // nguồn thu (1.9.1): sửa tên, ẩn / hiện lại, từ khóa — cùng lưới với danh mục chi
    const incs = `<div class="grp-row"><label class="grp-name"><b>${circNum(1)}</b><input value="Thu" aria-label="Nguồn thu" disabled></label><button class="btn" data-iadd ${dis}>${svg("plus")}Thêm mục</button><span></span><span></span></div>` +
      s.incomeCats.map(c => `<div class="cat-row"><input class="input" data-in="${c.id}" value="${esc(c.name)}" ${dis}><span></span><select class="select" data-ia="${c.id}" ${dis}><option value="1">Đang dùng</option><option value="0" ${c.active === false ? "selected" : ""}>Ẩn</option></select><button class="btn icon" data-ikw="${c.id}" title="Từ khóa tự gán" ${dis}>${svg("gear")}</button></div>`).join("") +
      `<div class="grp-row"><label class="grp-name"><b>${circNum(2)}</b><input value="Chi" aria-label="Danh mục chi" disabled></label><span></span><span></span><span></span></div>`;
    const users = state.mode === "cloud" && can.users(role()) ? `<div class="card"><h2>Người dùng & phân quyền</h2><p class="muted small">Người mới đăng ký sẽ ở trạng thái "Chờ cấp quyền" cho đến khi viện chủ chọn quyền.</p>
      <div class="table-wrap"><table class="t"><thead><tr><th>Email</th><th>Tên</th><th>Quyền</th></tr></thead><tbody>${state.users.map(u => `<tr><td>${esc(u.email)}</td><td>${esc(u.name || "")}</td><td><select class="select" data-role="${u.uid}" ${u.uid === state.me.uid ? "disabled" : ""}>${Object.entries(ROLES).map(([k, l]) => `<option value="${k}" ${u.role === k ? "selected" : ""}>${l}</option>`).join("")}</select></td></tr>`).join("")}</tbody></table></div></div>` : "";
    return shell("Cài đặt", "", `<div class="stack">
      <div class="card"><h2>Giao diện</h2><p class="muted small">Áp dụng cho máy đang dùng. Cỡ chữ riêng từng trang chỉnh bằng nút Aa ở góc trên mỗi trang.</p>
        <div class="row wrap">
          <div class="field"><label>Cỡ chữ</label><div class="seg" id="ui-size">${Object.entries(UI_SIZES).map(([k2, v]) => `<button data-v="${k2}" class="${prefs.size === k2 ? "on" : ""}">${v[0]}</button>`).join("")}</div></div>
          <div class="field"><label>Màu chủ đạo</label><div class="swatches" id="ui-accent">${Object.entries(UI_ACCENTS).map(([k2, v]) => `<button data-v="${k2}" class="${prefs.accent === k2 ? "on" : ""}" title="${v[0]}" style="--c:${v[1]}"></button>`).join("")}</div></div>
          <div class="field"><label>Nền</label><div class="swatches" id="ui-bg">${Object.entries(UI_BGS).map(([k2, v]) => `<button data-v="${k2}" class="${prefs.bg === k2 ? "on" : ""}" title="${v[0]}" style="--c:${v[1]}"></button>`).join("")}</div></div>
        </div>
        <div class="btns" style="margin-top:12px"><button class="btn" id="ui-reset">Mặc định</button><button class="btn" id="ui-pages">Bỏ cỡ chữ riêng các trang</button></div></div>
      <div class="card"><h2>Thông tin chung</h2>
        <div class="row wrap"><div class="field"><label>Tên đơn vị (in trên báo cáo)</label><input class="input" id="s-org" value="${esc(s.org)}" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Số dư quỹ đầu năm ${y} (đ)</label><input class="input" id="s-open" inputmode="numeric" value="${s.opening?.[y] !== undefined && s.opening[y] !== "" ? money(s.opening[y]) : ""}" placeholder="${money(openingOf(Number(y)))} (tự tính)" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Ngưỡng cảnh báo (%)</label><input class="input" id="s-th" inputmode="numeric" value="${s.threshold}" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Chênh lệch tối thiểu để cảnh báo (đ)</label><input class="input" id="s-min" inputmode="numeric" value="${money(s.minDiff)}" ${ed ? "" : "disabled"}></div></div>
        ${ed ? `<p class="muted small" style="margin:10px 0 0"><span class="save-state" id="s-state">Tự động lưu khi gõ</span></p>` : ""}</div>
      <div class="card"><h2>Danh mục thu chi</h2><p class="muted small">Sửa tên nhóm (đầu mục chính) và tên mục, chuyển mục sang nhóm khác, ẩn nhóm/mục không dùng (dữ liệu cũ vẫn giữ). Nút bánh răng: từ khóa để app tự gán mục khi đọc sao kê. Sửa xong bấm Lưu danh mục (rời trang khi chưa lưu, app sẽ hỏi).</p>${incs}${cats}
        <div class="btns${ed ? " btns-4" : ""}" style="margin-top:14px">${ed ? `<button class="btn" id="g-add">${svg("plus")}Thêm nhóm</button>` : ""}<button class="btn" id="cat-xlsx-out">${svg("download")}Xuất Excel</button>${ed ? `<label class="btn" for="cat-xlsx-in">${svg("upload")}Nhập từ Excel</label><input type="file" id="cat-xlsx-in" accept=".xlsx,.xls,.csv" hidden><button class="btn primary" id="cat-save">Lưu danh mục</button>` : ""}</div></div>
      ${users}
      <div class="card"><h2>Dữ liệu</h2><div class="btns btns-4">
        <button class="btn" id="d-backup">Tải bản sao lưu (.json)</button>
        ${can.users(role()) ? `<label class="btn" for="d-restore">Khôi phục từ sao lưu</label><input type="file" id="d-restore" accept=".json" hidden>` : ""}
        ${state.mode === "local" ? `<button class="btn" id="d-sample">Tạo dữ liệu mẫu</button><button class="btn danger" id="d-wipe">Xóa dữ liệu dùng thử</button>` : ""}
      </div></div>
      <div class="card"><h2>Tài khoản & cài đặt app</h2>
        <p>${esc(state.me.name || "")} · ${esc(state.me.email || "")} · <span class="badge acc">${esc(ROLES[role()])}</span></p><p>Phiên bản app: <b>${APP_VERSION}</b></p>
        <p class="muted small">Cài lên điện thoại: Android (Chrome) bấm ⋮ → "Thêm vào màn hình chính". iPhone (Safari) bấm nút Chia sẻ → "Thêm vào MH chính". Máy tính (Chrome/Edge) bấm biểu tượng cài đặt trên thanh địa chỉ.</p>
        <div class="btns"><button class="btn" data-ver>Kiểm tra cập nhật</button>${deferredInstall ? `<button class="btn primary" id="a-install">Cài app lên máy này</button>` : ""}${state.mode === "cloud" ? `<button class="btn" id="a-out">Đăng xuất</button>` : ""}</div></div>
    </div>`);
  },
  bind(root) {
    const s = state.settings;
    // ---- Thông tin chung: tự lưu khi gõ (1.9.1) ----
    const sst = $("#s-state", root);
    const setSt = (t, err = false) => { if (sst) { sst.textContent = t; sst.classList.toggle("err", err); } };
    let infoTimer = null, infoDirty = false;
    const saveInfo = () => {
      clearTimeout(infoTimer); infoTimer = null;
      if (!infoDirty || !sst) return;
      infoDirty = false;
      const y = ui.ym.slice(0, 4), ov = $("#s-open", root).value.trim();
      const opening = { ...(state.settings.opening || {}) }; if (ov) opening[y] = vnd(ov); else delete opening[y];
      setSt("Đang lưu…");
      putSettings({ org: $("#s-org", root).value.trim() || state.settings.org, threshold: Math.max(1, parseInt($("#s-th", root).value) || 30), minDiff: vnd($("#s-min", root).value), opening })
        .then(() => setSt("Đã lưu lúc " + hhmm())).catch(e => { setSt("Chưa lưu được — kiểm tra mạng", true); warnErr("thông tin chung")(e); });
      if (!navigator.onLine) setSt("Đã lưu trên máy, sẽ gửi khi có mạng");
    };
    ["s-org", "s-open", "s-th", "s-min"].forEach(id => {
      const i = $("#" + id, root); if (!i || i.disabled) return;
      i.oninput = () => {
        if (id === "s-open" || id === "s-min") { const v = vnd(i.value); i.value = i.value.trim() === "" ? "" : money(v); }
        infoDirty = true; setSt("Đang gõ…"); clearTimeout(infoTimer); infoTimer = setTimeout(saveInfo, 800);
      };
      i.addEventListener("blur", () => { if (infoDirty) saveInfo(); });
    });
    ui.flush = saveInfo;
    // ---- Danh mục: giữ nút Lưu, rời trang khi chưa lưu thì hỏi ----
    const cats = s.cats.map(c => ({ ...c })), groups = s.groups.map(g => ({ ...g })), incs = s.incomeCats.map(c => ({ ...c }));
    const dirty = () => { ui.catDirty = true; };
    const saveCats = msg => { ui.catDirty = false; putSettings({ cats, groups, incomeCats: incs }).catch(warnErr("danh mục")); toast(msg); render(true); };
    const valid = () => !(groups.some(g => !g.name.trim()) || cats.some(c => !c.name.trim()) || incs.some(c => !c.name.trim()));
    ui.onLeave = () => {
      if (!ui.catDirty) return;
      if (confirm("Danh mục có thay đổi chưa lưu.\n\nBấm OK để lưu, Huỷ để bỏ các thay đổi đó.")) {
        if (!valid()) return toast("Chưa lưu danh mục: tên nhóm / tên mục bị để trống", 5000);
        ui.catDirty = false; putSettings({ cats, groups, incomeCats: incs }).catch(warnErr("danh mục")); toast("Đã lưu danh mục");
      }
    };
    $$("[data-gn]", root).forEach(i => i.oninput = () => { groups.find(g => g.id === i.dataset.gn).name = i.value; dirty(); });
    $$("[data-ga]", root).forEach(i => i.onchange = () => { groups.find(g => g.id === i.dataset.ga).active = i.value === "1"; dirty(); });
    $$("[data-cn]", root).forEach(i => i.oninput = () => { cats.find(c => c.id === i.dataset.cn).name = i.value; dirty(); });
    $$("[data-ca]", root).forEach(i => i.onchange = () => { cats.find(c => c.id === i.dataset.ca).active = i.value === "1"; dirty(); });
    $$("[data-in]", root).forEach(i => i.oninput = () => { incs.find(c => c.id === i.dataset.in).name = i.value; dirty(); });
    $$("[data-ia]", root).forEach(i => i.onchange = () => { incs.find(c => c.id === i.dataset.ia).active = i.value === "1"; dirty(); });
    $$("[data-cg]", root).forEach(i => i.onchange = () => { const c = cats.find(x => x.id === i.dataset.cg); c.g = i.value; saveCats(`Đã chuyển "${c.name}" sang nhóm ${circLetter(i.value)}`); });
    const kwEdit = c => {
      const v = prompt(`Từ khóa tự gán cho "${c.name}" (không dấu, cách nhau bằng dấu phẩy):`, (c.kw || []).join(", "));
      if (v !== null) { c.kw = v.split(",").map(x => norm(x)).filter(Boolean); dirty(); toast("Bấm Lưu danh mục để ghi"); }
    };
    $$("[data-kw]", root).forEach(b => b.onclick = () => kwEdit(cats.find(x => x.id === b.dataset.kw)));
    $$("[data-ikw]", root).forEach(b => b.onclick = () => kwEdit(incs.find(x => x.id === b.dataset.ikw)));
    $$("[data-iadd]", root).forEach(b => b.onclick = () => {
      const name = (prompt("Tên mục thu mới:") || "").trim(); if (!name) return;
      incs.push({ id: "i_" + uid(), name, kw: [], active: true }); saveCats("Đã thêm mục thu " + name);
    });
    $$("[data-gadd]", root).forEach(b => b.onclick = () => {
      const name = (prompt(`Tên mục mới trong nhóm ${circLetter(b.dataset.gadd)}:`) || "").trim(); if (!name) return;
      cats.push({ id: "c_" + uid(), g: b.dataset.gadd, name, kw: [], active: true }); saveCats("Đã thêm mục " + name);
    });
    $$("[data-gdel]", root).forEach(b => b.onclick = () => {
      const g = groups.find(x => x.id === b.dataset.gdel);
      if (cats.some(c => c.g === g.id)) return toast("Nhóm còn mục, hãy chuyển mục sang nhóm khác trước");
      if (!confirm(`Xóa nhóm ${circLetter(g.id)} ${g.name}?`)) return;
      groups.splice(groups.indexOf(g), 1); saveCats("Đã xóa nhóm");
    });
    $("#g-add", root) && ($("#g-add", root).onclick = () => {
      const name = (prompt("Tên nhóm (đầu mục chính) mới:") || "").trim(); if (!name) return;
      const used = new Set(groups.map(g => g.id));
      let id = "A"; while (used.has(id)) id = String.fromCharCode(id.charCodeAt(0) + 1);
      groups.push({ id, name, active: true }); saveCats(`Đã thêm nhóm ${circLetter(id)} ${name}`);
    });
    $("#cat-xlsx-out", root).onclick = () => exportScreen(periodOf("thang", ui.ym));
    const ci = $("#cat-xlsx-in", root);
    ci && (ci.onchange = async () => { const f = ci.files[0]; ci.value = ""; if (f) await importCats(f); });
    $("#cat-save", root) && ($("#cat-save", root).onclick = () => {
      if (!valid()) return toast("Tên nhóm và tên mục không được để trống");
      saveCats("Đã lưu danh mục");
    });
    $$("[data-role]", root).forEach(sel => sel.onchange = async () => { await api.setRole(sel.dataset.role, sel.value); toast("Đã cập nhật quyền"); });
    $("#d-backup", root).onclick = () => {
      const data = { app: "tvtl-taichinh", at: new Date().toISOString(), tx: [...state.tx.values()], budgets: state.budgets, settings: state.settings };
      download(`TVTL-saoluu-${todayStr()}.json`, new Blob([JSON.stringify(data)], { type: "application/json" }));
    };
    const rs = $("#d-restore", root);
    rs && (rs.onchange = async () => {
      try { const data = JSON.parse(await rs.files[0].text()); if (data.app !== "tvtl-taichinh") throw new Error("File không đúng định dạng sao lưu");
        if (!confirm(`Khôi phục ${data.tx.length} giao dịch từ bản sao lưu ${data.at?.slice(0, 10)}? Dữ liệu trùng mã sẽ bị ghi đè.`)) return;
        await api.importAll(data); toast("Đã khôi phục"); } catch (e) { toast("Lỗi: " + e.message, 5000); }
    });
    $("#d-sample", root) && ($("#d-sample", root).onclick = async () => { const d = makeSample(ui.ym); await api.importAll(d); toast("Đã tạo dữ liệu mẫu 14 tháng"); location.hash = "#/tong-quan"; });
    $("#d-wipe", root) && ($("#d-wipe", root).onclick = () => { if (confirm("Xóa toàn bộ dữ liệu dùng thử trên máy này?")) api.wipeLocal(); });
    $("#a-install", root) && ($("#a-install", root).onclick = async () => { deferredInstall.prompt(); await deferredInstall.userChoice; deferredInstall = null; render(); });
    $("#a-out", root) && ($("#a-out", root).onclick = () => api.signOut());
    const pick = (id, key) => $$(`#${id} button`, root).forEach(b => b.onclick = () => { prefs[key] = b.dataset.v; savePrefs(); render(true); });
    pick("ui-size", "size"); pick("ui-accent", "accent"); pick("ui-bg", "bg");
    $("#ui-reset", root).onclick = () => { Object.assign(prefs, { size: "vua", accent: "nghe", bg: "kem" }); savePrefs(); render(true); };
    $("#ui-pages", root).onclick = () => { prefs.page = {}; savePrefs(); render(true); toast("Đã đưa cỡ chữ các trang về mặc định"); };
  },
};


// ---------- xuất / nhập danh mục bằng Excel ----------
// ---------- Excel: xuất đúng bảng trên màn hình, nhập lại đầu mục ----------
let excelJsP = null;
function loadExcelJS() {
  if (window.ExcelJS) return Promise.resolve();
  return excelJsP ||= new Promise((res, rej) => { const sc = document.createElement("script"); sc.src = "vendor/exceljs.min.js"; sc.onload = res; sc.onerror = () => rej(new Error("Không tải được thư viện Excel")); document.head.appendChild(sc); });
}
async function exportScreen(period) {
  try {
    await loadExcelJS();
    const V = variance(period), rows = varianceTree(V);
    const u = { thang: "Tháng", quy: "Quý", nam: "Năm" }[period.kind];
    const wb = new ExcelJS.Workbook(); wb.creator = "Tài chính TVTL";
    const ws = wb.addWorksheet("Bien dong", { views: [{ state: "frozen", ySplit: 4, showGridLines: false }], properties: { defaultRowHeight: 20 },
      pageSetup: { paperSize: 9, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.6, right: 0.6, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 }, printTitlesRow: "4:4" } });
    const FONT = "EB Garamond", LC = { argb: "FF8C7B5E" }, LINE = { style: "thin", color: LC }, DBL = { style: "double", color: LC };
    const heads = ["Mục", `${u} trước`, `${u} này`, "±%", `${u} sau (KH)`, "Lũy kế KH", "Lũy kế TT", "±% LK"];
    // cột A, B: lề (rộng = chiều cao dòng 20pt ≈ 27px); C: tên; D..J: số; K: mã (ẩn)
    const NC = GUT + 1, V0 = NC + 1, VN = NC + 7, CODE = VN + 1;
    ws.columns = [{ width: 3.1 }, { width: 3.1 }, { width: 38 }, { width: 15 }, { width: 15 }, { width: 9 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 9 }, { width: 14, hidden: true }];
    const font = (bold, sz = 11, color) => ({ name: FONT, size: sz, bold: !!bold, ...(color ? { color: { argb: color } } : {}) });
    ws.mergeCells(1, 1, 1, VN); Object.assign(ws.getCell(1, 1), { value: `Bảng biến động thu chi · ${period.label} · ${state.settings.org}`, font: font(true, 14) });
    ws.mergeCells(2, 1, 2, VN); Object.assign(ws.getCell(2, 1), { value: `Đơn vị: đồng · lũy kế từ đầu năm · ngưỡng cảnh báo ±${state.settings.threshold}% · xuất ngày ${dmy(todayStr())}`, font: font(false, 10, "FF74655A") });
    ws.getRow(1).height = 24;
    const hr = ws.getRow(4); ws.mergeCells(4, 1, 4, NC);
    heads.forEach((h, i) => { const c = hr.getCell(i === 0 ? 1 : NC + i); c.value = h; c.font = font(true); c.alignment = { horizontal: i ? "right" : "left", vertical: "middle" }; });
    hr.getCell(CODE).value = "Mã";
    for (let c = 1; c <= VN; c++) { hr.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF3EADB" } }; hr.getCell(c).border = { top: LINE, bottom: LINE, left: c === 1 || c >= V0 ? LINE : undefined, right: c === VN ? LINE : undefined }; }
    const pctV = p => p === null || p === undefined || !isFinite(p) ? null : Math.round(p) / 100;
    let rn = 4;
    for (const [ri, r] of rows.entries()) {
      rn++; const row = ws.getRow(rn), sp = lineSpec(r), bold = r.t !== "item", nextDbl = rows[ri + 1] && rows[ri + 1].double;
      // chữ: tiêu đề ở ô bắt đầu tầng (tràn sang phải), mục ở cột tên, tổng căn phải ở cột tên
      const tc = r.t === "head" ? r.d + 1 : NC;
      Object.assign(row.getCell(tc), { value: r.label, font: font(bold), alignment: { horizontal: r.t === "total" ? "right" : "left", vertical: "middle" } });
      row.getCell(CODE).value = r.t === "item" ? (r.grp === "THU" ? "T:" : "C:") + r.id : r.code;
      if (r.row) {
        const x = r.row, v = [x.prev, x.cur, pctV(x.dPct), x.next, x.lkPlan, x.lkAct, pctV(x.lkPct)];
        v.forEach((val, i) => {
          const c = row.getCell(V0 + i);
          c.value = x.noPct && (i === 2 || i === 6) ? "" : val === null ? (i === 2 ? "mới" : "—") : val;
          c.numFmt = i === 2 || i === 6 ? "0%" : "#,##0";
          c.alignment = { horizontal: "right", vertical: "middle" };
          const fl = i === 2 ? x.flagCur : i === 6 ? x.flagLk : null;
          c.font = font(bold || i === 1, 11, fl === "neg" ? "FFB23A2E" : fl === "pos" ? "FF23744F" : (typeof val === "number" && val < 0 && i !== 2 && i !== 6 ? "FFB23A2E" : undefined));
          if (fl) c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fl === "neg" ? "FFF8E3DF" : "FFE3F1E9" } };
        });
      }
      for (let c = 1; c <= VN; c++) {
        const k = c - 1, b = {};                        // k: cột đơn vị 0..GUT (lề+tên), sau đó là cột số
        if (c === 1) b.left = LINE;
        if (c >= V0) b.left = LINE;
        if (c === VN) b.right = LINE;
        if (k <= GUT && sp.left.includes(k)) b.left = LINE;
        const inSpan = from => from !== null && (k >= from || c >= V0);
        if (inSpan(sp.top)) b.top = sp.double ? DBL : LINE;
        if (inSpan(sp.bottom)) b.bottom = LINE;
        if (nextDbl) b.bottom = DBL;
        if (r.final) { b.bottom = DBL; row.getCell(c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF3EADB" } }; }
        row.getCell(c).border = b;
      }
      row.height = 20;
    }
    const g = wb.addWorksheet("Huong dan");
    g.getColumn(1).width = 110;
    ["Hướng dẫn sửa đầu mục rồi nhập lại vào app (trang Biến động → Nhập Excel):",
     "- Dòng tiêu đề nhóm ở cột B, dạng “Ⓐ. Tên nhóm” (hoặc “A. Tên nhóm”). Sửa chữ sau dấu chấm để đổi tên nhóm.",
     "- Mục nằm ở cột C, dưới dòng tiêu đề nhóm. Sửa tên tại chỗ; chèn thêm dòng để thêm mục; xóa tên để ẩn mục; đổi chỗ dòng để đổi thứ tự.",
     "- Thêm nhóm mới: chèn một dòng có “Ⓔ. Tên nhóm” ở cột B rồi các dòng mục bên dưới (cột C).",
     "- Cột K (ẩn) giữ mã của từng mục để số liệu cũ gắn đúng mục; không xóa cột này. Các con số chỉ để xem, không được nhập ngược."].forEach((t, i) => { const c = g.getCell(i + 1, 1); c.value = t; c.font = font(i === 0, 11); });
    const buf = await wb.xlsx.writeBuffer();
    download(`Bien-dong-thu-chi-${period.short.replace("/", "-")}.xlsx`, new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  } catch (e) { console.error(e); toast("Lỗi xuất Excel: " + e.message, 6000); }
}

const CIRC_RE = /^\s*(?:([Ⓐ-Ⓩ])\s*[.)]?|([A-Z])\s*[.)])\s*(.+)$/;
async function importCats(file) {
  try {
    const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
    const sh = wb.Sheets["Bien dong"] || wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sh, { header: 1, defval: "" });
    const hi = rows.findIndex(r => r.slice(0, 3).some(c => norm(c) === "muc"));
    if (hi < 0) throw new Error("Không thấy bảng đầu mục (dòng tiêu đề “Mục”). Hãy dùng file xuất từ nút Xuất Excel làm mẫu.");
    const codeCol = rows[hi].findIndex(c => norm(c) === "ma");
    const entries = []; let sec = null;
    for (const r of rows.slice(hi + 1)) {
      const cells = [0, 1, 2].map(i => String(r[i] ?? "").trim());
      const first = cells.findIndex(x => x), txt = first >= 0 ? cells[first] : "";
      const code = codeCol >= 0 ? String(r[codeCol] ?? "").trim() : "";
      if (!txt) continue;
      const n0 = norm(txt);
      if (code === "S" || /^tong\b|^can doi|^du kien|^ton quy/.test(n0)) continue;
      if (code === "G:THU" || n0 === "thu") { sec = { kind: "thu" }; continue; }
      if (code === "H:CHI" || n0 === "chi" || code === "X" || n0.startsWith("tong hop")) { sec = code === "X" || n0.startsWith("tong hop") ? { kind: "X" } : null; continue; }
      const m = txt.match(CIRC_RE);
      const isHead = code.startsWith("G:") || (!code && m && first <= 1);
      if (isHead) {
        let gid = code.startsWith("G:") ? code.slice(2) : (m[1] || m[2]);
        if (gid.charCodeAt(0) >= 0x24B6) gid = String.fromCharCode(gid.charCodeAt(0) - 0x24B6 + 65);
        sec = { kind: "chi", gid, gname: (m ? m[3] : txt).trim() }; continue;
      }
      if (!sec || sec.kind === "X") continue;
      const id = code.startsWith("C:") || code.startsWith("T:") ? code.slice(2) : "";
      entries.push({ type: sec.kind, gid: sec.gid, gname: sec.gname, id, name: txt });
    }
    if (!entries.some(e => e.type === "chi")) throw new Error("File không có mục chi nào.");
    const s = state.settings;
    const oldCats = new Map(s.cats.map(c => [c.id, c])), oldInc = new Map(s.incomeCats.map(c => [c.id, c]));
    const groups = [], gSeen = new Map(), cats = [], inc = [], used = new Set();
    let added = 0, renamed = 0;
    for (const e of entries) {
      if (e.type === "thu") {
        let id = e.id; const o = oldInc.get(id);
        if (!o) { id = "t_" + uid(); added++; } else if (o.name !== e.name) renamed++;
        if (used.has(id)) continue; used.add(id);
        inc.push({ ...(o || { kw: [] }), id, name: e.name, active: true }); continue;
      }
      if (!gSeen.has(e.gid)) { const g = { id: e.gid, name: e.gname || `Nhóm ${e.gid}`, active: true }; gSeen.set(e.gid, g); groups.push(g); }
      let id = e.id; const o = oldCats.get(id);
      if (!o) { id = "c_" + uid(); added++; } else if (o.name !== e.name || o.g !== e.gid) renamed++;
      if (used.has(id)) continue; used.add(id);
      cats.push({ ...(o || { kw: [] }), id, g: e.gid, name: e.name, active: true });
    }
    let hidden = 0;
    for (const c of s.cats) if (!used.has(c.id)) {
      if (!gSeen.has(c.g)) { const g0 = s.groups.find(g => g.id === c.g) || { id: c.g, name: `Nhóm ${c.g}` }; const g = { ...g0, active: false }; gSeen.set(c.g, g); groups.push(g); }
      cats.push({ ...c, active: false }); if (c.active !== false) hidden++;
    }
    for (const c of s.incomeCats) if (!used.has(c.id)) inc.push({ ...c, active: c.id === "cung_duong" ? true : false });
    const gRen = groups.filter(g => { const o = s.groups.find(x => x.id === g.id); return o && o.name !== g.name; }).length;
    const msg = `Nhập đầu mục từ "${file.name}":\n- ${groups.filter(g => g.active !== false).length} nhóm (${gRen} nhóm đổi tên), ${cats.filter(c => c.active).length} mục chi, ${inc.filter(c => c.active !== false).length} mục thu\n- ${added} mục mới, ${renamed} mục đổi tên/nhóm, ${hidden} mục không còn trong file sẽ chuyển sang Ẩn\n\nĐồng ý ghi?`;
    if (!confirm(msg)) return;
    await api.saveSettings({ groups, cats, incomeCats: inc });
    toast("Đã nhập đầu mục từ Excel", 4000); render(true);
  } catch (e) { console.error(e); toast("Không nhập được: " + e.message, 6000); }
}

// ================= ĐĂNG NHẬP =================
function renderAuth() {
  let mode = "in";
  const draw = () => {
    $("#app").innerHTML = `<div class="auth"><div class="card"><div class="logo"><img src="icons/book-icon-192.png" alt=""><h1>Tài chính TVTL</h1><span class="muted">${esc(state.settings.org)}</span></div>
      <div class="stack" style="gap:12px">
        ${mode === "up" ? `<div class="field"><label>Họ tên / Pháp danh</label><input class="input" id="au-name" autocomplete="name"></div>` : ""}
        <div class="field"><label>Email</label><input class="input" id="au-email" type="email" autocomplete="email"></div>
        ${mode !== "reset" ? `<div class="field"><label>Mật khẩu</label><input class="input" id="au-pw" type="password" autocomplete="${mode === "up" ? "new-password" : "current-password"}"></div>` : ""}
        <button class="btn primary" id="au-go">${{ in: "Đăng nhập", up: "Đăng ký tài khoản", reset: "Gửi email đặt lại mật khẩu" }[mode]}</button>
        <div class="row"><button class="btn ghost small" id="au-sw">${mode === "in" ? "Đăng ký mới" : "Đã có tài khoản"}</button>${mode === "in" ? `<button class="btn ghost small" id="au-reset">Quên mật khẩu</button>` : ""}</div>
        <p class="muted small center" id="au-msg" style="margin:0"></p></div></div></div>`;
    $("#au-sw").onclick = () => { mode = mode === "in" ? "up" : "in"; draw(); };
    $("#au-reset") && ($("#au-reset").onclick = () => { mode = "reset"; draw(); });
    $("#au-go").onclick = async () => {
      const e = $("#au-email").value.trim(), p = $("#au-pw")?.value || "";
      const msg = $("#au-msg");
      try {
        if (mode === "in") await api.signIn(e, p);
        else if (mode === "up") { if (p.length < 6) throw new Error("Mật khẩu tối thiểu 6 ký tự"); await api.signUp(e, p, $("#au-name").value.trim()); }
        else { await api.resetPw(e); msg.textContent = "Đã gửi email đặt lại mật khẩu."; }
      } catch (err) { msg.textContent = viErr(err); msg.className = "small center neg"; }
    };
  };
  draw();
}
function viErr(e) {
  const c = e.code || "";
  if (c.includes("invalid-credential") || c.includes("wrong-password") || c.includes("user-not-found")) return "Sai email hoặc mật khẩu.";
  if (c.includes("email-already-in-use")) return "Email này đã có tài khoản.";
  if (c.includes("invalid-email")) return "Email không hợp lệ.";
  if (c.includes("too-many-requests")) return "Thử lại sau ít phút.";
  if (c.includes("network")) return "Không có mạng.";
  return e.message;
}
function renderWaiting() {
  $("#app").innerHTML = `<div class="auth"><div class="card center"><div class="logo"><img src="icons/book-icon-192.png" alt=""><h1>Chờ cấp quyền</h1></div>
    <p>Tài khoản <b>${esc(state.me.email)}</b> đã được tạo. Xin báo viện chủ vào Cài đặt → Người dùng để cấp quyền.</p>
    <button class="btn" id="w-out">Đăng xuất</button></div></div>`;
  $("#w-out").onclick = () => api.signOut();
}
