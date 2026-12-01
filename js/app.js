import { state, subscribe, initStore, api, can, ROLES } from "./store.js";
import { actual, plan, variance, alerts, periodOf, balanceAfter, yearSeries, bumpCache, catName, openingOf } from "./analysis.js";
import { readExcel, readPdf, rowsToItems, classify, autoMap, FIELD_LABELS } from "./importer.js";
import { buildReport } from "./report.js";
import { $, $$, esc, norm, money, moneyD, signed, pct, pctStr, todayStr, ymOf, addMonths, monthLabel, monthShort, dmy, monthsBetween, uid, toast, compressImage, download, parseAmount } from "./util.js";
import { makeSample } from "./sample.js";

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
const svg = (k, cls = "") => `<svg viewBox="0 0 24 24" class="${cls}" aria-hidden="true">${I[k]}</svg>`;

const NAV = [
  { id: "tong-quan", label: "Tổng quan", icon: "home" },
  { id: "giao-dich", label: "Giao dịch", icon: "list" },
  { id: "nhap-lieu", label: "Nhập liệu", icon: "upload" },
  { id: "bien-dong", label: "Biến động", icon: "chart" },
  { id: "ngan-sach", label: "Ngân sách", icon: "wallet" },
  { id: "bao-cao", label: "Báo cáo", icon: "file" },
  { id: "cai-dat", label: "Cài đặt", icon: "gear" },
];
const BOTTOM = ["tong-quan", "giao-dich", "nhap-lieu", "bien-dong", "khac"];

const ui = { ym: ymOf(todayStr()), pkind: "thang", f: { type: "", cat: "", status: "", q: "" }, sel: new Set(), imp: null, charts: [], mobile: matchMedia("(max-width: 820px)").matches };
const role = () => state.me?.role || "xem";

// ---------- khởi động ----------
let deferredInstall = null;
addEventListener("beforeinstallprompt", e => { e.preventDefault(); deferredInstall = e; });
if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register("sw.js").catch(() => {});
matchMedia("(max-width: 820px)").addEventListener("change", e => { ui.mobile = e.matches; render(); });
addEventListener("hashchange", () => render());

let started = false;
window.addEventListener("DOMContentLoaded", start);
if (document.readyState !== "loading") start();
async function start() {
  if (started) return; started = true;
  try {
    await initStore(me => { if (!me) renderAuth(); else if (me.role === "cho") renderWaiting(); else render(); });
  } catch (e) { $("#app").innerHTML = `<div class="boot">Không khởi động được: ${esc(e.message)}</div>`; }
  subscribe(() => { bumpCache(); if (state.me && state.me.role !== "cho" && livePage()) render(true); });
}
const route = () => (location.hash.replace(/^#\/?/, "") || "tong-quan").split("?")[0];
function livePage() { return ["tong-quan", "giao-dich", "bien-dong", "khac"].includes(route()) && !$(".modal-bg"); }

// ---------- khung ----------
function shell(title, tools, body) {
  const r = route();
  const navHtml = NAV.map(n => `<a class="nav-item ${r === n.id ? "active" : ""}" href="#/${n.id}">${svg(n.icon)}<span>${n.label}</span></a>`).join("");
  const bottom = BOTTOM.map(id => {
    const n = id === "khac" ? { id, label: "Khác", icon: "more" } : NAV.find(x => x.id === id);
    const act = r === id || (id === "khac" && ["ngan-sach", "bao-cao", "cai-dat", "khac"].includes(r));
    return `<a class="nav-item ${act ? "active" : ""}" href="#/${n.id}">${svg(n.icon)}<span>${n.label}</span></a>`;
  }).join("");
  return `<div class="shell">
    <nav class="side"><div class="brand"><img src="icons/icon-192.png" alt=""><div><b>Tài chính TVTL</b><span>${esc(state.settings.org)}</span></div></div>
      ${navHtml}<div class="spacer"></div><div class="who">${esc(state.me?.name || "")}<br>${esc(ROLES[role()] || "")}</div></nav>
    <main class="main">
      ${state.mode === "local" ? `<div class="demo-banner">Chế độ dùng thử: dữ liệu chỉ lưu trên trình duyệt của máy này. Cấu hình Firebase để dùng chung nhiều người (xem HUONG-DAN).</div>` : ""}
      <div class="topbar"><h1>${title}</h1>${tools || ""}</div>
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
  const r = route();
  const page = PAGES[r] || PAGES["tong-quan"];
  const y = live ? scrollY : 0;
  const keepFocus = live && document.activeElement && document.activeElement.id;
  $("#app").innerHTML = page.html();
  bindMonthPicker($("#app"));
  page.bind && page.bind($("#app"));
  if (live) { scrollTo(0, y); if (keepFocus && $("#" + keepFocus)) { const el = $("#" + keepFocus); el.focus(); if (el.setSelectionRange && el.value) el.setSelectionRange(el.value.length, el.value.length); } }
  else scrollTo(0, 0);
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
          ${gsum.map(x => `<div class="bar-row"><span>${x.g.id}. ${esc(x.g.name)}</span><div class="track"><div class="fill" style="width:${x.v / gmax * 100}%"></div></div><span class="right">${money(x.v)}</span></div>`).join("")}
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
      s.groups.map(g => `<optgroup label="${g.id}. ${esc(g.name)}">${s.cats.filter(c => c.g === g.id).map(c => `<option value="${c.id}" ${ui.f.cat === c.id ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</optgroup>`).join("") +
      `<option value="chuyen" ${ui.f.cat === "chuyen" ? "selected" : ""}>Chuyển quỹ</option>`;
    const tools = `${monthPicker()}${can.write(role()) ? `<button class="btn primary" id="new-tx">${svg("plus")}Lập phiếu</button>` : ""}`;
    const bulk = can.approve(role()) ? `<div class="preview-tools" id="bulk" ${ui.sel.size ? "" : 'style="display:none"'}><b>${ui.sel.size} đã chọn</b><select class="select" id="bulk-cat" style="width:260px"><option value="">Gán vào mục…</option>${s.groups.map(g => `<optgroup label="${g.id}. ${esc(g.name)}">${s.cats.filter(c => c.g === g.id && c.active !== false).map(c => `<option value="${c.id}">${esc(c.name)}</option>`).join("")}</optgroup>`).join("")}</select><button class="btn" id="bulk-apply">Gán mục</button><button class="btn" id="bulk-ok">Duyệt</button><button class="btn ghost" id="bulk-clear">Bỏ chọn</button></div>` : "";
    const body = !list.length ? `<div class="empty">Không có giao dịch nào phù hợp.</div>` : ui.mobile ?
      `<div class="tx-list">${list.map(t => `<div class="tx" data-id="${t.id}"><div class="d">${dmy(t.date)} · ${esc(catName(t.cat, t.type))}</div><div class="amt ${t.type === "thu" ? "pos" : t.type === "chi" ? "" : "muted"}">${t.type === "thu" ? "+" : t.type === "chi" ? "−" : ""}${money(t.amount)}</div><div class="desc">${esc(t.desc || "(không có nội dung)")}</div><div class="meta">${t.status === "cho" ? '<span class="badge warn">Chờ duyệt</span>' : ""}${t.hasReceipt ? '<span class="badge">Có chứng từ</span>' : ""}</div></div>`).join("")}</div>` :
      `<div class="table-wrap"><table class="t"><thead><tr>${can.approve(role()) ? '<th style="width:36px"><input type="checkbox" id="sel-all"></th>' : ""}<th>Ngày</th><th>Nội dung</th><th>Mục</th><th class="num">Thu</th><th class="num">Chi</th><th>Trạng thái</th></tr></thead><tbody>
        ${list.map(t => `<tr class="click" data-id="${t.id}">${can.approve(role()) ? `<td><input type="checkbox" class="sel" data-sel="${t.id}" ${ui.sel.has(t.id) ? "checked" : ""}></td>` : ""}<td class="nowrap">${dmy(t.date)}</td><td>${esc(t.desc || "")}${t.hasReceipt ? ' <span class="badge">CT</span>' : ""}</td><td>${esc(catName(t.cat, t.type))}</td><td class="num pos">${t.type === "thu" ? money(t.amount) : ""}</td><td class="num">${t.type === "chi" ? money(t.amount) : t.type === "chuyen" ? `<span class="muted">${money(t.amount)}</span>` : ""}</td><td>${t.status === "cho" ? '<span class="badge warn">Chờ duyệt</span>' : '<span class="badge pos">Đã duyệt</span>'}</td></tr>`).join("")}
      </tbody></table></div>`;
    return shell("Giao dịch", tools, `
      <div class="card">
        <div class="row wrap">
          <div class="seg" id="f-type">${[["", "Tất cả"], ["thu", "Thu"], ["chi", "Chi"], ["chuyen", "Chuyển"]].map(([v, l]) => `<button data-v="${v}" class="${ui.f.type === v ? "on" : ""}">${l}</button>`).join("")}</div>
          <select class="select" id="f-cat">${catOpts}</select>
          <select class="select" id="f-status"><option value="">Mọi trạng thái</option><option value="cho" ${ui.f.status === "cho" ? "selected" : ""}>Chờ duyệt</option><option value="duyet" ${ui.f.status === "duyet" ? "selected" : ""}>Đã duyệt</option></select>
          <input class="input" id="f-q" placeholder="Tìm nội dung, số tiền…" value="${esc(ui.f.q)}">
        </div>
        <p class="muted small" style="margin:12px 0 0">${list.length} giao dịch · Thu <b class="pos">${money(tt)}</b> · Chi <b>${money(tc)}</b>${ui.f.status === "cho" ? " · đang lọc: chờ duyệt (mọi tháng)" : ""}</p>
        ${bulk}
        <div style="margin-top:12px">${body}</div>
      </div>`);
  },
  bind(root) {
    $$("#f-type button", root).forEach(b => b.onclick = () => { ui.f.type = b.dataset.v; render(); });
    $("#f-cat", root).onchange = e => { ui.f.cat = e.target.value; render(); };
    $("#f-status", root).onchange = e => { ui.f.status = e.target.value; render(); };
    let qt; $("#f-q", root).oninput = e => { clearTimeout(qt); qt = setTimeout(() => { ui.f.q = e.target.value; render(true); }, 250); };
    $("#new-tx", root) && ($("#new-tx", root).onclick = () => txModal(null));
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
  return `<select class="select" id="${id}">${s.groups.map(g => `<optgroup label="${g.id}. ${esc(g.name)}">${s.cats.filter(c => c.g === g.id && (c.active !== false || c.id === val)).map(c => `<option value="${c.id}" ${c.id === val ? "selected" : ""}>${esc(c.name)}</option>`).join("")}</optgroup>`).join("")}</select>`;
}
function txModal(t, presetType = "chi") {
  const isNew = !t;
  const ro = !can.write(role()) || (!isNew && role() === "thuquy" && t.status !== "cho");
  t = t || { date: todayStr(), type: presetType, amount: "", cat: presetType === "thu" ? "cung_duong" : "vat_thuc", method: "tm", desc: "", party: "", status: "cho", source: "phieu" };
  let type = t.type, receiptData = null;
  const root = $("#modal-root");
  const draw = () => {
    root.innerHTML = `<div class="modal-bg"><div class="modal" role="dialog" aria-modal="true">
      <h2>${isNew ? "Lập phiếu" : t.source === "saoke" ? "Giao dịch từ sao kê" : "Phiếu " + (t.type === "thu" ? "thu" : "chi")}</h2>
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
    const amt = $("#m-amt"); amt.oninput = () => { const v = parseAmount(amt.value); amt.value = v ? money(v) : ""; };
    $("#m-cancel").onclick = close;
    $(".modal-bg").onclick = e => { if (e.target.classList.contains("modal-bg")) close(); };
    if (t.hasReceipt && !receiptData) api.getReceipt(t.id).then(d => { if (d && $("#m-rc")) $("#m-rc").innerHTML = `<img class="receipt-img" src="${d}" alt="Chứng từ">`; });
    if (receiptData) $("#m-rc").innerHTML = `<img class="receipt-img" src="${receiptData}" alt="Chứng từ">`;
    $("#m-file") && ($("#m-file").onchange = async e => { const f = e.target.files[0]; if (!f) return; receiptData = await compressImage(f); $("#m-rc").innerHTML = `<img class="receipt-img" src="${receiptData}" alt="Chứng từ">`; });
    $("#m-del") && ($("#m-del").onclick = async () => { if (!confirm("Xóa giao dịch này?")) return; await api.deleteTx(t.id); close(); toast("Đã xóa"); });
    $("#m-save") && ($("#m-save").onclick = save);
  };
  const snapshot = () => { t.date = $("#m-date").value; t.amount = parseAmount($("#m-amt").value); t.cat = $("#m-cat").value; t.method = $("#m-method").value; t.party = $("#m-party").value; t.desc = $("#m-desc").value; };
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
PAGES["nhap-lieu"] = {
  html() {
    const imp = ui.imp;
    const w = can.write(role());
    let pv = "";
    if (imp) {
      const sel = imp.rows.filter(r => r.include);
      const st = sel.reduce((a, r) => (a[r.type] = (a[r.type] || 0) + r.amount, a), {});
      const months = [...new Set(imp.rows.map(r => ymOf(r.date)))].sort();
      const mapUi = imp.kind === "excel" ? `<details ${imp.rows.length ? "" : "open"}><summary class="small" style="cursor:pointer;margin-bottom:10px">Cột đã nhận diện (bấm để sửa nếu đọc sai)</summary><div class="map-row">${Object.entries(FIELD_LABELS).map(([f, l]) => `<div class="field"><label>${l}</label><select class="select" data-map="${f}"><option value="">—</option>${imp.headers.map((h, i) => `<option value="${i}" ${imp.map[f] === i ? "selected" : ""}>${esc(h || "Cột " + (i + 1))}</option>`).join("")}</select></div>`).join("")}</div></details>`
        : `<p class="muted small">${imp.headerFound ? "Đã nhận diện tiêu đề cột trong PDF." : "Không thấy tiêu đề cột: thu/chi được đoán theo dấu ± hoặc biến động số dư. Hãy kiểm tra cột Loại."} Kiểm tra kỹ từng dòng trước khi lưu.</p>`;
      pv = `<div class="card" style="margin-top:var(--gap)">
        <div class="card-head"><h2>Xem trước: ${esc(imp.name)}</h2><span class="badge acc">${imp.kind === "pdf" ? "PDF" : "Excel/CSV"}</span></div>
        ${mapUi}
        <p>${imp.rows.length} dòng · ${months.map(monthLabel).join(", ") || "—"} · Đã chọn ${sel.length}: thu <b class="pos">${money(st.thu || 0)}</b>, chi <b>${money(st.chi || 0)}</b>${st.chuyen ? `, chuyển quỹ ${money(st.chuyen)}` : ""}${imp.rows.some(r => r.dup) ? ` · <span class="badge">${imp.rows.filter(r => r.dup).length} dòng đã có, tự bỏ chọn</span>` : ""}</p>
        <div class="preview-tools"><button class="btn" id="pv-all">Chọn tất cả</button><button class="btn" id="pv-none">Bỏ chọn</button><span class="spacer"></span><button class="btn" id="pv-cancel">Hủy</button><button class="btn primary" id="pv-save" ${sel.length ? "" : "disabled"}>Lưu ${sel.length} giao dịch</button></div>
        <div class="table-wrap" style="max-height:65vh"><table class="t pv"><thead><tr><th></th><th>Ngày</th><th>Nội dung</th><th>Loại</th><th class="num">Số tiền</th><th>Mục</th><th>Ghi chú</th></tr></thead><tbody>
        ${imp.rows.map((r, i) => `<tr class="${r.dup ? "dup" : ""}"><td><input type="checkbox" data-inc="${i}" ${r.include ? "checked" : ""}></td><td class="nowrap">${dmy(r.date)}</td><td class="descc">${esc(r.desc)}</td>
          <td><select class="select" data-type="${i}" style="min-width:110px"><option value="thu" ${r.type === "thu" ? "selected" : ""}>Thu</option><option value="chi" ${r.type === "chi" ? "selected" : ""}>Chi</option><option value="chuyen" ${r.type === "chuyen" ? "selected" : ""}>Chuyển quỹ</option></select></td>
          <td class="num ${r.type === "thu" ? "pos" : ""}">${money(r.amount)}</td><td>${catSelect(r.type, r.cat, "pc" + i).replace('class="select"', `class="select" data-cat="${i}"`)}</td>
          <td class="small">${r.matchId ? `<span class="badge pos">${esc(r.note)}</span>` : r.dup ? '<span class="badge">Đã có</span>' : r.type === "chi" && !r.auto ? '<span class="badge warn">Chưa rõ mục</span>' : ""}</td></tr>`).join("")}
        </tbody></table></div></div>`;
    }
    return shell("Nhập liệu", "", `
      <div class="grid k2">
        <div class="card"><h2>Sao kê ngân hàng</h2>
          <label class="drop" id="drop">${svg("upload")}<b>Chọn hoặc kéo thả file sao kê</b><span class="muted small">Excel (.xlsx, .xls), CSV hoặc PDF gốc từ ngân hàng</span>
            <input type="file" id="bank-file" accept=".xlsx,.xls,.csv,.pdf,application/pdf" hidden ${w ? "" : "disabled"}></label>
          <p class="muted small" style="margin-bottom:0">Tiền vào được ghi là thu cúng dường. Tiền ra được tự gán mục theo từ khóa và tự khớp với phiếu chi chuyển khoản cùng số tiền. Dòng đã nhập trước đó sẽ không bị nhập trùng.</p></div>
        <div class="card"><h2>Phiếu thu / chi</h2>
          <p class="muted">Dùng cho khoản chi tiền mặt, hoặc chi chuyển khoản muốn ghi kèm hóa đơn trước khi có sao kê.</p>
          <div class="row"><button class="btn primary" id="new-chi" ${w ? "" : "disabled"}>Lập phiếu chi</button><button class="btn" id="new-thu" ${w ? "" : "disabled"}>Lập phiếu thu</button></div></div>
      </div>${pv}`);
  },
  bind(root) {
    $("#new-chi", root).onclick = () => txModal(null, "chi");
    $("#new-thu", root).onclick = () => txModal(null, "thu");
    const inp = $("#bank-file", root), drop = $("#drop", root);
    inp.onchange = () => inp.files[0] && loadBank(inp.files[0]);
    drop.ondragover = e => { e.preventDefault(); drop.classList.add("over"); };
    drop.ondragleave = () => drop.classList.remove("over");
    drop.ondrop = e => { e.preventDefault(); drop.classList.remove("over"); const f = e.dataTransfer.files[0]; if (f) loadBank(f); };
    if (!ui.imp) return;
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
  },
};
async function loadBank(file) {
  toast("Đang đọc file…", 1500);
  try {
    const isPdf = /\.pdf$/i.test(file.name) || file.type === "application/pdf";
    const res = isPdf ? await readPdf(file) : await readExcel(file);
    if (!res.items.length) throw new Error("Không tìm thấy dòng giao dịch nào.");
    ui.imp = { name: file.name, kind: res.kind, headers: res.headers, map: res.map, raw: res.rows, hi: res.hi, headerFound: res.headerFound, rows: classify(res.items) };
    render(); toast(`Đã đọc ${res.items.length} giao dịch`);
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
    ui.imp = null; if (adds[0]) ui.ym = ymOf(adds[adds.length - 1].date); location.hash = "#/giao-dich";
  } catch (e) { toast("Lỗi khi lưu: " + e.message, 6000); $("#pv-save").disabled = false; }
}

// ================= BIẾN ĐỘNG =================
PAGES["bien-dong"] = {
  html() {
    const P = periodOf(ui.pkind, ui.ym);
    const V = variance(P), al = alerts(P);
    const u = { thang: "Tháng", quy: "Quý", nam: "Năm" }[ui.pkind];
    const cell = (v, fl) => `<td class="num ${fl === "neg" ? "hl-neg" : fl === "pos" ? "hl-pos" : ""}">${v}</td>`;
    const rows = V.rows.map(r => {
      if (r.kind === "grp" || r.kind === "grp2") return `<tr class="grp"><td class="sticky" colspan="1">${esc(r.name)}</td><td colspan="7"></td></tr>`;
      const cls = r.kind === "cat" ? "" : r.kind === "sub" ? "sub" : "total";
      const link = r.kind === "cat" && ui.pkind === "thang" ? `data-cat="${r.id}"` : "";
      const neg = v => v < 0 ? `<span class="neg">${signed(v)}</span>` : r.kind === "bal" ? signed(v) : money(v);
      return `<tr class="${cls} ${link ? "click" : ""}" ${link}><td class="sticky ${r.kind === "cat" ? "indent" : ""}">${esc(r.name)}</td>
        <td class="num">${neg(r.prev)}</td><td class="num"><b>${neg(r.cur)}</b></td>${cell(pctStr(r.dPct), r.flagCur)}<td class="num">${neg(r.next)}</td><td class="num">${neg(r.lkPlan)}</td><td class="num">${neg(r.lkAct)}</td>${cell(r.lkPct === null ? "—" : pctStr(r.lkPct), r.flagLk)}</tr>`;
    }).join("");
    const tools = `<div class="seg" id="pk" style="width:240px">${[["thang", "Tháng"], ["quy", "Quý"], ["nam", "Năm"]].map(([v, l]) => `<button data-v="${v}" class="${ui.pkind === v ? "on" : ""}">${l}</button>`).join("")}</div>${monthPicker()}`;
    return shell("Biến động thu chi", tools, `
      <div class="card"><h2>Cảnh báo bất thường · ${P.label}</h2>${alertsHtml(al)}</div>
      <div class="card" style="margin-top:var(--gap)">
        <div class="card-head"><h2>Bảng biến động · ${P.label}</h2><span class="muted small">Đơn vị: đồng · lũy kế từ đầu năm · ngưỡng ±${state.settings.threshold}%</span></div>
        ${!V.hasPlan ? `<p class="muted small">Chưa có ngân sách kế hoạch nên các cột KH để trống. <a href="#/ngan-sach">Lập ngân sách</a></p>` : ""}
        <div class="table-wrap"><table class="t var-table"><thead><tr><th class="sticky">Mục</th><th class="num">${u} trước</th><th class="num">${u} này</th><th class="num">±%</th><th class="num">${u} sau (KH)</th><th class="num">Lũy kế KH</th><th class="num">Lũy kế TT</th><th class="num">±% LK</th></tr></thead>
        <tbody>${rows}</tbody></table></div>
        <p class="muted small">Ô đỏ: biến động bất lợi vượt ngưỡng (chi tăng, thu giảm) hoặc vượt hạn mức. Ô xanh: biến động có lợi. ${ui.pkind === "thang" ? "Bấm vào một mục để xem giao dịch." : ""}</p>
      </div>`);
  },
  bind(root) {
    $$("#pk button", root).forEach(b => b.onclick = () => { ui.pkind = b.dataset.v; render(); });
    $$("tr[data-cat]", root).forEach(tr => tr.onclick = () => { ui.f = { type: "", cat: tr.dataset.cat, status: "", q: "" }; location.hash = "#/giao-dich"; });
  },
};

// ================= NGÂN SÁCH =================
PAGES["ngan-sach"] = {
  html() {
    const s = state.settings, b = state.budgets[ui.ym] || { income: 0, cats: {} };
    const ed = can.budget(role());
    const a = actual([ui.ym]), p3 = actual([1, 2, 3].map(k => addMonths(ui.ym, -k)));
    const inputCell = (key, v) => `<td class="num" style="width:180px"><input class="input right" inputmode="numeric" data-b="${key}" value="${v ? money(v) : ""}" ${ed ? "" : "disabled"}></td>`;
    const total = Object.values(b.cats || {}).reduce((x, y) => x + (Number(y) || 0), 0);
    return shell("Ngân sách kế hoạch", monthPicker(), `
      <div class="card">
        <div class="card-head"><h2>${monthLabel(ui.ym)}</h2><span class="muted small">Kế hoạch thu ${money(b.income)} · hạn mức chi ${money(total)} · dự kiến ${signed((Number(b.income) || 0) - total)}</span></div>
        ${ed ? `<div class="row wrap" style="margin-bottom:14px"><button class="btn" id="b-copy">Chép từ tháng trước</button><button class="btn" id="b-avg">Theo thực tế TB 3 tháng</button><button class="btn" id="b-year">Áp dụng đến hết năm</button><button class="btn primary" id="b-save">Lưu ngân sách</button></div>` : ""}
        <div class="table-wrap"><table class="t"><thead><tr><th class="sticky">Mục</th><th class="num">Kế hoạch tháng</th><th class="num">Thực tế tháng này</th><th class="num">TB 3 tháng trước</th></tr></thead><tbody>
          <tr class="grp"><td class="sticky">THU</td><td></td><td></td><td></td></tr>
          <tr><td class="sticky indent">Thu cúng dường dự kiến</td>${inputCell("income", b.income)}<td class="num">${money(a.thu)}</td><td class="num">${money(p3.thu / 3)}</td></tr>
          <tr class="grp"><td class="sticky">CHI</td><td></td><td></td><td></td></tr>
          ${s.groups.filter(g => g.active !== false).map(g => `<tr class="grp"><td class="sticky">${g.id}. ${esc(g.name)}</td><td></td><td></td><td></td></tr>` + s.cats.filter(c => c.g === g.id && c.active !== false).map(c => `<tr><td class="sticky indent">${esc(c.name)}</td>${inputCell(c.id, (b.cats || {})[c.id])}<td class="num">${money(a.cat[c.id] || 0)}</td><td class="num">${money((p3.cat[c.id] || 0) / 3)}</td></tr>`).join("")).join("")}
        </tbody></table></div></div>`);
  },
  bind(root) {
    $$("[data-b]", root).forEach(i => i.oninput = () => { const v = parseAmount(i.value); i.value = v ? money(v) : ""; });
    if (!$("#b-save", root)) return;
    const read = () => { const out = { income: 0, cats: {} }; $$("[data-b]", root).forEach(i => { const v = parseAmount(i.value); if (i.dataset.b === "income") out.income = v; else if (v) out.cats[i.dataset.b] = v; }); return out; };
    const fill = d => { $$("[data-b]", root).forEach(i => { const v = i.dataset.b === "income" ? d.income : (d.cats || {})[i.dataset.b]; i.value = v ? money(Math.round(v / 1000) * 1000) : ""; }); };
    $("#b-copy", root).onclick = () => { const p = state.budgets[addMonths(ui.ym, -1)]; if (!p) return toast("Tháng trước chưa có ngân sách"); fill(p); toast("Đã chép, bấm Lưu để ghi"); };
    $("#b-avg", root).onclick = () => { const p3 = actual([1, 2, 3].map(k => addMonths(ui.ym, -k))); const c = {}; Object.entries(p3.cat).forEach(([k, v]) => c[k] = v / 3); fill({ income: p3.thu / 3, cats: c }); toast("Đã điền theo TB 3 tháng, bấm Lưu để ghi"); };
    $("#b-save", root).onclick = async () => { await api.setBudget(ui.ym, read()); toast("Đã lưu ngân sách " + monthLabel(ui.ym)); render(); };
    $("#b-year", root).onclick = async () => {
      const d = read(), y = ui.ym.slice(0, 4), map = {};
      monthsBetween(ui.ym, `${y}-12`).forEach(m => map[m] = d);
      if (!confirm(`Ghi ngân sách này cho ${Object.keys(map).length} tháng, từ ${monthLabel(ui.ym)} đến hết năm ${y}?`)) return;
      await api.setBudgets(map); toast("Đã áp dụng đến hết năm"); render();
    };
  },
};

// ================= BÁO CÁO =================
PAGES["bao-cao"] = {
  html() {
    const P = periodOf(ui.pkind, ui.ym), a = actual(P.months);
    return shell("Báo cáo thu chi", "", `
      <div class="card" style="max-width:760px">
        <h2>Chọn kỳ báo cáo</h2>
        <div class="row" style="margin-bottom:12px"><div class="seg" id="pk">${[["thang", "Tháng"], ["quy", "Quý"], ["nam", "Năm"]].map(([v, l]) => `<button data-v="${v}" class="${ui.pkind === v ? "on" : ""}">${l}</button>`).join("")}</div>${monthPicker()}</div>
        <p>Kỳ: <b>${P.label}</b> · Thu <b class="pos">${money(a.thu)}</b> · Chi <b>${money(a.chi)}</b> · Cân đối <b class="${a.thu - a.chi < 0 ? "neg" : "pos"}">${signed(a.thu - a.chi)}</b> · ${a.n} giao dịch</p>
        <label class="small" style="display:block;margin-bottom:14px"><input type="checkbox" id="r-detail"> Kèm bảng kê chi tiết từng giao dịch</label>
        <div class="row"><button class="btn primary" id="r-pdf">${svg("download")}Xuất báo cáo PDF</button><button class="btn" id="r-xlsx">${svg("download")}Xuất sổ giao dịch Excel</button></div>
        <p class="muted small" style="margin-bottom:0">Báo cáo gồm: tổng hợp kế hoạch và thực tế, bảng biến động theo mục (kỳ trước, kỳ này, kỳ sau, lũy kế), các cảnh báo bất thường và phần ký duyệt.</p>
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
    return shell("Khác", "", `<div class="menu-list">${["ngan-sach", "bao-cao", "cai-dat"].map(id => { const n = NAV.find(x => x.id === id); return `<a class="nav-item" href="#/${id}">${svg(n.icon)}<span>${n.label}</span></a>`; }).join("")}</div>`);
  },
};

// ================= CÀI ĐẶT =================
PAGES["cai-dat"] = {
  html() {
    const s = state.settings, ed = can.settings(role()), y = ui.ym.slice(0, 4);
    const dis = ed ? "" : "disabled";
    const gOpts = sel => s.groups.map(g => `<option value="${g.id}" ${g.id === sel ? "selected" : ""}>Nhóm ${g.id}</option>`).join("");
    const cats = s.groups.map(g => {
      const n = s.cats.filter(c => c.g === g.id).length;
      return `<div class="grp-row"><label class="grp-name"><b>${g.id}.</b><input data-gn="${g.id}" value="${esc(g.name)}" aria-label="Tên nhóm ${g.id}" ${dis}></label><button class="btn" data-gadd="${g.id}" ${dis}>${svg("plus")}Thêm mục</button><select class="select" data-ga="${g.id}" ${dis}><option value="1">Đang dùng</option><option value="0" ${g.active === false ? "selected" : ""}>Ẩn nhóm</option></select><button class="btn icon danger" data-gdel="${g.id}" title="${n ? "Chỉ xóa được nhóm không còn mục" : "Xóa nhóm"}" ${ed && !n ? "" : "disabled"}>×</button></div>` +
        s.cats.filter(c => c.g === g.id).map(c => `<div class="cat-row"><input class="input" data-cn="${c.id}" value="${esc(c.name)}" ${dis}><select class="select" data-cg="${c.id}" title="Chuyển sang nhóm khác" ${dis}>${gOpts(g.id)}</select><select class="select" data-ca="${c.id}" ${dis}><option value="1">Đang dùng</option><option value="0" ${c.active === false ? "selected" : ""}>Ẩn</option></select><button class="btn icon" data-kw="${c.id}" title="Từ khóa tự gán" ${dis}>${svg("gear")}</button></div>`).join("");
    }).join("");
    const users = state.mode === "cloud" && can.users(role()) ? `<div class="card"><h2>Người dùng & phân quyền</h2><p class="muted small">Người mới đăng ký sẽ ở trạng thái "Chờ cấp quyền" cho đến khi viện chủ chọn quyền.</p>
      <div class="table-wrap"><table class="t"><thead><tr><th>Email</th><th>Tên</th><th>Quyền</th></tr></thead><tbody>${state.users.map(u => `<tr><td>${esc(u.email)}</td><td>${esc(u.name || "")}</td><td><select class="select" data-role="${u.uid}" ${u.uid === state.me.uid ? "disabled" : ""}>${Object.entries(ROLES).map(([k, l]) => `<option value="${k}" ${u.role === k ? "selected" : ""}>${l}</option>`).join("")}</select></td></tr>`).join("")}</tbody></table></div></div>` : "";
    return shell("Cài đặt", "", `<div class="stack">
      <div class="card"><h2>Thông tin chung</h2>
        <div class="row wrap"><div class="field"><label>Tên đơn vị (in trên báo cáo)</label><input class="input" id="s-org" value="${esc(s.org)}" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Số dư quỹ đầu năm ${y} (đ)</label><input class="input" id="s-open" inputmode="numeric" value="${s.opening?.[y] !== undefined && s.opening[y] !== "" ? money(s.opening[y]) : ""}" placeholder="${money(openingOf(Number(y)))} (tự tính)" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Ngưỡng cảnh báo (%)</label><input class="input" id="s-th" inputmode="numeric" value="${s.threshold}" ${ed ? "" : "disabled"}></div>
          <div class="field"><label>Chênh lệch tối thiểu để cảnh báo (đ)</label><input class="input" id="s-min" inputmode="numeric" value="${money(s.minDiff)}" ${ed ? "" : "disabled"}></div></div>
        ${ed ? `<div class="row" style="margin-top:14px;max-width:240px"><button class="btn primary" id="s-save">Lưu</button></div>` : ""}</div>
      <div class="card"><h2>Danh mục chi</h2><p class="muted small">Sửa tên nhóm (đầu mục chính) và tên mục, chuyển mục sang nhóm khác, ẩn nhóm/mục không dùng (dữ liệu cũ vẫn giữ). Nút bánh răng: từ khóa để app tự gán mục khi đọc sao kê. Sửa xong bấm Lưu danh mục.</p>${cats}
        ${ed ? `<div class="row" style="margin-top:16px"><button class="btn" id="g-add">${svg("plus")}Thêm nhóm</button><button class="btn primary" id="cat-save">Lưu danh mục</button></div>` : ""}</div>
      ${users}
      <div class="card"><h2>Dữ liệu</h2><div class="row wrap">
        <button class="btn" id="d-backup">Tải bản sao lưu (.json)</button>
        ${can.users(role()) ? `<label class="btn" for="d-restore">Khôi phục từ sao lưu</label><input type="file" id="d-restore" accept=".json" hidden>` : ""}
        ${state.mode === "local" ? `<button class="btn" id="d-sample">Tạo dữ liệu mẫu</button><button class="btn danger" id="d-wipe">Xóa dữ liệu dùng thử</button>` : ""}
      </div></div>
      <div class="card"><h2>Tài khoản & cài đặt app</h2>
        <p>${esc(state.me.name || "")} · ${esc(state.me.email || "")} · <span class="badge acc">${esc(ROLES[role()])}</span></p>
        <p class="muted small">Cài lên điện thoại: Android (Chrome) bấm ⋮ → "Thêm vào màn hình chính". iPhone (Safari) bấm nút Chia sẻ → "Thêm vào MH chính". Máy tính (Chrome/Edge) bấm biểu tượng cài đặt trên thanh địa chỉ.</p>
        <div class="row wrap">${deferredInstall ? `<button class="btn primary" id="a-install">Cài app lên máy này</button>` : ""}${state.mode === "cloud" ? `<button class="btn" id="a-out">Đăng xuất</button>` : ""}</div></div>
    </div>`);
  },
  bind(root) {
    const s = state.settings;
    $("#s-save", root) && ($("#s-save", root).onclick = async () => {
      const y = ui.ym.slice(0, 4), ov = $("#s-open", root).value.trim();
      const opening = { ...(s.opening || {}) }; if (ov) opening[y] = parseAmount(ov); else delete opening[y];
      await api.saveSettings({ org: $("#s-org", root).value.trim() || s.org, threshold: Math.max(1, parseInt($("#s-th", root).value) || 30), minDiff: parseAmount($("#s-min", root).value), opening });
      toast("Đã lưu cài đặt");
    });
    const cats = s.cats.map(c => ({ ...c })), groups = s.groups.map(g => ({ ...g }));
    const saveCats = async msg => { await api.saveSettings({ cats, groups }); toast(msg); render(true); };
    $$("[data-gn]", root).forEach(i => i.oninput = () => { groups.find(g => g.id === i.dataset.gn).name = i.value; });
    $$("[data-ga]", root).forEach(i => i.onchange = () => { groups.find(g => g.id === i.dataset.ga).active = i.value === "1"; });
    $$("[data-cn]", root).forEach(i => i.oninput = () => { cats.find(c => c.id === i.dataset.cn).name = i.value; });
    $$("[data-ca]", root).forEach(i => i.onchange = () => { cats.find(c => c.id === i.dataset.ca).active = i.value === "1"; });
    $$("[data-cg]", root).forEach(i => i.onchange = () => { const c = cats.find(x => x.id === i.dataset.cg); c.g = i.value; saveCats(`Đã chuyển "${c.name}" sang nhóm ${i.value}`); });
    $$("[data-kw]", root).forEach(b => b.onclick = () => {
      const c = cats.find(x => x.id === b.dataset.kw);
      const v = prompt(`Từ khóa tự gán cho "${c.name}" (không dấu, cách nhau bằng dấu phẩy):`, (c.kw || []).join(", "));
      if (v !== null) { c.kw = v.split(",").map(x => norm(x)).filter(Boolean); toast("Bấm Lưu danh mục để ghi"); }
    });
    $$("[data-gadd]", root).forEach(b => b.onclick = () => {
      const name = (prompt(`Tên mục mới trong nhóm ${b.dataset.gadd}:`) || "").trim(); if (!name) return;
      cats.push({ id: "c_" + uid(), g: b.dataset.gadd, name, kw: [], active: true }); saveCats("Đã thêm mục " + name);
    });
    $$("[data-gdel]", root).forEach(b => b.onclick = () => {
      const g = groups.find(x => x.id === b.dataset.gdel);
      if (cats.some(c => c.g === g.id)) return toast("Nhóm còn mục, hãy chuyển mục sang nhóm khác trước");
      if (!confirm(`Xóa nhóm ${g.id}. ${g.name}?`)) return;
      groups.splice(groups.indexOf(g), 1); saveCats("Đã xóa nhóm");
    });
    $("#g-add", root) && ($("#g-add", root).onclick = () => {
      const name = (prompt("Tên nhóm (đầu mục chính) mới:") || "").trim(); if (!name) return;
      const used = new Set(groups.map(g => g.id));
      let id = "A"; while (used.has(id)) id = String.fromCharCode(id.charCodeAt(0) + 1);
      groups.push({ id, name, active: true }); saveCats(`Đã thêm nhóm ${id}. ${name}`);
    });
    $("#cat-save", root) && ($("#cat-save", root).onclick = () => {
      if (groups.some(g => !g.name.trim()) || cats.some(c => !c.name.trim())) return toast("Tên nhóm và tên mục không được để trống");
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
  },
};

// ================= ĐĂNG NHẬP =================
function renderAuth() {
  let mode = "in";
  const draw = () => {
    $("#app").innerHTML = `<div class="auth"><div class="card"><div class="logo"><img src="icons/icon-192.png" alt=""><h1>Tài chính TVTL</h1><span class="muted">${esc(state.settings.org)}</span></div>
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
  $("#app").innerHTML = `<div class="auth"><div class="card center"><div class="logo"><img src="icons/icon-192.png" alt=""><h1>Chờ cấp quyền</h1></div>
    <p>Tài khoản <b>${esc(state.me.email)}</b> đã được tạo. Xin báo viện chủ vào Cài đặt → Người dùng để cấp quyền.</p>
    <button class="btn" id="w-out">Đăng xuất</button></div></div>`;
  $("#w-out").onclick = () => api.signOut();
}
