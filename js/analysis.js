// Tính toán: cân đối, biến động, cảnh báo.
import { state } from "./store.js";
import { addMonths, ymOf, pct, monthsBetween, circLetter } from "./util.js";

export function catsOf(s = state.settings) {
  const known = new Set(s.cats.map(c => c.id));
  return { cats: s.cats, groups: s.groups, income: s.incomeCats, known };
}

export function catName(id, type) {
  const s = state.settings;
  const list = type === "thu" ? s.incomeCats : s.cats;
  return (list.find(c => c.id === id) || {}).name || (type === "chuyen" ? "Chuyển quỹ" : type === "thu" ? "Cúng dường" : "Khác");
}

// ---- tổng hợp thực tế cho danh sách tháng ----
const cache = new Map();
let cacheVer = -1;
export function bumpCache() { cache.clear(); }
export function actual(months) {
  const key = months.join(",");
  if (cache.has(key)) return cache.get(key);
  const set = new Set(months);
  const r = { thu: 0, chi: 0, cat: {}, inc: {}, n: 0 };
  const known = new Set(state.settings.cats.map(c => c.id));
  const incKnown = new Set(state.settings.incomeCats.map(c => c.id));
  for (const t of state.tx.values()) {
    if (!set.has(ymOf(t.date))) continue;
    if (t.type === "thu") { r.thu += t.amount; const c = incKnown.has(t.cat) ? t.cat : "cung_duong"; r.inc[c] = (r.inc[c] || 0) + t.amount; r.n++; }
    else if (t.type === "chi") { r.chi += t.amount; const c = known.has(t.cat) ? t.cat : "khac"; r.cat[c] = (r.cat[c] || 0) + t.amount; r.n++; }
  }
  cache.set(key, r);
  return r;
}
// Kế hoạch thu theo nguồn thu. Bản cũ (trước 1.9.1) chỉ có một số `income` → tính là "Thu cúng dường".
export function planIncomes(b) {
  if (!b) return {};
  if (b.incomes && typeof b.incomes === "object") return b.incomes;
  return Number(b.income) ? { cung_duong: Number(b.income) } : {};
}
export function plan(months) {
  const r = { thu: 0, chi: 0, cat: {}, inc: {}, has: false };
  for (const m of months) {
    const b = state.budgets[m]; if (!b) continue;
    r.has = true;
    for (const [k, v] of Object.entries(planIncomes(b))) { r.inc[k] = (r.inc[k] || 0) + (Number(v) || 0); r.thu += Number(v) || 0; }
    for (const [k, v] of Object.entries(b.cats || {})) { r.cat[k] = (r.cat[k] || 0) + (Number(v) || 0); r.chi += Number(v) || 0; }
  }
  return r;
}

// ---- kỳ báo cáo ----
export function periodOf(kind, ym) {
  const [y, m] = ym.split("-").map(Number);
  if (kind === "quy") { const q = Math.ceil(m / 3); const s = `${y}-${String((q - 1) * 3 + 1).padStart(2, "0")}`; return { kind, months: monthsBetween(s, addMonths(s, 2)), label: `Quý ${q}/${y}`, short: `Q${q}/${y}` }; }
  if (kind === "nam") return { kind, months: monthsBetween(`${y}-01`, `${y}-12`), label: `Năm ${y}`, short: `${y}` };
  return { kind: "thang", months: [ym], label: `Tháng ${m}/${y}`, short: `T${m}/${y}` };
}
const shift = (months, k) => months.map(m => addMonths(m, k));

// ---- số dư ----
export function openingOf(y, depth = 0) {
  const o = state.settings.opening || {};
  if (o[y] !== undefined && o[y] !== null && o[y] !== "") return Number(o[y]);
  if (depth > 15) return 0;
  const prevMonths = monthsBetween(`${y - 1}-01`, `${y - 1}-12`);
  const a = actual(prevMonths);
  if (a.n === 0 && o[y - 1] === undefined) return 0;
  return openingOf(y - 1, depth + 1) + a.thu - a.chi;
}
export function balanceAfter(ym) {
  const y = Number(ym.slice(0, 4));
  const a = actual(monthsBetween(`${y}-01`, ym));
  return openingOf(y) + a.thu - a.chi;
}
// tồn quỹ đầu tháng ym (= tồn cuối tháng trước; tháng 1 lấy số dư đầu năm trong Cài đặt)
export function openBefore(ym) {
  return ym.endsWith("-01") ? openingOf(Number(ym.slice(0, 4))) : balanceAfter(addMonths(ym, -1));
}

// ---- bảng biến động ----
export function variance(period) {
  const s = state.settings, th = Number(s.threshold) || 30, minDiff = Number(s.minDiff) || 0;
  const L = period.months.length, last = period.months[L - 1], y = last.slice(0, 4);
  const cur = actual(period.months), prev = actual(shift(period.months, -L));
  const curPlan = plan(period.months), nextPlan = plan(shift(period.months, L));
  const lkMonths = monthsBetween(`${y}-01`, last);
  const lkA = actual(lkMonths), lkP = plan(lkMonths);
  const rows = [];
  const mk = (kind, name, v, isIncome, extra = {}) => {
    const r = { kind, name, ...v, dPct: pct(v.cur, v.prev), lkPct: v.lkPlan ? pct(v.lkAct, v.lkPlan) : null, ...extra };
    r.flagCur = flag(r.cur, r.prev, r.dPct, isIncome, th, minDiff, r.curPlan);
    r.flagLk = r.lkPlan ? flag(r.lkAct, r.lkPlan, r.lkPct, isIncome, th, minDiff * 3) : null;
    return r;
  };
  const sumOf = (pick) => ({ prev: pick(prev), cur: pick(cur), curPlan: pick(curPlan), next: pick(nextPlan), lkPlan: pick(lkP), lkAct: pick(lkA) });

  // Thu
  rows.push({ kind: "grp", name: "THU" });
  const incList = s.incomeCats.filter(c => c.active !== false || cur.inc[c.id] || lkA.inc[c.id] || curPlan.inc[c.id] || lkP.inc[c.id]);
  incList.forEach(c => rows.push(mk("cat", c.name, {
    prev: prev.inc[c.id] || 0, cur: cur.inc[c.id] || 0, curPlan: curPlan.inc[c.id] || 0,
    next: nextPlan.inc[c.id] || 0, lkPlan: lkP.inc[c.id] || 0, lkAct: lkA.inc[c.id] || 0,
  }, true, { id: c.id, type: "thu" })));
  const thuRow = mk("total", "Tổng thu", sumOf(x => x.thu), true, { id: "_thu" });
  rows.push(thuRow);

  // Chi theo nhóm
  rows.push({ kind: "grp", name: "CHI" });
  for (const g of s.groups) {
    const gOn = g.active !== false;
    const cats = s.cats.filter(c => c.g === g.id && ((gOn && c.active !== false) || cur.cat[c.id] || lkA.cat[c.id] || prev.cat[c.id]));
    if (!cats.length) continue;
    rows.push({ kind: "grp2", name: `${circLetter(g.id)} ${g.name}`, g: g.id, gname: g.name });
    const ids = cats.map(c => c.id);
    cats.forEach(c => rows.push(mk("cat", c.name, sumOf(x => x.cat[c.id] || 0), false, { id: c.id, type: "chi", g: g.id })));
    rows.push(mk("sub", `Cộng nhóm ${g.id}`, sumOf(x => ids.reduce((a, k) => a + (x.cat[k] || 0), 0)), false, { id: "_g" + g.id, g: g.id }));
  }
  const chiRow = mk("total", "Tổng chi", sumOf(x => x.chi), false, { id: "_chi" });
  rows.push(chiRow);
  const bal = {};
  ["prev", "cur", "curPlan", "next", "lkPlan", "lkAct"].forEach(k => bal[k] = thuRow[k] - chiRow[k]);
  const balRow = { kind: "bal", name: "CÂN ĐỐI (Thu − Chi)", ...bal, dPct: pct(bal.cur, bal.prev), lkPct: bal.lkPlan ? pct(bal.lkAct, bal.lkPlan) : null, id: "_bal" };
  balRow.flagCur = bal.cur < 0 ? "neg" : (bal.prev > 0 && bal.cur < bal.prev * (1 - th / 100)) ? "neg" : null;
  balRow.flagLk = bal.lkAct < 0 ? "neg" : null;
  rows.push(balRow);
  // tồn quỹ (1.9.2): không cộng vào thu; đầu kỳ = cuối kỳ trước, cuối kỳ = đầu kỳ + thu − chi
  const first = period.months[0], o0 = openBefore(first), oPrev = openBefore(addMonths(first, -L)), c0 = balanceAfter(last), oY = openingOf(Number(y));
  const openRow = { kind: "fund", id: "_open", name: "Tồn quỹ đầu kỳ (kỳ trước chuyển sang)", prev: oPrev, cur: o0, next: c0, lkPlan: oY, lkAct: oY, dPct: null, lkPct: null, noPct: true };
  const closeRow = { kind: "fund", id: "_close", name: "Tồn quỹ cuối kỳ (đầu kỳ + ① − ②)", prev: o0, cur: c0, next: c0 + nextPlan.thu - nextPlan.chi, lkPlan: oY + lkP.thu - lkP.chi, lkAct: c0, dPct: null, lkPct: null, noPct: true };
  return { rows, cur, prev, curPlan, lkA, lkP, thu: thuRow, chi: chiRow, bal: balRow, open: openRow, close: closeRow, period, hasPlan: curPlan.has || lkP.has };
}

function flag(cur, base, p, isIncome, th, minDiff, planCur) {
  const diff = cur - base;
  if (!isIncome) {
    if (planCur && cur > planCur && cur - planCur >= minDiff) return "neg";
    if (p === null) return cur >= minDiff ? "neg" : null;
    if (p > th && diff >= minDiff) return "neg";
    if (p < -th && -diff >= minDiff) return "pos";
  } else {
    if (p === null) return null;
    if (p < -th && -diff >= minDiff) return "neg";
    if (p > th && diff >= minDiff) return "pos";
  }
  return null;
}

// ---- cảnh báo bất thường ----
export function alerts(period) {
  const s = state.settings, th = Number(s.threshold) || 30, minDiff = Number(s.minDiff) || 0;
  const months = period.months, L = months.length;
  const cur = actual(months), prev = actual(shift(months, -L)), pl = plan(months);
  const out = [];
  const unit = L === 1 ? "tháng trước" : "kỳ trước";
  let avg = null;
  if (L === 1) { const six = []; for (let i = 1; i <= 6; i++) six.push(addMonths(months[0], -i)); avg = six.map(m => actual([m])); }

  // khoản chi đơn lẻ đột biến
  const monthSet = new Set(months);
  const histStart = addMonths(months[0], -6);
  const hist = {};
  for (const t of state.tx.values()) {
    if (t.type !== "chi") continue;
    const m = ymOf(t.date);
    if (m >= histStart && m < months[0]) (hist[t.cat] = hist[t.cat] || []).push(t.amount);
  }

  for (const c of s.cats) {
    const a = cur.cat[c.id] || 0, b = prev.cat[c.id] || 0, p = pl.cat[c.id] || 0;
    const why = []; let level = "warn";
    if (p && a > p && a - p >= minDiff) { why.push(`vượt hạn mức ${Math.round((a - p) / p * 100)}% (${fmt(a)} / ${fmt(p)})`); level = "neg"; }
    if (b > 0) { const d = (a - b) / b * 100; if (d > th && a - b >= minDiff) why.push(`tăng ${Math.round(d)}% so với ${unit} (${fmt(b)} → ${fmt(a)})`); }
    else if (a >= minDiff) {
      const hadBefore = avg && avg.some(x => (x.cat[c.id] || 0) > 0);
      if (!hadBefore) why.push(`phát sinh mới ${fmt(a)}`);
    }
    if (avg) {
      const mean = avg.reduce((x, y) => x + (y.cat[c.id] || 0), 0) / 6;
      if (mean > 0 && (a - mean) / mean * 100 > th && a - mean >= minDiff && !why.some(w => w.startsWith("tăng"))) why.push(`cao hơn trung bình 6 tháng ${Math.round((a - mean) / mean * 100)}% (TB ${fmt(mean)})`);
    }
    const h = (hist[c.id] || []).slice().sort((x, y) => x - y);
    if (h.length >= 3) {
      const med = h[Math.floor(h.length / 2)];
      const big = [...state.tx.values()].filter(t => t.type === "chi" && t.cat === c.id && monthSet.has(ymOf(t.date)) && t.amount >= minDiff && t.amount > med * 3).sort((x, y) => y.amount - x.amount);
      if (big.length) {
        const t = big[0];
        why.push(`${big.length > 1 ? big.length + " khoản chi lớn bất thường, lớn nhất" : "khoản chi lớn bất thường"} ${fmt(t.amount)} ngày ${t.date.slice(8, 10)}/${t.date.slice(5, 7)}${t.desc ? ` (“${t.desc.slice(0, 40)}”)` : ""}`);
      }
    }
    if (why.length) out.push({ level, cat: c.id, title: c.name, text: why.join("; "), amount: a });
  }
  if (prev.thu > 0) {
    const d = (cur.thu - prev.thu) / prev.thu * 100;
    if (d < -th) out.unshift({ level: "warn", cat: "_thu", title: "Thu cúng dường", text: `giảm ${Math.round(-d)}% so với ${unit} (${fmt(prev.thu)} → ${fmt(cur.thu)})` });
  }
  if (pl.thu && cur.thu < pl.thu * (1 - th / 100)) out.unshift({ level: "warn", cat: "_thu2", title: "Thu so với kế hoạch", text: `mới đạt ${Math.round(cur.thu / pl.thu * 100)}% kế hoạch (${fmt(cur.thu)} / ${fmt(pl.thu)})` });
  if (cur.thu - cur.chi < 0) out.unshift({ level: "neg", cat: "_bal", title: "Ngân sách thâm hụt", text: `chi vượt thu ${fmt(cur.chi - cur.thu)} trong ${period.label.toLowerCase()}` });
  return out.sort((x, y) => (x.level === "neg" ? 0 : 1) - (y.level === "neg" ? 0 : 1));
}
const fmt = n => new Intl.NumberFormat("vi-VN").format(Math.round(n)) + " đ";

export function yearSeries(y) {
  return monthsBetween(`${y}-01`, `${y}-12`).map(m => { const a = actual([m]); return { m, thu: a.thu, chi: a.chi, net: a.thu - a.chi }; });
}
