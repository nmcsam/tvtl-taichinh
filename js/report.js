// Báo cáo thu chi thực tế (PDF, A4 ngang) theo mẫu: Kế hoạch / Thực tế / Chênh lệch của kỳ và lũy kế, kèm biểu đồ.
import { state } from "./store.js";
import { alerts, actual, plan, balanceAfter, openingOf, catName } from "./analysis.js";
import { money, dmy, lastDay, addMonths, ymOf, pad, monthsBetween, circLetter } from "./util.js";

export const MARGIN = { top: 15, right: 15, bottom: 15, left: 15 }; // mm, lề đều 4 phía
const INK = [43, 33, 24], MUTED = [116, 101, 90], LINE = [190, 180, 160], HEAD = [31, 104, 134], SUB = [238, 243, 246], TOTAL = [221, 233, 239], RED = [204, 0, 0];
const C_KH = [140, 196, 214], C_TT = [196, 170, 120];

let fontCache = null;
async function loadFonts() {
  if (fontCache) return fontCache;
  const get = async f => {
    const b = new Uint8Array(await (await fetch(`fonts/${f}`)).arrayBuffer());
    let s = ""; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    return btoa(s);
  };
  fontCache = { r: await get("EBGaramond-Regular.ttf"), b: await get("EBGaramond-Bold.ttf") };
  return fontCache;
}

const k = n => Math.round((n || 0) / 1000);                       // nghìn đồng
const fmtN = n => new Intl.NumberFormat("vi-VN").format(n);
const fmtP = p => (Math.abs(p) < 0.05 ? 0 : Math.round(p * 10) / 10).toLocaleString("vi-VN", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
const TRI = "▲";

// một dòng số liệu: kh, tt của kỳ và lũy kế; base = tổng thu để tính %
function line(name, kind, kh, tt, lkh, ltt) { return { name, kind, kh, tt, lkh, ltt }; }

export function buildRows(period) {
  const s = state.settings, ms = period.months, last = ms[ms.length - 1], y = Number(last.slice(0, 4));
  const lkMs = monthsBetween(`${y}-01`, last);
  const A = actual(ms), P = plan(ms), LA = actual(lkMs), LP = plan(lkMs);
  const rows = [];
  rows.push(line("Tổng thu (cúng dường)", "head", P.thu, A.thu, LP.thu, LA.thu));
  s.incomeCats.forEach((c, i) => {
    const kh = c.id === "cung_duong" ? P.thu : 0, lkh = c.id === "cung_duong" ? LP.thu : 0;
    const tt = A.inc[c.id] || 0, ltt = LA.inc[c.id] || 0;
    if (kh || tt || lkh || ltt) rows.push(line(`${i + 1}. ${c.name}`, "item", kh, tt, lkh, ltt));
  });
  for (const g of s.groups) {
    const cats = s.cats.filter(c => c.g === g.id);
    const items = cats.map(c => line(c.name, "item", P.cat[c.id] || 0, A.cat[c.id] || 0, LP.cat[c.id] || 0, LA.cat[c.id] || 0)).filter(r => r.kh || r.tt || r.lkh || r.ltt);
    if (!items.length && g.active === false) continue;
    items.forEach((r, i) => { r.name = `${i + 1}. ${r.name}`; rows.push(r); });
    const sum = f => items.reduce((a, r) => a + r[f], 0);
    rows.push(line(`Tổng ${circLetter(g.id)} ${g.name}`, "sub", sum("kh"), sum("tt"), sum("lkh"), sum("ltt")));
  }
  rows.push(line("Tổng chi", "total", P.chi, A.chi, LP.chi, LA.chi));
  rows.push(line("Cân đối thu chi (dư +, thâm −)", "total", P.thu - P.chi, A.thu - A.chi, LP.thu - LP.chi, LA.thu - LA.chi));
  const openK = balanceAfter(addMonths(ms[0], -1)), openY = openingOf(y);
  const openKy = ms[0].endsWith("-01") ? openY : openK;
  rows.push(line("Số dư quỹ đầu kỳ", "bal", openKy, openKy, openY, openY));
  rows.push(line("Số dư quỹ cuối kỳ", "bal", openKy + P.thu - P.chi, balanceAfter(last), openY + LP.thu - LP.chi, balanceAfter(last)));
  return { rows, base: { kh: P.thu, tt: A.thu, lkh: LP.thu, ltt: LA.thu }, hasPlan: P.has || LP.has };
}

export async function buildReport(period, opts = {}) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "mm", format: "a4", orientation: "landscape" });
  const f = await loadFonts();
  doc.addFileToVFS("EBG-R.ttf", f.r); doc.addFont("EBG-R.ttf", "EBG", "normal");
  doc.addFileToVFS("EBG-B.ttf", f.b); doc.addFont("EBG-B.ttf", "EBG", "bold");
  const W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  const L = MARGIN.left, R = W - MARGIN.right, CW = R - L, BOTTOM = H - MARGIN.bottom;
  const s = state.settings, ms = period.months, last = ms[ms.length - 1];
  const y = Number(last.slice(0, 4));

  // ---- tiêu đề ----
  doc.setTextColor(...INK);
  doc.setFont("EBG", "bold"); doc.setFontSize(14);
  doc.text(`Báo cáo thu chi thực tế · ${s.org}`, L, MARGIN.top + 4);
  doc.setFont("EBG", "normal"); doc.setFontSize(9.5); doc.setTextColor(...MUTED);
  doc.text(`${period.label} (từ ${dmy(ms[0] + "-01")} đến ${dmy(`${last}-${pad(lastDay(last))}`)}) · Đơn vị: nghìn đồng · Lập ngày ${dmy(new Date().toISOString().slice(0, 10))}`, R, MARGIN.top + 4, { align: "right" });

  // ---- bảng chính ----
  const { rows, base } = buildRows(period);
  const pc = (v, b) => b ? v / b * 100 : null;
  const cell = (v, b) => [fmtN(k(v)), pc(v, b) === null ? "" : fmtP(pc(v, b))];
  const diff = (tt, kh, btt, bkh) => {
    const d = k(tt) - k(kh), pT = pc(tt, btt), pK = pc(kh, bkh);
    const dp = pT !== null && pK !== null ? pT - pK : null;
    return [d < 0 ? TRI + fmtN(-d) : fmtN(d), dp === null ? "" : dp < -0.05 ? TRI + fmtP(-dp) : fmtP(dp)];
  };
  const body = rows.map(r => {
    const isBal = r.kind === "bal";
    return [r.name,
      ...(isBal ? [fmtN(k(r.kh)), "", fmtN(k(r.tt)), ""] : [...cell(r.kh, base.kh), ...cell(r.tt, base.tt)]),
      ...(isBal ? [diff(r.tt, r.kh, 0, 0)[0], ""] : diff(r.tt, r.kh, base.tt, base.kh)),
      ...(isBal ? [fmtN(k(r.lkh)), "", fmtN(k(r.ltt)), ""] : [...cell(r.lkh, base.lkh), ...cell(r.ltt, base.ltt)]),
      ...(isBal ? [diff(r.ltt, r.lkh, 0, 0)[0], ""] : diff(r.ltt, r.lkh, base.ltt, base.lkh)),
    ];
  });
  const lbl = period.kind === "thang" ? `Tháng ${last.slice(5)}/${String(y).slice(2)}` : period.label;
  const wName = 62, wPct = 11.5, wVal = (CW - wName - 6 * wPct) / 6;
  const colStyles = { 0: { cellWidth: wName, halign: "left" } };
  for (let i = 1; i <= 12; i++) colStyles[i] = { cellWidth: i % 2 ? wVal : wPct, halign: "right" };
  doc.autoTable({
    startY: MARGIN.top + 8, theme: "grid",
    margin: { left: L, right: MARGIN.right, top: MARGIN.top, bottom: MARGIN.bottom },
    styles: { font: "EBG", fontSize: 8.6, textColor: INK, lineColor: LINE, lineWidth: 0.12, cellPadding: { top: 0.55, bottom: 0.55, left: 1.4, right: 1.4 }, valign: "middle", overflow: "ellipsize" },
    headStyles: { font: "EBG", fontStyle: "bold", fillColor: HEAD, textColor: [255, 255, 255], halign: "center", lineColor: [255, 255, 255], lineWidth: 0.2 },
    head: [
      [{ content: "Đầu mục", rowSpan: 2, styles: { valign: "middle" } }, { content: lbl, colSpan: 6 }, { content: "Lũy kế từ đầu năm", colSpan: 6 }],
      ["Kế hoạch", "%", "Thực tế", "%", "Chênh lệch", "%", "Kế hoạch", "%", "Thực tế", "%", "Chênh lệch", "%"],
    ],
    body, columnStyles: colStyles,
    didParseCell: d => {
      if (d.section !== "body") return;
      const r = rows[d.row.index];
      if (r.kind === "head" || r.kind === "total") { d.cell.styles.fontStyle = "bold"; d.cell.styles.fillColor = TOTAL; }
      if (r.kind === "sub") { d.cell.styles.fontStyle = "bold"; d.cell.styles.fillColor = SUB; if (d.column.index === 0) d.cell.styles.halign = "center"; }
      if (r.kind === "item" && d.column.index === 0) d.cell.styles.cellPadding = { top: 0.55, bottom: 0.55, left: 4, right: 1.4 };
      if (r.kind === "bal") d.cell.styles.fontStyle = "bold";
      const t = String(d.cell.raw ?? "");
      if (t.startsWith(TRI)) d.cell.styles.textColor = RED;
      else if ([1, 3, 7, 9].includes(d.column.index) && t.startsWith("-")) d.cell.styles.textColor = RED;
    },
  });
  let yy = doc.lastAutoTable.finalY + 2;
  doc.setFont("EBG", "normal"); doc.setFontSize(8); doc.setTextColor(...MUTED);
  doc.text(`% tính trên tổng thu của cột tương ứng. ${TRI}: chênh lệch âm (thực tế thấp hơn kế hoạch).`, L, yy + 2.5);
  yy += 6;

  // ---- biểu đồ ----
  const chartH = 62;
  if (yy + chartH + 8 > BOTTOM) { doc.addPage(); yy = MARGIN.top; }
  const months = monthsBetween(`${y}-01`, `${y}-12`);
  const serThu = months.map(m => ({ kh: plan([m]).thu, tt: m <= last ? actual([m]).thu : 0 }));
  const serBal = months.map(m => { const p = plan([m]), a = actual([m]); return { kh: p.thu - p.chi, tt: m <= last ? a.thu - a.chi : 0 }; });
  const gap = 10, cw = (CW - gap) / 2;
  barChart(doc, L, yy, cw, chartH, `Thu cúng dường năm ${y}`, serThu, last, months);
  barChart(doc, L + cw + gap, yy, cw, chartH, `Cân đối thu chi năm ${y}`, serBal, last, months);
  yy += chartH + 6;

  // ---- cảnh báo + ký ----
  const al = alerts(period);
  const sigH = 30;
  doc.setFont("EBG", "normal"); doc.setFontSize(9);
  const alLines = al.map((a, i) => doc.splitTextToSize(`${i + 1}. ${a.title}: ${a.text}.`, CW));
  const alH = 7 + (alLines.length ? alLines.reduce((x, l) => x + l.length * 4 + 0.8, 0) : 5);
  if (yy + alH + sigH > BOTTOM) { doc.addPage(); yy = MARGIN.top; }
  doc.setFont("EBG", "bold"); doc.setFontSize(10.5); doc.setTextColor(...INK);
  doc.text("Cảnh báo biến động bất thường", L, yy + 3); yy += 7;
  doc.setFontSize(9);
  if (!al.length) { doc.setFont("EBG", "normal"); doc.text("Không có biến động bất thường trong kỳ.", L, yy + 2); yy += 6; }
  alLines.forEach((ls, i) => { doc.setFont("EBG", "normal"); doc.setTextColor(...(al[i].level === "neg" ? RED : INK)); doc.text(ls, L, yy + 2); yy += ls.length * 4 + 0.8; });
  yy += 4;
  if (yy + sigH > BOTTOM) { doc.addPage(); yy = MARGIN.top; }
  doc.setTextColor(...INK); doc.setFont("EBG", "normal"); doc.setFontSize(9.5);
  doc.text("……………, ngày …… tháng …… năm 20……", R, yy + 2, { align: "right" });
  const sw = CW / 3;
  ["NGƯỜI LẬP BIỂU", "KẾ TOÁN", "VIỆN CHỦ"].forEach((c, i) => {
    const cx = L + sw * i + sw / 2;
    doc.setFont("EBG", "bold"); doc.setFontSize(10); doc.setTextColor(...INK); doc.text(c, cx, yy + 8, { align: "center" });
    doc.setFont("EBG", "normal"); doc.setFontSize(8.5); doc.setTextColor(...MUTED); doc.text("(Ký, ghi rõ họ tên)", cx, yy + 12, { align: "center" });
  });

  // ---- bảng kê (tùy chọn) ----
  if (opts.detail) {
    const set = new Set(ms);
    const list = [...state.tx.values()].filter(t => set.has(ymOf(t.date)) && t.type !== "chuyen").sort((a, b) => a.date.localeCompare(b.date));
    doc.addPage();
    doc.setFont("EBG", "bold"); doc.setFontSize(12); doc.setTextColor(...INK);
    doc.text(`Bảng kê giao dịch · ${period.label}`, L, MARGIN.top + 4);
    doc.setFont("EBG", "normal"); doc.setFontSize(9); doc.setTextColor(...MUTED); doc.text("Đơn vị: đồng", R, MARGIN.top + 4, { align: "right" });
    let tt = 0, tc = 0;
    const b = list.map(t => { if (t.type === "thu") tt += t.amount; else tc += t.amount; return [dmy(t.date), t.desc || "", catName(t.cat, t.type), t.type === "thu" ? money(t.amount) : "", t.type === "chi" ? money(t.amount) : ""]; });
    b.push([{ content: "Cộng", colSpan: 3, styles: { fontStyle: "bold", halign: "right" } }, { content: money(tt), styles: { fontStyle: "bold" } }, { content: money(tc), styles: { fontStyle: "bold" } }]);
    doc.autoTable({
      startY: MARGIN.top + 8, theme: "grid", margin: { left: L, right: MARGIN.right, top: MARGIN.top, bottom: MARGIN.bottom },
      styles: { font: "EBG", fontSize: 8.6, textColor: INK, lineColor: LINE, lineWidth: 0.12, cellPadding: { top: 0.6, bottom: 0.6, left: 1.5, right: 1.5 } },
      headStyles: { font: "EBG", fontStyle: "bold", fillColor: HEAD, textColor: [255, 255, 255], halign: "center" },
      head: [["Ngày", "Nội dung", "Mục", "Thu", "Chi"]], body: b,
      columnStyles: { 0: { cellWidth: 20 }, 2: { cellWidth: 60 }, 3: { halign: "right", cellWidth: 30 }, 4: { halign: "right", cellWidth: 30 } },
    });
  }

  // ---- số trang ----
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i); doc.setFont("EBG", "normal"); doc.setFontSize(8); doc.setTextColor(...MUTED);
    doc.text(`Trang ${i}/${n}`, R, H - MARGIN.bottom + 6, { align: "right" });
  }
  return doc;
}

// biểu đồ cột: Kế hoạch / Thực tế theo 12 tháng, ghi số ở tháng đang báo cáo
function barChart(doc, x, y, w, h, title, ser, cur, months) {
  doc.setFont("EBG", "bold"); doc.setFontSize(11); doc.setTextColor(...INK);
  doc.text(title, x + w / 2, y + 4, { align: "center" });
  // chú thích
  doc.setFont("EBG", "normal"); doc.setFontSize(8);
  doc.setTextColor(...MUTED);
  doc.setFillColor(...C_KH); doc.rect(x + w / 2 - 22, y + h - 3, 3, 3, "F"); doc.text("Kế hoạch", x + w / 2 - 18, y + h - 0.4);
  doc.setFillColor(...C_TT); doc.rect(x + w / 2 + 4, y + h - 3, 3, 3, "F"); doc.text("Thực tế", x + w / 2 + 8, y + h - 0.4);
  const px = x + 14, py = y + 8, pw = w - 16, ph = h - 18;
  const vals = ser.flatMap(s => [k(s.kh), k(s.tt)]);
  let max = Math.max(0, ...vals), min = Math.min(0, ...vals);
  if (max === min) max = 1;
  max = max > 0 ? max * 1.2 : max;
  const step = niceStep((max - min) / 4);
  max = Math.ceil(max / step) * step; min = Math.floor(min / step) * step;
  const Y = v => py + ph - (v - min) / (max - min) * ph;
  doc.setDrawColor(225, 220, 210); doc.setLineWidth(0.15); doc.setTextColor(...MUTED); doc.setFontSize(7);
  for (let v = min; v <= max + 1e-9; v += step) { doc.line(px, Y(v), px + pw, Y(v)); doc.text(fmtN(v), px - 1.5, Y(v) + 1, { align: "right" }); }
  doc.setDrawColor(150, 140, 125); doc.setLineWidth(0.25); doc.line(px, Y(0), px + pw, Y(0));
  const slot = pw / 12, bw = slot * 0.32;
  ser.forEach((s, i) => {
    const cx = px + slot * i + slot / 2;
    const bar = (v, xx, col) => { const a = Y(Math.max(0, v)), b = Y(Math.min(0, v)); if (b - a > 0.05) { doc.setFillColor(...col); doc.rect(xx, a, bw, b - a, "F"); } };
    bar(k(s.kh), cx - bw - 0.3, C_KH); bar(k(s.tt), cx + 0.3, C_TT);
    doc.setTextColor(...MUTED); doc.setFontSize(7.5); doc.text(`T${i + 1}`, cx, py + ph + 4, { align: "center" });
    if (months[i] === cur) {
      const top = Math.min(Y(Math.max(k(s.kh), k(s.tt), 0)), Y(0));
      doc.setFontSize(7.5); doc.setFont("EBG", "bold"); doc.setTextColor(...INK);
      doc.setFillColor(...C_TT); doc.rect(cx - 9, top - 9.2, 2, 2, "F"); doc.text(fmtN(k(s.tt)), cx - 6.5, top - 7.5);
      doc.setFillColor(...C_KH); doc.rect(cx - 9, top - 5.6, 2, 2, "F"); doc.text(fmtN(k(s.kh)), cx - 6.5, top - 3.9);
      doc.setFont("EBG", "normal");
    }
  });
}
function niceStep(raw) {
  const p = Math.pow(10, Math.floor(Math.log10(Math.max(raw, 1))));
  const m = raw / p;
  return (m <= 1 ? 1 : m <= 2 ? 2 : m <= 2.5 ? 2.5 : m <= 5 ? 5 : 10) * p;
}
