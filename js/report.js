// Xuất báo cáo thu chi ra PDF (jsPDF + AutoTable, phông EB Garamond, lề in ấn).
import { state } from "./store.js";
import { variance, alerts, actual, plan, balanceAfter, openingOf, catName } from "./analysis.js";
import { money, thousand, pctStr, dmy, lastDay, addMonths, ymOf, pad } from "./util.js";

export const MARGIN = { top: 20, right: 20, bottom: 22, left: 20 }; // mm
const INK = [43, 33, 24], MUTED = [116, 101, 90], LINE = [205, 190, 165], HEAD = [243, 234, 219], GRP = [247, 239, 226], NEG = [178, 58, 46], NEG_BG = [248, 227, 223], POS = [35, 116, 79], POS_BG = [227, 241, 233];

let fontCache = null;
async function loadFonts() {
  if (fontCache) return fontCache;
  const get = async f => {
    const buf = await (await fetch(`fonts/${f}`)).arrayBuffer();
    let s = ""; const b = new Uint8Array(buf);
    for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    return btoa(s);
  };
  fontCache = { r: await get("EBGaramond-Regular.ttf"), b: await get("EBGaramond-Bold.ttf") };
  return fontCache;
}

export async function buildReport(period, opts = {}) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "mm", format: "a4", orientation: "portrait" });
  const f = await loadFonts();
  doc.addFileToVFS("EBG-R.ttf", f.r); doc.addFont("EBG-R.ttf", "EBG", "normal");
  doc.addFileToVFS("EBG-B.ttf", f.b); doc.addFont("EBG-B.ttf", "EBG", "bold");
  doc.setFont("EBG", "normal");
  const W = doc.internal.pageSize.getWidth(), H = doc.internal.pageSize.getHeight();
  const L = MARGIN.left, R = W - MARGIN.right, CW = R - L;
  const s = state.settings;
  const first = period.months[0], last = period.months[period.months.length - 1];
  const fromD = `${first}-01`, toD = `${last}-${pad(lastDay(last))}`;

  // ---- Tiêu đề ----
  let y = MARGIN.top;
  doc.setTextColor(...INK);
  doc.setFont("EBG", "bold"); doc.setFontSize(11.5);
  doc.text((s.org || "").toUpperCase(), L, y + 4);
  doc.setFont("EBG", "normal"); doc.setFontSize(9.5); doc.setTextColor(...MUTED);
  doc.text(`Lập ngày ${dmy(new Date().toISOString().slice(0, 10))}`, R, y + 4, { align: "right" });
  y += 9;
  doc.setDrawColor(...LINE); doc.setLineWidth(0.3); doc.line(L, y, R, y);
  y += 11;
  doc.setTextColor(...INK); doc.setFont("EBG", "bold"); doc.setFontSize(18);
  doc.text("BÁO CÁO THU CHI", W / 2, y, { align: "center" });
  y += 7;
  doc.setFont("EBG", "normal"); doc.setFontSize(12);
  doc.text(`${period.label}  (từ ${dmy(fromD)} đến ${dmy(toD)})`, W / 2, y, { align: "center" });
  y += 10;

  const V = variance(period);
  const pl = plan(period.months);
  const open = first.endsWith("-01") ? openingOf(Number(first.slice(0, 4))) : balanceAfter(addMonths(first, -1));
  const endBal = balanceAfter(last);

  const tableBase = {
    theme: "grid",
    margin: { left: L, right: MARGIN.right, top: MARGIN.top, bottom: MARGIN.bottom },
    styles: { font: "EBG", fontSize: 9.5, textColor: INK, lineColor: LINE, lineWidth: 0.15, cellPadding: { top: 1.4, bottom: 1.4, left: 2, right: 2 }, valign: "middle" },
    headStyles: { font: "EBG", fontStyle: "bold", fillColor: HEAD, textColor: INK, halign: "center" },
  };
  const section = (title, unit) => {
    if (y > H - MARGIN.bottom - 30) { doc.addPage(); y = MARGIN.top; }
    doc.setFont("EBG", "bold"); doc.setFontSize(12); doc.setTextColor(...INK);
    doc.text(title, L, y);
    if (unit) { doc.setFont("EBG", "normal"); doc.setFontSize(9.5); doc.setTextColor(...MUTED); doc.text(unit, R, y, { align: "right" }); }
    y += 3;
  };

  // ---- I. Tổng hợp ----
  section("I. TỔNG HỢP", "Đơn vị: đồng");
  const dash = "—";
  const pctTH = (a, p) => p ? Math.round(a / p * 100) + "%" : dash;
  const balPlan = pl.has ? pl.thu - pl.chi : null;
  const net = V.cur.thu - V.cur.chi;
  doc.autoTable({
    ...tableBase, startY: y,
    head: [["Chỉ tiêu", "Kế hoạch", "Thực tế", "Chênh lệch", "Thực hiện / KH"]],
    body: [
      ["Số dư đầu kỳ", dash, money(open), dash, dash],
      ["Tổng thu", pl.has ? money(pl.thu) : dash, money(V.cur.thu), pl.has ? sgn(V.cur.thu - pl.thu) : dash, pctTH(V.cur.thu, pl.thu)],
      ["Tổng chi", pl.has ? money(pl.chi) : dash, money(V.cur.chi), pl.has ? sgn(V.cur.chi - pl.chi) : dash, pctTH(V.cur.chi, pl.chi)],
      [net >= 0 ? "Cân đối kỳ: DƯ" : "Cân đối kỳ: THÂM HỤT", balPlan !== null ? sgn(balPlan) : dash, sgn(net), balPlan !== null ? sgn(net - balPlan) : dash, dash],
      ["Số dư cuối kỳ", dash, money(endBal), dash, dash],
    ],
    columnStyles: { 0: { cellWidth: 52 }, 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right" }, 4: { halign: "right", cellWidth: 26 } },
    didParseCell: d => {
      if (d.section !== "body") return;
      if (d.row.index === 3 || d.row.index === 4) d.cell.styles.fontStyle = "bold";
      if (d.row.index === 3 && d.column.index === 2) { d.cell.styles.textColor = net < 0 ? NEG : POS; d.cell.styles.fillColor = net < 0 ? NEG_BG : POS_BG; }
    },
  });
  y = doc.lastAutoTable.finalY + 9;

  // ---- II. Biến động ----
  const one = period.months.length === 1;
  const unitName = one ? "tháng" : period.kind === "quy" ? "quý" : "năm";
  section("II. BIẾN ĐỘNG THU CHI THEO MỤC", "Đơn vị: nghìn đồng");
  const body = [], meta = [];
  for (const r of V.rows) {
    if (r.kind === "grp" || r.kind === "grp2") { body.push([{ content: r.name, colSpan: 8 }]); meta.push(r); continue; }
    body.push([r.kind === "cat" ? "   " + r.name : r.name, thousand(r.prev), thousand(r.cur), pctStr(r.dPct), thousand(r.next), thousand(r.lkPlan), thousand(r.lkAct), r.lkPct === null ? dash : pctStr(r.lkPct)]);
    meta.push(r);
  }
  doc.autoTable({
    ...tableBase, startY: y,
    styles: { ...tableBase.styles, fontSize: 8.8 },
    head: [[`Mục`, `${cap(unitName)} trước`, `${cap(unitName)} này`, "±%", `${cap(unitName)} sau (KH)`, "Lũy kế KH", "Lũy kế TT", "±% LK"]],
    body,
    columnStyles: { 0: { cellWidth: 50 }, 1: { halign: "right" }, 2: { halign: "right" }, 3: { halign: "right", cellWidth: 17 }, 4: { halign: "right" }, 5: { halign: "right" }, 6: { halign: "right" }, 7: { halign: "right", cellWidth: 17 } },
    didParseCell: d => {
      if (d.section !== "body") return;
      const r = meta[d.row.index];
      if (r.kind === "grp") { d.cell.styles.fontStyle = "bold"; d.cell.styles.fillColor = HEAD; }
      if (r.kind === "grp2") { d.cell.styles.fontStyle = "bold"; d.cell.styles.fillColor = GRP; }
      if (r.kind === "sub" || r.kind === "total" || r.kind === "bal") d.cell.styles.fontStyle = "bold";
      if (r.kind === "total" || r.kind === "bal") d.cell.styles.fillColor = GRP;
      const fl = d.column.index === 3 ? r.flagCur : d.column.index === 7 ? r.flagLk : null;
      if (fl === "neg") { d.cell.styles.textColor = NEG; d.cell.styles.fillColor = NEG_BG; d.cell.styles.fontStyle = "bold"; }
      if (fl === "pos") { d.cell.styles.textColor = POS; d.cell.styles.fillColor = POS_BG; }
      if (r.kind === "bal" && [1, 2, 4, 5, 6].includes(d.column.index)) {
        const v = [null, r.prev, r.cur, null, r.next, r.lkPlan, r.lkAct][d.column.index];
        if (v < 0) d.cell.styles.textColor = NEG;
      }
    },
  });
  y = doc.lastAutoTable.finalY + 4;
  doc.setFont("EBG", "normal"); doc.setFontSize(8.5); doc.setTextColor(...MUTED);
  doc.text(`Ô tô đỏ: biến động bất lợi vượt ngưỡng ±${s.threshold}% (và chênh tối thiểu ${money(s.minDiff)} đ) hoặc chi vượt hạn mức. Lũy kế tính từ đầu năm.`, L, y + 2, { maxWidth: CW });
  y += 11;

  // ---- III. Cảnh báo ----
  const al = alerts(period);
  section("III. CẢNH BÁO BIẾN ĐỘNG BẤT THƯỜNG");
  y += 3;
  doc.setFontSize(10); doc.setTextColor(...INK);
  if (!al.length) { doc.setFont("EBG", "normal"); doc.text("Không có biến động bất thường trong kỳ.", L, y + 2); y += 8; }
  al.forEach((a, i) => {
    const txt = `${i + 1}. ${a.title}: ${a.text}.`;
    const lines = doc.splitTextToSize(txt, CW - 4);
    if (y + lines.length * 4.6 > H - MARGIN.bottom) { doc.addPage(); y = MARGIN.top + 4; }
    doc.setFont("EBG", "normal"); doc.setTextColor(...(a.level === "neg" ? NEG : INK));
    doc.text(lines, L + 2, y + 2);
    y += lines.length * 4.6 + 1.2;
  });
  y += 6;

  // ---- IV. Bảng kê ----
  if (opts.detail) {
    const set = new Set(period.months);
    const list = [...state.tx.values()].filter(t => set.has(ymOf(t.date)) && t.type !== "chuyen").sort((a, b) => a.date.localeCompare(b.date));
    section("IV. BẢNG KÊ GIAO DỊCH", "Đơn vị: đồng");
    let tt = 0, tc = 0;
    const rows = list.map(t => { if (t.type === "thu") tt += t.amount; else tc += t.amount; return [dmy(t.date), t.desc || "", catName(t.cat, t.type), t.type === "thu" ? money(t.amount) : "", t.type === "chi" ? money(t.amount) : ""]; });
    rows.push([{ content: "Cộng", colSpan: 3, styles: { fontStyle: "bold", halign: "right" } }, { content: money(tt), styles: { fontStyle: "bold" } }, { content: money(tc), styles: { fontStyle: "bold" } }]);
    doc.autoTable({
      ...tableBase, startY: y, styles: { ...tableBase.styles, fontSize: 8.5 },
      head: [["Ngày", "Nội dung", "Mục", "Thu", "Chi"]], body: rows,
      columnStyles: { 0: { cellWidth: 18 }, 2: { cellWidth: 38 }, 3: { halign: "right", cellWidth: 24 }, 4: { halign: "right", cellWidth: 24 } },
    });
    y = doc.lastAutoTable.finalY + 8;
  }

  // ---- Chữ ký ----
  if (y > H - MARGIN.bottom - 46) { doc.addPage(); y = MARGIN.top; }
  y += 4;
  doc.setFont("EBG", "normal"); doc.setFontSize(10.5); doc.setTextColor(...INK);
  doc.text("……………, ngày …… tháng …… năm 20……", R, y, { align: "right" });
  y += 8;
  const cols = ["NGƯỜI LẬP BIỂU", "KẾ TOÁN", "VIỆN CHỦ"], cw = CW / 3;
  cols.forEach((c, i) => {
    const cx = L + cw * i + cw / 2;
    doc.setFont("EBG", "bold"); doc.setFontSize(10.5); doc.text(c, cx, y, { align: "center" });
    doc.setFont("EBG", "normal"); doc.setFontSize(9); doc.setTextColor(...MUTED); doc.text("(Ký, ghi rõ họ tên)", cx, y + 4.6, { align: "center" }); doc.setTextColor(...INK);
  });

  // ---- Chân trang ----
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) {
    doc.setPage(i);
    doc.setDrawColor(...LINE); doc.setLineWidth(0.2); doc.line(L, H - MARGIN.bottom + 6, R, H - MARGIN.bottom + 6);
    doc.setFont("EBG", "normal"); doc.setFontSize(8.5); doc.setTextColor(...MUTED);
    doc.text(`${s.org} — Báo cáo thu chi ${period.label.toLowerCase()}`, L, H - MARGIN.bottom + 11);
    doc.text(`Trang ${i}/${n}`, R, H - MARGIN.bottom + 11, { align: "right" });
  }
  return doc;
}
const sgn = n => (n > 0 ? "+" : n < 0 ? "−" : "") + money(Math.abs(n));
const cap = s => s.charAt(0).toUpperCase() + s.slice(1);
