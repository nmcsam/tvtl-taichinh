// Báo cáo nội bộ dạng Excel, bố cục 1 trang A3 ngang theo mẫu "Báo Cáo Nội Bộ-TVTL" (6 khối ①–⑥).
import { state } from "./store.js";
import { actual, plan, balanceAfter, openingOf, alerts, catName } from "./analysis.js";
import { addMonths, ymOf, monthsBetween, dmy, todayStr, circLetter } from "./util.js";

const FONT = "EB Garamond";
const C = { bar: "FF1F3B32", head: "FFEFE6D5", line: "FF6E6250", soft: "FFD9CFBE", blue: "FF1F4E9A", red: "FFB23A2E", green: "FF23744F", okFill: "FFE3F1E9", ngFill: "FFF8E3DF", note: "FF74655A", kh: "FFFFF5D6" };
const thin = (argb = C.soft) => ({ style: "thin", color: { argb } });
const MONEY = "#,##0", PCT = "0.0%";
const CIRC = n => String.fromCharCode(0x2460 + n - 1); // ① ② ③ …

export async function exportReportXlsx(period, loadExcelJS) {
  await loadExcelJS();
  const s = state.settings, ms = period.months, first = ms[0], last = ms[ms.length - 1], y = Number(last.slice(0, 4));
  const A = actual(ms), P = plan(ms), prevMs = ms.map(m => addMonths(m, -ms.length)), PA = actual(prevMs);
  const lkMs = monthsBetween(`${y}-01`, last), LA = actual(lkMs), LP = plan(lkMs);
  const openK = first.endsWith("-01") ? openingOf(y) : balanceAfter(addMonths(first, -1)), closeK = balanceAfter(last);
  const set = new Set(ms), txs = [...state.tx.values()].filter(t => set.has(ymOf(t.date)));

  const wb = new ExcelJS.Workbook(); wb.creator = "Tài chính TVTL";
  const ws = wb.addWorksheet("Bao cao", {
    properties: { defaultRowHeight: 18 }, views: [{ showGridLines: false }],
    pageSetup: { paperSize: 8, orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true, margins: { left: 0.5, right: 0.5, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 } },
    headerFooter: { oddFooter: `&L&8Báo cáo nội bộ TVTL · ${period.label}&C&8Ô vàng nhạt: số kế hoạch · OK = thu ≥ chi và quỹ ≥ 0 · NG = chưa đạt&R&8Lập ngày ${dmy(todayStr())}` },
  });
  // cột: A lề | B–G khối trái | H khe | I–N khối phải | O lề
  const widths = [1.6, 4, 30, 16, 15, 14, 25, 1.6, 4, 30, 15, 15, 15, 25, 1.6];
  ws.columns = widths.map(w => ({ width: w }));
  const font = (o = {}) => ({ name: FONT, size: o.size || 11, bold: !!o.bold, italic: !!o.italic, color: { argb: o.color || "FF2B2118" } });
  const cell = (r, c) => ws.getRow(r).getCell(c);
  const put = (r, c, v, o = {}) => {
    const x = cell(r, c); x.value = v; x.font = font(o);
    x.alignment = { vertical: "middle", horizontal: o.align || (typeof v === "number" ? "right" : "left"), wrapText: !!o.wrap, indent: o.indent || 0 };
    if (o.fmt) x.numFmt = o.fmt; if (o.fill) x.fill = { type: "pattern", pattern: "solid", fgColor: { argb: o.fill } };
    return x;
  };
  const boxBorder = (r1, r2, c1, c2) => {
    for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) {
      const x = cell(r, c), b = { ...(x.border || {}) };
      if (c > c1) b.left = b.left || thin(); // kẻ dọc mờ giữa các cột
      if (r === r1) b.top = thin(C.line); if (r === r2) b.bottom = thin(C.line);
      if (c === c1) b.left = thin(C.line); if (c === c2) b.right = thin(C.line);
      x.border = b;
    }
  };

  // ---- panel: thanh tiêu đề + dòng đầu cột + các dòng + dòng tổng ----
  // cols: [{h, fmt, w?}] 6 cột; rows: mảng 6 giá trị hoặc {v:[...], o:{...}}
  function panel(r, c0, title, cols, rows, total, extra = {}) {
    const c1 = c0 + cols.length - 1;
    ws.mergeCells(r, c0, r, c1);
    put(r, c0, title, { bold: true, color: "FFFFFFFF", fill: C.bar, size: 12 });
    for (let c = c0; c <= c1; c++) cell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: C.bar } };
    const top = r; r++;
    cols.forEach((k, i) => put(r, c0 + i, k.h, { bold: true, fill: C.head, align: "center" }));
    for (let c = c0; c <= c1; c++) cell(r, c).border = { bottom: thin(C.line) };
    r++;
    rows.forEach((row, ri) => {
      const v = Array.isArray(row) ? row : row.v, ro = Array.isArray(row) ? {} : row.o || {};
      v.forEach((x, i) => {
        if (x === undefined) return;
        const k = cols[i], isNum = typeof x === "number";
        put(r, c0 + i, x === null ? "—" : x, { fmt: isNum ? (k.fmt || MONEY) : undefined, color: (ro.colors && ro.colors[i]) || (k.blue && isNum ? C.blue : undefined), bold: ro.bold, italic: ro.italic, align: x === null ? "right" : i === 0 ? "center" : undefined, fill: k.kh && isNum ? C.kh : (ro.fills && ro.fills[i]) });
      });
      if (ro.topLine) for (let c = c0; c <= c1; c++) cell(r, c).border = { ...(cell(r, c).border || {}), top: thin(C.line) };
      r++;
    });
    if (total) {
      if (total.merge) ws.mergeCells(r, c0, r, c0 + total.merge);
      total.v.forEach((x, i) => { if (x !== undefined) put(r, c0 + i, x, { bold: true, fmt: typeof x === "number" ? (cols[i].fmt || MONEY) : undefined, color: total.colors && total.colors[i] }); });
      for (let c = c0; c <= c1; c++) cell(r, c).border = { top: thin(C.line) };
      r++;
    }
    boxBorder(top + 1, r - 1, c0, c1);
    return r;
  }
  const pctOf = (a, b) => (b ? a / b : null);

  // ---- tiêu đề + ô thông tin ----
  ws.getRow(2).height = 30;
  ws.mergeCells("B2:N2");
  put(2, 2, `BÁO CÁO TÀI CHÍNH NỘI BỘ · ${s.org.toUpperCase()}`, { bold: true, size: 18 });
  cell(2, 2).border = { left: { style: "thick", color: { argb: "FFB8651B" } } };
  const net = A.thu - A.chi, ok = A.thu >= A.chi && closeK >= 0;
  ws.getRow(4).height = 26;
  const info = [[3, "Kỳ báo cáo", 4, period.label, null], [6, "Quỹ đầu kỳ", 7, openK, MONEY], [10, "Quỹ cuối kỳ", 11, closeK, MONEY]];
  info.forEach(([lc, l, vc, v, fmt]) => {
    put(4, lc, l, { bold: true, align: "right" });
    put(4, vc, v, { bold: true, fmt, color: C.blue, fill: C.kh, align: "center", size: 12 });
    cell(4, vc).border = { top: thin(C.line), bottom: thin(C.line), left: thin(C.line), right: thin(C.line) };
  });
  ws.mergeCells("L4:M4"); put(4, 12, "ĐÁNH GIÁ", { bold: true, size: 16, align: "center" });
  put(4, 14, ok ? "OK" : "NG", { bold: true, size: 18, align: "center", color: ok ? C.blue : C.red, fill: ok ? C.okFill : C.ngFill });
  ["L4", "M4", "N4"].forEach(a => ws.getCell(a).border = { top: thin(C.line), bottom: thin(C.line), left: thin(C.line), right: thin(C.line) });

  // ---- ① Nguồn thu (trái) | ② Thu theo hình thức (phải) ----
  let r = 6;
  const incRows = s.incomeCats.filter(c => c.active !== false || A.inc[c.id] || P.inc[c.id]).map((c, i) => {
    const kh = c.id in P.inc ? P.inc[c.id] : (c.id === "cung_duong" ? 0 : null), tt = A.inc[c.id] || 0;
    const n = txs.filter(t => t.type === "thu" && (t.cat === c.id || (c.id === "cung_duong" && !s.incomeCats.some(x => x.id === t.cat)))).length;
    return [i + 1, c.name, kh, tt, pctOf(tt, kh), `${n} lượt`];
  });
  const rL = panel(r, 2, `${CIRC(1)} NGUỒN THU TRONG KỲ`, [{ h: "#" }, { h: "Nguồn thu" }, { h: "Kế hoạch", blue: true, kh: true }, { h: "Thực tế" }, { h: "% TH/KH", fmt: PCT }, { h: "Ghi chú" }], incRows,
    { v: ["TỔNG THU / KỲ", undefined, P.thu, A.thu, pctOf(A.thu, P.thu), ""], merge: 1 });
  const thuTx = txs.filter(t => t.type === "thu");
  const byM = m => thuTx.filter(t => (t.method || "ck") === m);
  const big = thuTx.slice().sort((a, b) => b.amount - a.amount)[0];
  const sum = a => a.reduce((x, t) => x + t.amount, 0);
  const methRows = [["ck", "Chuyển khoản (sao kê)"], ["tm", "Tiền mặt (phiếu thu)"]].map(([m, l], i) => { const a = byM(m); return [i + 1, l, a.length, sum(a), a.length ? sum(a) / a.length : null, pctOf(sum(a), A.thu)]; });
  methRows.push([3, "Khoản thu lớn nhất", big ? 1 : 0, big ? big.amount : 0, null, big ? dmy(big.date) : ""]);
  const rR = panel(r, 9, `${CIRC(2)} THU THEO HÌNH THỨC`, [{ h: "#" }, { h: "Hình thức" }, { h: "Số lượt", fmt: "#,##0" }, { h: "Số tiền" }, { h: "Bình quân / lượt" }, { h: "Tỷ trọng", fmt: PCT }], methRows,
    { v: ["CỘNG", undefined, thuTx.length, A.thu, thuTx.length ? A.thu / thuTx.length : null, 1], merge: 1 });
  r = Math.max(rL, rR) + 1;

  // ---- ③ Chi theo mục: nhóm đầu (trái) | nhóm sau (phải) + cơ cấu ----
  const gs = s.groups.filter(g => g.active !== false || s.cats.some(c => c.g === g.id && A.cat[c.id]));
  const half = Math.ceil(gs.length / 2);
  const chiRows = groups => {
    const out = []; let n = 0;
    for (const g of groups) {
      const cs = s.cats.filter(c => c.g === g.id && (c.active !== false || A.cat[c.id] || P.cat[c.id]));
      cs.forEach(c => { const kh = P.cat[c.id] || 0, tt = A.cat[c.id] || 0; out.push({ v: [++n, c.name, kh, tt, tt - kh, `${circLetter(g.id)} ${g.name}`], o: { colors: [null, null, null, null, tt - kh > 0 ? C.red : C.green, C.note] } }); });
    }
    return out;
  };
  const sumG = (groups, f) => groups.reduce((x, g) => x + s.cats.filter(c => c.g === g.id).reduce((y, c) => y + (f[c.id] || 0), 0), 0);
  const gL = gs.slice(0, half), gR = gs.slice(half);
  const chiCols = [{ h: "#" }, { h: "Khoản" }, { h: "Kế hoạch", blue: true, kh: true }, { h: "Thực tế" }, { h: "Chênh lệch" }, { h: "Nhóm" }];
  const tL = [sumG(gL, P.cat), sumG(gL, A.cat)], tR = [sumG(gR, P.cat), sumG(gR, A.cat)];
  const r3 = panel(r, 2, `${CIRC(3)} CHI PHÍ — ${gL.map(g => circLetter(g.id)).join(" ")}`, chiCols, chiRows(gL),
    { v: [`TỔNG CHI ${gL.map(g => circLetter(g.id)).join("+")} / KỲ`, undefined, tL[0], tL[1], tL[1] - tL[0], ""], merge: 1, colors: [null, null, null, null, tL[1] > tL[0] ? C.red : C.green] });
  let r4 = panel(r, 9, `${CIRC(4)} CHI PHÍ — ${gR.map(g => circLetter(g.id)).join(" ")}`, chiCols, chiRows(gR),
    { v: [`TỔNG CHI ${gR.map(g => circLetter(g.id)).join("+")} / KỲ`, undefined, tR[0], tR[1], tR[1] - tR[0], ""], merge: 1, colors: [null, null, null, null, tR[1] > tR[0] ? C.red : C.green] });
  // cơ cấu theo nhóm (dưới khối phải)
  const coCau = gs.map((g, i) => { const v = sumG([g], A.cat); return [i + 1, `${circLetter(g.id)} ${g.name}`, sumG([g], P.cat), v, pctOf(v, A.chi), ""]; });
  r4 = panel(r4 + 0, 9, "Cơ cấu chi theo nhóm", [{ h: "#" }, { h: "Nhóm" }, { h: "Kế hoạch", blue: true, kh: true }, { h: "Thực tế" }, { h: "Tỷ trọng", fmt: PCT }, { h: "" }], coCau,
    { v: ["TỔNG CHI / KỲ", undefined, P.chi, A.chi, A.chi ? 1 : null, ""], merge: 1 });
  r = Math.max(r3, r4) + 1;

  // ---- ⑤ Dòng tiền 12 tháng (trái) | ⑥ Tổng hợp · cân đối (phải) ----
  const months = monthsBetween(`${y}-01`, `${y}-12`);
  let minQ = Infinity, q = openingOf(y);
  const flow = months.map((m, i) => {
    const isKH = m > last, a = actual([m]), p = plan([m]);
    const thu = isKH ? p.thu : a.thu, chi = isKH ? p.chi : a.chi;
    q = isKH ? q + thu - chi : balanceAfter(m);
    if (!isKH) minQ = Math.min(minQ, q);
    const inK = set.has(m);
    return { v: [i + 1, `Tháng ${i + 1}${isKH ? " (KH)" : ""}`, thu, chi, thu - chi, q], o: { italic: isKH, colors: isKH ? [C.note, C.note, C.note, C.note, C.note, C.note] : [null, null, null, null, thu - chi < 0 ? C.red : null, q < 0 ? C.red : C.green], bold: inK, fills: inK ? [C.head, C.head, C.head, C.head, C.head, C.head] : null } };
  });
  const r5 = panel(r, 2, `${CIRC(5)} DÒNG TIỀN 12 THÁNG NĂM ${y} — tháng sau kỳ báo cáo lấy theo kế hoạch`, [{ h: "#" }, { h: "Tháng" }, { h: "Thu" }, { h: "Chi" }, { h: "Thu − Chi" }, { h: "Quỹ cuối" }], flow,
    { v: ["CẢ NĂM", undefined, flow.reduce((x, f) => x + f.v[2], 0), flow.reduce((x, f) => x + f.v[3], 0), flow.reduce((x, f) => x + f.v[4], 0), q], merge: 1 });
  if (minQ === Infinity) minQ = closeK;
  const avgLuot = thuTx.length ? A.thu / thuTx.length : 0;
  const thieu = Math.max(0, A.chi - A.thu);
  const verdict = ok ? `OK — dư ${(net / 1e6).toLocaleString("vi-VN", { maximumFractionDigits: 1 })} triệu trong kỳ. Hướng: đưa phần dư vào quỹ dự phòng.`
    : `NG — thiếu ${(thieu / 1e6).toLocaleString("vi-VN", { maximumFractionDigits: 1 })} triệu. Hướng: cần thêm khoảng ${avgLuot ? Math.ceil(thieu / avgLuot) : "—"} lượt cúng dường (bình quân ${Math.round(avgLuot / 1000).toLocaleString("vi-VN")} nghìn/lượt) hoặc giảm chi các mục vượt hạn mức.`;
  const sumRows = [
    [1, "Tổng thu", A.thu, P.thu || null, ""],
    [2, "Tổng chi", A.chi, P.chi || null, `${CIRC(3)} + ${CIRC(4)}`],
    { v: [3, "Thu − Chi", net, P.has ? P.thu - P.chi : null, ""], o: { bold: true, colors: [null, null, net < 0 ? C.red : C.green] } },
    { v: [4, "Trang trải (thu / chi)", pctOf(A.thu, A.chi), P.chi ? P.thu / P.chi : null, ""], o: { topLine: true } },
    [5, "Quỹ đầu kỳ", openK, undefined, ""],
    [6, "Quỹ cuối kỳ", closeK, undefined, ""],
    [7, "Quỹ thấp nhất trong năm", minQ, undefined, ""],
    [8, "Lũy kế năm: thu − chi", LA.thu - LA.chi, LP.has ? LP.thu - LP.chi : null, "từ đầu năm"],
  ];
  let r6 = panel(r, 9, `${CIRC(6)} TỔNG HỢP · CÂN ĐỐI`, [{ h: "#" }, { h: "Khoản" }, { h: "Thực tế" }, { h: "Kế hoạch", blue: true, kh: true }, { h: "Ghi chú" }, { h: "" }],
    sumRows.map(x => { const v = Array.isArray(x) ? x : x.v; return { v: [...v, ""], o: Array.isArray(x) ? {} : x.o }; }), null);
  // định dạng % cho dòng trang trải
  [11, 12].forEach(c => { const x = cell(r6 - 5, c); if (typeof x.value === "number") x.numFmt = PCT; });
  ws.mergeCells(r6, 9, r6, 10); put(r6, 9, "Đánh giá", { bold: true, size: 12 });
  put(r6, 11, ok ? "OK" : "NG", { bold: true, size: 14, align: "center", color: ok ? C.blue : C.red, fill: ok ? C.okFill : C.ngFill });
  r6++;
  ws.mergeCells(r6, 9, r6 + 1, 14); put(r6, 9, verdict, { wrap: true, align: "center", size: 11 });
  ws.getRow(r6).height = 20; ws.getRow(r6 + 1).height = 20;
  boxBorder(r6 - 1, r6 + 1, 9, 14);
  r6 += 2;
  // so sánh kỳ (dưới khối ⑥)
  const cmp = [
    [1, "Thu", PA.thu, A.thu, LA.thu, LP.thu || null],
    [2, "Chi", PA.chi, A.chi, LA.chi, LP.chi || null],
    { v: [3, "Thu − Chi", PA.thu - PA.chi, net, LA.thu - LA.chi, LP.has ? LP.thu - LP.chi : null], o: { bold: true } },
  ];
  r6 = panel(r6 + 1, 9, "So sánh kỳ trước · lũy kế năm", [{ h: "#" }, { h: "Khoản" }, { h: "Kỳ trước" }, { h: "Kỳ này" }, { h: "Lũy kế TT" }, { h: "Lũy kế KH", blue: true, kh: true }], cmp, null);
  r = Math.max(r5, r6) + 1;

  // ---- ⑦ Cảnh báo bất thường (cả chiều ngang) ----
  const al = alerts(period);
  ws.mergeCells(r, 2, r, 14); put(r, 2, `${CIRC(7)} CẢNH BÁO BIẾN ĐỘNG BẤT THƯỜNG`, { bold: true, color: "FFFFFFFF", fill: C.bar, size: 12 });
  for (let c = 2; c <= 14; c++) cell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: C.bar } };
  const a0 = ++r;
  (al.length ? al : [{ title: "Không có", text: "không có biến động bất thường trong kỳ", level: "" }]).forEach((a, i) => {
    ws.mergeCells(r, 2, r, 14);
    put(r, 2, `${al.length ? i + 1 + ". " : ""}${a.title}: ${a.text}.`, { color: a.level === "neg" ? C.red : undefined, wrap: true });
    ws.getRow(r).height = a.text.length > 150 ? 32 : 18; r++;
  });
  boxBorder(a0, r - 1, 2, 14);
  r++;
  ws.mergeCells(r, 2, r, 14);
  put(r, 2, `Ghi chú: số liệu thực tế lấy từ sao kê ngân hàng và phiếu thu/chi đã nhập; chuyển quỹ nội bộ (rút/nộp tiền mặt) không tính vào thu chi. Ô vàng nhạt là số kế hoạch.`, { italic: true, size: 10, color: C.note, wrap: true });
  ws.getRow(r).height = 28;
  r += 2;
  // chỗ ký
  [["NGƯỜI LẬP BIỂU", 3], ["KẾ TOÁN", 6], ["VIỆN CHỦ", 11]].forEach(([t, c]) => { put(r, c, t, { bold: true, align: "center" }); put(r + 1, c, "(Ký, ghi rõ họ tên)", { italic: true, size: 10, align: "center", color: C.note }); });
  ws.pageSetup.printArea = `A1:O${r + 5}`;

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
