// Đọc sao kê ngân hàng: Excel/CSV (SheetJS) và PDF (pdf.js), rồi phân loại tự động.
import { norm, hasKw, parseAmount, parseDate, ymOf } from "./util.js";
import { TRANSFER_KW } from "./categories.js";
import { state } from "./store.js";

const FIELD_KEYS = {
  date: ["ngay giao dich", "ngay gd", "ngay hach toan", "ngay hieu luc", "ngay thuc hien", "transaction date", "posting date", "value date", "txn date", "ngay", "date"],
  credit: ["so tien ghi co", "ghi co", "phat sinh co", "so tien co", "tien vao", "credit amount", "credit", "deposit", "co"],
  debit: ["so tien ghi no", "ghi no", "phat sinh no", "so tien no", "tien ra", "debit amount", "debit", "withdrawal", "no"],
  amount: ["so tien giao dich", "so tien", "amount", "phat sinh"],
  desc: ["noi dung giao dich", "noi dung chi tiet", "noi dung", "dien giai", "mo ta", "chi tiet giao dich", "description", "transaction details", "details", "remarks", "remark"],
  ref: ["so tham chieu", "ma giao dich", "so but toan", "so chung tu", "so ct", "ma gd", "so gd", "reference", "ref no", "transaction no", "trace"],
  balance: ["so du", "balance"],
};
export const FIELD_LABELS = { date: "Ngày", credit: "Ghi có (tiền vào)", debit: "Ghi nợ (tiền ra)", amount: "Số tiền (một cột, có dấu ±)", desc: "Nội dung", ref: "Số tham chiếu" };

// điểm khớp của tiêu đề cột với một trường
function scoreHeader(h, field) {
  const n = norm(h);
  if (!n) return 0;
  let best = 0;
  for (const k of FIELD_KEYS[field]) {
    if (k.length <= 3) { if (n === k || n.split(" ").includes(k) && n.split(" ").length <= 2) best = Math.max(best, 2); }
    else if (n === k) best = Math.max(best, 10 + k.length);
    else if (hasKw(n, k)) best = Math.max(best, 5 + k.length);
  }
  return best;
}

export function autoMap(headers) {
  const map = {};
  const used = new Set();
  for (const f of ["date", "credit", "debit", "desc", "ref", "balance", "amount"]) {
    let bi = -1, bs = 0;
    headers.forEach((h, i) => { if (used.has(i)) return; const s = scoreHeader(h, f); if (s > bs) { bs = s; bi = i; } });
    if (bi >= 0) { map[f] = bi; used.add(bi); }
  }
  if (map.credit !== undefined && map.debit !== undefined) delete map.amount;
  return map;
}

// ================= Excel / CSV =================
export async function readExcel(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true, raw: false });
  let best = null;
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: "" });
    // tìm dòng tiêu đề: dòng có nhiều trường khớp nhất trong 40 dòng đầu
    for (let i = 0; i < Math.min(40, rows.length); i++) {
      const hdr = mergeHeader(rows, i);
      const m = autoMap(hdr);
      const score = (m.date !== undefined) * 3 + (m.credit !== undefined) * 2 + (m.debit !== undefined) * 2 + (m.amount !== undefined) + (m.desc !== undefined);
      if (score >= 5 && (!best || score > best.score)) best = { score, sheet: name, rows, hi: i, headers: hdr, map: m };
    }
  }
  if (!best) throw new Error("Không nhận ra dòng tiêu đề (Ngày, Ghi nợ, Ghi có, Nội dung…) trong file.");
  return { kind: "excel", ...best, items: rowsToItems(best.rows, best.hi, best.map) };
}
// tiêu đề song ngữ đôi khi nằm trên 2 dòng → ghép dòng dưới nếu dòng dưới cũng là chữ
function mergeHeader(rows, i) {
  const a = rows[i].map(x => String(x ?? "").trim());
  const b = (rows[i + 1] || []).map(x => String(x ?? "").trim());
  const bIsText = b.length && b.every(x => !x || (!parseDate(x) && !/\d{3}/.test(x)));
  return a.map((x, k) => (bIsText && b[k] && b[k] !== x ? `${x} ${b[k]}` : x));
}
export function rowsToItems(rows, hi, map) {
  const items = [];
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i];
    const date = parseDate(r[map.date]);
    if (!date) continue;
    let credit = 0, debit = 0;
    if (map.credit !== undefined || map.debit !== undefined) {
      credit = map.credit !== undefined ? parseAmount(r[map.credit]) : 0;
      debit = map.debit !== undefined ? parseAmount(r[map.debit]) : 0;
    } else if (map.amount !== undefined) {
      const raw = r[map.amount];
      const v = parseAmount(raw);
      const neg = typeof raw === "number" ? raw < 0 : /^\s*[-(]/.test(String(raw));
      if (neg) debit = v; else credit = v;
    }
    if (!credit && !debit) continue;
    const desc = String(r[map.desc] ?? "").replace(/\s+/g, " ").trim();
    const ref = map.ref !== undefined ? String(r[map.ref] ?? "").trim() : "";
    if (credit) items.push({ date, type: "thu", amount: credit, desc, ref });
    if (debit) items.push({ date, type: "chi", amount: debit, desc, ref });
  }
  return items;
}

// ================= PDF =================
export async function readPdf(file) {
  const lib = window.pdfjsLib;
  lib.GlobalWorkerOptions.workerSrc = "vendor/pdf.worker.min.js";
  const pdf = await lib.getDocument({ data: await file.arrayBuffer() }).promise;
  const lines = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const its = tc.items.filter(i => i.str && i.str.trim()).map(i => ({ s: i.str.trim(), x: i.transform[4], y: i.transform[5], w: i.width }));
    // gom theo dòng (cùng y, sai số 3)
    its.sort((a, b) => b.y - a.y || a.x - b.x);
    let cur = null;
    for (const it of its) {
      if (!cur || Math.abs(cur.y - it.y) > 3) { cur = { page: p, y: it.y, items: [] }; lines.push(cur); }
      cur.items.push(it);
    }
    lines.filter(l => l.page === p).forEach(l => l.items.sort((a, b) => a.x - b.x));
  }
  if (!lines.length) throw new Error("PDF không có lớp chữ (có thể là bản scan). Hãy xuất sao kê dạng Excel hoặc PDF gốc từ ngân hàng.");
  return { kind: "pdf", ...parsePdfLines(lines), lineCount: lines.length };
}

const AMT_RE = /^[+-]?\(?\d{1,3}(?:[.,]\d{3})+(?:[.,]\d{1,2})?\)?$|^[+-]?\d{4,12}(?:[.,]\d{1,2})?$/;
const DATE_RE = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})(?:\s|$)|^(\d{4})-(\d{2})-(\d{2})/;
const SKIP_RE = /(^| )(tong cong|cong phat sinh|tong phat sinh|so du dau ky|so du cuoi ky|opening balance|closing balance|total|trang \d|page \d)( |$)/;

export function parsePdfLines(lines) {
  // 1) tìm tiêu đề cột để lấy toạ độ x
  const anchors = {};
  let headerIdx = -1;
  for (let i = 0; i < lines.length && headerIdx < 0; i++) {
    const txt = norm(lines[i].items.map(t => t.s).join(" ") + " " + (lines[i + 1] ? lines[i + 1].items.map(t => t.s).join(" ") : ""));
    const hasD = /(ghi no|debit|rut ra|tien ra|withdrawal|phat sinh no)/.test(txt);
    const hasC = /(ghi co|credit|gui vao|tien vao|deposit|phat sinh co)/.test(txt);
    const hasDate = /(ngay|date)/.test(txt);
    if (hasDate && (hasD || hasC)) {
      headerIdx = i;
      for (const ln of [lines[i], lines[i + 1]].filter(Boolean)) {
        for (const it of ln.items) {
          const n = norm(it.s), cx = it.x + it.w / 2;
          for (const f of ["debit", "credit", "balance", "desc", "date", "ref", "amount"]) {
            if (anchors[f] !== undefined) continue;
            if (scoreHeader(n, f) > 0 || FIELD_KEYS[f].some(k => k.length > 3 && n.includes(k))) { anchors[f] = cx; break; }
          }
        }
      }
    }
  }
  const amountCols = ["debit", "credit", "balance", "amount"].filter(f => anchors[f] !== undefined);
  const items = [];
  let last = null, prevBal = null;
  const start = headerIdx >= 0 ? headerIdx + 1 : 0;
  for (let i = start; i < lines.length; i++) {
    const ln = lines[i];
    const full = ln.items.map(t => t.s).join(" ");
    const n = norm(full);
    if (SKIP_RE.test(n)) { last = null; continue; }
    // lặp lại tiêu đề trên trang sau
    if (/(ghi no|debit)/.test(n) && /(ghi co|credit)/.test(n)) { last = null; continue; }
    let date = null; const amts = []; const words = [];
    for (const it of ln.items) {
      const s = it.s;
      if (!date && DATE_RE.test(s)) { date = parseDate(s); const rest = s.replace(DATE_RE, "").trim(); if (rest) splitTokens(rest, it, amts, words); continue; }
      splitTokens(s, it, amts, words);
    }
    if (date && amts.length) {
      let credit = 0, debit = 0, bal = null;
      if (amountCols.length >= 2) {
        for (const a of amts) {
          const col = nearest(a.cx, anchors, amountCols.concat(["desc", "ref", "date"].filter(f => anchors[f] !== undefined)));
          if (col === "debit") debit += a.v; else if (col === "credit") credit += a.v; else if (col === "balance") bal = a.v;
          else if (col === "amount") { if (a.neg) debit += a.v; else credit += a.v; }
          else words.push({ s: a.raw, x: a.cx });
        }
      } else {
        // không có tiêu đề: dùng dấu ± hoặc biến động số dư
        const signed = amts.find(a => a.neg || a.plus);
        if (amts.length >= 2) bal = amts[amts.length - 1].v;
        const main = signed || amts[0];
        if (main.neg) debit = main.v;
        else if (main.plus) credit = main.v;
        else if (bal !== null && prevBal !== null) { if (bal >= prevBal) credit = main.v; else debit = main.v; }
        else credit = main.v;
      }
      if (bal !== null) prevBal = bal;
      const desc = words.sort((a, b) => a.x - b.x).map(w => w.s).join(" ").replace(/\s+/g, " ").trim();
      const base = { date, desc, ref: "" };
      if (credit) items.push(last = { ...base, type: "thu", amount: credit });
      if (debit) items.push(last = { ...base, type: "chi", amount: debit });
      if (!credit && !debit) last = null;
    } else if (last && !date && !amts.length && full.length < 200) {
      last.desc = (last.desc + " " + full).trim(); // nội dung xuống dòng
    }
  }
  items.forEach(it => { const m = it.desc.match(/^(?:\S+\s)?\b(FT\d{6,}|[A-Z]{0,4}\d{6,})\b/); if (m) { it.ref = m[1]; it.desc = it.desc.replace(m[1], "").replace(/\s+/g, " ").trim(); } });
  return { items, anchors, headerFound: headerIdx >= 0 };
}
function splitTokens(s, it, amts, words) {
  const parts = s.split(/\s+/);
  const step = parts.length > 1 ? it.w / s.length : 0;
  let off = 0;
  for (const p of parts) {
    const cx = it.x + (parts.length > 1 ? (off + p.length / 2) * step : it.w / 2);
    off += p.length + 1;
    if (AMT_RE.test(p)) amts.push({ v: parseAmount(p), raw: p, neg: /^-|^\(/.test(p), plus: /^\+/.test(p), cx });
    else words.push({ s: p, x: cx });
  }
}
function nearest(x, anchors, fields) {
  let best = null, bd = Infinity;
  for (const f of fields) { const d = Math.abs(anchors[f] - x); if (d < bd) { bd = d; best = f; } }
  return best;
}

// ================= Phân loại + trùng lặp + khớp phiếu chi =================
export function classify(items) {
  const s = state.settings;
  const existing = new Map();
  for (const t of state.tx.values()) if (t.bankKey) existing.set(t.bankKey, t.id);
  const openPhieu = [...state.tx.values()].filter(t => t.source === "phieu" && t.type === "chi" && t.method === "ck" && !t.bankKey);
  const usedPhieu = new Set();
  const seen = new Map();
  return items.map(it => {
    const n = norm(it.desc);
    let key = `${it.date}|${it.type}|${it.amount}|${it.ref || n.slice(0, 60)}`;
    const k0 = seen.get(key) || 0; seen.set(key, k0 + 1);
    if (k0) key += `#${k0}`;
    const row = { ...it, bankKey: key, include: true, note: "" };
    if (existing.has(key)) { row.include = false; row.dup = true; row.note = "Đã có"; }
    if (TRANSFER_KW.some(k => hasKw(n, k)) && it.type === "chi") { row.type = "chuyen"; row.cat = "chuyen"; return row; }
    if (it.type === "thu") {
      const inc = s.incomeCats.find(c => c.active !== false && (c.kw || []).some(k => hasKw(n, k)));
      row.cat = inc ? inc.id : "cung_duong";
      return row;
    }
    const cat = s.cats.find(c => c.active !== false && (c.kw || []).some(k => hasKw(n, norm(k))));
    row.cat = cat ? cat.id : "khac";
    row.auto = !!cat;
    // khớp phiếu chi chuyển khoản: cùng số tiền, lệch ≤ 5 ngày
    const m = openPhieu.find(p => !usedPhieu.has(p.id) && p.amount === it.amount && Math.abs(new Date(p.date) - new Date(it.date)) <= 5 * 864e5);
    if (m && !row.dup) { usedPhieu.add(m.id); row.matchId = m.id; row.cat = m.cat; row.note = `Khớp phiếu chi ${m.date.slice(8)}/${m.date.slice(5, 7)}`; }
    return row;
  });
}

export function summarizeItems(rows) {
  const months = [...new Set(rows.map(r => ymOf(r.date)))].sort();
  return { months, thu: rows.filter(r => r.include && r.type === "thu").reduce((a, r) => a + r.amount, 0), chi: rows.filter(r => r.include && r.type === "chi").reduce((a, r) => a + r.amount, 0) };
}
