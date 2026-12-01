export const $ = (s, el = document) => el.querySelector(s);
export const $$ = (s, el = document) => [...el.querySelectorAll(s)];

export function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

// bỏ dấu tiếng Việt, chữ thường, gộp khoảng trắng
export function norm(s) {
  return String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/đ/g, "d").replace(/Đ/g, "d")
    .toLowerCase().replace(/[^a-z0-9/]+/g, " ").trim();
}

// khớp từ khóa theo nguyên từ
export function hasKw(text, kw) {
  const t = " " + text + " ";
  return t.includes(" " + kw + " ");
}

const nf = new Intl.NumberFormat("vi-VN", { maximumFractionDigits: 0 });
export const money = n => nf.format(Math.round(n || 0));
export const moneyD = n => money(n) + " đ";
export const thousand = n => nf.format(Math.round((n || 0) / 1000));
export function signed(n) { return (n > 0 ? "+" : n < 0 ? "−" : "") + money(Math.abs(n)); }
export function pct(cur, base) {
  if (!base) return cur ? null : 0;
  return (cur - base) / Math.abs(base) * 100;
}
export function pctStr(p) {
  if (p === null || p === undefined || !isFinite(p)) return "mới";
  const r = Math.round(p);
  return (r > 0 ? "+" : r < 0 ? "−" : "") + Math.abs(r) + "%";
}

// ---- tháng ----
export const pad = n => String(n).padStart(2, "0");
export function todayStr() { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
export const ymOf = date => String(date).slice(0, 7);
export function addMonths(ym, k) {
  let [y, m] = ym.split("-").map(Number);
  m += k; while (m > 12) { m -= 12; y++; } while (m < 1) { m += 12; y--; }
  return `${y}-${pad(m)}`;
}
export function monthLabel(ym) { const [y, m] = ym.split("-"); return `Tháng ${Number(m)}/${y}`; }
export function monthShort(ym) { const [y, m] = ym.split("-"); return `T${Number(m)}/${String(y).slice(2)}`; }
export function dmy(date) { if (!date) return ""; const [y, m, d] = date.split("-"); return `${d}/${m}/${y}`; }
export function monthsBetween(a, b) { const out = []; let x = a; while (x <= b) { out.push(x); x = addMonths(x, 1); } return out; }
export function lastDay(ym) { const [y, m] = ym.split("-").map(Number); return new Date(y, m, 0).getDate(); }

export function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }

// đọc số tiền dạng "1.250.000", "1,250,000.00", "-350.000", 1250000
export function parseAmount(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return Math.round(Math.abs(v));
  let s = String(v).replace(/\s|VND|vnd|đ|₫/g, "").replace(/^\((.*)\)$/, "$1").replace(/^[+-]/, "");
  if (!/\d/.test(s)) return 0;
  const lastDot = s.lastIndexOf("."), lastCom = s.lastIndexOf(",");
  if (lastDot >= 0 && lastCom >= 0) {
    const dec = lastDot > lastCom ? "." : ",";
    const th = dec === "." ? "," : ".";
    s = s.split(th).join("").replace(dec, ".");
  } else {
    const sep = lastDot >= 0 ? "." : lastCom >= 0 ? "," : null;
    if (sep) {
      const parts = s.split(sep);
      if (parts.length > 2 || parts[parts.length - 1].length === 3) s = parts.join("");
      else s = parts.join(".");
    }
  }
  const n = parseFloat(s.replace(/[^0-9.]/g, ""));
  return isFinite(n) ? Math.round(n) : 0;
}

// đọc ngày: Date, số serial Excel, "dd/mm/yyyy", "dd-mm-yy", "yyyy-mm-dd", có thể kèm giờ
export function parseDate(v) {
  if (v === null || v === undefined || v === "") return null;
  if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
  if (typeof v === "number" && v > 20000 && v < 80000) {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return valid(+m[1], +m[2], +m[3]);
  m = s.match(/(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
  if (m) { let y = +m[3]; if (y < 100) y += 2000; return valid(y, +m[2], +m[1]); }
  return null;
}
function valid(y, m, d) {
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 2000 || y > 2100) return null;
  return `${y}-${pad(m)}-${pad(d)}`;
}

export function toast(msg, ms = 2600) {
  const t = document.getElementById("toast");
  t.textContent = msg; t.classList.add("show");
  clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove("show"), ms);
}

// nén ảnh hóa đơn về JPEG ~1000px để lưu gọn
export function compressImage(file, maxSide = 1100, quality = 0.72) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, maxSide / Math.max(img.width, img.height));
      const c = document.createElement("canvas");
      c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(img.src);
      res(c.toDataURL("image/jpeg", quality));
    };
    img.onerror = rej;
    img.src = URL.createObjectURL(file);
  });
}

export function download(name, blob) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

// Ⓐ Ⓑ Ⓒ … cho mã nhóm chữ cái; ➀ ➁ … cho số
export const circLetter = id => /^[A-Z]$/.test(id) ? String.fromCharCode(0x24B6 + id.charCodeAt(0) - 65) : `(${id})`;
export const circNum = n => String.fromCharCode(0x2780 + n - 1);
