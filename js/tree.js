// Bảng kiểu sổ sách nhiều tầng (dùng chung cho màn hình, Excel, PDF).
//   Thu ①                      ← tiêu đề tầng 0
//   │ Cúng dường               ← mục tầng 1 (trong khung)
//   Tổng thu ①                 ← dòng tổng tầng 0
//   ══════════ (kẻ đôi)
//   Chi ②
//   │ Ⓐ. Sinh hoạt hằng ngày   ← tiêu đề tầng 1
//   │ │ Vật thực               ← mục tầng 2
//   │ Tổng Ⓐ                   ← tổng tầng 1
//   Tổng chi ②
//   Cân đối thu − chi (① − ②)
// Mỗi cột lề rộng đúng bằng chiều cao một dòng.
import { circLetter, esc } from "./util.js";

export const GUT = 2;                        // số cột lề (độ sâu tối đa)
export const N1 = "①", N2 = "②";

// rows: {t: "head"|"item"|"total", d: độ sâu, label, row, id?, grp?, code?, double?, final?}
// addRows: thêm dòng "+ Thêm mục" cuối mỗi nhóm (chỉ dùng trên màn hình Ngân sách)
export function makeRows({ thuItems, thuTotal, groups, chiTotal, bal, balLabel, addRows = false }) {
  const out = [];
  out.push({ t: "head", d: 0, label: `Thu ${N1}`, code: "G:THU" });
  thuItems.forEach(it => out.push({ t: "item", d: 1, label: it.name, row: it.row, id: it.id, grp: "THU" }));
  if (addRows) out.push({ t: "add", d: 1, label: "Thêm mục thu", add: "THU" });
  out.push({ t: "total", d: 0, label: `Tổng thu ${N1}`, row: thuTotal, code: "S" });
  out.push({ t: "head", d: 0, label: `Chi ${N2}`, code: "H:CHI", double: true });
  for (const g of groups) {
    out.push({ t: "head", d: 1, label: `${circLetter(g.id)}. ${g.name}`, code: "G:" + g.id, gid: g.id });
    g.items.forEach(it => out.push({ t: "item", d: 2, label: it.name, row: it.row, id: it.id, grp: g.id }));
    if (addRows) out.push({ t: "add", d: 2, label: `Thêm mục vào ${circLetter(g.id)}`, add: g.id });
    out.push({ t: "total", d: 1, label: `Tổng ${circLetter(g.id)}`, row: g.total, code: "S" });
  }
  out.push({ t: "total", d: 0, label: `Tổng chi ${N2}`, row: chiTotal, code: "S" });
  out.push({ t: "total", d: 0, label: balLabel || `Cân đối thu − chi (${N1} − ${N2})`, row: bal, code: "S", final: true });
  return out;
}

// HTML: heads = ["Mục", ...cột số]; vals(row, rowSpec) → chuỗi <td class="num">…; attrs(rowSpec) → thuộc tính <tr>
// del: hiện nút ✕ cuối tên mỗi mục (data-del="nhóm:mã") — trang Ngân sách
export function htmlTable(rows, heads, vals, { attrs = () => "", drag = false, del = false } = {}) {
  const n = heads.length - 1;
  let h = `<table class="t tree"><colgroup>${'<col class="gcol">'.repeat(GUT)}<col class="ncol">${'<col>'.repeat(n)}</colgroup>`;
  h += `<thead><tr><th colspan="${GUT + 1}">${heads[0]}</th>${heads.slice(1).map(x => `<th class="num">${x}</th>`).join("")}</tr></thead><tbody>`;
  rows.forEach(r => {
    const cls = [`r-${r.t}`, r.double ? "dbl" : "", r.final ? "final" : ""].join(" ");
    let tds = "";
    for (let k = 0; k < r.d; k++) tds += `<td class="gut${k >= 1 ? " gl" : ""}"></td>`;
    if (r.t === "add") {
      tds += `<td colspan="${GUT - r.d + 1}" class="nm${r.d >= 1 ? " gl" : ""}"><button class="add-row" data-add="${esc(r.add)}">＋ ${esc(r.label)}</button></td>` + '<td class="num"></td>'.repeat(n);
      h += `<tr class="r-add">${tds}</tr>`;
      return;
    }
    const handle = drag && r.t === "item" ? `<span class="drag" title="Kéo để đổi thứ tự" aria-label="Kéo để đổi thứ tự">⋮⋮</span>` : "";
    const x = del && r.t === "item" ? `<button class="row-del" data-del="${esc(r.grp)}:${esc(r.id)}" title="Bỏ dòng này (ẩn mục)" aria-label="Bỏ dòng ${esc(r.label)}">✕</button>`
      : del && r.t === "head" && r.gid ? `<button class="row-del" data-gdel="${esc(r.gid)}" title="Bỏ cả nhóm này (ẩn nhóm)" aria-label="Bỏ nhóm ${esc(r.label)}">✕</button>` : "";
    tds += `<td colspan="${GUT - r.d + 1}" class="nm${r.d >= 1 ? " gl" : ""}${x ? " has-del" : ""}">${handle}${esc(r.label)}${x}</td>`;
    tds += r.row !== undefined ? vals(r.row, r) : '<td class="num"></td>'.repeat(n);
    h += `<tr class="${cls}" ${r.grp ? `data-grp="${r.grp}" data-id="${r.id}"` : ""} ${r.gid ? `data-gid="${r.gid}"` : ""} ${attrs(r)}>${tds}</tr>`;
  });
  return h + "</tbody></table>";
}

// Kéo thả để đổi thứ tự các mục trong cùng một nhóm. onDrop(grp, [ids theo thứ tự mới])
export function enableDrag(table, onDrop) {
  if (!table) return;
  let drag = null;
  table.addEventListener("pointerdown", e => {
    const hd = e.target.closest(".drag"); if (!hd) return;
    const tr = hd.closest("tr"); e.preventDefault(); e.stopPropagation();
    drag = { tr, grp: tr.dataset.grp, moved: false };
    tr.classList.add("dragging"); hd.setPointerCapture(e.pointerId);
  });
  table.addEventListener("pointermove", e => {
    if (!drag) return;
    const sibs = [...table.querySelectorAll(`tr[data-grp="${drag.grp}"]`)];
    for (const s of sibs) {
      if (s === drag.tr) continue;
      const b = s.getBoundingClientRect();
      if (e.clientY > b.top && e.clientY < b.bottom) {
        const after = e.clientY > b.top + b.height / 2;
        const sib = after ? s.nextSibling : s;
        if (sib !== drag.tr && sib !== drag.tr.nextSibling) { s.parentNode.insertBefore(drag.tr, sib); drag.moved = true; }
        break;
      }
    }
  });
  const end = () => {
    if (!drag) return;
    const d = drag; drag = null; d.tr.classList.remove("dragging");
    if (d.moved) onDrop(d.grp, [...table.querySelectorAll(`tr[data-grp="${d.grp}"]`)].map(x => x.dataset.id));
  };
  table.addEventListener("pointerup", end); table.addEventListener("pointercancel", end);
  table.addEventListener("click", e => { if (e.target.closest(".drag")) e.stopPropagation(); }, true);
}

// Quy tắc kẻ dùng chung (Excel/PDF): trả về đường kẻ của một dòng theo cột "đơn vị" (0..GUT = lề + tên, GUT+1.. = số)
//   top/bottom: chỉ số cột bắt đầu kẻ ngang; left: danh sách cột có kẻ dọc bên trái
export function lineSpec(r) {
  const left = []; for (let k = 1; k <= r.d; k++) left.push(k);     // cạnh trái các tầng cha + ô nội dung
  if (r.t === "head") return { top: r.d, bottom: r.d + 1, left, double: !!r.double };
  if (r.t === "total") return { top: r.d, bottom: r.d, left };
  return { top: null, bottom: null, left };
}
