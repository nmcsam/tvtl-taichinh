// Dữ liệu mẫu cho chế độ dùng thử (14 tháng đến tháng đang chọn), có cài sẵn vài biến động bất thường.
import { defaultSettings } from "./store.js";
import { addMonths, pad, lastDay } from "./util.js";

const BASE = { vat_thuc: 18e6, thue_nau: 8e6, gas: 1.2e6, tu_vat_dung: 2.5e6, ve_sinh: 1e6, tien_dien: 6e6, tien_nuoc: 0.8e6, internet: 0.4e6, bao_ve: 3e6, phi_ngan_hang: 0.11e6,
  cham_soc_cay: 2e6, bd_dien: 1e6, bd_nuoc: 0.6e6, bd_dieu_hoa: 0.8e6, bd_am_thanh: 0.5e6, bd_nha_cua: 4e6, du_phong: 5e6, ngoai_giao: 3e6, khoa_tu: 6e6, huong_den: 1.5e6, in_an: 2e6, xang_xe: 1.5e6, tu_thien: 5e6, khac: 1e6 };
const DESC = { vat_thuc: "Mua thực phẩm chợ", thue_nau: "Trả công nấu ăn", gas: "Mua bình gas", tu_vat_dung: "Mua thuốc, y áo chư Tăng", ve_sinh: "Vệ sinh, thu gom rác", tien_dien: "Thanh toán tiền điện EVN", tien_nuoc: "Tiền nước sinh hoạt", internet: "Cước internet VNPT", bao_ve: "Lương bảo vệ", phi_ngan_hang: "Phí SMS banking",
  cham_soc_cay: "Chăm sóc cây cảnh", bd_dien: "Bảo dưỡng tủ điện", bd_nuoc: "Bảo dưỡng máy bơm", bd_dieu_hoa: "Vệ sinh điều hòa", bd_am_thanh: "Sửa loa, micro", bd_nha_cua: "Sửa chữa cốc liêu", du_phong: "Trích quỹ dự phòng", ngoai_giao: "Quà ngoại giao", khoa_tu: "Chi phí khóa tu", huong_den: "Mua nhang, nến, hoa", in_an: "In kinh sách", xang_xe: "Xăng xe đi lại", tu_thien: "Ủng hộ từ thiện", khac: "Chi khác" };
const NAMES = ["Nguyễn Văn An", "Trần Thị Bình", "Lê Minh Châu", "Phạm Thu Dung", "Hoàng Đức Hải", "Vũ Thị Hoa", "Đặng Quốc Khánh", "Bùi Thị Lan", "Đỗ Văn Minh", "Ngô Thị Ngọc", "Gia đình Phật tử Diệu Tâm", "Nhóm Phật tử Tịnh Lạc"];

export function makeSample(endYm) {
  let seed = 7; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  const tx = [], budgets = {};
  const months = []; for (let i = 13; i >= 0; i--) months.push(addMonths(endYm, -i));
  let k = 0;
  for (const m of months) {
    const isLast = m === endYm, L = lastDay(m);
    // thu: ~45 khoản cúng dường, tổng ~100 tr
    let thu = 0; const target = (92 + rnd() * 18) * 1e6 * (isLast ? 0.96 : 1);
    while (thu < target) {
      const amt = Math.round((rnd() < 0.15 ? 5e6 + rnd() * 10e6 : 2e5 + rnd() * 2.5e6) / 1e4) * 1e4;
      const d = `${m}-${pad(1 + Math.floor(rnd() * L))}`, who = NAMES[Math.floor(rnd() * NAMES.length)];
      tx.push({ id: `s${k++}`, date: d, type: "thu", amount: amt, cat: "cung_duong", desc: `${who.toUpperCase()} CHUYEN KHOAN CUNG DUONG TAM BAO`, source: "saoke", method: "ck", status: "duyet", createdAt: k });
      thu += amt;
    }
    // chi
    for (const [cat, base] of Object.entries(BASE)) {
      let v = base * (0.88 + rnd() * 0.24);
      if (isLast && cat === "tien_dien") v = base * 1.58;
      if (isLast && cat === "bd_am_thanh") v = 4e6;
      if (cat === "khoa_tu" && [4, 7, 10].includes(Number(m.slice(5)))) v = base * 2.2;
      const parts = cat === "vat_thuc" ? 4 : cat === "thue_nau" ? 1 : rnd() < 0.3 ? 2 : 1;
      for (let p = 0; p < parts; p++) {
        const amt = Math.round(v / parts / 1e3) * 1e3;
        tx.push({ id: `s${k++}`, date: `${m}-${pad(Math.min(L, 3 + Math.floor(rnd() * 25)))}`, type: "chi", amount: amt, cat, desc: DESC[cat], source: rnd() < 0.6 ? "saoke" : "phieu", method: rnd() < 0.6 ? "ck" : "tm", status: "duyet", createdAt: k });
      }
    }
    const cats = {}; Object.entries(BASE).forEach(([c, b]) => cats[c] = Math.round(b * 1.05 / 1e5) * 1e5);
    budgets[m] = { income: 100e6, cats };
    budgets[addMonths(m, 1)] = { income: 100e6, cats };
  }
  const s = defaultSettings();
  s.opening = { [months[0].slice(0, 4)]: 50e6 };
  return { tx, budgets, settings: s };
}
