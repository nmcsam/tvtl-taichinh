// Danh mục mặc định. Có thể sửa trong Cài đặt → Danh mục (lưu vào cơ sở dữ liệu).
export const GROUPS = [
  { id: "A", name: "Sinh hoạt hằng ngày" },
  { id: "B", name: "Tiện ích & cố định" },
  { id: "C", name: "Bảo dưỡng" },
  { id: "D", name: "Phật sự & đối ngoại" },
];

// kw: từ khóa (không dấu) để tự gán mục khi đọc sao kê; khớp theo nguyên từ.
export const DEFAULT_CATS = [
  { id: "vat_thuc", g: "A", name: "Vật thực", kw: ["vat thuc", "thuc pham", "gao", "rau", "sieu thi", "bach hoa xanh", "winmart", "di cho"] },
  { id: "thue_nau", g: "A", name: "Thuê nấu", kw: ["thue nau", "cong nau", "nau an", "tien nau"] },
  { id: "gas", g: "A", name: "Gas, chất đốt", kw: ["gas", "binh ga", "chat dot"] },
  { id: "tu_vat_dung", g: "A", name: "Tứ vật dụng chư Tăng (y áo, thuốc men)", kw: ["y ao", "thuoc", "nha thuoc", "pharmacity", "long chau"] },
  { id: "ve_sinh", g: "A", name: "Vệ sinh, tạp vụ, rác thải", kw: ["ve sinh", "rac", "tap vu", "tay rua"] },
  { id: "tien_dien", g: "B", name: "Tiền điện", kw: ["evn", "tien dien", "dien luc", "evnhanoi", "evnhcmc"] },
  { id: "tien_nuoc", g: "B", name: "Tiền nước", kw: ["tien nuoc", "cap nuoc", "nuoc sach"] },
  { id: "internet", g: "B", name: "Internet", kw: ["internet", "vnpt", "fpt telecom", "cuoc mang", "wifi", "viettel internet"] },
  { id: "bao_ve", g: "B", name: "Bảo vệ, camera, PCCC", kw: ["bao ve", "camera", "pccc", "cuu hoa"] },
  { id: "phi_ngan_hang", g: "B", name: "Phí ngân hàng, bảo hiểm", kw: ["phi sms", "phi quan ly tai khoan", "phi dich vu", "sms banking", "bao hiem", "phi duy tri"] },
  { id: "cham_soc_cay", g: "C", name: "Chăm sóc cây cảnh, điện nước", kw: ["cay canh", "cat co", "phan bon", "cham soc cay"] },
  { id: "bd_dien", g: "C", name: "Bảo dưỡng hệ thống điện", kw: ["sua dien", "bao duong dien", "tu dien", "day dien"] },
  { id: "bd_nuoc", g: "C", name: "Bảo dưỡng hệ thống nước", kw: ["sua nuoc", "may bom", "bon nuoc", "ong nuoc", "loc nuoc"] },
  { id: "bd_dieu_hoa", g: "C", name: "Bảo dưỡng điều hòa, quạt", kw: ["dieu hoa", "may lanh", "quat", "ve sinh dieu hoa"] },
  { id: "bd_am_thanh", g: "C", name: "Bảo dưỡng hệ thống âm thanh", kw: ["am thanh", "loa", "micro", "amply"] },
  { id: "bd_nha_cua", g: "C", name: "Bảo dưỡng nhà cửa, cốc liêu", kw: ["sua nha", "coc lieu", "son nha", "chong tham", "mai ngoi", "sua chua nha"] },
  { id: "du_phong", g: "C", name: "Quỹ dự phòng sửa chữa lớn", kw: ["du phong"] },
  { id: "ngoai_giao", g: "D", name: "Ngoại giao", kw: ["ngoai giao", "qua tang", "tiep khach"] },
  { id: "khoa_tu", g: "D", name: "Khóa tu, lễ lớn (An cư, Kathina, Vu lan)", kw: ["khoa tu", "an cu", "kathina", "vu lan", "phat dan", "dai le"] },
  { id: "huong_den", g: "D", name: "Hương, đèn, hoa, lễ phẩm", kw: ["mua huong", "nhang", "nen","hoa tuoi", "le pham", "den dau"] },
  { id: "in_an", g: "D", name: "In ấn kinh sách, văn phòng phẩm", kw: ["in an", "in kinh", "kinh sach", "van phong pham", "photo"] },
  { id: "xang_xe", g: "D", name: "Xăng xe, đi lại", kw: ["xang", "petrolimex", "grab", "taxi", "ve xe", "ve may bay", "vetc", "epass"] },
  { id: "tu_thien", g: "D", name: "Từ thiện, cứu trợ", kw: ["tu thien", "cuu tro", "ung ho"] },
  { id: "khac", g: "D", name: "Khác", kw: [] },
];

export const INCOME_CATS = [
  { id: "cung_duong", name: "Cúng dường", kw: [] },
  { id: "thu_khac", name: "Thu khác", kw: ["lai tien gui", "tra lai", "hoan tien"] },
];

// Chuyển quỹ nội bộ (rút tiền mặt, nộp tiền giữa các quỹ) — không tính vào thu/chi.
export const TRANSFER_KW = ["rut tien", "rut tien mat", "atm", "chuyen quy", "nop tien mat vao quy"];
