// ================== CẤU HÌNH ==================
// 1) Dán cấu hình Firebase (Project settings → Your apps → Web app → firebaseConfig) vào FIREBASE_CONFIG.
//    Để null thì app chạy ở CHẾ ĐỘ DÙNG THỬ: dữ liệu chỉ lưu trên máy đang mở.
// 2) Ghi email của viện chủ vào ADMIN_EMAILS (đồng thời sửa trong firestore.rules).

export const FIREBASE_CONFIG = null;
/* Ví dụ:
export const FIREBASE_CONFIG = {
  apiKey: "AIza...",
  authDomain: "tvtl-taichinh.firebaseapp.com",
  projectId: "tvtl-taichinh",
  appId: "1:123456789:web:abcdef"
};
*/

export const ADMIN_EMAILS = ["nmcsam@gmail.com"];

export const ORG_DEFAULT = "Thiền viện Tịnh Lạc";
export const FIREBASE_VERSION = "10.12.2";
