// Lớp dữ liệu: Firebase (đồng bộ nhiều người) hoặc chế độ dùng thử (lưu trên máy).
import { FIREBASE_CONFIG, ORG_DEFAULT, FIREBASE_VERSION } from "./config.js";
import { DEFAULT_CATS, GROUPS, INCOME_CATS } from "./categories.js";
import { uid } from "./util.js";

export const ROLES = {
  admin: "Viện chủ (toàn quyền)",
  ketoan: "Kế toán (duyệt, ngân sách)",
  thuquy: "Thủ quỹ (nhập liệu)",
  xem: "Chỉ xem",
  cho: "Chờ cấp quyền",
};
export const can = {
  write: r => ["admin", "ketoan", "thuquy"].includes(r),
  approve: r => ["admin", "ketoan"].includes(r),
  budget: r => ["admin", "ketoan"].includes(r),
  settings: r => ["admin", "ketoan"].includes(r),
  users: r => r === "admin",
  del: r => ["admin", "ketoan"].includes(r),
};

export function defaultSettings() {
  return {
    org: ORG_DEFAULT,
    groups: GROUPS.map(g => ({ ...g })),
    cats: DEFAULT_CATS.map(c => ({ ...c, kw: [...c.kw], active: true })),
    incomeCats: INCOME_CATS.map(c => ({ ...c, kw: [...c.kw], active: true })),
    threshold: 30,      // % lệch được coi là bất thường
    minDiff: 500000,    // chênh lệch tối thiểu (đ) mới cảnh báo
    opening: {},        // số dư đầu năm theo năm: {"2026": 12000000}
  };
}

const listeners = new Set();
export const state = { tx: new Map(), budgets: {}, settings: defaultSettings(), users: [], me: null, mode: FIREBASE_CONFIG ? "cloud" : "local", ready: false, minYear: null };
export function subscribe(fn) { listeners.add(fn); return () => listeners.delete(fn); }
let emitT = null;
function emit() { clearTimeout(emitT); emitT = setTimeout(() => listeners.forEach(f => f(state)), 30); }

let impl = null;
export async function initStore(onAuth) {
  impl = state.mode === "cloud" ? await cloudImpl(onAuth) : localImpl(onAuth);
  return impl;
}
export const api = {
  signIn: (e, p) => impl.signIn(e, p),
  signUp: (e, p, n) => impl.signUp(e, p, n),
  resetPw: e => impl.resetPw(e),
  signOut: () => impl.signOut(),
  addTx: tx => impl.putTx({ ...tx, id: tx.id || uid(), createdBy: state.me?.email || "", createdAt: Date.now() }),
  updateTx: (id, patch) => impl.patchTx(id, { ...patch, updatedAt: Date.now(), updatedBy: state.me?.email || "" }),
  deleteTx: id => impl.deleteTx(id),
  batchTx: (adds, patches) => impl.batchTx(adds.map(t => ({ ...t, id: t.id || uid(), createdBy: state.me?.email || "", createdAt: Date.now() })), patches),
  setBudget: (ym, data) => impl.setBudget(ym, data),
  setBudgets: map => impl.setBudgets(map),
  saveSettings: patch => impl.saveSettings({ ...state.settings, ...patch }),
  setRole: (u, role) => impl.setRole(u, role),
  getReceipt: id => impl.getReceipt(id),
  putReceipt: (id, data) => impl.putReceipt(id, data),
  ensureYear: y => impl.ensureYear(y),
  wipeLocal: () => impl.wipe && impl.wipe(),
  importAll: data => impl.importAll(data),
};

// ================= Chế độ dùng thử (localStorage) =================
function localImpl(onAuth) {
  const KEY = "tvtl-fin-v1", RKEY = "tvtl-fin-receipts-v1";
  let receipts = {};
  try {
    const raw = JSON.parse(localStorage.getItem(KEY) || "null");
    if (raw) {
      raw.tx.forEach(t => state.tx.set(t.id, t));
      state.budgets = raw.budgets || {};
      state.settings = { ...defaultSettings(), ...(raw.settings || {}) };
    }
    receipts = JSON.parse(localStorage.getItem(RKEY) || "{}");
  } catch (e) { console.warn(e); }
  const save = () => {
    try { localStorage.setItem(KEY, JSON.stringify({ tx: [...state.tx.values()], budgets: state.budgets, settings: state.settings })); }
    catch (e) { alert("Bộ nhớ trình duyệt đã đầy: " + e.message); }
    emit();
  };
  state.me = { uid: "local", email: "dung-thu", name: "Dùng thử", role: "admin" };
  state.ready = true;
  setTimeout(() => { onAuth(state.me); emit(); });
  return {
    signIn: async () => {}, signUp: async () => {}, resetPw: async () => {}, signOut: async () => {},
    putTx: async t => { state.tx.set(t.id, t); save(); return t.id; },
    patchTx: async (id, p) => { const t = state.tx.get(id); if (t) state.tx.set(id, { ...t, ...p }); save(); },
    deleteTx: async id => { state.tx.delete(id); delete receipts[id]; localStorage.setItem(RKEY, JSON.stringify(receipts)); save(); },
    batchTx: async (adds, patches = []) => { adds.forEach(t => state.tx.set(t.id, t)); patches.forEach(([id, p]) => { const t = state.tx.get(id); if (t) state.tx.set(id, { ...t, ...p }); }); save(); },
    setBudget: async (ym, d) => { state.budgets[ym] = d; save(); },
    setBudgets: async map => { Object.assign(state.budgets, map); save(); },
    saveSettings: async s => { state.settings = s; save(); },
    setRole: async () => {},
    getReceipt: async id => receipts[id] || null,
    putReceipt: async (id, data) => {
      receipts[id] = data;
      try { localStorage.setItem(RKEY, JSON.stringify(receipts)); } catch (e) { delete receipts[id]; throw new Error("Bộ nhớ trình duyệt đã đầy, không lưu được ảnh."); }
    },
    ensureYear: async () => {},
    wipe: () => { localStorage.removeItem(KEY); localStorage.removeItem(RKEY); location.reload(); },
    importAll: async data => {
      state.tx.clear(); (data.tx || []).forEach(t => state.tx.set(t.id, t));
      state.budgets = data.budgets || {}; state.settings = { ...defaultSettings(), ...(data.settings || {}) }; save();
    },
  };
}

// ================= Firebase =================
async function cloudImpl(onAuth) {
  const base = `https://www.gstatic.com/firebasejs/${FIREBASE_VERSION}`;
  const [{ initializeApp }, A, F] = await Promise.all([
    import(`${base}/firebase-app.js`), import(`${base}/firebase-auth.js`), import(`${base}/firebase-firestore.js`),
  ]);
  const app = initializeApp(FIREBASE_CONFIG);
  const auth = A.getAuth(app);
  let db;
  try { db = F.initializeFirestore(app, { localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }) }); }
  catch (e) { db = F.getFirestore(app); }
  let unsubs = [];
  const stopAll = () => { unsubs.forEach(u => u()); unsubs = []; };

  function startData() {
    stopAll();
    const y = new Date().getFullYear() - 1;
    state.minYear = state.minYear ? Math.min(state.minYear, y) : y;
    listenTx();
    unsubs.push(F.onSnapshot(F.collection(db, "budgets"), s => { const b = {}; s.forEach(d => b[d.id] = d.data()); state.budgets = b; emit(); }));
    unsubs.push(F.onSnapshot(F.doc(db, "settings", "main"), d => { state.settings = { ...defaultSettings(), ...(d.exists() ? d.data() : {}) }; emit(); }));
    if (state.me.role === "admin") unsubs.push(F.onSnapshot(F.collection(db, "users"), s => { state.users = s.docs.map(d => ({ uid: d.id, ...d.data() })); emit(); }));
  }
  let txUnsub = null;
  function listenTx() {
    if (txUnsub) txUnsub();
    const q = F.query(F.collection(db, "tx"), F.where("date", ">=", `${state.minYear}-01-01`));
    txUnsub = F.onSnapshot(q, s => {
      s.docChanges().forEach(ch => { if (ch.type === "removed") state.tx.delete(ch.doc.id); else state.tx.set(ch.doc.id, { id: ch.doc.id, ...ch.doc.data() }); });
      state.ready = true; emit();
    }, err => { console.error(err); alert("Không đọc được dữ liệu: " + err.message); });
    unsubs.push(() => txUnsub && txUnsub());
  }

  A.onAuthStateChanged(auth, async user => {
    stopAll(); state.tx.clear();
    if (!user) { state.me = null; onAuth(null); return; }
    const ref = F.doc(db, "users", user.uid);
    let snap = await F.getDoc(ref);
    if (!snap.exists()) {
      // Thử tạo hồ sơ quyền viện chủ; luật bảo mật chỉ cho phép với email viện chủ, còn lại là "chờ cấp quyền".
      const base = { email: user.email, name: user.displayName || user.email, createdAt: Date.now() };
      try { await F.setDoc(ref, { ...base, role: "admin" }); }
      catch (e) { await F.setDoc(ref, { ...base, role: "cho" }); }
      snap = await F.getDoc(ref);
    }
    state.me = { uid: user.uid, email: user.email, ...snap.data() };
    onAuth(state.me);
    if (state.me.role !== "cho") startData();
    // theo dõi thay đổi quyền của chính mình
    unsubs.push(F.onSnapshot(ref, d => { if (d.exists() && d.data().role !== state.me.role) location.reload(); }));
  });

  const clean = o => JSON.parse(JSON.stringify(o));
  return {
    signIn: (e, p) => A.signInWithEmailAndPassword(auth, e, p),
    signUp: async (e, p, n) => { const c = await A.createUserWithEmailAndPassword(auth, e, p); if (n) await A.updateProfile(c.user, { displayName: n }); },
    resetPw: e => A.sendPasswordResetEmail(auth, e),
    signOut: () => A.signOut(auth),
    putTx: async t => { const { id, ...d } = t; await F.setDoc(F.doc(db, "tx", id), clean(d)); return id; },
    patchTx: (id, p) => F.updateDoc(F.doc(db, "tx", id), clean(p)),
    deleteTx: async id => { await F.deleteDoc(F.doc(db, "tx", id)); try { await F.deleteDoc(F.doc(db, "receipts", id)); } catch (e) {} },
    batchTx: async (adds, patches = []) => {
      const ops = [...adds.map(t => ["set", t]), ...patches.map(p => ["upd", p])];
      for (let i = 0; i < ops.length; i += 400) {
        const b = F.writeBatch(db);
        ops.slice(i, i + 400).forEach(([k, v]) => {
          if (k === "set") { const { id, ...d } = v; b.set(F.doc(db, "tx", id), clean(d)); }
          else b.update(F.doc(db, "tx", v[0]), clean(v[1]));
        });
        await b.commit();
      }
    },
    setBudget: (ym, d) => F.setDoc(F.doc(db, "budgets", ym), clean(d)),
    setBudgets: async map => { const b = F.writeBatch(db); Object.entries(map).forEach(([k, v]) => b.set(F.doc(db, "budgets", k), clean(v))); await b.commit(); },
    saveSettings: s => F.setDoc(F.doc(db, "settings", "main"), clean(s)),
    setRole: (u, role) => F.updateDoc(F.doc(db, "users", u), { role }),
    getReceipt: async id => { const d = await F.getDoc(F.doc(db, "receipts", id)); return d.exists() ? d.data().data : null; },
    putReceipt: (id, data) => F.setDoc(F.doc(db, "receipts", id), { data }),
    ensureYear: async y => { if (state.minYear && y >= state.minYear) return; state.minYear = y; state.tx.clear(); listenTx(); },
    importAll: async data => {
      const adds = (data.tx || []);
      for (let i = 0; i < adds.length; i += 400) {
        const b = F.writeBatch(db);
        adds.slice(i, i + 400).forEach(t => { const { id, ...d } = t; b.set(F.doc(db, "tx", id), clean(d)); });
        await b.commit();
      }
      const b = F.writeBatch(db);
      Object.entries(data.budgets || {}).forEach(([k, v]) => b.set(F.doc(db, "budgets", k), clean(v)));
      if (data.settings) b.set(F.doc(db, "settings", "main"), clean(data.settings));
      await b.commit();
    },
  };
}
