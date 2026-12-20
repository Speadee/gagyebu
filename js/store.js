// 데이터 저장소: Firestore(실제) 또는 데모(이 브라우저 localStorage)
// 저장 구조
//   households/home                 { master: {...마스터 데이터...} }
//   households/home/months/2026-12  { entries: {id: 거래}, budget: {...}, notes: {...} }
import { firebaseConfig, HOUSEHOLD_ID } from "./config.js";

export const isDemo = !firebaseConfig.apiKey;
const SDK = "https://www.gstatic.com/firebasejs/10.12.2/";

let impl = null;
export const store = {
  user: null,
  async start(onState, onAuth, demoSeed) {
    impl = isDemo ? demoImpl(demoSeed) : await firebaseImpl();
    await impl.start(onState, (u) => { store.user = u; onAuth(u); });
  },
  login: () => impl.login(),
  logout: () => impl.logout(),
  saveEntry: (entry, prevYm) => impl.saveEntry(entry, prevYm),
  deleteEntry: (ym, id) => impl.deleteEntry(ym, id),
  setMonth: (ym, path, value) => impl.setMonth(ym, path, value),
  setMaster: (path, value) => impl.setMaster(path, value),
  importMonth: (ym, entries) => impl.importMonth(ym, entries),
  replaceMaster: (obj) => impl.replaceMaster(obj),
  resetDemo: () => impl.reset && impl.reset(),
};

export function newId() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

// ───────────────────────── Firestore ─────────────────────────
async function firebaseImpl() {
  const { initializeApp } = await import(SDK + "firebase-app.js");
  const A = await import(SDK + "firebase-auth.js");
  const F = await import(SDK + "firebase-firestore.js");
  const app = initializeApp(firebaseConfig);
  const auth = A.getAuth(app);
  let db;
  try {
    db = F.initializeFirestore(app, {
      localCache: F.persistentLocalCache({ tabManager: F.persistentMultipleTabManager() }),
    });
  } catch (e) { db = F.getFirestore(app); }

  const hh = F.doc(db, "households", HOUSEHOLD_ID);
  const monthRef = (ym) => F.doc(db, "households", HOUSEHOLD_ID, "months", ym);
  const nest = (path, value) => path.reduceRight((acc, k) => ({ [k]: acc }), value);
  let unsub = [];
  const state = { master: null, months: {} };

  return {
    async start(onState, onAuth) {
      A.getRedirectResult(auth).catch(() => {});
      A.onAuthStateChanged(auth, (u) => {
        unsub.forEach((f) => f()); unsub = [];
        onAuth(u);
        if (!u) return;
        const err = (e) => onState(null, e);
        unsub.push(F.onSnapshot(hh, (snap) => {
          state.master = snap.exists() ? snap.data().master || null : null;
          onState({ ...state });
        }, err));
        unsub.push(F.onSnapshot(F.collection(db, "households", HOUSEHOLD_ID, "months"), (qs) => {
          const months = {};
          qs.forEach((d) => (months[d.id] = d.data()));
          state.months = months;
          onState({ ...state });
        }, err));
      });
    },
    async login() { // 팝업이 막히는 환경(일부 홈 화면 앱)에서는 페이지 이동 방식으로 다시 시도
      const provider = new A.GoogleAuthProvider();
      try { return await A.signInWithPopup(auth, provider); }
      catch (e) {
        if (["auth/popup-blocked", "auth/operation-not-supported-in-this-environment", "auth/web-storage-unsupported"].includes(e.code)) return A.signInWithRedirect(auth, provider);
        if (e.code === "auth/popup-closed-by-user" || e.code === "auth/cancelled-popup-request") return;
        throw e;
      }
    },
    logout: () => A.signOut(auth),
    async saveEntry(entry, prevYm) {
      const ym = entry.date.slice(0, 7);
      const b = F.writeBatch(db);
      if (prevYm && prevYm !== ym) b.update(monthRef(prevYm), new F.FieldPath("entries", entry.id), F.deleteField());
      b.set(monthRef(ym), { entries: { [entry.id]: entry } }, { mergeFields: [new F.FieldPath("entries", entry.id)] });
      await b.commit();
    },
    deleteEntry: (ym, id) => F.updateDoc(monthRef(ym), new F.FieldPath("entries", id), F.deleteField()),
    setMonth(ym, path, value) {
      if (value === undefined) return F.updateDoc(monthRef(ym), new F.FieldPath(...path), F.deleteField());
      return F.setDoc(monthRef(ym), nest(path, value), { mergeFields: [new F.FieldPath(...path)] });
    },
    setMaster(path, value) {
      if (value === undefined) return F.updateDoc(hh, new F.FieldPath("master", ...path), F.deleteField());
      return F.setDoc(hh, nest(["master", ...path], value), { mergeFields: [new F.FieldPath("master", ...path)] });
    },
    replaceMaster: (obj) => F.setDoc(hh, { master: obj }, { merge: false }),
    importMonth: (ym, entries) => F.setDoc(monthRef(ym), { entries }, { merge: true }),
  };
}

// ───────────────────────── 데모 ─────────────────────────
function demoImpl(seedFn) {
  const KEY = "gagyebu-demo-v1";
  let state;
  try { state = JSON.parse(localStorage.getItem(KEY)); } catch (e) { state = null; }
  if (!state || !state.master) state = seedFn();
  let listener = () => {};
  const persist = () => {
    try { localStorage.setItem(KEY, JSON.stringify(state)); } catch (e) { /* 저장소 사용 불가 시 메모리만 */ }
    const snap = JSON.parse(JSON.stringify(state));
    setTimeout(() => listener(snap), 0);
  };
  const setPath = (obj, path, value) => {
    let o = obj;
    for (let i = 0; i < path.length - 1; i++) { o[path[i]] = o[path[i]] || {}; o = o[path[i]]; }
    if (value === undefined) delete o[path[path.length - 1]];
    else o[path[path.length - 1]] = JSON.parse(JSON.stringify(value));
  };
  return {
    async start(onState, onAuth) {
      listener = onState;
      onAuth({ displayName: "데모 사용자", email: "demo@example.com", demo: true });
      persist();
    },
    login() {}, logout() {},
    async saveEntry(entry, prevYm) {
      const ym = entry.date.slice(0, 7);
      if (prevYm && prevYm !== ym && state.months[prevYm]) delete state.months[prevYm].entries[entry.id];
      setPath(state, ["months", ym, "entries", entry.id], entry);
      persist();
    },
    async deleteEntry(ym, id) { if (state.months[ym]) delete state.months[ym].entries[id]; persist(); },
    async setMonth(ym, path, value) { setPath(state, ["months", ym, ...path], value); persist(); },
    async setMaster(path, value) { setPath(state, ["master", ...path], value); persist(); },
    async replaceMaster(obj) { state.master = JSON.parse(JSON.stringify(obj)); persist(); },
    async importMonth(ym, entries) { for (const [id, e] of Object.entries(entries)) setPath(state, ["months", ym, "entries", id], e); persist(); },
    reset() { state = seedFn(); persist(); },
  };
}
