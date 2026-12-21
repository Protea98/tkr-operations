/* TKR Finance — stage 1: purchase orders. Anyone can raise a PO (no sign-in needed: the device signs in by itself).
   Finance, approvers and admins sign in with username and password. Shared online through Firebase.
   Firestore rules: firestore-rules.txt, Finance block. */
import {
  initializeApp, deleteApp, getAuth, signInAnonymously, signInWithEmailAndPassword, signOut, onAuthStateChanged, createUserWithEmailAndPassword,
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, collection, doc, setDoc, getDoc, getDocs, updateDoc, deleteDoc,
  onSnapshot, query, where, arrayUnion, arrayRemove,
} from "../lib/firebase.js";
import * as B from "./books.js";
import * as Q from "./req.js";
import { spConfigured, spInit, spReady, spWho, spSignIn, spUpload } from "../lib/sharepoint.js";

const firebaseConfig = {
  apiKey: "AIzaSyALzOBLObrONGVD1bS0Tz02aNKhQ40TRoI", authDomain: "tkr-operations-app.firebaseapp.com", projectId: "tkr-operations-app",
  storageBucket: "tkr-operations-app.firebasestorage.app", messagingSenderId: "158080247079", appId: "1:158080247079:web:7cb7786d2b7f9ee172b502",
};
// Must match the Firestore rules.
const ADMINS = ["muneer@tkroperations.com", "amogelang@tkroperations.com"];
const COST_CENTRES = ["Drilling", "Rompad", "Pit Project", "Support Fleet", "Drill Stores", "Rompad Stores", "Head Office"];
const FLOW = ["Raised", "Approved", "Sent", "Received", "Invoiced", "Paid", "Closed"];
const MAX_FILE = 700 * 1024;   // one document in Firebase holds up to 1 MB

const fbApp = initializeApp(firebaseConfig);
const auth = getAuth(fbApp);
let db;
try { db = initializeFirestore(fbApp, { localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() }) }); }
catch { db = initializeFirestore(fbApp, {}); }

/* ---------- helpers ---------- */
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const fmtD = s => { if (!s) return ""; const [y, m, d] = String(s).split("-"); return d ? `${d}/${m}/${y}` : s; };
const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const money = n => "R " + r2(n).toLocaleString("en-ZA", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const toLogin = v => { v = String(v || "").trim(); return v.includes("@") ? v : v.toLowerCase().replace(/[^a-z0-9]/g, "") + "@mgr.tkroperations.app"; };
const showName = e => { e = String(e || ""); const n = e.includes("@") ? e.slice(0, e.indexOf("@")) : e; return n ? n[0].toUpperCase() + n.slice(1) : ""; };
const lsGet = k => { try { return localStorage.getItem(k); } catch { return null; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch {} };
const loadLib = src => new Promise((res, rej) => { if (document.querySelector(`script[src="${src}"]`)?.dataset.ok) return res(); const s = document.createElement("script"); s.src = src; s.onload = () => { s.dataset.ok = 1; res(); }; s.onerror = rej; document.head.appendChild(s); });
function toast(m) { const t = $("toast"); t.textContent = m; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => t.hidden = true, 3500); }
function fail(e) { console.warn(e); toast(e?.code === "permission-denied" ? "You are not allowed to do that. Ask admin." : "Not saved: " + (e?.message || "try again")); }

/* ---------- state ---------- */
let user = null, email = "", cfg = { approvers: [], finance: [], vatRate: 15 }, suppliers = [], pos = [], view = "home", openPo = null;
let unsubs = [], draft = null;
const isAdmin = () => ADMINS.includes(email);
/* open for exploring: until an admin closes it in Settings, everyone sees and can use every part of Finance without signing in */
/* the landing page is the material request; everything else is behind the office login (for now any name gets in) */
let office = lsGet("finOffice") || "";
/* opened inside another section (Daily Task Board): only the daily document control calendar, no Finance header or tabs */
const EMBED = new URLSearchParams(location.search).get("only") === "dct";
if (EMBED) { document.documentElement.classList.add("embed"); try { new ResizeObserver(() => parent.postMessage({ tkrDctH: document.documentElement.scrollHeight }, location.origin)).observe(document.body); } catch (e) {} }
const inOffice = () => !!office || !!(user && !user.isAnonymous);
const X = () => inOffice() && cfg.explore !== false;
const isFin = () => isAdmin() || X() || (!!email && (cfg.finance || []).includes(email));
const isAppr = () => isAdmin() || X() || (!!email && (cfg.approvers || []).includes(email));
const inList = k => !!email && (cfg[k] || []).includes(email);
const isMgmt = () => isAdmin() || X() || inList("management");
const isBuy = () => isAdmin() || X() || inList("buyers");
const isReqMgr = () => isAdmin() || X() || inList("reqManagers");
const isSup = () => inList("supervisors") && !!supArea();
const supArea = () => (cfg.supArea || {})[email] || "";
const isPay = () => isAdmin() || X() || inList("payroll");
const isClock = () => isAdmin() || X() || inList("clockings");
const staff = () => isFin() || isAppr() || isMgmt();
const vatRate = () => Number(cfg.vatRate ?? 15);
const myName = () => office || (user && !user.isAnonymous ? showName(email) : (lsGet("finName") || ""));

/* ---------- sign in ---------- */
onAuthStateChanged(auth, async u => {
  if (!u) { try { await signInAnonymously(auth); } catch { net("Can't connect. Open Finance with signal."); } return; }
  user = u; email = (u.email || "").toLowerCase();
  head(); start();
});
function head() { $("who").textContent = office || (user && !user.isAnonymous ? showName(email) : ""); $("signBtn").textContent = inOffice() ? "Log out" : "Office login"; }
$("signBtn").onclick = async () => {
  if (inOffice()) { office = ""; lsSet("finOffice", ""); if (user && !user.isAnonymous) { await signOut(auth); } view = "home"; head(); B.subscribe(); Q.subscribe(); subPos(); render(); return; }
  enterOffice(lsGet("finName") || "Office");   // for now the office opens straight away, no name or password asked
};
function enterOffice(n) { office = n; lsSet("finOffice", n); view = "home"; head(); subPos(); B.subscribe(); Q.subscribe(); render(); }
$("oCancel").onclick = () => $("officeDlg").hidden = true;
$("oPass").onclick = () => { $("officeDlg").hidden = true; $("sErr").textContent = ""; $("signDlg").hidden = false; $("sEmail").focus(); };
$("officeForm").onsubmit = e => { e.preventDefault(); const n = $("oName").value.trim(); if (!n) { $("oErr").textContent = "Type your name."; return; }
  office = n; lsSet("finOffice", n); lsSet("finName", n); $("officeDlg").hidden = true; view = "home"; head(); subPos(); B.subscribe(); Q.subscribe(); render(); toast("Welcome, " + n); };
$("sCancel").onclick = () => $("signDlg").hidden = true;
$("signForm").onsubmit = async e => {
  e.preventDefault(); $("sErr").textContent = "";
  try { await signInWithEmailAndPassword(auth, toLogin($("sEmail").value), $("sPass").value); $("signDlg").hidden = true; $("sPass").value = ""; toast("Signed in"); }
  catch (err) { const c = err?.code || ""; $("sErr").textContent = c.includes("network") ? "No signal. Sign in needs signal." : "Username or password is wrong."; }
};
function net(m) { $("net").textContent = m; $("net").hidden = !m; }
addEventListener("online", () => net("")); addEventListener("offline", () => net("No signal. You can look at POs; raising and changing POs needs signal."));

/* ---------- live data ---------- */
let spCfg = null;
const SP = { configured: () => spConfigured(spCfg), ready: () => spReady(), who: () => spWho(), signIn: () => spSignIn(), upload: (f, n, b) => spUpload(f, n, b) };
function start() {
  unsubs.forEach(f => f()); unsubs = []; pos = []; B.stop(); Q.stop();
  Q.init({ db, roles: { isFin, isBuy, isMgmt, isAdmin, isReqMgr, isAll: () => isAdmin() || X() }, managers: () => cfg.reqManagers || [], user: () => user, email: () => email, myName, suppliers: () => suppliers, costCentres: () => cfg.costCentres || COST_CENTRES, soft, render: () => render(),
    go, lsSet, startPo, poFromReq, pos: () => pos, poPdf: no => { const p = pos.find(x => x.no === no); return p ? poPdf(p) : toast("The PO is still loading. Try again."); }, poAct, inOffice: () => inOffice(), h: { esc, money, fmtD, today, toast, fail, readFile, openFile, loadLib, showName } });
  B.init({ db, roles: { isAdmin, isFin, isAppr, isMgmt, isSup, isPay, isClock, supArea }, cfg: () => cfg, pos: () => pos, suppliers: () => suppliers, user: () => user,
    myName, vatRate, COST_CENTRES, soft, render: () => render(), sp: SP, h: { esc, money, fmtD, today, toast, fail, readFile, openFile, loadLib, showName } });
  if (!user.isAnonymous) getDoc(doc(db, "fcSettings", "sharepoint")).then(async s => { spCfg = s.exists() ? s.data() : null; if (spConfigured(spCfg)) { try { await spInit(spCfg); } catch (e) { console.warn(e); } } }).catch(() => {});
  unsubs.push(onSnapshot(doc(db, "config", "finance"), s => { cfg = { approvers: [], finance: [], vatRate: 15, ...(s.exists() ? s.data() : {}) }; subPos(); B.subscribe(); Q.subscribe(); soft(); }, () => {}));
  unsubs.push(onSnapshot(collection(db, "poSuppliers"), s => { suppliers = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => a.name.localeCompare(b.name)); soft(); }, () => {}));
  subPos(); render();
}
let posUnsub = null, posKey = "";
function subPos() {
  const key = staff() ? "all" : "mine:" + user.uid;
  if (key === posKey && posUnsub) return;
  posKey = key; if (posUnsub) posUnsub();
  const q = staff() ? collection(db, "po") : query(collection(db, "po"), where("uid", "==", user.uid));
  posUnsub = onSnapshot(q, s => { pos = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (b.seq || 0) - (a.seq || 0)); if (openPo) openPo = pos.find(p => p.id === openPo.id) || null; soft(); }, e => console.warn(e));
  unsubs.push(() => { posUnsub && posUnsub(); posUnsub = null; posKey = ""; });
}

/* ---------- home: one tile per job, only the jobs this person may do ---------- */
const TILES = () => [
  ["buy", "Purchases", "The 8 steps from requisition to invoice", true, '<path d="M6 6h15l-1.5 9h-12z"/><circle cx="9" cy="20" r="1.5"/><circle cx="18" cy="20" r="1.5"/>', Q.counts().mine],
  ["req", "Request material", "Ask for what you need – your manager approves it", true, '<path d="M9 2h6v4H9zM6 4h12v18H6z"/><path d="M9 11h6M9 15h6"/>'],
  ["eddie", "Eddie", "Approve requisitions and POs", true, ''],
  ["kamo", "Kamo – quotes", "Approved requisitions: upload the quote, the PO is made", true, ''],
  ["pat", "Pat – purchase orders", "POs made from the quotes", true, ''],
  ["myreq", "My requests", "Follow the requests you made", true, '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>'],
  ["qcheck", "Check quotes", "Quotes to check against what was requested", isFin(), '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3M8 11l2 2 4-4"/>', Q.counts().toCheck],
  ["reqok", "Approve requests", "Requests from the people who report to you", isReqMgr(), '<path d="M20 6L9 17l-5-5"/>', Q.counts().toApprove],
  ["quotes", "Get quotations", "Approved requests: quotes, then the PO", isBuy() || isFin(), '<path d="M4 4h16v12H5.2L4 17.2z"/><path d="M8 9h8M8 12h5"/>', Q.counts().toQuote],
  ["raise", "Raise a PO", "Order with the supplier's quote", isBuy() || isFin(), '<path d="M12 5v14M5 12h14"/>'],
  ["mine", "My POs", "Follow the POs you raised", isBuy() || isFin() || pos.some(p => p.uid === user.uid), '<path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/>'],
  ["approve", "Approve POs", "POs waiting for approval", isAppr(), '<path d="M20 6L9 17l-5-5"/>', pos.filter(p => p.status === "Raised").length],
  ["all", "All POs", "Every PO, with filters and Excel", staff(), '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M8 12h8M8 16h5"/>'],
  ["open", "Open POs", "Not yet received, or not yet invoiced", staff(), '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>', openLists().reduce((n, [, l]) => n + l.length, 0)],
  ["inv", "Supplier invoices", "Capture invoices and see what is owed", isFin() || isMgmt() || isSup(), '<path d="M6 2h9l5 5v15H6z"/><path d="M14 2v6h6M9 13h6M9 17h6"/>'],
  ["pay", "Payments", "Payments with reference and proof of payment", isFin() || isMgmt() || isSup(), '<rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/>', (isFin() && B.counts().noPop) || 0],
  ["bank", "Bank statements", "Upload and match to invoices", isFin() || isMgmt(), '<path d="M3 10l9-6 9 6M5 10v8M19 10v8M9 10v8M15 10v8M3 20h18"/>', (isFin() && B.counts().unalloc) || 0],
  ["stmt", "Supplier statements", "Reconcile a supplier's statement", isFin() || isMgmt(), '<path d="M9 11l3 3 8-8"/><path d="M20 12v7a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h9"/>'],
  ["tinv", "Tharisa invoices", "Our invoices to Tharisa and money received", isFin() || isMgmt(), '<path d="M4 4h16v16H4z"/><path d="M8 9h8M8 13h8M8 17h4"/>'],
  ["vat", "VAT", "VAT payable for the month and VAT mistakes", isFin() || isMgmt(), '<path d="M19 5L5 19"/><circle cx="7" cy="7" r="2.5"/><circle cx="17" cy="17" r="2.5"/>'],
  ["reports", "Reports", "Spend, age analysis, monthly, trial balance, ledger", isFin() || isMgmt(), '<path d="M3 3v18h18"/><path d="M7 15l4-4 3 3 5-6"/>'],
  ["clock", "Clockings", "Hours worked per employee", isClock(), '<circle cx="12" cy="12" r="9"/><path d="M12 7v5h4"/>'],
  ["payroll", "Payroll and payslips", "PAYE, UIF and SDL, payslips", isPay(), '<circle cx="9" cy="8" r="3"/><path d="M3 20c0-3.3 2.7-6 6-6s6 2.7 6 6M16 8h5M16 12h5"/>'],
  ["assets", "Asset register", "Company assets, cost and location", isFin() || isMgmt(), '<path d="M21 16V8l-9-5-9 5v8l9 5z"/><path d="M3.3 7L12 12l8.7-5M12 22V12"/>'],
  ["suppliers", "Suppliers", "The supplier list", isFin(), '<path d="M3 21h18M5 21V7l7-4 7 4v14"/><path d="M9 21v-6h6v6"/>'],
  ["settings", "Settings", "People, VAT, accounts, tax tables, backup", isAdmin() || X(), '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>'],
].filter(t => t[3]);
/* ---------- office home: the Daily Document Control tracker first (the TKR scope, one column per day), then all other finance work in one place ---------- */
const DCT = [["Daily inputs", [["AR", "Attendance report"], ["JC", "Job card"], ["CL", "Checklist"], ["SMI", "Site manager inspection"], ["SERV", "Service"], ["SER JC", "Service job card"], ["NR PTO", "NR PTO"], ["NR SOP", "NR SOP"], ["MA", "Machines available"], ["BR", "Breakdown report"], ["SL", "Stock list (in / out for the day)"]]], ["Outputs", [["PR", "Payment request"], ["HAZ", "Hazard report"]]]];
const DCT_NEXT = { "": "✓", "✓": "✗", "✗": "N/A", "N/A": "" };
let dctYm = new Date().toISOString().slice(0, 7), dct = {}, dctUnsub = null, dctKey = "", dctFiles = [], dctOpen = "";
/* documents attached per box: per machine for machine documents, one general place for the rest */
const DCT_MACH = ["JC", "CL", "SERV", "SER JC", "MA", "BR"];
const DCT_FLEET = [["Rockbreakers", ["TKRH011", "TKRH015", "TKRH017", "TKRH019", "TKRH020", "TKRH021", "TKRH022"]], ["Buses", ["TKR020", "TKR021", "TKR023", "TKR024", "TKR025", "TKR026", "TKR027"]], ["Lowbed", ["TKR06"]], ["Water bowser", ["TKR09"]], ["Bakkies", ["LDV011", "LDV012"]]];
function dctSub() {
  if (dctKey === dctYm && dctUnsub) return; dctUnsub?.(); dctKey = dctYm; dct = {}; dctFiles = [];
  const u1 = onSnapshot(doc(db, "fin", "dct-" + dctYm), s => { dct = (s.exists() && s.data().cells) || {}; soft(); }, e => console.warn(e));
  const u2 = onSnapshot(query(collection(db, "fin"), where("kind", "==", "dctf"), where("ym", "==", dctYm)), s => { dctFiles = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (a.at || 0) - (b.at || 0)); soft(); }, e => console.warn(e));
  const u3 = onSnapshot(query(collection(db, "ctrl"), where("ym", "==", dctYm), where("kind", "==", "doc")), s => { ctrlDocs = s.docs.map(d => d.data()).filter(r => !r.deleted && r.fid && dctCodeOf(r.type)); soft(); }, e => console.warn(e));
  const u4 = onSnapshot(doc(db, "ctrl", "avsum_" + dctYm), s => { avsum = (s.exists() && s.data().sh) || {}; avAt = s.exists() ? s.data().at || 0 : 0; soft(); }, e => console.warn(e));
  dctUnsub = () => { u1(); u2(); u3(); u4(); };
}
/* checklists, job cards and breakdown reports already uploaded in New Control show in the same boxes, read-only here */
let ctrlDocs = [], avsum = {}, avAt = 0;
/* Machines available: hours from New Control (control room hour boxes and logged breakdowns), per shift */
const hmF = h => { const t = Math.round((h || 0) * 60); return `${Math.floor(t / 60)}:${String(t % 60).padStart(2, "0")}`; };
const pcF = (a, d) => a + d > 0 ? Math.round(a / (a + d) * 1000) / 10 : null;
const dctCodeOf = t => /service job card/i.test(t || "") ? "SER JC" : /checklist/i.test(t || "") ? "CL" : /^job card/i.test(t || "") ? "JC" : /breakdown report/i.test(t || "") ? "BR" : /attendance/i.test(t || "") ? "AR" : /fleet report/i.test(t || "") ? "MA" : "";
const ctrlAsFiles = () => ctrlDocs.map(r => ({ id: "ctrl:" + r.id, ctrl: r, key: `${dctCodeOf(r.type)}|${+r.date.slice(8, 10)}|${r.shift === "Night" ? "N" : "D"}`, m: r.machine || "", name: (r.machine ? r.machine + " – " : "") + r.name, code: dctCodeOf(r.type), day: +r.date.slice(8, 10), shift: r.shift === "Night" ? "N" : "D" }));
const dctFilesOf = k => [...dctFiles, ...ctrlAsFiles()].filter(f => f.key === k);
async function dctData(f) {
  if (!f.ctrl) { const d = await getDoc(doc(db, "finFiles", f.file)); return d.exists() ? d.data() : null; }
  const parts = []; for (let i = 0; i < (f.ctrl.parts || 1); i++) { const d = await getDoc(doc(db, "ctrl", `file_${f.ctrl.fid}_${i}`)); if (!d.exists()) return null; parts.push(d.data().data); }
  return { data: parts.join(""), type: f.ctrl.mime || (parts[0] || "").slice(5, (parts[0] || "").indexOf(";")) };
}
function dctShow(x, name) {
  const bin = atob(x.data.split(",")[1]), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
  return URL.createObjectURL(new Blob([u8], { type: x.type || "application/octet-stream" }));
}
/* MA box opened: each machine's hours that shift, checked against the fleet report and the pre-use checklists */
function avPanel(d, sh) {
  const A = avsum[d + "|" + sh]; if (!A) return `<p class="muted">No control room hours for this shift in New Control yet.</p>`;
  const L = Object.entries(A.m).sort((x, y) => (x[1][3] || "").localeCompare(y[1][3] || "") || x[0].localeCompare(y[0])), key = "|" + d + "|" + sh;
  const fr = dctFilesOf("MA" + key).length, cl = new Set(dctFilesOf("CL" + key).map(f => f.m)), noCl = L.filter(([mc, x]) => x[0] > 0 && /^TKRH/.test(mc) && !cl.has(mc)).map(([mc]) => mc);
  const pc = pcF(A.a, A.b + A.p);
  return `<div class="avbox"><div class="avtiles"><div><small>Available</small><b>${hmF(A.a)}</b></div><div class="bd"><small>Breakdown</small><b>${hmF(A.b)}</b></div><div><small>Maintenance</small><b>${hmF(A.p)}</b></div><div><small>Availability</small><b>${pc == null ? "–" : pc + "%"}</b></div></div>
    <p class="muted" style="margin:6px 0">From the control room hours in New Control (hour boxes and logged breakdowns). Checked against: fleet report ${fr ? "<b style='color:#1e7d4f'>uploaded</b>" : "<b style='color:#b03a2e'>not uploaded</b>"} · rockbreaker checklists ${noCl.length ? `<b style="color:#b03a2e">missing for ${noCl.map(esc).join(", ")}</b> (they had available hours)` : "<b style='color:#1e7d4f'>there for every rockbreaker that worked</b>"}.</p>
    ${Object.keys(A.e || {}).length ? `<p style="margin:6px 0;color:#b03a2e;font-weight:600">Hour boxes not filled in New Control for ${Object.entries(A.e).map(([mc, h]) => esc(mc) + (h ? ` (hour meter shows ${hmF(h)} worked)` : "")).join(", ")}. These machines are left out of the figures above until the hours are filled in.</p>` : ""}
    <table class="avt"><thead><tr><th>Machine</th><th>Available</th><th>Breakdown</th><th>Maintenance</th><th>%</th></tr></thead><tbody>${L.map(([mc, x]) => { const p = pcF(x[0], x[1] + x[2]); return `<tr><td>${esc(mc)}</td><td>${hmF(x[0])}</td><td${x[1] ? ' class="bd"' : ""}>${hmF(x[1])}</td><td>${hmF(x[2])}</td><td>${p == null ? "–" : p + "%"}</td></tr>`; }).join("")}</tbody></table></div>`;
}
function dctPanel() {
  const [c, d, sh] = dctOpen.split("|"), row = DCT.flatMap(([, L]) => L).find(x => x[0] === c); if (!row) return "";
  const [y, m] = dctYm.split("-").map(Number), v = dct[dctOpen] || (sh === "D" ? dct[c + "|" + d] : "") || "", F = dctFilesOf(dctOpen);
  const when = new Date(y, m - 1, +d).toLocaleDateString("en-ZA", { weekday: "long", day: "numeric", month: "long" }) + " · " + (sh === "D" ? "day shift" : "night shift");
  const slot = (mc, label) => { const L = F.filter(f => (f.m || "") === mc); return `<div class="dslot"><b>${esc(label)}</b><div class="dfiles">${L.map(f => `<span class="dfile"><span class="dfn">${esc(f.name)}</span><button type="button" class="sm" data-dctopen="${f.id}">View</button><button type="button" class="sm" data-dctdl="${f.id}">Download</button>${f.ctrl ? `<small class="muted" title="Uploaded in New Control">New Control</small>` : `<button type="button" class="ghost sm" data-dctdel="${f.id}" aria-label="Remove ${esc(f.name)}">✕</button>`}</span>`).join("")}</div><div class="dacts"><label class="dup">${L.length ? "Add another" : "Upload"}<input type="file" accept="application/pdf,image/*" multiple data-dctup="${esc(mc)}" hidden></label><button type="button" class="sm dvw" data-dctsv="${esc(mc)}">View</button><button type="button" class="sm dvw" data-dctsd="${esc(mc)}">Download</button></div></div>`; };
  return `<div class="scrim" data-dctclose="1"><div class="panel dpanel" role="dialog" aria-label="${esc(row[1])}">
    <div class="row" style="justify-content:space-between;align-items:flex-start"><div><h2 style="margin:0">${esc(c)} · ${esc(row[1])}</h2><p class="muted" style="margin:4px 0 0">${esc(when)}</p></div><button type="button" class="ghost sm" data-dctclose="1">Close</button></div>
    <div class="dstat">${[["✓", "Received"], ["✗", "Outstanding"], ["N/A", "Not needed"], ["", "Clear"]].map(([x, t]) => `<button type="button" class="${v === x && x ? "on " : ""}${x === "✓" ? "ok" : x === "✗" ? "no" : x ? "na" : ""}" data-dctset="${x}">${x ? x + " " : ""}${t}</button>`).join("")}</div>
    ${c === "MA" ? avPanel(d, sh) : ""}
    <h3 style="margin:14px 0 6px">${DCT_MACH.includes(c) ? "Documents per machine" : "Documents"}</h3><p class="muted" style="margin:0 0 8px">PDF or photo. Attaching a document marks the box received.</p>
    ${DCT_MACH.includes(c) ? DCT_FLEET.map(([g, L]) => `<div class="dgrph">${esc(g)}</div>` + L.map(mc => slot(mc, mc)).join("")).join("") + (() => { const known = new Set(DCT_FLEET.flatMap(([, L]) => L)), other = [...new Set(F.map(f => f.m || "").filter(x => !known.has(x)))]; return other.length ? `<div class="dgrph">Other</div>` + other.map(mc => slot(mc, mc || "No machine")).join("") : ""; })() : slot("", "Documents for this shift")}
  </div></div>`;
}
async function dctUpload(el) {
  const files = [...el.files], mc = el.dataset.dctup, k = dctOpen, [c, d, sh] = k.split("|"); el.value = ""; if (!files.length || !k) return;
  let n = 0; for (const f of files) { try { const file = await readFile(f), id = "dctf-" + dctYm + "-" + Date.now() + "-" + Math.random().toString(36).slice(2, 6);
      await setDoc(doc(db, "finFiles", id), { name: file.name, type: file.type, data: file.data, uid: user.uid, owner: "dct", at: Date.now() });
      await setDoc(doc(db, "fin", id), { kind: "dctf", ym: dctYm, key: k, code: c, day: +d, shift: sh, m: mc, name: (mc ? mc + " – " : "") + file.name, file: id, at: Date.now(), by: myName() || "Office" }); n++; }
    catch (x) { x?.code ? fail(x) : toast(f.name + ": " + x.message); } }
  if (n && !dct[k]) { dct = { ...dct, [k]: "✓" }; setDoc(doc(db, "fin", "dct-" + dctYm), { kind: "dct", ym: dctYm, cells: { [k]: "✓" }, at: Date.now(), by: myName() || "Office" }, { merge: true }).catch(fail); }
  if (n) toast(n + " document" + (n > 1 ? "s" : "") + " attached"); render();
}
function dctView() {
  dctSub();
  const [y, m] = dctYm.split("-").map(Number), n = new Date(y, m, 0).getDate(), days = Array.from({ length: n }, (_, i) => i + 1), td = new Date(), isT = d => td.getFullYear() === y && td.getMonth() + 1 === m && td.getDate() === d;
  const wk = d => [0, 6].includes(new Date(y, m - 1, d).getDay()), dn = d => new Date(y, m - 1, d).toLocaleDateString("en-ZA", { weekday: "short" }).slice(0, 3);
  const mon = new Date(y, m - 1, 1).toLocaleDateString("en-ZA", { month: "long", year: "numeric" });
  const past = td.getFullYear() * 12 + td.getMonth() > y * 12 + m - 1, cur = td.getFullYear() === y && td.getMonth() + 1 === m;
  const shifts = []; for (const d of days) for (const s of ["D", "N"]) if (past || (cur && (d < td.getDate() || (d === td.getDate() && (s === "D" || td.getHours() >= 18))))) shifts.push(d + "|" + s);
  const ctrlK = new Set(ctrlAsFiles().map(f => f.key));
  const val = (c, d, s) => dct[c + "|" + d + "|" + s] || (s === "D" ? dct[c + "|" + d] : "") || (ctrlK.has(c + "|" + d + "|" + s) ? "✓" : "");
  const all = DCT.flatMap(([, L]) => L), toDate = all.length * shifts.length;
  const got = all.reduce((k, [c]) => k + shifts.filter(x => { const [d, s] = x.split("|"); return ["✓", "N/A"].includes(val(c, d, s)); }).length, 0);
  const avCell = (d, s) => { const A = avsum[d + "|" + s], nf = dctFilesOf("MA|" + d + "|" + s).length; if (!A) return "";
    const pc = pcF(A.a, A.b + A.p), ne = Object.keys(A.e || {}).length;
    return `<td class="${s === "N" ? "nt " : "dy "}${wk(d) ? "we" : ""}${isT(d) ? " td" : ""}"><button type="button" class="dc av${nf ? "" : " nofr"}${ne ? " gap" : ""}" data-dct="MA|${d}|${s}" aria-label="MA day ${d} ${s === "D" ? "day" : "night"} shift: available ${hmF(A.a)}, breakdown ${hmF(A.b)}, ${pc ?? "-"}%${nf ? ", fleet report uploaded" : ", no fleet report"}${ne ? `, ${ne} machines with no hours filled` : ""}">${ne ? `<i class="gp">${ne}</i>` : ""}<span>${hmF(A.a)}</span><span class="bd">${hmF(A.b)}</span><b>${pc == null ? "–" : Math.round(pc) + "%"}</b></button></td>`; };
  const cell = (c, d, s) => { if (c === "MA") { const x = avCell(d, s); if (x) return x; } const v = val(c, d, s), nf = dctFilesOf(c + "|" + d + "|" + s).length; return `<td class="${s === "N" ? "nt " : "dy "}${wk(d) ? "we" : ""}${isT(d) ? " td" : ""}"><button type="button" class="dc ${v === "✓" ? "ok" : v === "✗" ? "no" : v ? "na" : ""}" data-dct="${esc(c)}|${d}|${s}" aria-label="${esc(c)} day ${d} ${s === "D" ? "day" : "night"} shift: ${v || "not marked"}${nf ? ", " + nf + " documents" : ""}">${v}${nf ? `<i class="nf">${nf}</i>` : ""}</button></td>`; };
  return `<section class="card dct"><div class="row" style="justify-content:space-between;align-items:flex-start;gap:10px">
    <div><h2 style="margin:0">Daily document control</h2><p class="muted" style="margin:4px 0 0">Each day has a Day and a Night shift box. Tap a box to attach the documents (per machine) and mark it ✓ received · ✗ outstanding · N/A not needed. The small number shows how many documents are attached. Grey columns are weekends.</p></div>
    <div class="row"><button type="button" class="primary sm" data-dctpdf="1">Print</button><button type="button" class="ghost sm" data-dctm="-1" aria-label="Previous month">‹</button><b style="min-width:130px;text-align:center">${esc(mon)}</b><button type="button" class="ghost sm" data-dctm="1" aria-label="Next month">›</button></div></div>
    <div class="dctsum"><span><b>${got}</b> of ${toDate} received up to ${shifts.length ? (past ? "month end" : "this shift") : "–"}</span>${shifts.length ? `<span class="${toDate - got ? "bad" : "good"}"><b>${toDate - got}</b> outstanding or not marked</span>` : ""}</div>
    <div class="dctwrap"><table class="dctt"><thead><tr><th class="c" rowspan="2">Code</th><th class="d" rowspan="2">Document</th>${days.map(d => `<th colspan="2" class="${wk(d) ? "we" : ""}${isT(d) ? " td" : ""}">${d}<small>${dn(d)}</small></th>`).join("")}<th class="dd" rowspan="2">Shifts done</th></tr>
    <tr class="sh">${days.map(d => `<th class="${wk(d) ? "we" : ""}${isT(d) ? " td" : ""}">D</th><th class="nt ${wk(d) ? "we" : ""}${isT(d) ? " td" : ""}">N</th>`).join("")}</tr></thead>
    <tbody>${DCT.map(([g, L]) => `<tr class="grp"><td colspan="${n * 2 + 3}">${g}</td></tr>` + L.map(([c, t]) => `<tr><td class="c">${esc(c)}</td><td class="d">${esc(t)}</td>${days.map(d => cell(c, d, "D") + cell(c, d, "N")).join("")}<td class="dd">${c === "MA" && Object.keys(avsum).length ? (() => { const T = Object.values(avsum).reduce((t, x) => ({ a: t.a + x.a, b: t.b + x.b, p: t.p + x.p }), { a: 0, b: 0, p: 0 }), pc = pcF(T.a, T.b + T.p); return `<span class="avm" title="Month: available ${hmF(T.a)}, breakdown ${hmF(T.b)}, maintenance ${hmF(T.p)}">${pc == null ? "–" : pc + "%"}<small>BD ${hmF(T.b)}</small></span>`; })() : days.reduce((k, d) => k + ["D", "N"].filter(s => val(c, d, s) === "✓").length, 0)}</td></tr>`).join("")).join("")}</tbody></table></div>
    <p class="muted" style="margin:8px 0 0">D = day shift (06:00–18:00) · N = night shift (18:00–06:00) · Machines available (MA): top = available hours, red = breakdown hours, bottom = availability % (available ÷ available + breakdown + maintenance), from the control room hours in New Control. A dashed border means no fleet report is uploaded for that shift; a red number in the corner is how many machines have no hours filled in New Control that shift. Tap a box for each machine.</p></section>${dctOpen ? dctPanel() : ""}`;
}
async function dctClick(b) {
  if (b.dataset.dctpdf) return dctPdf();
  if (b.dataset.dct) { dctOpen = b.dataset.dct; render(); return; }
  if (b.dataset.dctclose) { dctOpen = ""; render(); return; }
  if (b.dataset.dctsv !== undefined || b.dataset.dctsd !== undefined) { const mc = b.dataset.dctsv ?? b.dataset.dctsd, L = dctFilesOf(dctOpen).filter(f => (f.m || "") === mc);
    if (!L.length) { toast("Nothing uploaded here yet."); return; }
    for (const f of L) { const x = document.createElement("button"); if (b.dataset.dctsv !== undefined) x.dataset.dctopen = f.id; else x.dataset.dctdl = f.id; await dctClick(x); } return; }
  if (b.dataset.dctdl) { const f = dctFilesOf(dctOpen).find(x => x.id === b.dataset.dctdl); if (!f) return;
    try { const x = await dctData(f); if (!x) { toast("File not found."); return; }
      const a = document.createElement("a"), u = dctShow(x); a.href = u; a.download = `${f.code}_${dctYm}-${String(f.day).padStart(2, "0")}_${f.shift === "D" ? "Day" : "Night"}_${f.name}`.replace(/ – /g, "_").replace(/\s+/g, "_").replace(/[^\w.\-]+/g, "_"); document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 5000); } catch (e) { fail(e); } return; }
  if (b.dataset.dctopen) { const f = dctFilesOf(dctOpen).find(x => x.id === b.dataset.dctopen); if (!f) return; if (!f.ctrl) { openFile(f.file, "finFiles"); return; }
    const w = window.open("", "_blank"); try { const x = await dctData(f); if (!x) { w?.close(); toast("File not found."); return; } const u = dctShow(x); if (w) w.location = u; else location.href = u; } catch (e) { w?.close(); fail(e); } return; }
  if (b.dataset.dctdel) { const f = dctFiles.find(x => x.id === b.dataset.dctdel); if (!f || !confirm("Remove " + f.name + "?")) return; try { await deleteDoc(doc(db, "fin", f.id)); await deleteDoc(doc(db, "finFiles", f.file)).catch(() => {}); toast("Removed"); } catch (x) { fail(x); } return; }
  if (b.dataset.dctset !== undefined) { const k = dctOpen, v = b.dataset.dctset; dct = { ...dct, [k]: v }; render();
    try { await setDoc(doc(db, "fin", "dct-" + dctYm), { kind: "dct", ym: dctYm, cells: { [k]: v }, at: Date.now(), by: myName() || "Office" }, { merge: true }); } catch (x) { fail(x); } return; }
  if (b.dataset.dctm) { const [y, m] = dctYm.split("-").map(Number), d = new Date(y, m - 1 + Number(b.dataset.dctm), 1); dctYm = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; dctOpen = ""; render(); return; }
  const k = b.dataset.dct, [kc, kd, ks] = k.split("|"), v = DCT_NEXT[dct[k] || (ks === "D" ? dct[kc + "|" + kd] : "") || ""]; dct = { ...dct, [k]: v }; if (!v) delete dct[k]; render();
  try { await setDoc(doc(db, "fin", "dct-" + dctYm), { kind: "dct", ym: dctYm, cells: { [k]: v || "" }, at: Date.now(), by: myName() || "Office" }, { merge: true }); } catch (x) { fail(x); }
}
/* the tracker as a TKR-branded A3 landscape PDF, one page, ready to print */
async function dctPdf() {
  try { await loadLib("../lib/jspdf.umd.min.js"); await loadLib("../lib/jspdf.plugin.autotable.min.js"); } catch { toast("Open Finance once with signal, then try again."); return; }
  const [y, m] = dctYm.split("-").map(Number), n = new Date(y, m, 0).getDate(), days = Array.from({ length: n }, (_, i) => i + 1);
  const mon = new Date(y, m - 1, 1).toLocaleDateString("en-ZA", { month: "long", year: "numeric" }), wk = d => [0, 6].includes(new Date(y, m - 1, d).getDay());
  const ctrlK = new Set(ctrlAsFiles().map(f => f.key));
  const val = (c, d, s) => dct[c + "|" + d + "|" + s] || (s === "D" ? dct[c + "|" + d] : "") || (ctrlK.has(c + "|" + d + "|" + s) ? "✓" : "");
  const { jsPDF } = window.jspdf, P = new jsPDF({ unit: "mm", format: "a3", orientation: "landscape" }), W = 420, M = 10, GOLD = [212, 161, 42], BLACK = [17, 17, 17];
  let logo = null; try { const bl = await (await fetch("../icons/icon-192.png")).blob(); logo = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(bl); }); } catch {}
  P.setFillColor(...BLACK); P.rect(0, 0, W, 24, "F"); P.setFillColor(...GOLD); P.rect(0, 24, W, 1.4, "F"); if (logo) P.addImage(logo, "PNG", M, 3, 18, 18);
  P.setTextColor(255, 255, 255); P.setFont("helvetica", "bold"); P.setFontSize(16); P.text("TKR OPERATIONS", M + 23, 12);
  P.setTextColor(...GOLD); P.setFontSize(10); P.text("DAILY DOCUMENT CONTROL TRACKER – " + mon.toUpperCase(), M + 23, 18.5);
  P.setFontSize(9); P.text("Printed " + new Date().toLocaleString("en-ZA", { dateStyle: "short", timeStyle: "short" }), W - M, 14, { align: "right" });
  const sym = v => v === "✓" ? "Y" : v === "✗" ? "X" : v;   // the PDF font has no tick: Y = received, X = outstanding
  const head = [[{ content: "Code", rowSpan: 2 }, { content: "Document", rowSpan: 2 }, ...days.map(d => ({ content: d + "\n" + new Date(y, m - 1, d).toLocaleDateString("en-ZA", { weekday: "short" }).slice(0, 3), colSpan: 2 })), { content: "Shifts done", rowSpan: 2 }],
    days.flatMap(() => ["D", "N"])];
  const body = []; DCT.forEach(([g, L]) => { body.push([{ content: g.toUpperCase(), colSpan: n * 2 + 3, styles: { fillColor: GOLD, textColor: [20, 16, 6], fontStyle: "bold", halign: "left", minCellHeight: 6 } }]);
    L.forEach(([c, t]) => body.push([c, t, ...days.flatMap(d => ["D", "N"].map(s => sym(val(c, d, s)))), String(days.reduce((k, d) => k + ["D", "N"].filter(s => val(c, d, s) === "✓").length, 0))])); });
  P.autoTable({ startY: 30, margin: { left: M, right: M }, theme: "grid", head, body, styles: { fontSize: 8, cellPadding: 0.8, minCellHeight: 11, halign: "center", valign: "middle", lineColor: [200, 192, 172], lineWidth: 0.15 },
    headStyles: { fillColor: BLACK, textColor: GOLD, fontSize: 7, minCellHeight: 6 }, columnStyles: { 0: { cellWidth: 15, halign: "left", fontStyle: "bold" }, 1: { cellWidth: 44, halign: "left" }, [n * 2 + 2]: { cellWidth: 13, fontStyle: "bold" } },
    didParseCell: h => { if (h.section !== "body" || h.column.index < 2 || h.column.index > n * 2 + 1) return; const d = Math.floor((h.column.index - 2) / 2) + 1, v = h.cell.raw;
      if (v === "Y") { h.cell.styles.fillColor = [217, 240, 226]; h.cell.styles.textColor = [30, 125, 79]; h.cell.styles.fontStyle = "bold"; }
      else if (v === "X") { h.cell.styles.fillColor = [248, 215, 211]; h.cell.styles.textColor = [176, 58, 46]; h.cell.styles.fontStyle = "bold"; }
      else if (v === "N/A") { h.cell.styles.fillColor = [230, 227, 220]; h.cell.styles.fontSize = 5; }
      else if (wk(d)) h.cell.styles.fillColor = [239, 236, 228]; } });
  let yy = P.lastAutoTable.finalY + 6; P.setTextColor(...BLACK); P.setFont("helvetica", "normal"); P.setFontSize(9);
  P.text("Key:  Y = received / done     X = outstanding     N/A = not applicable     D = day shift (06:00–18:00)     N = night shift (18:00–06:00)     Grey columns are weekends.", M, yy);
  yy += 14; P.setFont("helvetica", "bold"); [["Prepared by", M], ["Approved by", W / 2 + 5]].forEach(([l, x]) => { P.text(l + ":", x, yy); P.setDrawColor(...BLACK); P.line(x + 24, yy, x + 95, yy); P.text("Signature / date:", x + 100, yy); P.line(x + 130, yy, x + 190, yy); });
  P.save(`TKR_Daily_Document_Control_${dctYm}.pdf`);
}
let workOpen = false;
function homeView() {
  const T = TILES().filter(t => t[0] !== "req"), waiting = T.reduce((k, t) => k + (Number(t[5]) || 0), 0);
  /* for now the office home is only the calendar and purchases (the 8 agreed steps); the other finance parts are hidden until they are needed */
  const n = Q.counts(), S8 = Q.STEP8;
  return dctView() + `<section class="card"><div class="row" style="justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px"><div><h2 style="margin:0">Purchases</h2><p class="muted" style="margin:2px 0 0">Requisition to invoice, in the 8 steps agreed on 15/12/2026</p></div>
    <div class="row" style="gap:8px;flex-wrap:wrap"><button type="button" class="ghost" data-v="req">+ New requisition</button><button type="button" data-v="eddie">Eddie${Q.counts().eddie ? ` <span class="cnt">${Q.counts().eddie}</span>` : ""}</button><button type="button" data-v="kamo">Kamo – quotes${Q.counts().kamo ? ` <span class="cnt">${Q.counts().kamo}</span>` : ""}</button><button type="button" data-v="pat">Pat – POs${Q.counts().pat ? ` <span class="cnt">${Q.counts().pat}</span>` : ""}</button><button type="button" class="primary" data-v="buy">Open purchases${n.mine ? ` <span class="cnt">${n.mine} for you</span>` : ""}</button></div></div>
    <ol class="s8 big" style="margin-top:12px">${S8.map((t, i) => `<li class="${n.perStep[i] ? "now" : ""}"><b>${i + 1}</b><span>${esc(t)}</span><em>${n.perStep[i] || ""}</em></li>`).join("")}</ol>
    <div class="row" style="gap:8px;margin-top:12px">${isFin() || X() ? `<button type="button" class="ghost sm" data-v="suppliers">Suppliers</button>` : ""}${isAdmin() || X() ? `<button type="button" class="ghost sm" data-v="settings">Settings</button>` : ""}</div></section>`;
  /* eslint-disable no-unreachable */
  return dctView() + `<section class="card work"><button type="button" class="workhead" data-work="1" aria-expanded="${workOpen}"><span><b>All finance work</b><small>Requests, quotes, POs, invoices, payments, bank, VAT, reports, payroll, assets, suppliers and settings – all in one place</small></span>${waiting ? `<span class="cnt">${waiting} waiting</span>` : ""}<span class="chev">${workOpen ? "▲" : "▼"}</span></button>
    ${workOpen ? `<div class="worklist">${T.map(([k, t, d, , ic, n]) => `<button type="button" class="wl" data-v="${k}"><span class="ic"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ic}</svg></span><span><b>${esc(t)}${n ? ` <span class="cnt">${n}</span>` : ""}</b><small>${esc(d)}</small></span></button>`).join("")}</div>` : ""}</section>
    ${X() ? `<p class="info" style="margin-top:14px">Open for exploring: everyone can see and use every part of Finance without signing in. Muneer or Amogelang closes it under Settings when Finance starts for real.</p>` : ""}`;
}
function tabs() {
  if (!inOffice()) { $("tabs").innerHTML = ""; return; }
  if (view !== "home" && !TILES().some(t => t[0] === view)) view = "home";
  const t = TILES().find(x => x[0] === view);
  $("tabs").innerHTML = view === "home" ? "" : `<button type="button" class="ghost sm" data-v="home">‹ Finance home</button>`;
}
$("tabs").onclick = e => { const b = e.target.closest("[data-v]"); if (b) go(b.dataset.v); };
function go(v) { view = v; openPo = null; Q.close(); render(); scrollTo(0, 0); }
/* the PO raised from an approved requisition: its lines, cost centre, machine and the chosen quotation */
async function startPo(p) {
  const r = p.req, s = suppliers.find(x => x.name.toLowerCase() === String(p.supplier || "").toLowerCase());
  let file = null; if (p.quoteFile) { try { const d = await getDoc(doc(db, "finFiles", p.quoteFile)); if (d.exists()) file = { name: d.data().name, type: d.data().type, data: d.data().data }; } catch {} }
  draft = { ...newDraft(), supplierId: s ? s.id : (p.supplier ? "other" : ""), supplierOther: s ? "" : (p.supplier || ""), costCentre: r.cc, machine: (r.lines.find(l => l.fleet) || {}).fleet || "",
    reason: `${r.no}: ${r.lines.map(l => l.desc).join(", ")}`.slice(0, 200), lines: r.lines.map(l => ({ desc: l.desc, qty: l.qty, price: "" })), file, reqId: r.id };
  Q.close(); view = "raise"; openPo = null; render(); scrollTo(0, 0); toast(`Filled in from ${r.no}. Type the prices from the quotation and submit.`);
}

/* the PO made straight from the quote Kamo sends: requisition lines with his unit prices, the supplier and the quote file. Eddie approves it in his PO tab, Pat takes it from there */
async function poFromReq(r, { supplier, prices, quoteFileId }) {
  const s = suppliers.find(x => x.name.toLowerCase() === String(supplier).toLowerCase()), lines = r.lines.map((l, i) => ({ desc: l.desc, qty: Number(l.qty), price: r2(prices[i]) }));
  let file = null; try { const d = await getDoc(doc(db, "finFiles", quoteFileId)); if (d.exists()) file = { name: d.data().name, type: d.data().type, data: d.data().data }; } catch {}
  const seq = await nextNumber(), no = "TKR-PO-" + String(seq).padStart(4, "0"), now = Date.now(), t = sums(lines), by = myName() || "Kamo";
  await setDoc(doc(db, "po", no), { no, seq, date: today(), uid: user.uid, raisedBy: by, raisedEmail: email || "", supplierId: s ? s.id : "", supplier, newSupplier: !s,
    costCentre: r.cc, machine: (r.lines.find(l => l.fleet) || {}).fleet || "", reason: `${r.no}: ${r.lines.map(l => l.desc).join(", ")}`.slice(0, 200),
    lines, vatRate: vatRate(), ...t, status: "Raised", files: file ? { quote: file.name } : {}, createdAt: now, reqNo: r.id,
    history: [{ at: now, by, what: `Made from ${r.no} with the quote from ${supplier}` }] });
  if (file) await saveFile(no, "quote", file, false);
  return { no, total: t.total };
}
/* Eddie approves or rejects the PO in his PO tab */
async function poAct(no, ok, note = "") {
  const by = myName() || "Eddie", now = Date.now();
  await updateDoc(doc(db, "po", no), ok ? { status: "Approved", approvedBy: by, approvedDate: today(), history: arrayUnion({ at: now, by, what: "Approved", note }) }
    : { status: "Rejected", rejectedBy: by, rejectNote: note, history: arrayUnion({ at: now, by, what: "Rejected", note }) });
}

let held = false;
/* Live updates must not wipe what someone is typing: wait until they leave the field. */
function soft() {
  const a = document.activeElement;
  if (a && $("main").contains(a) && /^(INPUT|SELECT|TEXTAREA)$/.test(a.tagName) && a.type !== "file") { held = true; if (user) tabs(); return; }
  render();
}
$("main").addEventListener("focusout", () => setTimeout(() => { if (held) { const a = document.activeElement; if (!(a && $("main").contains(a) && /^(INPUT|SELECT|TEXTAREA)$/.test(a.tagName))) { held = false; render(); } } }, 0));
function render() {
  held = false;
  if (!user) return;
  if (EMBED) { $("tabs").innerHTML = ""; $("main").innerHTML = dctView(); return; }
  tabs();
  const m = $("main");
  if (!inOffice()) { m.innerHTML = Q.isOpen() ? Q.view("myreq") : Q.view("req") + `<div style="margin-top:22px">${Q.view("myreq")}</div>`; return; }
  if (openPo) { m.innerHTML = poView(openPo); return; }
  if (["req", "myreq", "reqok", "quotes", "qcheck", "buy", "eddie", "kamo", "pat"].includes(view)) { m.innerHTML = Q.view(view); return; }
  if (view === "home") m.innerHTML = homeView();
  else if (view === "raise") m.innerHTML = raiseView();
  else if (view === "mine") m.innerHTML = listView(pos.filter(p => p.uid === user.uid), "My purchase orders", false);
  else if (view === "approve") m.innerHTML = listView(pos.filter(p => p.status === "Raised"), "Waiting for approval", false);
  else if (view === "all") m.innerHTML = listView(pos, "All purchase orders", true);
  else if (view === "open") m.innerHTML = openView();
  else if (view === "suppliers") m.innerHTML = suppliersView();
  else if (view === "settings") m.innerHTML = settingsView();
  else m.innerHTML = B.view(view);
}

/* ---------- raise a PO ---------- */
const newDraft = () => ({ name: myName(), supplierId: "", supplierOther: "", costCentre: "", machine: "", reason: "", lines: [{ desc: "", qty: 1, price: "" }], file: null });
function sums(lines, rate = vatRate()) {
  const sub = r2(lines.reduce((s, l) => s + (Number(l.qty) || 0) * (Number(l.price) || 0), 0));
  const vat = r2(sub * rate / 100);
  return { sub, vat, total: r2(sub + vat) };
}
function raiseView() {
  if (!draft) draft = newDraft();
  const d = draft, t = sums(d.lines);
  return `<section class="card">
  <h2>Raise a purchase order</h2>
  <p class="muted">Fill in the order and attach the supplier's quotation. Once you submit it, it goes for approval and you can follow it under My POs.</p>
  <div class="form">
    <label>Your name<input data-f="name" value="${esc(d.name)}" maxlength="60" ${user.isAnonymous ? "" : "disabled"}></label>
    <label>Supplier<select data-f="supplierId"><option value="">Choose the supplier</option>${suppliers.map(s => `<option value="${s.id}" ${s.id === d.supplierId ? "selected" : ""}>${esc(s.name)}</option>`).join("")}<option value="other" ${d.supplierId === "other" ? "selected" : ""}>Other supplier (type the name)</option></select></label>
    ${d.supplierId === "other" ? `<label>Supplier name<input data-f="supplierOther" value="${esc(d.supplierOther)}" maxlength="80"></label>` : ""}
    <label>Cost centre<select data-f="costCentre"><option value="">Choose</option>${(cfg.costCentres || COST_CENTRES).map(c => `<option ${c === d.costCentre ? "selected" : ""}>${esc(c)}</option>`).join("")}</select></label>
    <label>Machine (if for a machine)<input data-f="machine" value="${esc(d.machine)}" maxlength="20" placeholder="e.g. TKRH020"></label>
    <label class="full">Reason for the order<input data-f="reason" value="${esc(d.reason)}" maxlength="200"></label>
  </div>
  <h3>Items</h3>
  <div class="tbl"><table class="lines"><thead><tr><th>Description</th><th>Qty</th><th>Unit price excl. VAT</th><th class="num">Line total</th><th></th></tr></thead><tbody>
  ${d.lines.map((l, i) => `<tr><td><input data-l="${i}" data-k="desc" value="${esc(l.desc)}" maxlength="120"></td>
    <td class="q"><input data-l="${i}" data-k="qty" type="number" min="0" step="any" inputmode="decimal" value="${esc(l.qty)}"></td>
    <td class="p"><input data-l="${i}" data-k="price" type="number" min="0" step="0.01" inputmode="decimal" value="${esc(l.price)}"></td>
    <td class="num" id="lt${i}">${money((Number(l.qty) || 0) * (Number(l.price) || 0))}</td>
    <td><button type="button" class="ghost sm" data-del="${i}" aria-label="Remove line" ${d.lines.length < 2 ? "disabled" : ""}>✕</button></td></tr>`).join("")}
  </tbody></table></div>
  <div class="row" style="margin-top:8px"><button type="button" id="addLine">Add item</button></div>
  <div class="totals" id="totals">${totalsHtml(t)}</div>
  <h3>Quotation</h3>
  <div class="row"><input type="file" id="quote" accept="image/*,application/pdf" style="flex:1 1 260px"><span class="muted" id="qName">${d.file ? esc(d.file.name) : "Photo or PDF of the supplier's quote"}</span></div>
  <div class="act row" style="justify-content:flex-end"><button type="button" class="ghost" id="clearPo">Clear</button><button type="button" class="primary" id="submitPo">Submit for approval</button></div>
</section>`;
}
const totalsHtml = t => `<span>Total excl. VAT</span><b>${money(t.sub)}</b><span>VAT ${vatRate()}%</span><b>${money(t.vat)}</b><span>Total incl. VAT</span><b class="big">${money(t.total)}</b>`;

$("main").addEventListener("input", e => {
  const el = e.target;
  if (view !== "raise" || openPo || !draft) return;
  if (el.dataset.f) { draft[el.dataset.f] = el.value; if (el.dataset.f === "supplierId") render(); if (el.dataset.f === "name") lsSet("finName", el.value); return; }
  if (el.dataset.l != null) {
    const i = +el.dataset.l; draft.lines[i][el.dataset.k] = el.value;
    const l = draft.lines[i]; const lt = $("lt" + i); if (lt) lt.textContent = money((Number(l.qty) || 0) * (Number(l.price) || 0));
    $("totals").innerHTML = totalsHtml(sums(draft.lines));
  }
});
$("main").addEventListener("input", e => { if (view !== "raise" && !Q.input(e.target)) B.input(e.target); });
$("main").addEventListener("change", async e => {
  if (await B.change(e.target)) return;
  if (await Q.change(e.target)) return;
  if (e.target.dataset.dctup !== undefined) { await dctUpload(e.target); return; }
  if (e.target.id === "quote" && draft) {
    const f = e.target.files[0]; if (!f) return;
    try { draft.file = await readFile(f); $("qName").textContent = f.name; } catch (x) { e.target.value = ""; toast(x.message); }
  }
  if (e.target.dataset.upload) {
    const f = e.target.files[0]; if (!f) return;
    try { const file = await readFile(f); await saveFile(openPo.id, e.target.dataset.upload, file); toast("Uploaded"); } catch (x) { e.target.value = ""; x?.code ? fail(x) : toast(x.message); }
  }
});

/* Photos are made smaller; a PDF must be under 700 KB. */
async function readFile(f) {
  const asUrl = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(b); });
  if (f.type.startsWith("image/")) {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error("That photo can't be opened.")); i.src = URL.createObjectURL(f); });
    let w = img.naturalWidth, h = img.naturalHeight, s = Math.min(1, 1600 / Math.max(w, h));
    for (let q = 0.75; q >= 0.35; q -= 0.1) {
      const c = document.createElement("canvas"); c.width = Math.round(w * s); c.height = Math.round(h * s);
      c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
      const data = c.toDataURL("image/jpeg", q);
      if (data.length * 0.75 < MAX_FILE) return { name: f.name.replace(/\.[^.]+$/, "") + ".jpg", type: "image/jpeg", data };
      s *= 0.8;
    }
    throw new Error("That photo is too big. Take it again closer up.");
  }
  if (f.type === "application/pdf") { if (f.size > MAX_FILE) throw new Error("That PDF is over 700 KB. Send a photo of the quote instead."); return { name: f.name, type: f.type, data: await asUrl(f) }; }
  throw new Error("Attach a photo or a PDF.");
}
async function saveFile(poId, kind, file, onPo = true) {
  await setDoc(doc(db, "poFiles", `${poId}-${kind}`), { poId, kind, uid: user.uid, name: file.name, type: file.type, data: file.data, at: Date.now() });
  if (onPo) await updateDoc(doc(db, "po", poId), { ["files." + kind]: file.name });
}

$("main").addEventListener("click", async e => {
  const rq = e.target.closest("[data-rq]"); if (rq) { Q.click(rq); return; }
  const bk = e.target.closest("[data-b]"); if (bk) { if (!e.target.closest("select,input,a") || bk.tagName === "BUTTON") B.click(bk); return; }
  const tile = e.target.closest(".tile[data-v], .wl[data-v], button[data-v]"); if (tile) { go(tile.dataset.v); return; }
  const dc = e.target.closest("[data-dct], [data-dctm], [data-dctpdf], [data-dctopen], [data-dctdl], [data-dctdel], [data-dctset], [data-dctsv], [data-dctsd]") || (e.target.dataset?.dctclose ? e.target : e.target.closest("button[data-dctclose]")); if (dc) { dctClick(dc); return; }
  if (e.target.closest("[data-work]")) { workOpen = !workOpen; render(); return; }
  const b = e.target.closest("button,[data-open]"); if (!b) return;
  if (b.id === "addLine") { draft.lines.push({ desc: "", qty: 1, price: "" }); render(); return; }
  if (b.dataset.del != null) { draft.lines.splice(+b.dataset.del, 1); render(); return; }
  if (b.id === "clearPo") { draft = newDraft(); render(); return; }
  if (b.id === "submitPo") return submitPo(b);
  if (b.dataset.open) { openPo = pos.find(p => p.id === b.dataset.open) || null; render(); scrollTo(0, 0); return; }
  if (b.id === "backList") { openPo = null; render(); return; }
  if (b.dataset.file) return openFile(b.dataset.file);
  if (b.dataset.act) return act(b.dataset.act, b);
  if (b.id === "pdfPo") return poPdf(openPo);
  if (b.id === "xlsx") return exportXlsx();
  if (b.id === "addSup") return addSupplier();
  if (b.dataset.delsup) { if (confirm("Remove this supplier from the list? Old POs keep the name.")) deleteDoc(doc(db, "poSuppliers", b.dataset.delsup)).catch(fail); return; }
  if (b.id === "addUser") return addUser();
  if (b.dataset.rmuser) { const [lvl, em] = b.dataset.rmuser.split("|"); setDoc(doc(db, "config", "finance"), { [lvl]: arrayRemove(em) }, { merge: true }).catch(fail); return; }
  if (b.id === "saveSet") return saveSettings();
  if (b.id === "saveTax") return saveTax();
  if (b.id === "tglExplore") { setDoc(doc(db, "config", "finance"), { explore: !X() }, { merge: true }).then(() => toast(X() ? "Open for exploring" : "Closed – sign-in and levels apply now")).catch(fail); return; }
  if (b.id === "addAcc") return addAcc();
  if (b.dataset.rmacc) { const accs = (cfg.accounts && cfg.accounts.length ? cfg.accounts : B.ACCOUNTS).filter(a => a.code !== b.dataset.rmacc); setDoc(doc(db, "config", "finance"), { accounts: accs }, { merge: true }).catch(fail); return; }
});

async function submitPo(btn) {
  const d = draft, lines = d.lines.filter(l => l.desc.trim() && Number(l.qty) > 0);
  const sup = d.supplierId === "other" ? d.supplierOther.trim() : (suppliers.find(s => s.id === d.supplierId)?.name || "");
  const miss = [!d.name.trim() && "your name", !sup && "the supplier", !d.costCentre && "the cost centre", !d.reason.trim() && "the reason", !lines.length && "at least one item with a quantity"].filter(Boolean);
  if (miss.length) { toast("Fill in " + miss.join(", ") + "."); return; }
  if (lines.some(l => !(Number(l.price) > 0))) { toast("Every item needs a unit price."); return; }
  if (!d.file) { toast("Attach the supplier's quotation."); return; }
  if (!navigator.onLine) { toast("No signal. Submit the PO when you have signal."); return; }
  btn.disabled = true; btn.textContent = "Submitting…";
  try {
    const seq = await nextNumber();
    const no = "TKR-PO-" + String(seq).padStart(4, "0");
    const t = sums(lines), now = Date.now(), id = no;
    await setDoc(doc(db, "po", id), {
      no, seq, date: today(), uid: user.uid, raisedBy: d.name.trim(), raisedEmail: email || "",
      supplierId: d.supplierId === "other" ? "" : d.supplierId, supplier: sup, newSupplier: d.supplierId === "other",
      costCentre: d.costCentre, machine: d.machine.trim().toUpperCase(), reason: d.reason.trim(),
      lines: lines.map(l => ({ desc: l.desc.trim(), qty: Number(l.qty), price: r2(l.price) })), vatRate: vatRate(), ...t,
      status: "Raised", files: { quote: d.file.name }, createdAt: now, history: [{ at: now, by: d.name.trim(), what: "Raised" + (d.reqId ? " from " + d.reqId : "") }], ...(d.reqId ? { reqNo: d.reqId } : {}),
    });
    if (d.reqId) await Q.poRaised(d.reqId, no).catch(() => {});
    await saveFile(id, "quote", d.file, false);
    lsSet("finName", d.name.trim()); draft = newDraft();
    toast(`${no} submitted for approval.`); view = "mine"; render();
  } catch (x) { fail(x); btn.disabled = false; btn.textContent = "Submit for approval"; }
}
/* PO numbers: each number can be taken only once (the rules refuse a number that exists), so two people never get the same one. */
async function nextNumber() {
  let n = 0; try { const s = await getDoc(doc(db, "poSeq", "top")); n = (s.exists() && s.data().n) || 0; } catch {}
  for (let i = 1; i <= 50; i++) {
    try { await setDoc(doc(db, "poSeq", String(n + i)), { at: Date.now(), uid: user.uid }); setDoc(doc(db, "poSeq", "top"), { n: n + i }).catch(() => {}); return n + i; }
    catch (x) { if (x?.code !== "permission-denied") throw x; }
  }
  throw new Error("No PO number could be given. Try again.");
}

/* ---------- lists ---------- */
let filt = { q: "", status: "", cc: "", sup: "", from: "", to: "" };
const passes = p => (!filt.status || p.status === filt.status) && (!filt.cc || p.costCentre === filt.cc) && (!filt.sup || p.supplier === filt.sup)
  && (!filt.from || (p.date || "") >= filt.from) && (!filt.to || (p.date || "") <= filt.to)
  && (!filt.q || [p.no, p.supplier, p.raisedBy, p.machine, p.reason, p.invoiceNo].join(" ").toLowerCase().includes(filt.q.toLowerCase()));
function listView(list, title, filters) {
  if (filters) list = list.filter(passes);
  const tot = list.reduce((s, p) => s + (p.total || 0), 0);
  return `<section>
  ${title ? `<div class="row" style="justify-content:space-between;margin-bottom:10px"><h2 style="margin:0">${esc(title)}</h2>${filters ? `<button id="xlsx">Export to Excel</button>` : ""}</div>` : ""}
  ${filters ? `<div class="bar"><input type="search" id="fq" placeholder="Search PO, supplier, person, machine" value="${esc(filt.q)}">
    <select id="fs"><option value="">All statuses</option>${[...FLOW, "Rejected"].map(s => `<option ${s === filt.status ? "selected" : ""}>${s}</option>`).join("")}</select>
    <select id="fc"><option value="">All cost centres</option>${(cfg.costCentres || COST_CENTRES).map(c => `<option ${c === filt.cc ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>
    <select id="fu"><option value="">All suppliers</option>${[...new Set(pos.map(p => p.supplier).filter(Boolean))].sort().map(n => `<option ${n === filt.sup ? "selected" : ""}>${esc(n)}</option>`).join("")}</select>
    <label class="dt">From <input type="date" id="ff" value="${esc(filt.from)}"></label><label class="dt">To <input type="date" id="ft" value="${esc(filt.to)}"></label></div>
    <p class="muted">${list.length} POs · ${money(tot)} incl. VAT</p>` : ""}
  ${list.length ? `<div class="polist">${list.map(p => `<button type="button" class="po s-${p.status}" data-open="${p.id}">
    <span><b>${esc(p.no)}</b> <span class="st s-${p.status}">${esc(p.status)}</span></span><span class="amt">${money(p.total)}</span>
    <span class="meta">${esc(p.supplier)} · ${esc(p.costCentre)}${p.machine ? " · " + esc(p.machine) : ""} · ${esc(p.raisedBy)}</span><span class="meta">${fmtD(p.date)}</span>
  </button>`).join("")}</div>` : `<div class="empty card"><b>No purchase orders</b>${view === "mine" ? "POs you raise on this phone or computer show here." : ""}</div>`}
</section>`;
}
$("main").addEventListener("input", e => {
  if (!["fq", "fs", "fc", "fu", "ff", "ft"].includes(e.target.id)) return;
  filt = { q: $("fq").value, status: $("fs").value, cc: $("fc").value, sup: $("fu").value, from: $("ff").value, to: $("ft").value };
  const pos0 = e.target.selectionStart; render(); const el = $(e.target.id); el.focus(); if (e.target.id === "fq") el.setSelectionRange(pos0, pos0);
});

/* ---------- open POs: approved or sent but not yet received in full, and received but not yet invoiced ---------- */
const openLists = () => [["Approved, not yet received in full", pos.filter(p => p.status === "Approved" || p.status === "Sent")],
  ["Received, not yet invoiced", pos.filter(p => p.status === "Received")]];
function openView() {
  const L = openLists();
  return `<div class="row" style="justify-content:space-between;margin-bottom:10px"><h2 style="margin:0">Open purchase orders</h2><button id="xlsx">Export to Excel</button></div>`
    + L.map(([t, l]) => `<section style="margin-bottom:18px"><h3>${esc(t)} <span class="muted">· ${l.length} · ${money(l.reduce((s, p) => s + (p.total || 0), 0))}</span></h3>${listView(l, "", false)}</section>`).join("");
}

/* ---------- one PO ---------- */
function poView(p) {
  const at = FLOW.indexOf(p.status);
  const steps = p.status === "Rejected" ? `<span class="done">Raised</span><span class="now" style="color:var(--bad);border-color:var(--bad)">Rejected</span>`
    : FLOW.map((s, i) => `<span class="${i < at ? "done" : i === at ? "now" : ""}">${s}</span>`).join("");
  const kv = [["Date", fmtD(p.date)], ["Raised by", p.raisedBy], ["Supplier", p.supplier + (p.newSupplier ? " (new supplier)" : "")], ["Cost centre", p.costCentre],
    ["Machine", p.machine], ["Reason", p.reason], ["Approved by", p.approvedBy ? `${p.approvedBy}, ${fmtD(p.approvedDate)}` : ""],
    ["Sent to supplier", fmtD(p.sentDate)], ["Received", p.receivedDate ? `${fmtD(p.receivedDate)}${p.receivedPart ? " (part)" : ""}` : ""],
    ["Supplier invoice", p.invoiceNo ? `${p.invoiceNo}, ${fmtD(p.invoiceDate)}, ${money(p.invoiceTotal)}` : ""],
    ["Paid", p.paidDate ? `${fmtD(p.paidDate)}, ${money(p.paidAmount)}, ref ${p.payRef}` : ""]].filter(x => x[1]);
  const files = Object.entries(p.files || {}).map(([k, n]) => `<button type="button" class="sm" data-file="${p.id}-${k}">${{ quote: "Quotation", invoice: "Supplier invoice", pop: "Proof of payment" }[k] || k}: ${esc(n)}</button>`).join(" ");
  const warns = invoiceWarnings(p);
  return `<section class="card">
  <div class="row" style="justify-content:space-between"><button type="button" class="ghost sm" id="backList">‹ Back to the list</button><button type="button" id="pdfPo" ${p.status === "Rejected" ? "disabled" : ""}>PO as PDF</button></div>
  <h2 style="margin-top:10px">${esc(p.no)} <span class="st s-${p.status}">${esc(p.status)}</span></h2>
  <div class="steps">${steps}</div>
  ${p.status === "Rejected" ? `<div class="warn">Rejected by ${esc(p.rejectedBy)}: ${esc(p.rejectNote || "")}</div>` : ""}
  ${warns.map(w => `<div class="warn">${esc(w)}</div>`).join("")}
  <div class="kv">${kv.map(([l, v]) => `<div><span>${l}</span><b>${esc(v)}</b></div>`).join("")}</div>
  <div class="tbl"><table><thead><tr><th>Description</th><th class="num">Qty</th><th class="num">Unit price</th><th class="num">Total</th></tr></thead><tbody>
  ${p.lines.map(l => `<tr><td>${esc(l.desc)}</td><td class="num">${l.qty}</td><td class="num">${money(l.price)}</td><td class="num">${money(l.qty * l.price)}</td></tr>`).join("")}
  </tbody></table></div>
  <div class="totals"><span>Total excl. VAT</span><b>${money(p.sub)}</b><span>VAT ${p.vatRate}%</span><b>${money(p.vat)}</b><span>Total incl. VAT</span><b class="big">${money(p.total)}</b></div>
  ${files ? `<h3>Documents</h3><div class="row">${files}</div>` : ""}
  ${actions(p)}
  <h3>History</h3><ul class="hist">${(p.history || []).map(h => `<li>${new Date(h.at).toLocaleString("en-ZA", { dateStyle: "short", timeStyle: "short" })} · ${esc(h.what)} · ${esc(h.by)}${h.note ? " · " + esc(h.note) : ""}</li>`).join("")}</ul>
</section>`;
}
function invoiceWarnings(p) {
  if (p.invoiceTotal == null) return [];
  const w = [], vatShould = r2((p.invoiceTotal - (p.invoiceVat || 0)) * p.vatRate / 100);
  if (Math.abs(p.invoiceTotal - p.total) > 0.99) w.push(`Invoice total ${money(p.invoiceTotal)} is not the same as the PO total ${money(p.total)} (difference ${money(p.invoiceTotal - p.total)}).`);
  if (Math.abs((p.invoiceVat || 0) - vatShould) > 0.99) w.push(`VAT on the invoice is ${money(p.invoiceVat)}; at ${p.vatRate}% it should be ${money(vatShould)}.`);
  if (p.paidAmount != null && Math.abs(p.paidAmount - p.invoiceTotal) > 0.99) w.push(`Amount paid ${money(p.paidAmount)} is not the same as the invoice ${money(p.invoiceTotal)}.`);
  return w;
}
function actions(p) {
  const s = p.status, f = (id, l, type = "text", v = "") => `<label>${l}<input id="${id}" type="${type}" value="${esc(v)}" ${type === "number" ? 'step="0.01" inputmode="decimal"' : ""}></label>`;
  const up = (k, l) => `<label>${l}<input type="file" accept="image/*,application/pdf" data-upload="${k}"></label>`;
  if (s === "Raised" && isAppr() && p.raisedEmail === email && email && !isAdmin()) return `<div class="act muted">Another approver must approve a PO you raised.</div>`;
  if (s === "Raised" && isAppr()) return `<div class="act"><h3 style="margin-top:0">Approve</h3>${cfg.secondAbove != null && p.total > cfg.secondAbove ? `<p class="muted">Over ${money(cfg.secondAbove)}: two approvers must approve.${(p.approvals || []).length ? ` Approved by ${esc(p.approvals[0].by)} so far.` : ""}</p>` : ""}<div class="form">${f("aNote", "Comment (needed when rejecting)")}</div>
    <div class="row" style="justify-content:flex-end"><button class="danger" data-act="reject">Reject</button><button class="primary" data-act="approve">Approve</button></div></div>`;
  if (!isFin()) return "";
  if (s === "Approved") return `<div class="act"><h3 style="margin-top:0">Send to supplier</h3><div class="form">${f("sDate", "Date sent", "date", today())}</div>
    <div class="row" style="justify-content:flex-end"><button class="primary" data-act="sent">Mark as sent</button></div></div>`;
  if (s === "Sent") return `<div class="act"><h3 style="margin-top:0">Goods or service received</h3><div class="form">${f("rDate", "Date received", "date", today())}${f("rNote", "Note (what was short, if any)")}</div>
    <div class="row" style="justify-content:flex-end"><button data-act="part">Received in part</button><button class="primary" data-act="received">Received in full</button></div></div>`;
  if (s === "Received") return `<div class="act"><h3 style="margin-top:0">Supplier invoice</h3><div class="form">${f("iNo", "Invoice number")}${f("iDate", "Invoice date", "date", today())}${f("iTotal", "Invoice total incl. VAT", "number", p.total)}${f("iVat", "VAT on the invoice", "number", p.vat)}${up("invoice", "Invoice (photo or PDF)")}</div>
    <div class="row" style="justify-content:flex-end"><button class="primary" data-act="invoiced">Save invoice</button></div></div>`;
  if (s === "Invoiced") return `<div class="act"><h3 style="margin-top:0">Payment</h3><div class="form">${f("pDate", "Date paid", "date", today())}${f("pAmt", "Amount paid", "number", p.invoiceTotal)}${f("pRef", "Payment reference")}${up("pop", "Proof of payment")}</div>
    <div class="row" style="justify-content:flex-end"><button class="primary" data-act="paid">Save payment</button></div></div>`;
  if (s === "Paid") return `<div class="act row" style="justify-content:flex-end"><button class="primary" data-act="close">Close PO</button></div>`;
  return "";
}
async function act(a, btn) {
  const p = openPo, by = myName(), v = id => ($(id)?.value || "").trim(), now = Date.now();
  let upd = {}, what = "", note = "";
  if (a === "approve") { const ap = p.approvals || [], need2 = cfg.secondAbove != null && p.total > cfg.secondAbove;
    if (email && ap.some(x => x.email === email)) { toast("You approved it already. A second approver must approve it too."); return; }
    const rec = [...ap, { by, email, date: today() }];
    if (need2 && !ap.length) { upd = { approvals: rec }; what = "First approval (a second approver is needed)"; }
    else { upd = { status: "Approved", approvedBy: rec.map(x => x.by).join(" and "), approvedDate: today(), approvals: rec }; what = "Approved"; }
    note = v("aNote"); }
  else if (a === "reject") { if (!v("aNote")) { toast("Write why it is rejected."); return; } upd = { status: "Rejected", rejectedBy: by, rejectNote: v("aNote") }; what = "Rejected"; note = v("aNote"); }
  else if (a === "sent") { upd = { status: "Sent", sentDate: v("sDate") }; what = "Sent to supplier"; }
  else if (a === "part") { upd = { receivedDate: v("rDate"), receivedPart: true }; what = "Received in part"; note = v("rNote"); }
  else if (a === "received") { upd = { status: "Received", receivedDate: v("rDate"), receivedPart: false }; what = "Received in full"; note = v("rNote"); }
  else if (a === "invoiced") {
    if (!v("iNo") || !(Number(v("iTotal")) > 0)) { toast("Fill in the invoice number and total."); return; }
    upd = { status: "Invoiced", invoiceNo: v("iNo"), invoiceDate: v("iDate"), invoiceTotal: r2(v("iTotal")), invoiceVat: r2(v("iVat")) }; what = "Invoice " + v("iNo");
  } else if (a === "paid") {
    if (!v("pRef") || !(Number(v("pAmt")) > 0)) { toast("Fill in the amount and the payment reference."); return; }
    if (!(p.files || {}).pop) { toast("Upload the proof of payment first."); return; }
    upd = { status: "Paid", paidDate: v("pDate"), paidAmount: r2(v("pAmt")), payRef: v("pRef") }; what = "Paid, ref " + v("pRef");
  } else if (a === "close") { upd = { status: "Closed" }; what = "Closed"; }
  btn.disabled = true;
  try { await updateDoc(doc(db, "po", p.id), { ...upd, history: arrayUnion({ at: now, by, what, note }) }); toast(what);
    if (a === "invoiced" || a === "paid") { const q = { ...p, ...upd }; if (a === "invoiced") await setDoc(doc(db, "fin", "inv-" + p.id), { ...B.poInvoice(q), at: now, by }, { merge: true }); else await setDoc(doc(db, "fin", "pay-" + p.id), { ...B.poPayment(q), at: now, by }, { merge: true }); } }
  catch (x) { fail(x); btn.disabled = false; }
}
async function openFile(id, col = "poFiles") {
  try {
    const s = await getDoc(doc(db, col, id)); if (!s.exists()) { toast("File not found."); return; }
    const f = s.data(), bin = atob(f.data.split(",")[1]), u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    window.open(URL.createObjectURL(new Blob([u8], { type: f.type })), "_blank");
  } catch (x) { fail(x); }
}

/* ---------- PO as PDF (TKR template) ---------- */
async function poPdf(p) {
  try { await loadLib("../lib/jspdf.umd.min.js"); await loadLib("../lib/jspdf.plugin.autotable.min.js"); } catch { toast("Open the app once with signal, then try again."); return; }
  const { jsPDF } = window.jspdf, P = new jsPDF({ unit: "mm", format: "a4" }), W = 210, M = 14;
  const GOLD = [212, 161, 42], BLACK = [17, 17, 17], MUTED = [107, 101, 88];
  let logo = null; try { const bl = await (await fetch("../icons/icon-192.png")).blob(); logo = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(bl); }); } catch {}
  P.setFillColor(...BLACK); P.rect(0, 0, W, 30, "F"); P.setFillColor(...GOLD); P.rect(0, 30, W, 1.6, "F");
  if (logo) P.addImage(logo, "PNG", M, 5, 20, 20);
  P.setTextColor(255, 255, 255); P.setFont("helvetica", "bold"); P.setFontSize(17); P.text("TKR OPERATIONS", M + 25, 14);
  P.setTextColor(...GOLD); P.setFontSize(10); P.text("PURCHASE ORDER", M + 25, 21);
  P.setFontSize(13); P.text(p.no, W - M, 17, { align: "right" });
  let y = 40;
  const info = [["DATE", fmtD(p.date)], ["SUPPLIER", p.supplier], ["COST CENTRE", p.costCentre], ["MACHINE", p.machine || "-"],
    ["RAISED BY", p.raisedBy], ["APPROVED BY", p.approvedBy ? `${p.approvedBy} (${fmtD(p.approvedDate)})` : "-"], ["REASON", p.reason]];
  P.setDrawColor(217, 211, 197); P.setFillColor(247, 244, 236); P.roundedRect(M, y, W - 2 * M, 34, 2, 2, "FD");
  info.forEach(([l, v], i) => { const col = i % 4, row = Math.floor(i / 4), x = M + 5 + col * ((W - 2 * M) / 4), yy = y + 7 + row * 16;
    P.setTextColor(...MUTED); P.setFont("helvetica", "bold"); P.setFontSize(7); P.text(l, x, yy);
    P.setTextColor(...BLACK); P.setFont("helvetica", "normal"); P.setFontSize(9.5); P.text(P.splitTextToSize(String(v), (W - 2 * M) / 4 - 7).slice(0, 2), x, yy + 5); });
  y += 42;
  P.autoTable({ startY: y, margin: { left: M, right: M }, theme: "grid", head: [["Description", "Qty", "Unit price excl. VAT", "Total excl. VAT"]],
    body: p.lines.map(l => [l.desc, String(l.qty), money(l.price), money(l.qty * l.price)]),
    headStyles: { fillColor: BLACK, textColor: GOLD, fontStyle: "bold", fontSize: 9 }, styles: { fontSize: 9.5, cellPadding: 2.2 },
    columnStyles: { 1: { halign: "right", cellWidth: 18 }, 2: { halign: "right", cellWidth: 40 }, 3: { halign: "right", cellWidth: 40 } } });
  y = P.lastAutoTable.finalY + 6;
  [["Total excl. VAT", money(p.sub)], [`VAT ${p.vatRate}%`, money(p.vat)], ["Total incl. VAT", money(p.total)]].forEach(([l, v], i) => {
    P.setFont("helvetica", i === 2 ? "bold" : "normal"); P.setFontSize(i === 2 ? 11 : 10); P.setTextColor(...BLACK);
    P.text(l, W - M - 45, y, { align: "right" }); P.text(v, W - M, y, { align: "right" }); y += 6; });
  y = Math.max(y + 18, 240);
  P.setDrawColor(...MUTED); P.setLineWidth(0.3); P.setFontSize(9); P.setTextColor(...MUTED); P.setFont("helvetica", "normal");
  [["Raised by", p.raisedBy], ["Approved by", p.approvedBy || ""]].forEach(([l, n], i) => { const x = M + i * 95;
    P.line(x, y, x + 80, y); P.text(`${l}: ${n}`, x, y + 5); P.text("Signature and date", x, y + 10); });
  P.setFontSize(7.5); P.text(`Quote ${p.no} on the supplier's invoice.`, M, 287);
  P.save(`${p.no}.pdf`);
}

/* ---------- Excel ---------- */
function exportXlsx() {
  const list = view === "open" ? openLists().flatMap(([, l]) => l) : pos.filter(passes);
  const rows = list.map(p => ({ "PO number": p.no, Date: fmtD(p.date), "Raised by": p.raisedBy, Supplier: p.supplier, "Cost centre": p.costCentre, Machine: p.machine, Reason: p.reason,
    "Total excl. VAT": p.sub, VAT: p.vat, "Total incl. VAT": p.total, Status: p.status, "Approved by": p.approvedBy || "", "Date sent": fmtD(p.sentDate), "Date received": fmtD(p.receivedDate),
    "Invoice number": p.invoiceNo || "", "Invoice total": p.invoiceTotal ?? "", "Invoice VAT": p.invoiceVat ?? "", "Date paid": fmtD(p.paidDate), "Amount paid": p.paidAmount ?? "", "Payment reference": p.payRef || "" }));
  const ws = XLSX.utils.json_to_sheet(rows); ws["!cols"] = Object.keys(rows[0] || { a: 1 }).map(k => ({ wch: Math.max(12, k.length + 2) }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "Purchase orders");
  XLSX.writeFile(wb, `TKR Purchase Orders ${today()}.xlsx`);
}

/* ---------- suppliers ---------- */
function suppliersView() {
  const newOnes = [...new Set(pos.filter(p => p.newSupplier && !suppliers.some(s => s.name.toLowerCase() === p.supplier.toLowerCase())).map(p => p.supplier))];
  return `<section class="card"><h2>Suppliers</h2>
  ${newOnes.length ? `<div class="info">Typed on POs but not on the list yet: ${newOnes.map(esc).join(", ")}</div>` : ""}
  <div class="form"><label>Supplier name<input id="supName" maxlength="80"></label><label>Contact person<input id="supContact" maxlength="60"></label>
    <label>Phone<input id="supPhone" maxlength="30" inputmode="tel"></label><label>Email<input id="supEmail" maxlength="80" inputmode="email"></label><label>VAT number<input id="supVat" maxlength="20"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="addSup">Add supplier</button></div></section>
  <div class="tbl"><table><thead><tr><th>Supplier</th><th>Contact</th><th>Phone</th><th>Email</th><th>VAT number</th><th class="num">POs</th><th class="num">Spend incl. VAT</th><th></th></tr></thead><tbody>
  ${suppliers.map(s => { const ps = pos.filter(p => p.status !== "Rejected" && (p.supplierId === s.id || p.supplier.toLowerCase() === s.name.toLowerCase()));
    return `<tr><td><b>${esc(s.name)}</b></td><td>${esc(s.contact)}</td><td>${esc(s.phone)}</td><td>${esc(s.email)}</td><td>${esc(s.vatNo)}</td><td class="num">${ps.length}</td><td class="num">${money(ps.reduce((a, p) => a + p.total, 0))}</td><td><button class="ghost sm" data-delsup="${s.id}" aria-label="Remove">✕</button></td></tr>`; }).join("")}
  </tbody></table></div>`;
}
async function addSupplier() {
  const name = $("supName").value.trim(); if (!name) { toast("Type the supplier's name."); return; }
  if (suppliers.some(s => s.name.toLowerCase() === name.toLowerCase())) { toast("That supplier is on the list already."); return; }
  const id = name.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "") || String(Date.now());
  try { await setDoc(doc(db, "poSuppliers", id), { name, contact: $("supContact").value.trim(), phone: $("supPhone").value.trim(), email: $("supEmail").value.trim(), vatNo: $("supVat").value.trim(), at: Date.now() }); toast(name + " added"); }
  catch (x) { fail(x); }
}

/* ---------- settings (admins) ---------- */
const LEVELS = [["finance", "Finance", "Invoices, payments, bank and supplier statements, VAT, suppliers"], ["reqManagers", "Managers", "Approve or decline the material requests of the people who report to them"], ["buyers", "Quotations", "Get quotations for approved requests and raise the POs"], ["approvers", "PO approvers", "Approve or reject POs"],
  ["supervisors", "Supervisors", "Upload supplier invoices and proof of payment for their own area"], ["management", "Management", "See all reports and export them"],
  ["clockings", "Clockings", "Capture clockings only"], ["payroll", "Payroll", "Run payroll and issue payslips only"]];
function settingsView() {
  const ppl = ([lvl, l, d]) => `<div class="lvl"><h3>${l} <small class="muted">· ${d}</small></h3>${(cfg[lvl] || []).length ? `<div class="files">${cfg[lvl].map(em => `<div class="file"><span>${esc(showName(em))}${lvl === "supervisors" ? ` · ${esc((cfg.supArea || {})[em] || "no area")}` : ""}</span><button class="ghost sm" data-rmuser="${lvl}|${esc(em)}">Remove</button></div>`).join("")}</div>` : `<p class="muted">Nobody yet.</p>`}</div>`;
  const tax = { brackets: [], rebate: "", uif: 1, uifCeiling: 17712, sdl: 1, ot: 1.5, ...(cfg.tax || {}) };
  const accs = cfg.accounts && cfg.accounts.length ? cfg.accounts : B.ACCOUNTS;
  return `<section class="card"><h2>Open for exploring</h2><p class="muted">While it is open, everyone with the link can see and use every part of Finance without signing in. Close it when Finance starts for real; then each person only sees their own jobs.</p>
  <div class="row" style="justify-content:space-between"><b>${X() ? "Open to everyone now" : "Closed – sign-in and levels apply"}</b>${isAdmin() ? `<button class="${X() ? "danger" : ""}" id="tglExplore">${X() ? "Close it" : "Open it again"}</button>` : `<span class="muted">Only Muneer or Amogelang can close it</span>`}</div></section>
  <section class="card"><h2>Levels of duty</h2>
  <p class="muted">Anyone can raise a PO and see their own POs. Admins (Muneer and Amogelang) can do everything. Every action is logged with who did it and when.</p>
  ${LEVELS.map(ppl).join("")}
  <h3>Add a person</h3><div class="form"><label>Username or email<input id="uName" autocapitalize="none" autocomplete="off"></label><label>Password (6+ characters, only for someone new)<input id="uPass" autocomplete="off"></label>
  <label>Level<select id="uLvl">${LEVELS.map(([k, l]) => `<option value="${k}">${l}</option>`).join("")}</select></label><label>Area (supervisors only)<select id="uArea"><option value="">-</option>${(cfg.costCentres || COST_CENTRES).map(c => `<option>${esc(c)}</option>`).join("")}</select></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="addUser">Add</button></div><p class="muted" id="uMsg"></p></section>
  <section class="card"><h2>VAT and PO approval</h2><div class="form"><label>VAT rate %<input id="setVat" type="number" step="0.01" value="${vatRate()}"></label>
  <label>A second approver is needed above (R incl. VAT, empty = never)<input id="setTwo" type="number" step="0.01" value="${cfg.secondAbove ?? ""}"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="saveSet">Save</button></div></section>
  <section class="card"><h2>Tax tables for payroll</h2><p class="muted">Type the PAYE table for the current tax year from SARS, one line per bracket: <b>from amount, tax on that amount, rate %</b>. For example a line "237101, 42678, 26" means R42 678 plus 26% of the income above R237 101.</p>
  <div class="form"><label class="full">PAYE brackets (yearly)<textarea id="tBr" rows="7" placeholder="0, 0, 18">${esc((tax.brackets || []).map(b => `${b.from}, ${b.base}, ${b.rate}`).join("\n"))}</textarea></label>
  <label>Primary rebate per year (R)<input id="tReb" type="number" step="0.01" value="${tax.rebate}"></label><label>UIF % (employee, the company pays the same)<input id="tUif" type="number" step="0.01" value="${tax.uif}"></label>
  <label>UIF earnings ceiling per month (R)<input id="tCeil" type="number" step="0.01" value="${tax.uifCeiling}"></label><label>SDL %<input id="tSdl" type="number" step="0.01" value="${tax.sdl}"></label><label>Overtime rate (× normal rate)<input id="tOt" type="number" step="0.01" value="${tax.ot}"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="saveTax">Save tax tables</button></div></section>
  <section class="card"><h2>Chart of accounts</h2><p class="muted">The accounts used by the general ledger and trial balance. Add or remove accounts here. Accounts 1000–2300 and 4000 are used by the system.</p>
  <div class="tbl"><table><thead><tr><th>Code</th><th>Account</th><th>Type</th><th></th></tr></thead><tbody>${accs.map(a => `<tr><td>${esc(a.code)}</td><td>${esc(a.name)}</td><td>${esc(a.type)}</td><td>${/^(1000|1100|1200|2000|2100|2200|2210|2220|2300|4000|5000|6000|6010|6020)$/.test(a.code) ? "" : `<button class="ghost sm" data-rmacc="${esc(a.code)}">Remove</button>`}</td></tr>`).join("")}</tbody></table></div>
  <div class="form" style="margin-top:10px"><label>Code<input id="acCode" maxlength="8"></label><label>Account name<input id="acName" maxlength="60"></label><label>Type<select id="acType">${["Asset", "Liability", "Equity", "Income", "Expense"].map(t => `<option>${t}</option>`).join("")}</select></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="addAcc">Add account</button></div></section>
  ${B.view("backup")}`;
}
async function addUser() {
  const em = toLogin($("uName").value).toLowerCase(), pw = $("uPass").value, lvl = $("uLvl").value;
  if (!$("uName").value.trim()) { $("uMsg").textContent = "Type the username or email."; return; }
  if (pw && pw.length < 6) { $("uMsg").textContent = "The password must be at least 6 characters."; return; }
  $("uMsg").textContent = "Adding…"; let note = "";
  if (pw) {
    const tmp = initializeApp(firebaseConfig, "add-" + Date.now());   // makes their sign-in without signing the admin out
    try { await createUserWithEmailAndPassword(getAuth(tmp), em, pw); note = " Their sign-in is made."; }
    catch (err) { if (err?.code === "auth/email-already-in-use") note = " They already had a sign-in, so their password stays."; else { $("uMsg").textContent = "The sign-in couldn't be made."; deleteApp(tmp).catch(() => {}); return; } }
    deleteApp(tmp).catch(() => {});
  }
  if (lvl === "supervisors" && !$("uArea").value) { $("uMsg").textContent = "Choose the supervisor's area."; return; }
  try { await setDoc(doc(db, "config", "finance"), { [lvl]: arrayUnion(em), ...(lvl === "supervisors" ? { supArea: { [em]: $("uArea").value } } : {}) }, { merge: true }); $("uMsg").textContent = `${showName(em)} added.${note}`; }
  catch (x) { fail(x); }
}
async function saveSettings() {
  const v = Number($("setVat").value); if (!(v >= 0 && v < 100)) { toast("Type a VAT rate between 0 and 100."); return; }
  const two = $("setTwo").value === "" ? null : Number($("setTwo").value);
  try { await setDoc(doc(db, "config", "finance"), { vatRate: v, secondAbove: two }, { merge: true }); toast("Saved"); } catch (x) { fail(x); }
}
async function saveTax() {
  const lines = $("tBr").value.split("\n").map(l => l.trim()).filter(Boolean), brackets = [];
  for (const l of lines) { const n = l.split(/[,;\t]+/).map(x => Number(x.replace(/[R\s]/g, ""))); if (n.length < 3 || n.some(isNaN)) { toast(`This line can't be read: "${l}". Use: from, tax, rate`); return; } brackets.push({ from: n[0], base: n[1], rate: n[2] }); }
  const num = id => Number($(id).value) || 0;
  try { await setDoc(doc(db, "config", "finance"), { tax: { brackets: brackets.sort((a, b) => a.from - b.from), rebate: num("tReb"), uif: num("tUif"), uifCeiling: num("tCeil"), sdl: num("tSdl"), ot: num("tOt") || 1.5 } }, { merge: true }); toast("Tax tables saved"); } catch (x) { fail(x); }
}
async function addAcc() {
  const code = $("acCode").value.trim(), name = $("acName").value.trim(); if (!code || !name) { toast("Type the code and the account name."); return; }
  const accs = cfg.accounts && cfg.accounts.length ? cfg.accounts : B.ACCOUNTS; if (accs.some(a => a.code === code)) { toast("That code is used already."); return; }
  try { await setDoc(doc(db, "config", "finance"), { accounts: [...accs, { code, name, type: $("acType").value }].sort((a, b) => a.code.localeCompare(b.code)) }, { merge: true }); toast("Account added"); } catch (x) { fail(x); }
}

/* always run the newest version: check for an update each time Finance opens, and reload once when it arrives */
if ("serviceWorker" in navigator) { if (navigator.serviceWorker.controller) { let r = false; navigator.serviceWorker.addEventListener("controllerchange", () => { if (r) return; r = true; location.reload(); }); }
  navigator.serviceWorker.register("../sw.js", { scope: "../", updateViaCache: "none" }).then(r => r.update()).catch(() => {}); }

/* Back goes to the Finance landing (the material request) first; only from the landing does it leave Finance */
document.addEventListener("click", e => {
  if (!e.target.closest?.(".tkr-back")) return;
  if (inOffice()) { e.stopImmediatePropagation(); e.preventDefault(); $("signBtn").click(); scrollTo(0, 0); return; }
  if (Q.isOpen() || view !== "home") { e.stopImmediatePropagation(); e.preventDefault(); Q.close(); view = "home"; render(); scrollTo(0, 0); }
}, true);
