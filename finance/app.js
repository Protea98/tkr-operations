/* TKR Finance — stage 1: purchase orders. Anyone can raise a PO (no sign-in needed: the device signs in by itself).
   Finance, approvers and admins sign in with username and password. Shared online through Firebase.
   Firestore rules: firestore-rules.txt, Finance block. */
import {
  initializeApp, deleteApp, getAuth, signInAnonymously, signInWithEmailAndPassword, signOut, onAuthStateChanged, createUserWithEmailAndPassword,
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, collection, doc, setDoc, getDoc, getDocs, updateDoc, deleteDoc,
  onSnapshot, query, where, arrayUnion, arrayRemove,
} from "../lib/firebase.js";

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
let user = null, email = "", cfg = { approvers: [], finance: [], vatRate: 15 }, suppliers = [], pos = [], view = "raise", openPo = null;
let unsubs = [], draft = null;
const isAdmin = () => ADMINS.includes(email);
const isFin = () => isAdmin() || (!!email && (cfg.finance || []).includes(email));
const isAppr = () => isAdmin() || (!!email && (cfg.approvers || []).includes(email));
const staff = () => isFin() || isAppr();
const vatRate = () => Number(cfg.vatRate ?? 15);
const myName = () => user && !user.isAnonymous ? showName(email) : (lsGet("finName") || "");

/* ---------- sign in ---------- */
onAuthStateChanged(auth, async u => {
  if (!u) { try { await signInAnonymously(auth); } catch { net("Can't connect. Open Finance with signal."); } return; }
  user = u; email = (u.email || "").toLowerCase();
  $("who").textContent = u.isAnonymous ? "" : showName(email);
  $("signBtn").textContent = u.isAnonymous ? "Finance sign in" : "Sign out";
  start();
});
$("signBtn").onclick = async () => {
  if (user && !user.isAnonymous) { await signOut(auth); view = "raise"; return; }
  $("sErr").textContent = ""; $("signDlg").hidden = false; $("sEmail").focus();
};
$("sCancel").onclick = () => $("signDlg").hidden = true;
$("signForm").onsubmit = async e => {
  e.preventDefault(); $("sErr").textContent = "";
  try { await signInWithEmailAndPassword(auth, toLogin($("sEmail").value), $("sPass").value); $("signDlg").hidden = true; $("sPass").value = ""; toast("Signed in"); }
  catch (err) { const c = err?.code || ""; $("sErr").textContent = c.includes("network") ? "No signal. Sign in needs signal." : "Username or password is wrong."; }
};
function net(m) { $("net").textContent = m; $("net").hidden = !m; }
addEventListener("online", () => net("")); addEventListener("offline", () => net("No signal. You can look at POs; raising and changing POs needs signal."));

/* ---------- live data ---------- */
function start() {
  unsubs.forEach(f => f()); unsubs = []; pos = [];
  unsubs.push(onSnapshot(doc(db, "config", "finance"), s => { cfg = { approvers: [], finance: [], vatRate: 15, ...(s.exists() ? s.data() : {}) }; subPos(); soft(); }, () => {}));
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

/* ---------- tabs ---------- */
function tabs() {
  const t = [["raise", "Raise a PO"], ["mine", "My POs"]];
  if (isAppr()) t.push(["approve", `Approvals (${pos.filter(p => p.status === "Raised").length})`]);
  if (staff()) t.push(["all", "All POs"], ["open", `Open POs (${openLists().reduce((n, [, l]) => n + l.length, 0)})`]);
  if (isFin()) t.push(["suppliers", "Suppliers"]);
  if (isAdmin()) t.push(["settings", "Settings"]);
  if (!t.some(x => x[0] === view)) view = "raise";
  $("tabs").innerHTML = t.map(([k, l]) => `<button role="tab" data-v="${k}" aria-selected="${k === view}">${esc(l)}</button>`).join("");
}
$("tabs").onclick = e => { const b = e.target.closest("[data-v]"); if (b) { view = b.dataset.v; openPo = null; render(); } };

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
  tabs();
  const m = $("main");
  if (openPo) { m.innerHTML = poView(openPo); return; }
  if (view === "raise") m.innerHTML = raiseView();
  else if (view === "mine") m.innerHTML = listView(pos.filter(p => p.uid === user.uid), "My purchase orders", false);
  else if (view === "approve") m.innerHTML = listView(pos.filter(p => p.status === "Raised"), "Waiting for approval", false);
  else if (view === "all") m.innerHTML = listView(pos, "All purchase orders", true);
  else if (view === "open") m.innerHTML = openView();
  else if (view === "suppliers") m.innerHTML = suppliersView();
  else if (view === "settings") m.innerHTML = settingsView();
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
$("main").addEventListener("change", async e => {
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
      status: "Raised", files: { quote: d.file.name }, createdAt: now, history: [{ at: now, by: d.name.trim(), what: "Raised" }],
    });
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
  if (s === "Raised" && isAppr()) return `<div class="act"><h3 style="margin-top:0">Approve</h3><div class="form">${f("aNote", "Comment (needed when rejecting)")}</div>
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
  if (a === "approve") { upd = { status: "Approved", approvedBy: by, approvedDate: today() }; what = "Approved"; note = v("aNote"); }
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
  try { await updateDoc(doc(db, "po", p.id), { ...upd, history: arrayUnion({ at: now, by, what, note }) }); toast(what); }
  catch (x) { fail(x); btn.disabled = false; }
}
async function openFile(id) {
  try {
    const s = await getDoc(doc(db, "poFiles", id)); if (!s.exists()) { toast("File not found."); return; }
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
function settingsView() {
  const ppl = (lvl, l) => `<h3>${l}</h3>${(cfg[lvl] || []).length ? `<div class="files">${cfg[lvl].map(em => `<div class="file"><span>${esc(showName(em))}</span><button class="ghost sm" data-rmuser="${lvl}|${esc(em)}">Remove</button></div>`).join("")}</div>` : `<p class="muted">Nobody yet. Admins can do everything.</p>`}`;
  return `<section class="card"><h2>Levels of duty</h2>
  <p class="muted">Anyone can raise a PO. Approvers approve or reject POs. Finance sends, receives, captures invoices and payments, and keeps the supplier list.</p>
  ${ppl("approvers", "Approvers")}${ppl("finance", "Finance")}
  <h3>Add a person</h3><div class="form"><label>Username or email<input id="uName" autocapitalize="none" autocomplete="off"></label><label>Password (6+ characters)<input id="uPass" autocomplete="off"></label>
  <label>Level<select id="uLvl"><option value="approvers">Approver</option><option value="finance">Finance</option></select></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="addUser">Add</button></div><p class="muted" id="uMsg"></p></section>
  <section class="card"><h2>VAT</h2><div class="form"><label>VAT rate %<input id="setVat" type="number" step="0.01" value="${vatRate()}"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" id="saveSet">Save</button></div></section>`;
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
  try { await setDoc(doc(db, "config", "finance"), { [lvl]: arrayUnion(em) }, { merge: true }); $("uMsg").textContent = `${showName(em)} added.${note}`; }
  catch (x) { fail(x); }
}
async function saveSettings() {
  const v = Number($("setVat").value); if (!(v >= 0 && v < 100)) { toast("Type a VAT rate between 0 and 100."); return; }
  try { await setDoc(doc(db, "config", "finance"), { vatRate: v }, { merge: true }); toast("Saved"); } catch (x) { fail(x); }
}
