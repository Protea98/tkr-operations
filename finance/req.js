/* TKR Finance — material requisitions, the step before a PO.
   Anyone asks for material (what, how many, which machine) and picks their direct manager. The manager approves or declines it.
   Approved requisitions go to the person who gets the quotations; they attach the quotes and raise the PO from it. */
import { collection, doc, setDoc, getDoc, updateDoc, onSnapshot, query, where, arrayUnion } from "../lib/firebase.js";

let C = null, reqs = [], unsub = [], key = "", draft = null, open = "", parts = {};
const $ = id => document.getElementById(id);
const v = id => ($(id)?.value || "").trim();
/* the requisition-to-payment process agreed in the finance meeting of 15/12/2026 – 8 steps */
export const STEP8 = ["Manager approves the requisition", "Quotations are got and uploaded", "Quote goes back to the manager", "Manager approves the quote",
  "PO is made", "PO goes to the supplier", "Payment first (only if the supplier asks)", "Supplier invoices against the PO"];
const S = { mgr: "Waiting for the manager", quote: "Approved – getting quotations", qmgr: "Quote with the manager", po: "Quote approved – raise PO", send: "PO raised – send to the supplier", pay: "Supplier wants payment first", inv: "Waiting for the supplier's invoice", done: "Done – invoiced" };
const OLD = { "Quote with finance": S.qmgr, "PO raised": S.send };
const st = r => OLD[r.status] || r.status;
/* the step each status is waiting on (1–8); 9 = finished, 0 = declined */
export const stepOf = r => ({ [S.mgr]: 1, [S.quote]: 2, [S.qmgr]: 4, [S.po]: 5, [S.send]: 6, [S.pay]: 7, [S.inv]: 8, [S.done]: 9 })[st(r)] || 0;
const STEPS = Object.values(S);
const QUOTING = [S.quote, S.po];
export function init(ctx) { C = ctx; }
export const list = () => reqs;
/* finance, quotations and management see every request; a manager sees the requests sent to them; everyone sees their own */
export function subscribe() {
  const R = C.roles, all = R.isFin() || R.isBuy() || R.isMgmt(), em = C.email(), k = all ? "all" : `mine:${C.user().uid}|${R.isReqMgr() ? em : ""}`;
  if (k === key) return; stop(); key = k;
  const col = collection(C.db, "req"), qs = all ? { all: col } : { mine: query(col, where("uid", "==", C.user().uid)), ...(R.isReqMgr() && em ? { mgr: query(col, where("mgr", "==", em)) } : {}) };
  for (const [n, q] of Object.entries(qs)) unsub.push(onSnapshot(q, s => { parts[n] = s.docs.map(d => ({ id: d.id, ...d.data() }));
    const M = new Map(); Object.values(parts).flat().forEach(r => M.set(r.id, r)); reqs = [...M.values()].sort((a, b) => (b.seq || 0) - (a.seq || 0)); C.soft(); }, e => console.warn(e)));
}
export function stop() { unsub.forEach(f => f()); unsub = []; key = ""; reqs = []; parts = {}; }
const mine = r => C.roles.isAll() || (C.email() && r.mgr === C.email());
const waiting = () => reqs.filter(r => r.status === S.mgr && mine(r));
/* whose turn it is */
export const myTurn = r => { const R = C.roles, k = stepOf(r);
  if (k === 1 || k === 4) return mine(r) && !(k === 1 && C.email() && r.email === C.email() && !R.isAdmin());
  if (k === 7) return R.isFin() || R.isAll();
  if (k === 2 || k === 5 || k === 6 || k === 8) return R.isBuy() || R.isFin() || R.isAll();
  return false; };
export const counts = () => ({ eddie: reqs.filter(r => st(r) === S.mgr).length + C.pos().filter(p => p.reqNo && p.status === "Raised").length, kamo: reqs.filter(r => st(r) === S.quote).length,
  pat: C.pos().filter(p => p.reqNo && p.status === "Approved").length, toApprove: waiting().length, toQuote: reqs.filter(r => QUOTING.includes(st(r))).length, toCheck: 0, mine: reqs.filter(myTurn).length,
  perStep: STEP8.map((_, i) => reqs.filter(r => stepOf(r) === i + 1).length) });

const E = s => C.h.esc(s), D = s => C.h.fmtD(s);
const newDraft = () => ({ name: C.myName(), coy: "", cc: "", supplier: "", need: "", mgr: "", mgrName: "", lines: [{ desc: "", qty: 1, fleet: "" }], files: [] });

/* ---------- views ---------- */
export function view(v) {
  if (open) { const r = reqs.find(x => x.id === open); if (r) return detail(r); open = ""; }
  if (v === "req") return form();
  if (v === "buy") return board();
  if (v === "eddie") return eddie();
  if (v === "kamo") return kamo();
  if (v === "pat") return pat();
  if (v === "myreq") return table(reqs.filter(r => r.uid === C.user().uid), "My requests", "Requests you made on this phone or computer, and where each one is");
  if (v === "reqok") return table(waiting(), "Requests to approve", "Requests from the people who report to you. Approve or decline each one; approved requests go for quotations");
  if (v === "quotes") return table(reqs.filter(r => QUOTING.includes(r.status)), "Get quotations", "Approved requests: get the quotes and send the chosen one to finance. Once finance approves the quote, raise the PO");
  if (v === "qcheck") return table(reqs.filter(r => r.status === "Quote with finance"), "Check quotes", "Check that each quote matches what was requested before the PO is raised");
  return "";
}
const stepper = r => { const k = stepOf(r); return `<ol class="s8">${STEP8.map((t, i) => `<li class="${k === 0 && i === 0 ? "no" : i + 1 < k ? "done" : i + 1 === k ? "now" : ""}${i === 6 && k > 7 && !r.prepay ? " skip" : ""}"><b>${i + 1}</b><span>${t}</span></li>`).join("")}</ol>`; };
let fil = "turn";
function board() {
  const all = reqs.filter(r => stepOf(r) >= 1), L = fil === "turn" ? all.filter(r => myTurn(r)) : fil === "open" ? all.filter(r => stepOf(r) <= 8) : fil === "done" ? reqs.filter(r => stepOf(r) === 9) : reqs;
  const n = counts().perStep;
  return `<section class="card"><div class="row" style="justify-content:space-between;align-items:center"><h2 style="margin:0">Purchases</h2><button class="primary" data-rq="new">+ New requisition</button></div>
  <p class="muted" style="margin:4px 0 12px">Every purchase follows the 8 steps agreed on 15/12/2026.</p>
  <ol class="s8 big">${STEP8.map((t, i) => `<li class="${n[i] ? "now" : ""}"><b>${i + 1}</b><span>${t}</span><em>${n[i] || ""}</em></li>`).join("")}</ol>
  <div class="row" style="gap:6px;margin:14px 0 8px;flex-wrap:wrap">${[["turn", `Waiting on me (${all.filter(r => myTurn(r)).length})`], ["open", "Busy"], ["done", "Done"], ["all", "All"]].map(([k, t]) => `<button class="${fil === k ? "primary" : "ghost"} sm" data-rq="fil" data-f="${k}">${t}</button>`).join("")}</div>
  ${L.length ? `<div class="polist">${L.map(r => { const k = stepOf(r); return `<button type="button" class="po ${k === 0 ? "s-Rejected" : k === 9 ? "s-Paid" : myTurn(r) ? "s-Raised" : "s-Approved"}" data-rq="open" data-id="${r.id}">
    <span><b>${E(r.no)}</b> <span class="st">${k === 0 ? "Declined" : k === 9 ? "Done" : `Step ${k} of 8 · ${E(STEP8[k - 1])}`}</span></span><span class="amt">${myTurn(r) ? "<b>Your turn</b>" : ""}</span>
    <span class="meta">${E(r.name)} · ${E(r.cc)} · ${E(r.lines.map(l => l.desc).join(", ").slice(0, 80))}</span><span class="meta">${D(r.date)}${r.poNo ? " · " + E(r.poNo) : ""}</span></button>`; }).join("")}</div>` : `<div class="empty"><b>Nothing here</b></div>`}</section>`;
}
/* ---------- Eddie, Kamo and Pat (open to everyone for testing; sign-in rules come later) ---------- */
let eTab = "req";
const items = r => `<div class="tbl"><table><thead><tr><th>Item</th><th class="num">Qty</th><th>Machine</th></tr></thead><tbody>${r.lines.map(l => `<tr><td>${E(l.desc)}</td><td class="num">${l.qty}</td><td>${E(l.fleet || "")}</td></tr>`).join("")}</tbody></table></div>`;
const docsOf = r => (r.docs || []).length ? `<div class="files">${r.docs.map((f, i) => `<div class="file"><span>${E(f.name)}</span><button class="sm" data-rq="dfile" data-id="${r.id}" data-i="${i}">Open</button></div>`).join("")}</div>` : "";
const head2 = (t, sub) => `<h2 style="margin:0">${t}</h2><p class="muted" style="margin:4px 0 12px">${sub}</p>`;
const poCard = (p, btns) => `<section class="card" style="margin-bottom:12px"><div class="row" style="justify-content:space-between;flex-wrap:wrap;gap:6px"><div><b>${E(p.no)}</b> <span class="st">${E(p.status)}</span></div><b>${C.h.money(p.total)}</b></div>
  <p class="muted" style="margin:6px 0">${E(p.supplier)} · ${E(p.costCentre)}${p.machine ? " · " + E(p.machine) : ""} · ${D(p.date)}<br>From ${E(p.reqNo)}${(reqs.find(x => x.id === p.reqNo) || {}).okBy ? ", approved by " + E(reqs.find(x => x.id === p.reqNo).okBy) : ""} · Quote uploaded by ${E(p.raisedBy)}${p.approvedBy ? ` · PO approved by ${E(p.approvedBy)}, ${D(p.approvedDate)}` : ""}${p.status === "Rejected" ? ` · Rejected by ${E(p.rejectedBy)}: ${E(p.rejectNote)}` : ""}</p>
  <div class="tbl"><table><thead><tr><th>Item</th><th class="num">Qty</th><th class="num">Unit price excl. VAT</th></tr></thead><tbody>${p.lines.map(l => `<tr><td>${E(l.desc)}</td><td class="num">${l.qty}</td><td class="num">${C.h.money(l.price)}</td></tr>`).join("")}</tbody></table></div>
  <div class="row" style="justify-content:flex-end;gap:8px;margin-top:10px;flex-wrap:wrap"><button data-rq="popdf" data-no="${E(p.no)}">Download PO</button>${btns}</div></section>`;
function eddie() {
  const tabsH = `<div class="row" style="gap:6px;margin-bottom:12px">${[["req", "Requisitions", reqs.filter(r => st(r) === S.mgr).length], ["po", "Purchase orders", C.pos().filter(p => p.reqNo && p.status === "Raised").length]].map(([k, t, n]) => `<button class="${eTab === k ? "primary" : "ghost"}" data-rq="etab" data-t="${k}">${t}${n ? ` <span class="cnt">${n}</span>` : ""}</button>`).join("")}</div>`;
  if (eTab === "po") { const L = C.pos().filter(p => p.reqNo);
    return head2("Manager approval – purchase orders", "POs made in procurement. Approve or reject each one; approved POs go to Purchase orders") + tabsH + (L.length ? L.map(p => poCard(p, p.status === "Raised" ? `<input id="pn-${E(p.no)}" placeholder="Comment (needed to reject)" maxlength="200" style="min-width:200px"><button class="danger" data-rq="pono" data-no="${E(p.no)}">Reject</button><button class="primary" data-rq="pook" data-no="${E(p.no)}">Approve PO</button>` : "")).join("") : `<div class="empty card"><b>No purchase orders yet</b></div>`); }
  const W = reqs.filter(r => st(r) === S.mgr), O = reqs.filter(r => st(r) !== S.mgr);
  return head2("Manager approval – requisitions", "Every requisition. Approve it and it goes to procurement for the quote; reject it and the person who asked sees why") + tabsH +
    (W.length ? W.map(r => `<section class="card" style="margin-bottom:12px"><div class="row" style="justify-content:space-between"><b>${E(r.no)}</b><span class="muted">${D(r.date)}</span></div>
      <p class="muted" style="margin:6px 0">${E(r.name)}${r.coy ? ` (Coy ${E(r.coy)})` : ""} · ${E(r.cc)}${r.need ? " · needed by " + D(r.need) : ""}${r.supplier ? " · preferred supplier " + E(r.supplier) : ""}</p>${items(r)}${docsOf(r)}
      <div class="row" style="justify-content:flex-end;gap:8px;margin-top:10px;flex-wrap:wrap"><input id="rn-${r.id}" placeholder="Comment (needed to reject)" maxlength="200" style="min-width:200px"><button class="danger" data-rq="eno" data-id="${r.id}">Reject</button><button class="primary" data-rq="eok" data-id="${r.id}">Approve</button></div></section>`).join("") : `<div class="empty card"><b>No requisitions waiting</b></div>`) +
    (O.length ? `<h3 style="margin-top:18px">Already done</h3><div class="polist">${O.map(r => `<button type="button" class="po ${st(r) === "Declined" ? "s-Rejected" : "s-Approved"}" data-rq="open" data-id="${r.id}"><span><b>${E(r.no)}</b> <span class="st">${E(st(r) === "Declined" ? "Rejected" : r.status)}</span></span><span class="amt">${E(r.okBy || r.noBy || "")}</span><span class="meta">${E(r.name)} · ${E(r.lines.map(l => l.desc).join(", ").slice(0, 80))}</span><span class="meta">${D(r.date)}${r.poNo ? " · " + E(r.poNo) : ""}</span></button>`).join("")}</div>` : "");
}
function kamo() {
  const L = reqs.filter(r => st(r) === S.quote);
  return head2("Procurement", "Approved requisitions. Get the quote, fill in the prices and upload it; sending it makes the PO, which goes for manager approval and to Purchase orders") +
    (L.length ? L.map(r => `<section class="card" style="margin-bottom:12px"><div class="row" style="justify-content:space-between"><b>${E(r.no)}</b><span class="muted">${D(r.date)}</span></div>
      <p class="muted" style="margin:6px 0">Asked by ${E(r.name)} · ${E(r.cc)} · <b>Approved by ${E(r.okBy || "the manager")}, ${D(r.okDate)}</b>${r.supplier ? " · preferred supplier " + E(r.supplier) : ""}</p>
      ${r.backNote ? `<div class="warn">${E(r.backNote)}</div>` : ""}
      <div class="tbl"><table><thead><tr><th>Item</th><th class="num">Qty</th><th>Machine</th><th class="num">Unit price excl. VAT</th></tr></thead><tbody>${r.lines.map((l, i) => `<tr><td>${E(l.desc)}</td><td class="num">${l.qty}</td><td>${E(l.fleet || "")}</td><td class="p"><input id="qp-${r.id}-${i}" type="number" min="0" step="0.01" inputmode="decimal"></td></tr>`).join("")}</tbody></table></div>${docsOf(r)}
      <div class="form" style="margin-top:10px"><label>Supplier<input id="qs-${r.id}" maxlength="80" list="qSupL" value="${E(r.supplier || "")}"></label><label>Quote (photo or PDF)<input id="qf-${r.id}" type="file" accept="image/*,application/pdf"></label></div>
      <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-rq="ksend" data-id="${r.id}">Send with the quote – make the PO</button></div></section>`).join("") + `<datalist id="qSupL">${C.suppliers().map(s => `<option value="${E(s.name)}">`).join("")}</datalist>` : `<div class="empty card"><b>No approved requisitions waiting for a quote</b></div>`);
}
function pat() {
  const L = C.pos().filter(p => p.reqNo), A = L.filter(p => p.status === "Approved"), O = L.filter(p => p.status !== "Approved");
  const open = p => { const r = reqs.find(x => x.id === p.reqNo); return r ? `<button class="primary" data-rq="open" data-id="${r.id}">${stepOf(r) >= 6 && stepOf(r) <= 8 ? "Next step" : "Open"}</button>` : ""; };
  return head2("Purchase orders", "POs made from the quotes. Once the manager approves a PO, send it to the supplier and follow it to the invoice") +
    (A.length ? A.map(p => poCard(p, open(p))).join("") : `<div class="empty card"><b>No approved POs waiting</b></div>`) +
    (O.length ? `<h3 style="margin-top:18px">Waiting for manager approval, or rejected</h3>` + O.map(p => poCard(p, "")).join("") : "");
}

function form() {
  if (!draft) draft = newDraft();
  const d = draft;
  return `<section class="card"><h2>Request material</h2>
  <p class="muted">Say what you need. Your manager approves it, then the quotations are done and the PO is raised.</p>
  <div class="form"><label>Your name<input data-r="name" value="${E(d.name)}" maxlength="60"></label><label>Coy no. (if you have one)<input data-r="coy" value="${E(d.coy)}" maxlength="20"></label>
  <label>For<select data-r="cc"><option value="">Choose</option>${C.costCentres().map(c => `<option ${c === d.cc ? "selected" : ""}>${E(c)}</option>`).join("")}</select></label>
  <label>Needed by<input data-r="need" type="date" value="${E(d.need)}"></label>
  ${C.managers().length ? `<label>Your manager (approves it)<select data-r="mgr"><option value="">Choose</option>${C.managers().map(m => `<option value="${E(m)}" ${m === d.mgr ? "selected" : ""}>${E(C.h.showName(m))}</option>`).join("")}</select></label>`
    : `<label>Your manager (approves it)<input data-r="mgrName" value="${E(d.mgrName)}" maxlength="60"></label>`}
  <label class="full">Preferred supplier (if any)<input data-r="supplier" value="${E(d.supplier)}" maxlength="80"></label></div>
  <h3>What you need</h3>
  <div class="tbl"><table class="lines"><thead><tr><th>Description</th><th>Qty</th><th>Machine (fleet no.)</th><th></th></tr></thead><tbody>
  ${d.lines.map((l, i) => `<tr><td><input data-rl="${i}" data-k="desc" value="${E(l.desc)}" maxlength="120"></td><td class="q"><input data-rl="${i}" data-k="qty" type="number" min="0" step="any" inputmode="decimal" value="${E(l.qty)}"></td>
    <td class="p"><input data-rl="${i}" data-k="fleet" value="${E(l.fleet)}" maxlength="20" placeholder="e.g. TKRH020"></td><td><button type="button" class="ghost sm" data-rq="del" data-i="${i}" ${d.lines.length < 2 ? "disabled" : ""} aria-label="Remove line">✕</button></td></tr>`).join("")}
  </tbody></table></div>
  <h3>Supporting documents</h3>
  <div class="form"><label class="full">Attach supporting docs or motivation letter (needed to send)<input id="rqFiles" type="file" accept="image/*,application/pdf" multiple></label></div>
  ${d.files.length ? `<div class="files">${d.files.map((f, i) => `<div class="file"><span>${E(f.name)}</span><button type="button" class="ghost sm" data-rq="fdel" data-i="${i}" aria-label="Remove">✕</button></div>`).join("")}</div>` : ""}
  <div class="row" style="justify-content:space-between;margin-top:10px"><button type="button" data-rq="add">Add a line</button><div class="row"><button type="button" class="ghost" data-rq="clear">Clear</button><button type="button" class="primary" data-rq="send">Send request</button></div></div></section>`;
}
function table(L, title, sub) {
  return `<h2 style="margin:0">${title}</h2><p class="muted" style="margin:4px 0 12px">${sub}</p>` + (L.length ? `<div class="polist">${L.map(r => `<button type="button" class="po ${r.status === "Declined" ? "s-Rejected" : r.status === "PO raised" ? "s-Paid" : r.status === "Waiting for the manager" ? "s-Raised" : "s-Approved"}" data-rq="open" data-id="${r.id}">
    <span><b>${E(r.no)}</b> <span class="st">${E(r.status)}</span></span><span class="amt">${r.lines.length} item${r.lines.length > 1 ? "s" : ""}</span>
    <span class="meta">${E(r.name)} · ${E(r.cc)} · ${E(r.lines.map(l => l.desc).join(", ").slice(0, 80))}</span><span class="meta">${D(r.date)}</span></button>`).join("")}</div>` : `<div class="empty card"><b>Nothing here</b></div>`);
}
function detail(r) {
  const R = C.roles, k = stepOf(r), turn = myTurn(r), canDo = turn;
  const kv = [["Date", D(r.date)], ["Requested by", r.name + (r.coy ? ` (Coy ${r.coy})` : "")], ["Manager", r.mgrName], ["For", r.cc], ["Needed by", D(r.need)], ["Preferred supplier", r.supplier], ["Approved by", r.okBy ? `${r.okBy}, ${D(r.okDate)}` : ""], ["Quote approved by", r.qOkBy ? `${r.qOkBy}, ${D(r.qOkDate)}` : ""], ["PO", r.poNo], ["Sent to the supplier", r.sentBy ? `${r.sentBy}, ${D(r.sentDate)}${r.prepay ? " · wants payment first" : ""}` : ""], ["Paid", r.paidBy ? `${C.h.money(r.paidAmt)} by ${r.paidBy}, ${D(r.paidDate)}` : ""], ["Supplier invoice", r.invNo ? `${r.invNo} · ${C.h.money(r.invAmt)}` : ""]].filter(x => x[1]);
  let act = "";
  if (k === 1 && canDo) act = `<div class="act"><h3 style="margin-top:0">Manager</h3><div class="form"><label class="full">Comment (needed when declining)<input id="rqNote" maxlength="200"></label></div>
    <div class="row" style="justify-content:flex-end"><button class="danger" data-rq="no">Decline</button><button class="primary" data-rq="ok">Approve</button></div></div>`;
  if (k === 2 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 2 · Quotations</h3>
    ${(r.quotes || []).length ? `<div class="files">${r.quotes.map((q, i) => `<div class="file"><span>${E(q.supplier)} · ${C.h.money(q.total)}</span><button class="sm" data-rq="qfile" data-i="${i}">${E(q.name)}</button></div>`).join("")}</div>` : `<p class="muted">No quotations attached yet.</p>`}
    <div class="form" style="margin-top:10px"><label>Supplier<input id="qSup" maxlength="80" list="qSupL"></label><datalist id="qSupL">${C.suppliers().map(s => `<option value="${E(s.name)}">`).join("")}</datalist>
    <label>Quote total incl. VAT<input id="qTot" type="number" step="0.01" inputmode="decimal"></label><label>Quotation (photo or PDF)<input id="qFile" type="file" accept="image/*,application/pdf"></label></div>
    ${r.backNote ? `<div class="warn">The manager sent it back: ${E(r.backNote)}</div>` : ""}
    <div class="row" style="justify-content:space-between;margin-top:10px"><button data-rq="qadd">Attach quotation</button>${(r.quotes || []).length ? `<div class="row"><label class="dt">Quote to use <select id="qPick">${r.quotes.map((q, i) => `<option value="${i}">${E(q.supplier)} · ${C.h.money(q.total)}</option>`).join("")}</select></label><button class="primary" data-rq="tofin">Send to the manager to check</button></div>` : ""}</div></div>`;
  const q = (r.quotes || [])[r.pick ?? -1];
  if (k === 4 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 4 · Approve the quote</h3>
    <p class="muted">Check the quote against what was asked for: same items, quantities and machine, and a fair price.</p>
    ${q ? `<div class="file"><span><b>Chosen:</b> ${E(q.supplier)} · ${C.h.money(q.total)} incl. VAT</span><button class="sm" data-rq="qfile" data-i="${r.pick}">Open the quote</button></div>` : ""}
    ${(r.quotes || []).length > 1 ? `<p class="muted" style="margin-top:8px">Other quotes: ${r.quotes.filter((_, i) => i !== r.pick).map(x => `${E(x.supplier)} ${C.h.money(x.total)}`).join(", ")}</p>` : ""}
    <div class="form" style="margin-top:10px"><label class="full">Comment (needed when sending back)<input id="rqNote" maxlength="200"></label></div>
    <div class="row" style="justify-content:flex-end"><button class="danger" data-rq="qback">Send back for other quotes</button><button class="primary" data-rq="qok">Approve the quote</button></div></div>`;
  if (k === 5 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 5 · Make the PO</h3>
    ${q ? `<div class="file"><span>Approved quote: ${E(q.supplier)} · ${C.h.money(q.total)}${r.qOkBy ? ` (checked by ${E(r.qOkBy)})` : ""}</span><button class="sm" data-rq="qfile" data-i="${r.pick}">Open the quote</button></div>` : ""}
    <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-rq="po">Make the PO</button></div></div>`;
  if (k === 6 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 6 · Send the PO to the supplier</h3>
    <p class="muted">Send ${E(r.poNo || "the PO")} to the supplier, then say what they want.</p>
    <div class="row" style="justify-content:flex-end;flex-wrap:wrap"><button data-rq="sent" data-pre="1">Sent – supplier wants payment first</button><button class="primary" data-rq="sent" data-pre="0">Sent – supplier will invoice us</button></div></div>`;
  if (k === 7 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 7 · Pay the supplier first (office)</h3>
    <div class="form"><label>Amount paid<input id="pAmt" type="number" step="0.01" inputmode="decimal" value="${E(q ? q.total : "")}"></label><label>Proof of payment (photo or PDF)<input id="pFile" type="file" accept="image/*,application/pdf"></label></div>
    <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-rq="paid">Paid</button></div></div>`;
  if (k === 8 && canDo) act = `<div class="act"><h3 style="margin-top:0">Step 8 · Supplier's invoice against the PO</h3>
    <div class="form"><label>Invoice number<input id="iNo" maxlength="40"></label><label>Invoice total incl. VAT<input id="iAmt" type="number" step="0.01" inputmode="decimal" value="${E(q ? q.total : "")}"></label><label>Invoice (photo or PDF)<input id="iFile" type="file" accept="image/*,application/pdf"></label></div>
    <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-rq="inv">Invoice received – done</button></div></div>`;
  if (k >= 1 && k <= 8 && !canDo) act = `<p class="muted" style="margin-top:12px">Waiting on: <b>${E(k === 1 || k === 4 ? (r.mgrName || "the manager") : k === 7 ? "the office (payment)" : k === 2 ? "quotations" : "the PO section")}</b></p>`;
  return `<section class="card"><div class="row" style="justify-content:space-between"><button class="ghost sm" data-rq="back">‹ Back to the list</button><button data-rq="pdf">Requisition as PDF</button></div>
  <h2 style="margin-top:10px">${E(r.no)} <span class="st">${k === 0 ? "Declined" : k === 9 ? "Done" : "Step " + k + " of 8"}</span></h2>${stepper(r)}
  ${r.status === "Declined" ? `<div class="warn">Declined by ${E(r.noBy)}: ${E(r.noNote)}</div>` : ""}
  <div class="kv">${kv.map(([l, x]) => `<div><span>${l}</span><b>${E(x)}</b></div>`).join("")}</div>
  <div class="tbl"><table><thead><tr><th>Description</th><th class="num">Qty</th><th>Machine</th></tr></thead><tbody>${r.lines.map(l => `<tr><td>${E(l.desc)}</td><td class="num">${l.qty}</td><td>${E(l.fleet || "")}</td></tr>`).join("")}</tbody></table></div>
  ${(r.docs || []).length ? `<h3>Supporting documents</h3><div class="files">${r.docs.map((f, i) => `<div class="file"><span>${E(f.name)}</span><button class="sm" data-rq="dfile" data-i="${i}">Open</button></div>`).join("")}</div>` : ""}
  ${r.popFile || r.invFile ? `<div class="files">${r.popFile ? `<div class="file"><span>Proof of payment</span><button class="sm" data-rq="ofile" data-f="${E(r.popFile)}">Open</button></div>` : ""}${r.invFile ? `<div class="file"><span>Supplier invoice ${E(r.invNo || "")}</span><button class="sm" data-rq="ofile" data-f="${E(r.invFile)}">Open</button></div>` : ""}</div>` : ""}
  ${act}
  <h3>History</h3><ul class="hist">${(r.history || []).map(h => `<li>${new Date(h.at).toLocaleString("en-ZA", { dateStyle: "short", timeStyle: "short" })} · ${E(h.what)} · ${E(h.by)}${h.note ? " · " + E(h.note) : ""}</li>`).join("")}</ul></section>`;
}

/* ---------- actions ---------- */
async function nextNo() {
  let n = 0; try { const s = await getDoc(doc(C.db, "reqSeq", "top")); n = (s.exists() && s.data().n) || 0; } catch {}
  for (let i = 1; i <= 50; i++) { try { await setDoc(doc(C.db, "reqSeq", String(n + i)), { at: Date.now(), uid: C.user().uid }); setDoc(doc(C.db, "reqSeq", "top"), { n: n + i }).catch(() => {}); return n + i; } catch (x) { if (x?.code !== "permission-denied") throw x; } }
  throw new Error("No requisition number could be given. Try again.");
}
const hist = (what, note = "") => arrayUnion({ at: Date.now(), by: C.myName() || "TKR", what, note });
export async function click(b) {
  const a = b.dataset.rq, r = reqs.find(x => x.id === (b.dataset.id || open));
  try {
    if (a === "add") draft.lines.push({ desc: "", qty: 1, fleet: "" });
    else if (a === "del") draft.lines.splice(+b.dataset.i, 1);
    else if (a === "clear") draft = newDraft();
    else if (a === "fdel") draft.files.splice(+b.dataset.i, 1);
    else if (a === "dfile") return C.h.openFile(r.docs[+b.dataset.i].file, "finFiles");
    else if (a === "open") { open = b.dataset.id; scrollTo(0, 0); }
    else if (a === "back") open = "";
    else if (a === "new") { open = ""; return C.go("req"); }
    else if (a === "fil") fil = b.dataset.f;
    else if (a === "etab") eTab = b.dataset.t;
    else if (a === "eok") { await updateDoc(doc(C.db, "req", r.id), { status: S.quote, okBy: C.myName() || "Eddie", okDate: C.h.today(), history: hist("Approved", v("rn-" + r.id)) }); C.h.toast(r.no + " approved – sent to procurement for the quote"); }
    else if (a === "eno") { const n = v("rn-" + r.id); if (!n) { C.h.toast("Write why it is rejected."); return; } await updateDoc(doc(C.db, "req", r.id), { status: "Declined", noBy: C.myName() || "Eddie", noNote: n, history: hist("Rejected", n) }); C.h.toast(r.no + " rejected"); }
    else if (a === "ksend") {
      const prices = r.lines.map((_, i) => Number(v(`qp-${r.id}-${i}`))), sup = v("qs-" + r.id), f = $("qf-" + r.id)?.files?.[0];
      if (!sup || prices.some(x => !(x > 0)) || !f) { C.h.toast("Fill in the supplier, a unit price for every item and attach the quote."); return; }
      b.disabled = true; b.textContent = "Making the PO…"; const file = await C.h.readFile(f), id = "q-" + r.id + "-" + Date.now();
      await setDoc(doc(C.db, "finFiles", id), { name: file.name, type: file.type, data: file.data, uid: C.user().uid, owner: "quote", at: Date.now() });
      const po = await C.poFromReq(r, { supplier: sup, prices, quoteFileId: id });
      await updateDoc(doc(C.db, "req", r.id), { quotes: arrayUnion({ supplier: sup, total: po.total, name: file.name, file: id }), pick: (r.quotes || []).length, status: S.send, poNo: po.no, qOkBy: C.myName() || "Kamo", qOkDate: C.h.today(), history: hist(`Quote from ${sup} uploaded, ${po.no} made`) });
      C.h.toast(`${po.no} made – waiting for manager approval`); }
    else if (a === "pook" || a === "pono") { const no = b.dataset.no, n = v("pn-" + no); if (a === "pono" && !n) { C.h.toast("Write why the PO is rejected."); return; } await C.poAct(no, a === "pook", n); C.h.toast(no + (a === "pook" ? " approved – in Purchase orders" : " rejected")); }
    else if (a === "popdf") return C.poPdf(b.dataset.no);

    else if (a === "ofile") return C.h.openFile(b.dataset.f, "finFiles");
    else if (a === "sent") { const pre = b.dataset.pre === "1"; await updateDoc(doc(C.db, "req", r.id), { status: pre ? S.pay : S.inv, prepay: pre, sentBy: C.myName() || "TKR", sentDate: C.h.today(), history: hist(`${r.poNo || "PO"} sent to the supplier` + (pre ? " – supplier wants payment first" : "")) }); C.h.toast(pre ? "Sent – now with the office for payment" : "Sent – waiting for the supplier's invoice"); }
    else if (a === "paid") { const f = $("pFile")?.files?.[0], amt = Number(v("pAmt")); if (!(amt > 0) || !f) { C.h.toast("Fill in the amount and attach the proof of payment."); return; }
      b.disabled = true; const file = await C.h.readFile(f), id = "pop-" + r.id + "-" + Date.now(); await setDoc(doc(C.db, "finFiles", id), { name: file.name, type: file.type, data: file.data, uid: C.user().uid, owner: "pop", at: Date.now() });
      await updateDoc(doc(C.db, "req", r.id), { status: S.inv, paidAmt: Math.round(amt * 100) / 100, paidBy: C.myName() || "Office", paidDate: C.h.today(), popFile: id, history: hist("Paid " + C.h.money(amt)) }); C.h.toast("Paid – waiting for the supplier's invoice"); }
    else if (a === "inv") { const f = $("iFile")?.files?.[0], amt = Number(v("iAmt")); if (!v("iNo") || !(amt > 0) || !f) { C.h.toast("Fill in the invoice number and total, and attach the invoice."); return; }
      b.disabled = true; const file = await C.h.readFile(f), id = "inv-" + r.id + "-" + Date.now(); await setDoc(doc(C.db, "finFiles", id), { name: file.name, type: file.type, data: file.data, uid: C.user().uid, owner: "inv", at: Date.now() });
      await updateDoc(doc(C.db, "req", r.id), { status: S.done, invNo: v("iNo"), invAmt: Math.round(amt * 100) / 100, invFile: id, invDate: C.h.today(), history: hist("Supplier invoice " + v("iNo") + " received against " + (r.poNo || "the PO")) }); C.h.toast("Done – invoiced against the PO"); }
    else if (a === "send") {
      const d = draft, lines = d.lines.filter(l => l.desc.trim() && Number(l.qty) > 0);
      const mgrName = d.mgr ? C.h.showName(d.mgr) : d.mgrName.trim();
      const miss = [!d.name.trim() && "your name", !d.cc && "what it is for", !mgrName && "your manager", !lines.length && "at least one item with a quantity"].filter(Boolean);
      if (miss.length) { C.h.toast("Fill in " + miss.join(", ") + "."); return; }
      if (!d.files.length) { C.h.toast("Attach supporting docs or a motivation letter before you send."); return; }
      b.disabled = true; const seq = await nextNo(), no = "REQ-" + String(seq).padStart(4, "0"), now = Date.now(), docs = [];
      for (const [i, f] of d.files.entries()) { const id = `r-${no}-${now}-${i}`;
        await setDoc(doc(C.db, "finFiles", id), { name: f.name, type: f.type, data: f.data, uid: C.user().uid, owner: "req", mgr: d.mgr || "", at: now }); docs.push({ name: f.name, file: id }); }
      await setDoc(doc(C.db, "req", no), { no, seq, date: C.h.today(), uid: C.user().uid, email: C.email(), name: d.name.trim(), coy: d.coy.trim(), cc: d.cc, supplier: d.supplier.trim(), need: d.need, mgr: d.mgr || "", mgrName, docs,
        lines: lines.map(l => ({ desc: l.desc.trim(), qty: Number(l.qty), fleet: l.fleet.trim().toUpperCase() })), status: "Waiting for the manager", createdAt: now, history: [{ at: now, by: d.name.trim(), what: "Requested" }] });
      C.lsSet("finName", d.name.trim()); draft = newDraft(); C.h.toast(`${no} sent to ${mgrName} for approval.`); C.go(C.inOffice && C.inOffice() ? "buy" : "myreq"); scrollTo(0, document.body.scrollHeight); return;
    }
    else if (a === "ok") { await updateDoc(doc(C.db, "req", r.id), { status: S.quote, okBy: C.myName() || r.mgrName || "Manager", okDate: C.h.today(), history: hist("Approved", v("rqNote")) }); C.h.toast("Approved – sent for quotations"); }
    else if (a === "no") { if (!v("rqNote")) { C.h.toast("Write why it is declined."); return; } await updateDoc(doc(C.db, "req", r.id), { status: "Declined", noBy: C.myName() || r.mgrName || "Manager", noNote: v("rqNote"), history: hist("Declined", v("rqNote")) }); C.h.toast("Declined"); }
    else if (a === "qadd") {
      const f = $("qFile")?.files?.[0]; if (!v("qSup") || !(Number(v("qTot")) > 0) || !f) { C.h.toast("Fill in the supplier, the total and attach the quotation."); return; }
      b.disabled = true; const file = await C.h.readFile(f), id = "q-" + r.id + "-" + Date.now();
      await setDoc(doc(C.db, "finFiles", id), { name: file.name, type: file.type, data: file.data, uid: C.user().uid, owner: "quote", at: Date.now() });
      await updateDoc(doc(C.db, "req", r.id), { quotes: arrayUnion({ supplier: v("qSup"), total: Math.round(Number(v("qTot")) * 100) / 100, name: file.name, file: id }), history: hist("Quotation from " + v("qSup")) }); C.h.toast("Quotation attached");
    }
    else if (a === "qfile") return C.h.openFile(r.quotes[+b.dataset.i].file, "finFiles");
    else if (a === "tofin") { const pick = +($("qPick")?.value || 0); await updateDoc(doc(C.db, "req", r.id), { status: S.qmgr, pick, backNote: "", history: hist("Quote from " + r.quotes[pick].supplier + " sent to the manager") }); C.h.toast("Sent to the manager to approve the quote"); }
    else if (a === "qok") { await updateDoc(doc(C.db, "req", r.id), { status: S.po, qOkBy: C.myName() || r.mgrName || "Manager", qOkDate: C.h.today(), history: hist("Quote approved by the manager", v("rqNote")) }); C.h.toast("Quote approved – now to the PO section"); }
    else if (a === "qback") { if (!v("rqNote")) { C.h.toast("Write what is wrong with the quote."); return; } await updateDoc(doc(C.db, "req", r.id), { status: S.quote, backNote: v("rqNote"), history: hist("Quote sent back by the manager", v("rqNote")) }); C.h.toast("Sent back for other quotes"); }
    else if (a === "po") { const q = (r.quotes || [])[r.pick ?? 0];
      return C.startPo({ req: r, supplier: q?.supplier || r.supplier, quoteFile: q?.file || "", quoteName: q?.name || "" }); }
    else if (a === "pdf") return pdf(r);
  } catch (e) { b.disabled = false; e?.code ? C.h.fail(e) : C.h.toast(e.message || String(e)); return; }
  C.render();
}
export function input(el) {
  if (!draft) return false;
  if (el.dataset.r) { draft[el.dataset.r] = el.value; return true; }
  if (el.dataset.rl != null) { draft.lines[+el.dataset.rl][el.dataset.k] = el.value; return true; }
  return false;
}
/* supporting documents picked on the request form */
export async function change(el) {
  if (el.id !== "rqFiles" || !draft) return false;
  for (const f of el.files) { try { draft.files.push(await C.h.readFile(f)); } catch (x) { C.h.toast(f.name + ": " + x.message); } }
  el.value = ""; C.render(); return true;
}
export const isOpen = () => !!open;
export function close() { open = ""; }
/* the PO raised from a requisition marks it done */
export async function poRaised(reqId, poNo) { await updateDoc(doc(C.db, "req", reqId), { status: S.send, poNo, history: hist("PO " + poNo + " raised") }); }

async function pdf(r) {
  await C.h.loadLib("../lib/jspdf.umd.min.js"); await C.h.loadLib("../lib/jspdf.plugin.autotable.min.js");
  const { jsPDF } = window.jspdf, P = new jsPDF({ unit: "mm", format: "a4" }), W = 210, M = 14, GOLD = [212, 161, 42], BLACK = [17, 17, 17];
  let logo = null; try { const bl = await (await fetch("../icons/icon-192.png")).blob(); logo = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(bl); }); } catch {}
  P.setFillColor(...BLACK); P.rect(0, 0, W, 30, "F"); P.setFillColor(...GOLD); P.rect(0, 30, W, 1.6, "F"); if (logo) P.addImage(logo, "PNG", M, 5, 20, 20);
  P.setTextColor(255, 255, 255); P.setFont("helvetica", "bold"); P.setFontSize(17); P.text("TKR OPERATIONS", M + 25, 14);
  P.setTextColor(...GOLD); P.setFontSize(10); P.text("MATERIAL REQUISITION", M + 25, 21); P.setFontSize(13); P.text(r.no, W - M, 17, { align: "right" });
  P.setTextColor(...BLACK); P.setFont("helvetica", "normal"); P.setFontSize(10.5); let y = 42;
  [["Requested by", r.name + (r.coy ? ` (Coy ${r.coy})` : "")], ["Date", D(r.date)], ["Manager", r.mgrName || "-"], ["For", r.cc], ["Needed by", D(r.need) || "-"], ["Preferred supplier", r.supplier || "-"], ["Status", r.status], ["Approved by", r.okBy ? `${r.okBy} (${D(r.okDate)})` : "-"], ["PO", r.poNo || "-"]]
    .forEach(([l, x], i) => { P.setFont("helvetica", "bold"); P.text(l + ":", M + (i % 2) * 95, y); P.setFont("helvetica", "normal"); P.text(String(x), M + 38 + (i % 2) * 95, y); if (i % 2) y += 7; });
  P.autoTable({ startY: y + 4, margin: { left: M, right: M }, theme: "grid", head: [["Description", "Qty", "Fleet no."]], body: r.lines.map(l => [l.desc, String(l.qty), l.fleet || ""]), headStyles: { fillColor: BLACK, textColor: GOLD }, columnStyles: { 1: { halign: "right", cellWidth: 20 }, 2: { cellWidth: 35 } } });
  P.save(`${r.no}.pdf`);
}
