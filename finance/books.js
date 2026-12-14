/* TKR Finance — the books: supplier invoices, payments, bank statements, supplier statements, Tharisa invoices,
   VAT, reports (spend, age analysis, monthly, trial balance, general ledger), payroll, clockings, assets and backup.
   Everything is kept in the "fin" collection (one record per invoice, payment, statement ...), files in "finFiles".
   The general ledger is worked out from those records, so it always matches them. */
import { collection, doc, setDoc, updateDoc, deleteDoc, onSnapshot, query, where, getDoc } from "../lib/firebase.js";

let C = null;        // what app.js shares: db, roles, helpers, state getters
let fin = [], finUnsub = null, finKey = "";
const T = {};        // tables on screen, for the Excel buttons
const ui = { rep: "spend", month: "", from: "", to: "", asof: "", acc: "", cc: "", sup: "", payTab: "run", stmtOpen: "", bankOpen: "", invForm: false, tinvForm: false, payForm: false };

export const DEFAULT_ACCOUNTS = [
  ["1000", "Bank", "Asset"], ["1100", "Debtors (Tharisa)", "Asset"], ["1200", "VAT input", "Asset"], ["1500", "Equipment and vehicles", "Asset"],
  ["2000", "Creditors (suppliers)", "Liability"], ["2100", "VAT output", "Liability"], ["2200", "PAYE payable", "Liability"], ["2210", "UIF payable", "Liability"],
  ["2220", "SDL payable", "Liability"], ["2300", "Salaries payable", "Liability"], ["3000", "Owner's equity", "Equity"],
  ["4000", "Sales – Tharisa", "Income"], ["4900", "Other income", "Income"],
  ["5000", "Spares and repairs", "Expense"], ["5100", "Consumables", "Expense"], ["5200", "PPE", "Expense"], ["5300", "Fuel and oil", "Expense"],
  ["5400", "Hire of equipment", "Expense"], ["5500", "Services and contractors", "Expense"], ["5600", "Transport", "Expense"], ["5900", "Other expenses", "Expense"],
  ["6000", "Salaries and wages", "Expense"], ["6010", "UIF (company)", "Expense"], ["6020", "SDL", "Expense"], ["6900", "Bank charges", "Expense"],
].map(([code, name, type]) => ({ code, name, type }));
const A = { bank: "1000", debtors: "1100", vatIn: "1200", creditors: "2000", vatOut: "2100", paye: "2200", uif: "2210", sdl: "2220", salPay: "2300", sales: "4000", wages: "6000", uifCo: "6010", sdlCo: "6020", spares: "5000" };

/* ---------- small helpers ---------- */
const H = () => C.h;
const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
const num = v => { if (typeof v === "number") return v; let s = String(v ?? "").trim(); if (!s) return NaN; let neg = /^\(.*\)$/.test(s) || /-\s*$/.test(s) || /\bDR$/i.test(s);
  s = s.replace(/\bCR$|\bDR$/i, "").replace(/[R\s()]/g, "").replace(/,(?=\d{3}(\D|$))/g, ""); s = s.replace(",", "."); let n = parseFloat(s.replace(/-$/, "")); if (isNaN(n)) return NaN; if (s.startsWith("-")) neg = false; return neg ? -Math.abs(n) : n; };
const norm = s => String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");
const ym = d => String(d || "").slice(0, 7);
const monthLabel = m => { if (!m) return ""; const [y, mo] = m.split("-"); return new Date(+y, +mo - 1, 1).toLocaleDateString("en-ZA", { month: "long", year: "numeric" }); };
const thisMonth = () => C.h.today().slice(0, 7);
const lastDay = m => { const [y, mo] = m.split("-").map(Number); return `${m}-${String(new Date(y, mo, 0).getDate()).padStart(2, "0")}`; };
const days = (a, b) => Math.round((new Date(b) - new Date(a)) / 864e5);
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const accs = () => (C.cfg().accounts && C.cfg().accounts.length ? C.cfg().accounts : DEFAULT_ACCOUNTS);
const accName = c => { const a = accs().find(x => x.code === c); return a ? `${a.code} ${a.name}` : c; };
const ccs = () => C.cfg().costCentres || C.COST_CENTRES;
const rate = () => C.vatRate();
const vatShould = (sub, rt = rate()) => r2((Number(sub) || 0) * rt / 100);
const byKind = k => fin.filter(r => r.kind === k);
const sup = s => String(s || "").trim().toLowerCase();

/* ---------- live data ---------- */
export function init(ctx) { C = ctx; }
export function subscribe() {
  const R = C.roles, key = R.isFin() || R.isMgmt() ? "all" : R.isPay() ? "pay" : R.isClock() ? "clock" : R.isSup() ? "sup:" + R.supArea() : "";
  if (key === finKey) return;
  finKey = key; if (finUnsub) { finUnsub(); finUnsub = null; } fin = [];
  if (!key) return;
  const col = collection(C.db, "fin");
  const q = key === "all" ? col : key === "pay" ? query(col, where("kind", "in", ["emp", "emprate", "clock", "payrun"]))
    : key === "clock" ? query(col, where("kind", "in", ["emp", "clock"])) : query(col, where("cc", "==", R.supArea()));
  finUnsub = onSnapshot(q, s => { fin = s.docs.map(d => ({ id: d.id, ...d.data() })); C.soft(); if (R.isFin()) syncFromPos(); maybeBackup(); }, e => console.warn(e));
}
export function stop() { if (finUnsub) finUnsub(); finUnsub = null; finKey = ""; fin = []; }
const save = (id, data) => setDoc(doc(C.db, "fin", id), { ...data, at: data.at || Date.now(), by: data.by || C.myName() }, { merge: true });

/* Supplier invoices and payments that went through a PO are kept in the books too (the same record, made once). */
let syncing = false;
async function syncFromPos() {
  if (syncing) return; syncing = true;
  try {
    for (const p of C.pos()) {
      if (p.invoiceNo && !fin.some(r => r.id === "inv-" + p.id)) await save("inv-" + p.id, poInvoice(p));
      if (p.paidDate && p.payRef && !fin.some(r => r.id === "pay-" + p.id)) await save("pay-" + p.id, poPayment(p));
    }
  } catch (e) { console.warn(e); }
  syncing = false;
}
export const poInvoice = p => { const total = r2(p.invoiceTotal), vat = r2(p.invoiceVat);
  return { kind: "inv", supplier: p.supplier, no: p.invoiceNo, date: p.invoiceDate || p.date, poNo: p.no, cc: p.costCentre, acc: A.spares, sub: r2(total - vat), vat, total, vatRate: p.vatRate,
    file: (p.files || {}).invoice ? { col: "poFiles", id: p.id + "-invoice", name: p.files.invoice } : null, by: p.history?.slice(-1)[0]?.by || "" }; };
export const poPayment = p => ({ kind: "pay", supplier: p.supplier, date: p.paidDate, amount: r2(p.paidAmount), ref: p.payRef, cc: p.costCentre,
  alloc: [{ inv: "inv-" + p.id, amt: r2(p.paidAmount) }], pop: (p.files || {}).pop ? { col: "poFiles", id: p.id + "-pop", name: p.files.pop } : null });

/* ---------- money owed ---------- */
const paidOn = (invId, upto) => r2(byKind("pay").filter(p => !upto || p.date <= upto).reduce((s, p) => s + (p.alloc || []).filter(a => a.inv === invId).reduce((x, a) => x + (Number(a.amt) || 0), 0), 0));
const owing = (i, upto) => r2(i.total - paidOn(i.id, upto));
const recOn = (t, upto) => r2((t.rec || []).filter(r => !upto || r.date <= upto).reduce((s, r) => s + (Number(r.amount) || 0), 0));
const tOwing = (t, upto) => r2(t.total - recOn(t, upto));
const unpaid = upto => byKind("inv").filter(i => (!upto || i.date <= upto) && owing(i, upto) > 0.009);

/* ---------- general ledger: worked out from the records ---------- */
function postings() {
  const E = [], add = (date, acc, dr, cr, desc, cc, src) => { if (r2(dr) || r2(cr)) E.push({ date, acc, dr: r2(dr), cr: r2(cr), desc, cc: cc || "", src }); };
  for (const i of byKind("inv")) { const d = `${i.supplier} invoice ${i.no}`;
    add(i.date, i.acc || A.spares, i.sub, 0, d, i.cc, i.id); add(i.date, A.vatIn, i.vat, 0, d, i.cc, i.id); add(i.date, A.creditors, 0, i.total, d, i.cc, i.id); }
  for (const p of byKind("pay")) { const d = `Paid ${p.supplier}, ref ${p.ref || "-"}`; add(p.date, A.creditors, p.amount, 0, d, p.cc, p.id); add(p.date, A.bank, 0, p.amount, d, p.cc, p.id); }
  for (const t of byKind("tinv")) { const d = `Tharisa invoice ${t.no}`;
    add(t.date, A.debtors, t.total, 0, d, t.cc, t.id); add(t.date, A.sales, 0, t.sub, d, t.cc, t.id); add(t.date, A.vatOut, 0, t.vat, d, t.cc, t.id);
    for (const r of t.rec || []) { const dd = `Received from Tharisa for ${t.no}, ref ${r.ref || "-"}`; add(r.date, A.bank, r.amount, 0, dd, t.cc, t.id); add(r.date, A.debtors, 0, r.amount, dd, t.cc, t.id); } }
  for (const b of byKind("bank")) (b.lines || []).forEach((l, i) => { if (l.a?.t !== "acc") return; const d = `Bank: ${l.desc}`;
    if (l.amt < 0) { add(l.d, l.a.acc, -l.amt, 0, d, l.a.cc, b.id + ":" + i); add(l.d, A.bank, 0, -l.amt, d, l.a.cc, b.id + ":" + i); }
    else { add(l.d, A.bank, l.amt, 0, d, l.a.cc, b.id + ":" + i); add(l.d, l.a.acc, 0, l.amt, d, l.a.cc, b.id + ":" + i); } });
  for (const p of byKind("payrun")) { const t = runTotals(p), d = `Payroll ${monthLabel(p.month)}`, dt = lastDay(p.month);
    add(dt, A.wages, t.gross, 0, d, "", p.id); add(dt, A.uifCo, t.uifEr, 0, d, "", p.id); add(dt, A.sdlCo, t.sdl, 0, d, "", p.id);
    add(dt, A.paye, 0, t.paye, d, "", p.id); add(dt, A.uif, 0, t.uif + t.uifEr, d, "", p.id); add(dt, A.sdl, 0, t.sdl, d, "", p.id); add(dt, A.salPay, 0, t.net, d, "", p.id); }
  for (const j of byKind("jrnl")) for (const l of j.lines || []) add(j.date, l.acc, l.dr, l.cr, j.desc, l.cc, j.id);
  return E.sort((a, b) => a.date.localeCompare(b.date));
}

/* ---------- tables with an Excel button ---------- */
function tbl(name, head, rows, opt = {}) {
  T[name] = { head, rows, title: opt.title || name };
  const money = new Set(opt.money || []), foot = opt.foot;
  const cell = (v, i) => money.has(i) ? `<td class="num">${v === "" || v == null ? "" : H().money(v)}</td>` : `<td>${H().esc(v ?? "")}</td>`;
  return `<div class="tbl"><table><thead><tr>${head.map((h, i) => `<th${money.has(i) ? ' class="num"' : ""}>${H().esc(h)}</th>`).join("")}</tr></thead><tbody>
  ${rows.length ? rows.map((r, ri) => `<tr${opt.rowAttr ? opt.rowAttr(ri) : ""}>${r.map(cell).join("")}</tr>`).join("") : `<tr><td colspan="${head.length}" class="muted">Nothing here yet.</td></tr>`}</tbody>
  ${foot ? `<tfoot><tr>${foot.map((v, i) => money.has(i) ? `<td class="num"><b>${v === "" ? "" : H().money(v)}</b></td>` : `<td><b>${H().esc(v)}</b></td>`).join("")}</tr></tfoot>` : ""}</table></div>`;
}
const xlsBtn = name => `<button type="button" data-b="xls" data-t="${name}">Excel</button>`;
function exportTable(name) {
  const t = T[name]; if (!t) return;
  const ws = XLSX.utils.aoa_to_sheet([[`TKR Operations – ${t.title}`], [], t.head, ...t.rows]);
  ws["!cols"] = t.head.map(h => ({ wch: Math.max(12, String(h).length + 2) }));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, t.title.slice(0, 31).replace(/[\\/?*[\]:]/g, "-"));
  XLSX.writeFile(wb, `TKR ${t.title.replace(/[\\/:*?"<>|]/g, "-")} ${H().today()}.xlsx`);
}
const head = (title, sub, right = "") => `<div class="row" style="justify-content:space-between;align-items:flex-end;margin-bottom:10px"><div><h2 style="margin:0">${title}</h2>${sub ? `<p class="muted" style="margin:4px 0 0">${sub}</p>` : ""}</div><div class="row">${right}</div></div>`;
const opt = (list, cur, blank) => (blank != null ? `<option value="">${blank}</option>` : "") + list.map(x => { const [v, l] = Array.isArray(x) ? x : [x, x]; return `<option value="${H().esc(v)}" ${String(v) === String(cur) ? "selected" : ""}>${H().esc(l)}</option>`; }).join("");
const supNames = () => [...new Set([...C.suppliers().map(s => s.name), ...fin.filter(r => r.supplier).map(r => r.supplier), ...C.pos().map(p => p.supplier)].filter(Boolean))].sort();
const fileBtn = f => f ? `<button type="button" class="sm" data-b="file" data-col="${f.col}" data-id="${H().esc(f.id)}">${H().esc(f.name || "File")}</button>` : "";
const monthPick = (id = "bMonth") => `<label class="dt">Month <input type="month" id="${id}" value="${ui.month || thisMonth()}"></label>`;

/* ======================================================================= views */
export function view(v) {
  try { return ({ inv: invView, pay: payView, bank: bankView, stmt: stmtView, tinv: tinvView, vat: vatView, reports: reportsView, payroll: payrollView, clock: clockView, assets: assetsView, backup: backupView })[v]?.() ?? ""; }
  catch (e) { console.warn(e); return `<div class="warn">This screen couldn't open: ${H().esc(e.message)}</div>`; }
}

/* ---------- supplier invoices ---------- */
function invView() {
  const R = C.roles, area = R.isSup() && !R.isFin() ? R.supArea() : "";
  let list = byKind("inv").filter(i => !area || i.cc === area);
  if (ui.sup) list = list.filter(i => i.supplier === ui.sup);
  list.sort((a, b) => b.date.localeCompare(a.date));
  const canAdd = R.isFin() || R.isSup();
  const rows = list.map(i => { const o = owing(i), w = Math.abs(i.vat - vatShould(i.sub, i.vatRate ?? rate())) > 0.99;
    return [H().fmtD(i.date), i.supplier, i.no, i.poNo || "", i.cc || "", i.sub, i.vat, i.total, o, o <= 0.009 ? "Paid" : o < i.total ? "Part paid" : "Not paid", w ? "VAT wrong" : ""]; });
  return head("Supplier invoices", area ? `Invoices for ${H().esc(area)}` : "Every supplier invoice, with what is still owed on it",
    `${canAdd ? `<button class="primary" data-b="invNew">Add an invoice</button>` : ""}${xlsBtn("inv")}`)
    + (ui.invForm ? invForm() : "")
    + `<div class="bar"><select id="bSup">${opt(supNames(), ui.sup, "All suppliers")}</select></div>`
    + tbl("inv", ["Date", "Supplier", "Invoice", "PO", "Cost centre", "Excl. VAT", "VAT", "Total", "Still owed", "Paid?", "Check"], rows,
      { money: [5, 6, 7, 8], title: "Supplier invoices", foot: ["", `${list.length} invoices`, "", "", "", r2(list.reduce((s, i) => s + i.sub, 0)), r2(list.reduce((s, i) => s + i.vat, 0)), r2(list.reduce((s, i) => s + i.total, 0)), r2(list.reduce((s, i) => s + owing(i), 0)), "", ""],
        rowAttr: ri => ` data-b="invOpen" data-id="${list[ri].id}" class="click"` })
    + (ui.invOpen ? invDetail(fin.find(r => r.id === ui.invOpen)) : "");
}
function invForm() {
  const R = C.roles, area = R.isSup() && !R.isFin() ? R.supArea() : "";
  return `<section class="card"><h3 style="margin-top:0">New supplier invoice</h3>
  <p class="muted">Invoices for a PO are captured on the PO itself. Use this for invoices without a PO.</p>
  <div class="form"><label>Supplier<input id="iSup" list="bSupList" maxlength="80"></label><datalist id="bSupList">${supNames().map(s => `<option value="${H().esc(s)}">`).join("")}</datalist>
  <label>Invoice number<input id="iNo" maxlength="40"></label><label>Invoice date<input id="iDate" type="date" value="${H().today()}"></label>
  <label>Cost centre<select id="iCc">${area ? `<option>${H().esc(area)}</option>` : opt(ccs(), "", "Choose")}</select></label>
  <label>Account<select id="iAcc">${opt(accs().filter(a => a.type === "Expense" || a.code === "1500").map(a => [a.code, `${a.code} ${a.name}`]), A.spares)}</select></label>
  <label>Total excl. VAT<input id="iSub" type="number" step="0.01" inputmode="decimal"></label><label>VAT on the invoice<input id="iVat" type="number" step="0.01" inputmode="decimal"></label>
  <label>Invoice (photo or PDF)<input id="iFile" type="file" accept="image/*,application/pdf"></label></div>
  <p class="muted" id="iChk"></p>
  <div class="row" style="justify-content:flex-end"><button class="ghost" data-b="invCancel">Cancel</button><button class="primary" data-b="invSave">Save invoice</button></div></section>`;
}
function invDetail(i) {
  if (!i) return "";
  const pays = byKind("pay").filter(p => (p.alloc || []).some(a => a.inv === i.id));
  return `<section class="card"><div class="row" style="justify-content:space-between"><h3 style="margin:0">${H().esc(i.supplier)} · invoice ${H().esc(i.no)}</h3><button class="ghost sm" data-b="invClose">Close</button></div>
  <div class="kv"><div><span>Date</span><b>${H().fmtD(i.date)}</b></div><div><span>Total</span><b>${H().money(i.total)}</b></div><div><span>Still owed</span><b>${H().money(owing(i))}</b></div>
  <div><span>Account</span><b>${H().esc(accName(i.acc))}</b></div><div><span>Captured by</span><b>${H().esc(i.by || "")}</b></div></div>
  ${Math.abs(i.vat - vatShould(i.sub, i.vatRate ?? rate())) > 0.99 ? `<div class="warn">VAT on this invoice is ${H().money(i.vat)}; at ${i.vatRate ?? rate()}% it should be ${H().money(vatShould(i.sub, i.vatRate ?? rate()))}.</div>` : ""}
  <div class="row">${fileBtn(i.file)}</div>
  <h3>Payments</h3>${pays.length ? pays.map(p => `<div class="file"><span>${H().fmtD(p.date)} · ${H().money((p.alloc.find(a => a.inv === i.id) || {}).amt)} · ref ${H().esc(p.ref)}</span>${p.pop ? fileBtn(p.pop) : `<span class="flag">No proof of payment</span>`}</div>`).join("") : `<p class="muted">Not paid yet.</p>`}
  ${C.roles.isFin() && !i.poNo ? `<div class="row" style="justify-content:flex-end;margin-top:10px"><button class="danger sm" data-b="invDel" data-id="${i.id}">Delete this invoice</button></div>` : ""}</section>`;
}

/* ---------- payments ---------- */
function payView() {
  const R = C.roles, area = R.isSup() && !R.isFin() ? R.supArea() : "";
  let list = byKind("pay").filter(p => !area || p.cc === area).sort((a, b) => b.date.localeCompare(a.date));
  if (ui.sup) list = list.filter(p => p.supplier === ui.sup);
  const rows = list.map(p => [H().fmtD(p.date), p.supplier, p.ref || "", (p.alloc || []).map(a => fin.find(r => r.id === a.inv)?.no || "").filter(Boolean).join(", "), p.amount, p.pop ? "Yes" : "No", p.bank ? "Yes" : "No"]);
  const noPop = list.filter(p => !p.pop);
  return head("Payments", "Every payment to a supplier, with its reference and proof of payment", `${R.isFin() ? `<button class="primary" data-b="payNew">Record a payment</button>` : ""}${xlsBtn("pay")}`)
    + (ui.payForm ? payForm() : "")
    + (noPop.length ? `<div class="info">${noPop.length} payment${noPop.length > 1 ? "s have" : " has"} no proof of payment yet. Tap the payment to upload it.</div>` : "")
    + `<div class="bar"><select id="bSup">${opt(supNames(), ui.sup, "All suppliers")}</select></div>`
    + tbl("pay", ["Date", "Supplier", "Reference", "Invoices", "Amount", "Proof of payment", "On bank statement"], rows,
      { money: [4], title: "Payments", foot: ["", `${list.length} payments`, "", "", r2(list.reduce((s, p) => s + p.amount, 0)), "", ""], rowAttr: ri => ` data-b="payOpen" data-id="${list[ri].id}" class="click"` })
    + (ui.payOpen ? payDetail(fin.find(r => r.id === ui.payOpen)) : "");
}
function payForm() {
  const open = unpaid().sort((a, b) => a.supplier.localeCompare(b.supplier) || a.date.localeCompare(b.date));
  return `<section class="card"><h3 style="margin-top:0">Record a payment</h3>
  <p class="muted">Tick the invoices this payment is for. Payments for a PO can also be captured on the PO.</p>
  <div class="form"><label>Supplier<select id="pSup">${opt([...new Set(open.map(i => i.supplier))], ui.paySup || "", "Choose")}</select></label>
  <label>Date paid<input id="pDate" type="date" value="${H().today()}"></label><label>Payment reference<input id="pRef" maxlength="60"></label>
  <label>Proof of payment<input id="pFile" type="file" accept="image/*,application/pdf"></label></div>
  ${ui.paySup ? `<div class="files" style="margin-top:10px">${open.filter(i => i.supplier === ui.paySup).map(i => `<label class="file"><span><input type="checkbox" data-pinv="${i.id}" data-amt="${owing(i)}" checked> Invoice ${H().esc(i.no)} · ${H().fmtD(i.date)}</span><b>${H().money(owing(i))}</b></label>`).join("") || `<p class="muted">Nothing owed to this supplier.</p>`}</div>` : ""}
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="ghost" data-b="payCancel">Cancel</button><button class="primary" data-b="paySave">Save payment</button></div></section>`;
}
function payDetail(p) {
  if (!p) return "";
  const canPop = C.roles.isFin() || (C.roles.isSup() && p.cc === C.roles.supArea());
  return `<section class="card"><div class="row" style="justify-content:space-between"><h3 style="margin:0">Payment to ${H().esc(p.supplier)} · ${H().money(p.amount)}</h3><button class="ghost sm" data-b="payClose">Close</button></div>
  <div class="kv"><div><span>Date</span><b>${H().fmtD(p.date)}</b></div><div><span>Reference</span><b>${H().esc(p.ref || "")}</b></div><div><span>Recorded by</span><b>${H().esc(p.by || "")}</b></div>
  <div><span>Invoices</span><b>${(p.alloc || []).map(a => { const i = fin.find(r => r.id === a.inv); return i ? `${H().esc(i.no)} (${H().money(a.amt)})` : ""; }).join(", ")}</b></div></div>
  <div class="row">${p.pop ? fileBtn(p.pop) : `<span class="flag">No proof of payment yet</span>`}</div>
  ${canPop && !p.pop ? `<div class="form" style="margin-top:10px"><label>Upload proof of payment<input type="file" accept="image/*,application/pdf" data-bpop="${p.id}"></label></div>` : ""}
  ${C.roles.isFin() && !p.id.startsWith("pay-TKR") ? `<div class="row" style="justify-content:flex-end;margin-top:10px"><button class="danger sm" data-b="payDel" data-id="${p.id}">Delete this payment</button></div>` : ""}</section>`;
}

/* ---------- bank statements ---------- */
function bankView() {
  const banks = byKind("bank").sort((a, b) => (b.to || "").localeCompare(a.to || ""));
  const b = banks.find(x => x.id === ui.bankOpen);
  return head("Bank statements", "Upload the bank statement (CSV or Excel from the bank). Payments and receipts are matched to invoices by reference and amount.",
    C.roles.isFin() ? `<label class="btn primary">Upload bank statement<input type="file" id="bBankFile" accept=".csv,.xlsx,.xls" hidden></label>` : "")
    + (b ? bankDetail(b) : tbl("banks", ["Statement", "From", "To", "Lines", "Matched", "Still to allocate"], banks.map(x => [x.name, H().fmtD(x.from), H().fmtD(x.to), x.lines.length, x.lines.filter(l => l.a).length, x.lines.filter(l => !l.a).length]),
      { title: "Bank statements", rowAttr: ri => ` data-b="bankOpen" data-id="${banks[ri].id}" class="click"` }));
}
function bankDetail(b) {
  const open = unpaid(), topen = byKind("tinv").filter(t => tOwing(t) > 0.009), fn = C.roles.isFin();
  const rows = b.lines.map((l, i) => {
    let what = "";
    if (l.a?.t === "pay") { const p = fin.find(r => r.id === l.a.id); what = p ? `Payment to ${H().esc(p.supplier)} (${H().esc(p.ref || "")})` : "Payment"; }
    else if (l.a?.t === "tinv") { const t = fin.find(r => r.id === l.a.id); what = t ? `Tharisa invoice ${H().esc(t.no)}` : "Tharisa invoice"; }
    else if (l.a?.t === "acc") what = H().esc(accName(l.a.acc));
    const pick = !l.a && fn ? `<select data-balloc="${i}"><option value="">Allocate to…</option>${l.amt < 0
      ? `<optgroup label="Supplier invoice">${open.map(x => `<option value="inv:${x.id}">${H().esc(x.supplier)} · ${H().esc(x.no)} · owed ${H().money(owing(x))}</option>`).join("")}</optgroup>`
      : `<optgroup label="Tharisa invoice">${topen.map(t => `<option value="tinv:${t.id}">${H().esc(t.no)} · owed ${H().money(tOwing(t))}</option>`).join("")}</optgroup>`}
      <optgroup label="Account">${accs().map(a => `<option value="acc:${a.code}">${H().esc(a.code + " " + a.name)}</option>`).join("")}</optgroup></select>` : "";
    return `<tr class="${l.a ? "" : "unm"}"><td>${H().fmtD(l.d)}</td><td>${H().esc(l.desc)}</td><td class="num">${l.amt < 0 ? H().money(-l.amt) : ""}</td><td class="num">${l.amt > 0 ? H().money(l.amt) : ""}</td><td>${what || pick || `<span class="flag">Not allocated</span>`}${l.a && fn ? ` <button class="ghost sm" data-b="bankUn" data-i="${i}" aria-label="Undo">✕</button>` : ""}</td></tr>`;
  }).join("");
  T.bank = { title: "Bank statement " + b.name, head: ["Date", "Description", "Money out", "Money in", "Allocated to"], rows: b.lines.map(l => [H().fmtD(l.d), l.desc, l.amt < 0 ? -l.amt : "", l.amt > 0 ? l.amt : "", l.a ? (l.a.t === "acc" ? accName(l.a.acc) : l.a.t === "pay" ? "Supplier payment" : "Tharisa invoice") : "Not allocated"]) };
  const un = b.lines.filter(l => !l.a).length;
  return `<div class="row" style="justify-content:space-between;margin-bottom:8px"><button class="ghost sm" data-b="bankBack">‹ All statements</button><div class="row">${xlsBtn("bank")}${fn ? `<button class="danger sm" data-b="bankDel">Delete statement</button>` : ""}</div></div>
  <h3>${H().esc(b.name)} · ${H().fmtD(b.from)} to ${H().fmtD(b.to)}</h3>
  <p class="${un ? "flag" : "muted"}">${un ? `${un} line${un > 1 ? "s" : ""} still to allocate (shown in red).` : "Every line is allocated."}</p>
  <div class="tbl"><table><thead><tr><th>Date</th><th>Description</th><th class="num">Money out</th><th class="num">Money in</th><th>Allocated to</th></tr></thead><tbody>${rows}</tbody></table></div>`;
}

/* reading a bank or supplier statement: CSV or Excel, the columns are found by their headings */
async function readSheet(file) {
  const buf = await file.arrayBuffer(), wb = XLSX.read(buf, { type: "array", cellDates: false });
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: "" });
  let hi = rows.findIndex(r => r.some(c => /date/i.test(String(c))) && r.some(c => /amount|debit|credit|withdraw|deposit|balance/i.test(String(c))));
  if (hi < 0) throw new Error("No heading row with Date and Amount (or Debit / Credit) was found in the file.");
  const h = rows[hi].map(c => String(c).toLowerCase().trim()), col = re => h.findIndex(x => re.test(x));
  const c = { d: col(/date/), desc: col(/desc|detail|narr|particular|transaction|memo/), ref: col(/ref|doc|invoice|number|^no\b/), amt: col(/^amount|amount$|^amount \(|value/),
    dr: col(/debit|^dr\b|withdraw|money out|paid out/), cr: col(/credit|^cr\b|deposit|money in|paid in/) };
  return { c, rows: rows.slice(hi + 1).filter(r => r.some(x => String(x).trim() !== "")) };
}
function toDate(v) {
  if (typeof v === "number" && v > 20000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 864e5)); return d.toISOString().slice(0, 10); }
  const s = String(v || "").trim(); let m;
  if ((m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/))) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
  if ((m = s.match(/^(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{2,4})/))) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  const mo = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
  if ((m = s.match(/^(\d{1,2})\s*([a-z]{3})[a-z]*\s*(\d{2,4})?/i)) && mo.includes(m[2].toLowerCase())) return `${m[3] ? (m[3].length === 2 ? "20" + m[3] : m[3]) : new Date().getFullYear()}-${String(mo.indexOf(m[2].toLowerCase()) + 1).padStart(2, "0")}-${m[1].padStart(2, "0")}`;
  return "";
}
async function uploadBank(file) {
  const { c, rows } = await readSheet(file);
  const lines = rows.map(r => { const d = toDate(r[c.d]); let amt;
    if (c.amt >= 0 && !isNaN(num(r[c.amt]))) amt = num(r[c.amt]); else amt = (num(r[c.cr]) || 0) - Math.abs(num(r[c.dr]) || 0);
    return { d, desc: [c.desc >= 0 ? r[c.desc] : "", c.ref >= 0 && c.ref !== c.desc ? r[c.ref] : ""].map(x => String(x).trim()).filter(Boolean).join(" · "), amt: r2(amt), a: null };
  }).filter(l => l.d && l.amt);
  if (!lines.length) throw new Error("No lines with a date and an amount were found.");
  const id = "bank-" + uid(), ds = lines.map(l => l.d).sort();
  const made = await autoAllocate(id, lines);
  await save(id, { kind: "bank", name: file.name.replace(/\.[^.]+$/, ""), from: ds[0], to: ds[ds.length - 1], lines });
  ui.bankOpen = id; H().toast(`${lines.length} lines read. ${lines.filter(l => l.a).length} matched${made ? `, ${made} payment${made > 1 ? "s" : ""} recorded from the statement` : ""}.`);
}
/* matching: a payment with the same amount and its reference in the description; then an unpaid invoice of that amount
   whose number or supplier name is in the description; money in: a Tharisa invoice of that amount */
async function autoAllocate(bankId, lines) {
  const usedPay = new Set(byKind("bank").flatMap(b => b.lines.filter(l => l.a?.t === "pay").map(l => l.a.id)));
  const taken = new Set(); let made = 0;
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i], D = norm(l.desc), A0 = Math.abs(l.amt);
    if (l.amt < 0) {
      const pays = byKind("pay").filter(p => !p.bank && !usedPay.has(p.id) && !taken.has(p.id) && Math.abs(p.amount - A0) < 0.01);
      let p = pays.find(x => x.ref && norm(x.ref).length >= 3 && D.includes(norm(x.ref))) || (pays.length === 1 ? pays[0] : null);
      if (p) { l.a = { t: "pay", id: p.id }; taken.add(p.id); await save(p.id, { bank: `${bankId}:${i}` }); continue; }
      const inv = unpaid().filter(x => !taken.has(x.id) && Math.abs(owing(x) - A0) < 0.01);
      const hit = inv.find(x => norm(x.no).length >= 3 && D.includes(norm(x.no))) || inv.find(x => D.includes(norm(x.supplier.split(/\s+/)[0]))) || (inv.length === 1 ? inv[0] : null);
      if (hit) { const pid = "pay-" + uid(); taken.add(hit.id);
        await save(pid, { kind: "pay", supplier: hit.supplier, date: l.d, amount: A0, ref: l.desc.slice(0, 60), cc: hit.cc || "", alloc: [{ inv: hit.id, amt: A0 }], pop: null, bank: `${bankId}:${i}`, fromBank: true });
        l.a = { t: "pay", id: pid }; made++; }
    } else {
      const ts = byKind("tinv").filter(t => !taken.has(t.id) && Math.abs(tOwing(t) - l.amt) < 0.01);
      const t = ts.find(x => norm(x.no).length >= 3 && D.includes(norm(x.no))) || (ts.length === 1 ? ts[0] : null);
      if (t) { taken.add(t.id); await save(t.id, { rec: [...(t.rec || []), { date: l.d, amount: l.amt, ref: l.desc.slice(0, 60), bank: `${bankId}:${i}` }] }); l.a = { t: "tinv", id: t.id }; }
    }
  }
  return made;
}
async function allocateLine(i, val) {
  const b = fin.find(r => r.id === ui.bankOpen); if (!b || !val) return;
  const lines = JSON.parse(JSON.stringify(b.lines)), l = lines[i], [t, ref] = val.split(":");
  if (t === "acc") l.a = { t: "acc", acc: ref, cc: "" };
  else if (t === "inv") { const inv = fin.find(r => r.id === ref), A0 = Math.abs(l.amt), pid = "pay-" + uid();
    await save(pid, { kind: "pay", supplier: inv.supplier, date: l.d, amount: A0, ref: l.desc.slice(0, 60), cc: inv.cc || "", alloc: [{ inv: inv.id, amt: Math.min(A0, owing(inv)) }], pop: null, bank: `${b.id}:${i}`, fromBank: true });
    l.a = { t: "pay", id: pid }; }
  else if (t === "tinv") { const tv = fin.find(r => r.id === ref); await save(tv.id, { rec: [...(tv.rec || []), { date: l.d, amount: l.amt, ref: l.desc.slice(0, 60), bank: `${b.id}:${i}` }] }); l.a = { t: "tinv", id: tv.id }; }
  await save(b.id, { lines }); H().toast("Allocated");
}
async function unallocate(i) {
  const b = fin.find(r => r.id === ui.bankOpen); if (!b) return;
  const lines = JSON.parse(JSON.stringify(b.lines)), l = lines[i], key = `${b.id}:${i}`;
  if (l.a?.t === "pay") { const p = fin.find(r => r.id === l.a.id); if (p?.fromBank) await deleteDoc(doc(C.db, "fin", p.id)); else if (p) await updateDoc(doc(C.db, "fin", p.id), { bank: "" }); }
  if (l.a?.t === "tinv") { const t = fin.find(r => r.id === l.a.id); if (t) await save(t.id, { rec: (t.rec || []).filter(r => r.bank !== key) }); }
  l.a = null; await save(b.id, { lines });
}

/* ---------- supplier statements ---------- */
function stmtView() {
  const st = byKind("stmt").sort((a, b) => (b.date || "").localeCompare(a.date || ""));
  const s = st.find(x => x.id === ui.stmtOpen);
  if (s) return stmtDetail(s);
  return head("Supplier statements", "Upload a supplier's statement (CSV or Excel). Each line is checked against our invoices and payments, and every difference is listed with its reason.")
    + (C.roles.isFin() ? `<section class="card"><div class="form"><label>Supplier<input id="sSup" list="bSupList2" maxlength="80"></label><datalist id="bSupList2">${supNames().map(x => `<option value="${H().esc(x)}">`).join("")}</datalist>
      <label>Statement date<input id="sDate" type="date" value="${H().today()}"></label><label>Statement (CSV or Excel)<input id="sFile" type="file" accept=".csv,.xlsx,.xls"></label></div>
      <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-b="stmtUp">Check the statement</button></div></section>` : "")
    + tbl("stmts", ["Supplier", "Statement date", "Their balance", "Our balance", "Difference"], st.map(x => { const r = recon(x); return [x.supplier, H().fmtD(x.date), r.theirs, r.ours, r2(r.theirs - r.ours)]; }),
      { money: [2, 3, 4], title: "Supplier statements", rowAttr: ri => ` data-b="stmtOpen" data-id="${st[ri].id}" class="click"` });
}
function recon(s) {
  const S = sup(s.supplier), I = byKind("inv").filter(i => sup(i.supplier) === S && i.date <= s.date), P = byKind("pay").filter(p => sup(p.supplier) === S && p.date <= s.date);
  const usedI = new Set(), usedP = new Set(), out = [];
  for (const l of s.lines) { const t = norm(l.ref + " " + l.desc);
    if (l.amt > 0) {
      const i = I.find(x => !usedI.has(x.id) && norm(x.no).length >= 2 && (norm(l.ref) === norm(x.no) || t.includes(norm(x.no))));
      if (i) { usedI.add(i.id); if (Math.abs(i.total - l.amt) > 0.009) out.push({ l, why: "Amount difference", ours: i.total, theirs: l.amt, diff: r2(l.amt - i.total), our: `Invoice ${i.no}` }); }
      else out.push({ l, why: "Invoice on their statement, missing on our side", ours: 0, theirs: l.amt, diff: l.amt });
    } else {
      const A0 = -l.amt, cand = P.filter(p => !usedP.has(p.id) && Math.abs(p.amount - A0) < 0.01);
      const p = cand.find(x => x.ref && t.includes(norm(x.ref))) || cand.find(x => Math.abs(days(x.date, l.d || x.date)) <= 10) || cand[0];
      if (p) usedP.add(p.id);
      else out.push({ l, why: /CREDIT|CRN|CN/.test(t) ? "Credit note on their side, not on ours" : "Payment on their side, not on ours", ours: 0, theirs: l.amt, diff: l.amt });
    }
  }
  for (const i of I) if (!usedI.has(i.id)) out.push({ l: { d: i.date, ref: i.no, desc: "" }, why: "Invoice on our side, not on their statement", ours: i.total, theirs: 0, diff: -i.total });
  for (const p of P) if (!usedP.has(p.id)) out.push({ l: { d: p.date, ref: p.ref, desc: "" }, why: "Payment not yet on their side", ours: -p.amount, theirs: 0, diff: p.amount });
  const theirs = r2(s.lines.reduce((a, l) => a + l.amt, 0)), ours = r2(I.reduce((a, i) => a + i.total, 0) - P.reduce((a, p) => a + p.amount, 0));
  return { out, theirs, ours };
}
function stmtDetail(s) {
  const r = recon(s);
  return `<div class="row" style="justify-content:space-between;margin-bottom:8px"><button class="ghost sm" data-b="stmtBack">‹ All statements</button><div class="row">${xlsBtn("recon")}${C.roles.isFin() ? `<button class="danger sm" data-b="stmtDel">Delete</button>` : ""}</div></div>
  <h2 style="margin:6px 0">${H().esc(s.supplier)} · statement ${H().fmtD(s.date)}</h2>
  <div class="kv"><div><span>Their balance</span><b>${H().money(r.theirs)}</b></div><div><span>Our balance</span><b>${H().money(r.ours)}</b></div><div><span>Difference</span><b class="${Math.abs(r.theirs - r.ours) > 0.009 ? "flag" : ""}">${H().money(r.theirs - r.ours)}</b></div><div><span>Lines on statement</span><b>${s.lines.length}</b></div></div>
  ${r.out.length ? "" : `<div class="info">Everything matches.</div>`}`
  + tbl("recon", ["Date", "Reference", "Reason", "On their statement", "On our side", "Difference"], r.out.map(x => [H().fmtD(x.l.d), x.l.ref || x.l.desc || "", x.why, x.theirs, x.ours, x.diff]),
    { money: [3, 4, 5], title: `Reconciliation ${s.supplier} ${s.date}`, foot: ["", "", "Total of differences", "", "", r2(r.out.reduce((a, x) => a + x.diff, 0))] });
}
async function uploadStmt() {
  const supplier = ($("sSup")?.value || "").trim(), date = $("sDate")?.value, f = $("sFile")?.files[0];
  if (!supplier || !date || !f) { H().toast("Fill in the supplier, the statement date and choose the file."); return; }
  const { c, rows } = await readSheet(f);
  const lines = rows.map(r => { let amt = c.amt >= 0 && !isNaN(num(r[c.amt])) ? num(r[c.amt]) : (Math.abs(num(r[c.dr]) || 0) - Math.abs(num(r[c.cr]) || 0));
    return { d: toDate(r[c.d]), ref: c.ref >= 0 ? String(r[c.ref]).trim() : "", desc: c.desc >= 0 ? String(r[c.desc]).trim() : "", amt: r2(amt) }; })
    .filter(l => l.amt && !/opening|balance b\/f|brought forward/i.test(l.desc + l.ref));
  if (!lines.length) throw new Error("No lines with an amount were found.");
  const id = "stmt-" + uid(); await save(id, { kind: "stmt", supplier, date, name: f.name, lines }); ui.stmtOpen = id; H().toast(`${lines.length} lines checked.`);
}

/* ---------- Tharisa invoices ---------- */
function tinvView() {
  const list = byKind("tinv").sort((a, b) => b.date.localeCompare(a.date));
  return head("Tharisa invoices", "Our invoices to Tharisa, kept apart from supplier invoices", `${C.roles.isFin() ? `<button class="primary" data-b="tinvNew">Add a Tharisa invoice</button>` : ""}${xlsBtn("tinv")}`)
    + (ui.tinvForm ? `<section class="card"><h3 style="margin-top:0">New Tharisa invoice</h3><div class="form">
      <label>Invoice number<input id="tNo" maxlength="40"></label><label>Invoice date<input id="tDate" type="date" value="${H().today()}"></label>
      <label>What for<input id="tDesc" maxlength="120" placeholder="e.g. Drilling November 2026"></label><label>Cost centre<select id="tCc">${opt(ccs(), "", "Choose")}</select></label>
      <label>Total excl. VAT<input id="tSub" type="number" step="0.01" inputmode="decimal"></label><label>VAT<input id="tVat" type="number" step="0.01" inputmode="decimal"></label>
      <label>Invoice (PDF or photo)<input id="tFile" type="file" accept="image/*,application/pdf"></label></div>
      <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="ghost" data-b="tinvCancel">Cancel</button><button class="primary" data-b="tinvSave">Save invoice</button></div></section>` : "")
    + tbl("tinv", ["Date", "Invoice", "What for", "Cost centre", "Excl. VAT", "VAT", "Total", "Received", "Still owed", "Check"],
      list.map(t => [H().fmtD(t.date), t.no, t.desc || "", t.cc || "", t.sub, t.vat, t.total, recOn(t), tOwing(t), Math.abs(t.vat - vatShould(t.sub)) > 0.99 ? "VAT wrong" : ""]),
      { money: [4, 5, 6, 7, 8], title: "Tharisa invoices", foot: ["", `${list.length} invoices`, "", "", r2(list.reduce((s, t) => s + t.sub, 0)), r2(list.reduce((s, t) => s + t.vat, 0)), r2(list.reduce((s, t) => s + t.total, 0)), r2(list.reduce((s, t) => s + recOn(t), 0)), r2(list.reduce((s, t) => s + tOwing(t), 0)), ""],
        rowAttr: ri => ` data-b="tinvOpen" data-id="${list[ri].id}" class="click"` })
    + (ui.tinvOpen ? tinvDetail(fin.find(r => r.id === ui.tinvOpen)) : "");
}
function tinvDetail(t) {
  if (!t) return "";
  return `<section class="card"><div class="row" style="justify-content:space-between"><h3 style="margin:0">Tharisa invoice ${H().esc(t.no)} · ${H().money(t.total)}</h3><button class="ghost sm" data-b="tinvClose">Close</button></div>
  <div class="row" style="margin:8px 0">${fileBtn(t.file)}</div>
  <h3>Money received</h3>${(t.rec || []).map(r => `<div class="file"><span>${H().fmtD(r.date)} · ref ${H().esc(r.ref || "")}${r.bank ? " · from bank statement" : ""}</span><b>${H().money(r.amount)}</b></div>`).join("") || `<p class="muted">Nothing received yet. It is matched when the bank statement is uploaded, or record it here.</p>`}
  ${C.roles.isFin() && tOwing(t) > 0.009 ? `<div class="form" style="margin-top:10px"><label>Date received<input id="rDate" type="date" value="${H().today()}"></label><label>Amount<input id="rAmt" type="number" step="0.01" value="${tOwing(t)}"></label><label>Reference<input id="rRef" maxlength="60"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-b="tinvRec" data-id="${t.id}">Record money received</button></div>` : ""}
  ${C.roles.isFin() && !(t.rec || []).length ? `<div class="row" style="justify-content:flex-end;margin-top:10px"><button class="danger sm" data-b="tinvDel" data-id="${t.id}">Delete this invoice</button></div>` : ""}</section>`;
}

/* ---------- VAT ---------- */
function vatView() {
  const m = ui.month || thisMonth(), inv = byKind("inv").filter(i => ym(i.date) === m), tv = byKind("tinv").filter(t => ym(t.date) === m);
  const out = r2(tv.reduce((s, t) => s + t.vat, 0)), inp = r2(inv.reduce((s, i) => s + i.vat, 0)), due = r2(out - inp);
  const wrong = [...inv.map(i => ({ k: "Supplier invoice", who: i.supplier, no: i.no, sub: i.sub, vat: i.vat, rt: i.vatRate ?? rate() })), ...tv.map(t => ({ k: "Tharisa invoice", who: "Tharisa", no: t.no, sub: t.sub, vat: t.vat, rt: rate() }))]
    .filter(x => Math.abs(x.vat - vatShould(x.sub, x.rt)) > 0.99);
  T.vatsum = { title: `VAT schedule ${monthLabel(m)}`, head: ["", "Amount"], rows: [["Output VAT (Tharisa invoices)", out], ["Input VAT (supplier invoices)", inp], [due >= 0 ? "VAT payable to SARS" : "VAT refund due from SARS", Math.abs(due)]] };
  return head("VAT schedule", `Output VAT on Tharisa invoices minus input VAT on supplier invoices, by invoice date. VAT rate ${rate()}%.`, `${monthPick()}${xlsBtn("vatsum")}`)
    + `<div class="kv big"><div><span>Output VAT (Tharisa)</span><b>${H().money(out)}</b></div><div><span>Input VAT (suppliers)</span><b>${H().money(inp)}</b></div><div><span>${due >= 0 ? "VAT payable" : "VAT refund due"}</span><b class="gold">${H().money(Math.abs(due))}</b></div></div>`
    + `<h3>Invoices with VAT mistakes</h3>` + (wrong.length ? tbl("vatwrong", ["Invoice", "From", "Number", "Excl. VAT", "VAT on invoice", "VAT should be", "Difference"], wrong.map(x => [x.k, x.who, x.no, x.sub, x.vat, vatShould(x.sub, x.rt), r2(x.vat - vatShould(x.sub, x.rt))]), { money: [3, 4, 5, 6], title: `VAT mistakes ${monthLabel(m)}` }) : `<p class="muted">No VAT mistakes this month.</p>`)
    + `<h3>Output VAT · Tharisa invoices</h3>` + tbl("vatout", ["Date", "Invoice", "Excl. VAT", "VAT", "Total"], tv.map(t => [H().fmtD(t.date), t.no, t.sub, t.vat, t.total]), { money: [2, 3, 4], title: `Output VAT ${monthLabel(m)}`, foot: ["", "Total", r2(tv.reduce((s, t) => s + t.sub, 0)), out, r2(tv.reduce((s, t) => s + t.total, 0))] })
    + `<h3>Input VAT · supplier invoices</h3>` + tbl("vatin", ["Date", "Supplier", "Invoice", "Excl. VAT", "VAT", "Total"], inv.map(i => [H().fmtD(i.date), i.supplier, i.no, i.sub, i.vat, i.total]), { money: [3, 4, 5], title: `Input VAT ${monthLabel(m)}`, foot: ["", "", "Total", r2(inv.reduce((s, i) => s + i.sub, 0)), inp, r2(inv.reduce((s, i) => s + i.total, 0))] });
}

/* ---------- reports ---------- */
const REPORTS = [["spend", "Spend per supplier"], ["age", "Age analysis"], ["month", "Invoices for the month"], ["monthly", "Monthly report"], ["tb", "Trial balance"], ["gl", "General ledger"], ["openpo", "Open POs"], ["payroll", "Payroll"], ["assets", "Asset register"]];
function reportsView() {
  const r = ui.rep;
  const chips = `<div class="bar">${REPORTS.filter(([k]) => k !== "payroll" || C.roles.isPay() || C.roles.isMgmt() || C.roles.isAdmin()).map(([k, l]) => `<button class="chip" data-b="rep" data-k="${k}" aria-pressed="${k === r}">${l}</button>`).join("")}</div>`;
  return `<h2 style="margin:0 0 10px">Reports</h2>` + chips + (({ spend: repSpend, age: repAge, month: repMonth, monthly: repMonthly, tb: repTb, gl: repGl, openpo: repOpenPo, payroll: repPayroll, assets: () => assetsView(true) })[r] || repSpend)();
}
const range = () => { const to = ui.to || H().today(), from = ui.from || `${to.slice(0, 4)}-03-01`; return [from, to]; };
const rangePick = () => { const [f, t] = range(); return `<label class="dt">From <input type="date" id="bFrom" value="${f}"></label><label class="dt">To <input type="date" id="bTo" value="${t}"></label>`; };
function repSpend() {
  const [f, t] = range(), S = {};
  const g = n => S[sup(n)] ||= { name: n, pos: 0, poAmt: 0, inv: 0, paid: 0 };
  C.pos().filter(p => p.status !== "Rejected" && p.date >= f && p.date <= t).forEach(p => { const x = g(p.supplier); x.pos++; x.poAmt += p.total; });
  byKind("inv").filter(i => i.date >= f && i.date <= t).forEach(i => { g(i.supplier).inv += i.total; });
  byKind("pay").filter(p => p.date >= f && p.date <= t).forEach(p => { g(p.supplier).paid += p.amount; });
  const rows = Object.values(S).sort((a, b) => b.inv - a.inv).map(x => [x.name, x.pos, r2(x.poAmt), r2(x.inv), r2(x.paid)]);
  return head("Spend per supplier", `${H().fmtD(f)} to ${H().fmtD(t)}, amounts incl. VAT`, `${rangePick()}${xlsBtn("spend")}`)
    + tbl("spend", ["Supplier", "POs", "Ordered", "Invoiced", "Paid"], rows, { money: [2, 3, 4], title: `Spend per supplier ${f} to ${t}`, foot: ["Total", rows.reduce((s, r) => s + r[1], 0), r2(rows.reduce((s, r) => s + r[2], 0)), r2(rows.reduce((s, r) => s + r[3], 0)), r2(rows.reduce((s, r) => s + r[4], 0))] });
}
function repAge() {
  const asof = ui.asof || H().today(), B = ["Current", "30 days", "60 days", "90 days", "120+ days"], S = {};
  const bucket = d => d < 30 ? 0 : d < 60 ? 1 : d < 90 ? 2 : d < 120 ? 3 : 4;
  const det = unpaid(asof).map(i => { const d = days(i.date, asof), o = owing(i, asof); (S[i.supplier] ||= [0, 0, 0, 0, 0])[bucket(d)] += o; return [i.supplier, i.no, H().fmtD(i.date), d, o, B[bucket(d)]]; }).sort((a, b) => b[3] - a[3]);
  const rows = Object.entries(S).map(([n, v]) => [n, ...v.map(r2), r2(v.reduce((a, b) => a + b, 0))]).sort((a, b) => b[6] - a[6]);
  const tot = [0, 1, 2, 3, 4, 5].map(k => r2(rows.reduce((s, r) => s + r[k + 1], 0)));
  return head("Age analysis", `Unpaid supplier invoices as at ${H().fmtD(asof)}, by how long they have been sitting`, `<label class="dt">As at <input type="date" id="bAsof" value="${asof}"></label>${xlsBtn("age")}${xlsBtn("agedet").replace("Excel", "Excel (each invoice)")}`)
    + tbl("age", ["Supplier", ...B, "Total owed"], rows, { money: [1, 2, 3, 4, 5, 6], title: `Age analysis ${asof}`, foot: ["Total", ...tot] })
    + `<h3>Each unpaid invoice</h3>` + tbl("agedet", ["Supplier", "Invoice", "Date", "Days", "Owed", "Age"], det, { money: [4], title: `Unpaid invoices ${asof}` });
}
function repMonth() {
  const m = ui.month || thisMonth(), tv = byKind("tinv").filter(t => ym(t.date) === m), inv = byKind("inv").filter(i => ym(i.date) === m);
  return head("Invoices for the month", monthLabel(m), monthPick())
    + `<div class="two"><div><h3>Tharisa invoices (income) ${xlsBtn("mt")}</h3>` + tbl("mt", ["Date", "Invoice", "Excl. VAT", "VAT", "Total"], tv.map(t => [H().fmtD(t.date), t.no, t.sub, t.vat, t.total]), { money: [2, 3, 4], title: `Tharisa invoices ${monthLabel(m)}`, foot: ["", "Total", r2(tv.reduce((s, t) => s + t.sub, 0)), r2(tv.reduce((s, t) => s + t.vat, 0)), r2(tv.reduce((s, t) => s + t.total, 0))] })
    + `</div><div><h3>Supplier invoices (spend) ${xlsBtn("ms")}</h3>` + tbl("ms", ["Date", "Supplier", "Invoice", "Excl. VAT", "VAT", "Total"], inv.map(i => [H().fmtD(i.date), i.supplier, i.no, i.sub, i.vat, i.total]), { money: [3, 4, 5], title: `Supplier invoices ${monthLabel(m)}`, foot: ["", "", "Total", r2(inv.reduce((s, i) => s + i.sub, 0)), r2(inv.reduce((s, i) => s + i.vat, 0)), r2(inv.reduce((s, i) => s + i.total, 0))] }) + `</div></div>`;
}
function repMonthly() {
  const m = ui.month || thisMonth(), end = lastDay(m), tv = byKind("tinv").filter(t => ym(t.date) === m), inv = byKind("inv").filter(i => ym(i.date) === m);
  const income = r2(tv.reduce((s, t) => s + t.sub, 0)), cc = {}; inv.forEach(i => { cc[i.cc || "No cost centre"] = r2((cc[i.cc || "No cost centre"] || 0) + i.sub); });
  const pr = byKind("payrun").filter(p => p.month === m).map(runTotals)[0];
  const cred = r2(byKind("inv").filter(i => i.date <= end).reduce((s, i) => s + Math.max(0, owing(i, end)), 0)), debt = r2(byKind("tinv").filter(t => t.date <= end).reduce((s, t) => s + Math.max(0, tOwing(t, end)), 0));
  const spend = r2(Object.values(cc).reduce((a, b) => a + b, 0) + (pr ? pr.gross + pr.uifEr + pr.sdl : 0));
  const rows = [["Income (Tharisa invoices, excl. VAT)", income], ...Object.entries(cc).sort().map(([k, v]) => [`Spend · ${k} (excl. VAT)`, v]), ...(pr ? [["Payroll (gross, UIF and SDL)", r2(pr.gross + pr.uifEr + pr.sdl)]] : []), ["Total spend", spend], ["Income less spend", r2(income - spend)], [`Creditors at ${H().fmtD(end)} (we owe suppliers)`, cred], [`Debtors at ${H().fmtD(end)} (Tharisa owes us)`, debt]];
  return head("Monthly report", monthLabel(m), `${monthPick()}${xlsBtn("monthly")}`) + tbl("monthly", ["", "Amount"], rows, { money: [1], title: `Monthly report ${monthLabel(m)}` });
}
function repTb() {
  const asof = ui.asof || H().today(), E = postings().filter(e => e.date <= asof), B = {};
  E.forEach(e => { const b = B[e.acc] ||= { dr: 0, cr: 0 }; b.dr += e.dr; b.cr += e.cr; });
  const rows = Object.entries(B).sort(([a], [b]) => a.localeCompare(b)).map(([acc, b]) => { const n = r2(b.dr - b.cr); return [accName(acc), n > 0 ? n : "", n < 0 ? -n : ""]; });
  const dr = r2(rows.reduce((s, r) => s + (r[1] || 0), 0)), cr = r2(rows.reduce((s, r) => s + (r[2] || 0), 0));
  return head("Trial balance", `As at ${H().fmtD(asof)}${Math.abs(dr - cr) > 0.009 ? ` · <span class="flag">Out by ${H().money(dr - cr)}</span>` : " · Debits equal credits"}`, `<label class="dt">As at <input type="date" id="bAsof" value="${asof}"></label>${xlsBtn("tb")}`)
    + tbl("tb", ["Account", "Debit", "Credit"], rows, { money: [1, 2], title: `Trial balance ${asof}`, foot: ["Total", dr, cr] });
}
function repGl() {
  const [f, t] = range(), acc = ui.acc, cc = ui.cc;
  let E = postings().filter(e => e.date <= t && (!acc || e.acc === acc) && (!cc || e.cc === cc));
  const open = r2(E.filter(e => e.date < f).reduce((s, e) => s + e.dr - e.cr, 0)); E = E.filter(e => e.date >= f);
  let bal = open; const rows = E.map(e => { bal = r2(bal + e.dr - e.cr); return [H().fmtD(e.date), accName(e.acc), e.cc, e.desc, e.dr || "", e.cr || "", acc ? bal : ""]; });
  return head("General ledger", "Every entry per account and cost centre", `${rangePick()}${xlsBtn("gl")}`)
    + `<div class="bar"><select id="bAcc">${opt(accs().map(a => [a.code, `${a.code} ${a.name}`]), acc, "All accounts")}</select><select id="bCc">${opt(ccs(), cc, "All cost centres")}</select>${C.roles.isFin() ? `<button data-b="jrnlNew">Add a journal entry</button>` : ""}</div>`
    + (ui.jrnl ? jrnlForm() : "")
    + (acc ? `<p class="muted">Opening balance on ${H().fmtD(f)}: ${H().money(open)}</p>` : "")
    + tbl("gl", ["Date", "Account", "Cost centre", "Description", "Debit", "Credit", "Balance"], rows, { money: [4, 5, 6], title: `General ledger ${f} to ${t}`, foot: ["", "", "", "Total", r2(E.reduce((s, e) => s + e.dr, 0)), r2(E.reduce((s, e) => s + e.cr, 0)), acc ? bal : ""] });
}
function jrnlForm() {
  const L = ui.jrnl.lines, dr = r2(L.reduce((s, l) => s + (Number(l.dr) || 0), 0)), cr = r2(L.reduce((s, l) => s + (Number(l.cr) || 0), 0));
  return `<section class="card"><h3 style="margin-top:0">Journal entry</h3><p class="muted">For opening balances and corrections. Debits must equal credits.</p>
  <div class="form"><label>Date<input id="jDate" type="date" value="${ui.jrnl.date}"></label><label class="full">Description<input id="jDesc" value="${H().esc(ui.jrnl.desc)}" maxlength="120"></label></div>
  <div class="tbl"><table><thead><tr><th>Account</th><th>Cost centre</th><th class="num">Debit</th><th class="num">Credit</th><th></th></tr></thead><tbody>
  ${L.map((l, i) => `<tr><td><select data-jl="${i}" data-k="acc">${opt(accs().map(a => [a.code, `${a.code} ${a.name}`]), l.acc, "Choose")}</select></td><td><select data-jl="${i}" data-k="cc">${opt(ccs(), l.cc, "-")}</select></td>
    <td><input data-jl="${i}" data-k="dr" type="number" step="0.01" value="${H().esc(l.dr)}"></td><td><input data-jl="${i}" data-k="cr" type="number" step="0.01" value="${H().esc(l.cr)}"></td><td><button class="ghost sm" data-b="jDel" data-i="${i}" ${L.length < 3 ? "disabled" : ""}>✕</button></td></tr>`).join("")}
  </tbody><tfoot><tr><td></td><td><b>Total</b></td><td class="num"><b id="jDr">${H().money(dr)}</b></td><td class="num"><b id="jCr">${H().money(cr)}</b></td><td></td></tr></tfoot></table></div>
  <div class="row" style="justify-content:space-between;margin-top:8px"><button data-b="jAdd">Add a line</button><div class="row"><button class="ghost" data-b="jCancel">Cancel</button><button class="primary" data-b="jSave">Save entry</button></div></div></section>`;
}
function repOpenPo() {
  const P = C.pos(), a = P.filter(p => p.status === "Approved" || p.status === "Sent"), b = P.filter(p => p.status === "Received");
  const row = p => [p.no, H().fmtD(p.date), p.supplier, p.costCentre, p.status, p.total];
  return head("Open POs", "Approved but not yet received in full, and received but not yet invoiced", xlsBtn("op1") + xlsBtn("op2").replace("Excel", "Excel (not invoiced)"))
    + `<h3>Approved, not yet received in full</h3>` + tbl("op1", ["PO", "Date", "Supplier", "Cost centre", "Status", "Total"], a.map(row), { money: [5], title: "Open POs not received", foot: ["", "", "", "", "Total", r2(a.reduce((s, p) => s + p.total, 0))] })
    + `<h3>Received, not yet invoiced</h3>` + tbl("op2", ["PO", "Date", "Supplier", "Cost centre", "Status", "Total"], b.map(row), { money: [5], title: "Open POs not invoiced", foot: ["", "", "", "", "Total", r2(b.reduce((s, p) => s + p.total, 0))] });
}

/* ---------- payroll ---------- */
const taxCfg = () => ({ brackets: [], rebate: 0, uif: 1, uifCeiling: 17712, sdl: 1, ot: 1.5, ...(C.cfg().tax || {}) });
function payeMonth(gross) {
  const t = taxCfg(), br = [...(t.brackets || [])].sort((a, b) => a.from - b.from); if (!br.length) return null;
  const yr = gross * 12; let b = br[0]; for (const x of br) if (yr >= x.from) b = x;
  const tax = (Number(b.base) || 0) + (Number(b.rate) || 0) / 100 * Math.max(0, yr - (Number(b.from) || 0)) - (Number(t.rebate) || 0);
  return r2(Math.max(0, tax) / 12);
}
function calcLine(e, c) {
  const r = byKind("emprate").find(x => x.empId === e.id) || {}, t = taxCfg(), rt = Number(r.rate) || 0;
  const gross = r2(r.type === "month" ? rt + (Number(c?.ot) || 0) * (rt / 195) * t.ot : (Number(c?.normal) || 0) * rt + (Number(c?.ot) || 0) * rt * t.ot);
  const paye = payeMonth(gross), base = Math.min(gross, Number(t.uifCeiling) || gross), uif = r2(base * t.uif / 100), uifEr = uif, sdl = r2(gross * t.sdl / 100);
  return { empId: e.id, name: e.name, empNo: e.empNo || "", cc: e.cc || "", type: r.type || "hour", rate: rt, normal: Number(c?.normal) || 0, ot: Number(c?.ot) || 0, gross, paye: paye ?? 0, uif, uifEr, sdl, net: r2(gross - (paye ?? 0) - uif) };
}
const runTotals = p => ["gross", "paye", "uif", "uifEr", "sdl", "net"].reduce((o, k) => (o[k] = r2((p.lines || []).reduce((s, l) => s + (l[k] || 0), 0)), o), {});
function payrollView() {
  const t = ui.payTab, tabs = [["run", "Payroll and payslips"], ["emp", "Employees and rates"]];
  return `<h2 style="margin:0 0 10px">Payroll</h2><div class="bar">${tabs.map(([k, l]) => `<button class="chip" data-b="payTab" data-k="${k}" aria-pressed="${k === t}">${l}</button>`).join("")}</div>` + (t === "emp" ? empView() : runView());
}
function empView() {
  const emps = byKind("emp").sort((a, b) => a.name.localeCompare(b.name));
  return `<section class="card"><h3 style="margin-top:0">Add an employee</h3><div class="form"><label>Name and surname<input id="eName" maxlength="60"></label><label>Employee number<input id="eNo" maxlength="20"></label>
  <label>Cost centre<select id="eCc">${opt(ccs(), "", "Choose")}</select></label><label>Paid<select id="eType"><option value="hour">Per hour</option><option value="month">Per month</option></select></label>
  <label>Rate (R per hour, or R per month)<input id="eRate" type="number" step="0.01" inputmode="decimal"></label></div>
  <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-b="empAdd">Add employee</button></div></section>`
    + tbl("emps", ["Name", "Number", "Cost centre", "Paid", "Rate"], emps.map(e => { const r = byKind("emprate").find(x => x.empId === e.id) || {}; return [e.name, e.empNo || "", e.cc || "", r.type === "month" ? "Per month" : "Per hour", Number(r.rate) || 0]; }),
      { money: [4], title: "Employees", rowAttr: ri => ` data-b="empEdit" data-id="${emps[ri].id}" class="click"` })
    + (ui.empEdit ? (() => { const e = fin.find(r => r.id === ui.empEdit), r = byKind("emprate").find(x => x.empId === ui.empEdit) || {}; return e ? `<section class="card"><h3 style="margin-top:0">${H().esc(e.name)}</h3><div class="form">
      <label>Paid<select id="xType">${opt([["hour", "Per hour"], ["month", "Per month"]], r.type || "hour")}</select></label><label>Rate<input id="xRate" type="number" step="0.01" value="${Number(r.rate) || ""}"></label><label>Cost centre<select id="xCc">${opt(ccs(), e.cc || "", "-")}</select></label></div>
      <div class="row" style="justify-content:space-between;margin-top:10px"><button class="danger sm" data-b="empDel">Remove employee</button><div class="row"><button class="ghost" data-b="empClose">Close</button><button class="primary" data-b="empSave">Save</button></div></div></section>` : ""; })() : "");
}
function runView() {
  const m = ui.month || thisMonth(), saved = byKind("payrun").find(p => p.month === m), noTax = !(taxCfg().brackets || []).length;
  const lines = saved ? saved.lines : byKind("emp").sort((a, b) => a.name.localeCompare(b.name)).map(e => calcLine(e, byKind("clock").find(c => c.empId === e.id && c.month === m)));
  const tt = runTotals({ lines });
  T.run = { title: `Payroll ${monthLabel(m)}`, head: ["Name", "Number", "Normal hours", "Overtime hours", "Gross", "PAYE", "UIF (employee)", "UIF (company)", "SDL", "Net pay"], rows: lines.map(l => [l.name, l.empNo, l.normal, l.ot, l.gross, l.paye, l.uif, l.uifEr, l.sdl, l.net]) };
  return head(`Payroll · ${monthLabel(m)}`, saved ? `Saved by ${H().esc(saved.by || "")}. Payslips can be downloaded.` : "Worked out from the clockings and rates. Check it, then save it to make the payslips.", `${monthPick()}${xlsBtn("run")}`)
    + (noTax ? `<div class="warn">The PAYE tables are not filled in yet (Settings → Tax tables), so PAYE shows as 0. Fill them in before saving the payroll.</div>` : "")
    + `<div class="tbl"><table><thead><tr><th>Name</th><th class="num">Hours</th><th class="num">Overtime</th><th class="num">Gross</th><th class="num">PAYE</th><th class="num">UIF</th><th class="num">SDL</th><th class="num">Net pay</th>${saved ? "<th></th>" : ""}</tr></thead><tbody>
    ${lines.map((l, i) => `<tr><td>${H().esc(l.name)}</td><td class="num">${l.type === "month" ? "Month" : l.normal}</td><td class="num">${l.ot}</td><td class="num">${H().money(l.gross)}</td><td class="num">${H().money(l.paye)}</td><td class="num">${H().money(l.uif)}</td><td class="num">${H().money(l.sdl)}</td><td class="num"><b>${H().money(l.net)}</b></td>${saved ? `<td><button class="sm" data-b="slip" data-i="${i}">Payslip</button></td>` : ""}</tr>`).join("") || `<tr><td colspan="8" class="muted">No employees yet. Add them under Employees and rates.</td></tr>`}
    </tbody><tfoot><tr><td><b>Total</b></td><td></td><td></td><td class="num"><b>${H().money(tt.gross)}</b></td><td class="num"><b>${H().money(tt.paye)}</b></td><td class="num"><b>${H().money(tt.uif)}</b></td><td class="num"><b>${H().money(tt.sdl)}</b></td><td class="num"><b>${H().money(tt.net)}</b></td>${saved ? "<td></td>" : ""}</tr></tfoot></table></div>
    <div class="kv"><div><span>PAYE to SARS</span><b>${H().money(tt.paye)}</b></div><div><span>UIF to SARS (employee + company)</span><b>${H().money(tt.uif + tt.uifEr)}</b></div><div><span>SDL to SARS</span><b>${H().money(tt.sdl)}</b></div><div><span>Total to SARS</span><b class="gold">${H().money(tt.paye + tt.uif + tt.uifEr + tt.sdl)}</b></div></div>
    <div class="row" style="justify-content:flex-end">${saved ? `<button data-b="slipAll">All payslips (PDF)</button>${C.roles.isPay() ? `<button class="ghost" data-b="runRedo">Work it out again</button>` : ""}` : C.roles.isPay() && lines.length ? `<button class="primary" data-b="runSave">Save payroll for ${monthLabel(m)}</button>` : ""}</div>`;
}
function repPayroll() {
  const runs = byKind("payrun").sort((a, b) => b.month.localeCompare(a.month));
  return head("Payroll", "PAYE, UIF and SDL per month", xlsBtn("payrep")) + tbl("payrep", ["Month", "People", "Gross", "PAYE", "UIF (both)", "SDL", "Net pay"], runs.map(p => { const t = runTotals(p); return [monthLabel(p.month), p.lines.length, t.gross, t.paye, r2(t.uif + t.uifEr), t.sdl, t.net]; }), { money: [2, 3, 4, 5, 6], title: "Payroll per month" });
}
function clockView() {
  const m = ui.month || thisMonth(), emps = byKind("emp").sort((a, b) => a.name.localeCompare(b.name));
  return head("Clockings", `Hours worked in ${monthLabel(m)} per employee. Type the hours and tap Save.`, monthPick())
    + `<div class="tbl"><table><thead><tr><th>Employee</th><th>Number</th><th class="num">Normal hours</th><th class="num">Overtime hours</th></tr></thead><tbody>
    ${emps.map(e => { const c = byKind("clock").find(x => x.empId === e.id && x.month === m) || {}; return `<tr><td>${H().esc(e.name)}</td><td>${H().esc(e.empNo || "")}</td><td><input type="number" step="0.25" min="0" data-ck="${e.id}" data-k="normal" value="${c.normal ?? ""}"></td><td><input type="number" step="0.25" min="0" data-ck="${e.id}" data-k="ot" value="${c.ot ?? ""}"></td></tr>`; }).join("") || `<tr><td colspan="4" class="muted">No employees yet. Payroll adds them.</td></tr>`}
    </tbody></table></div><div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-b="clockSave">Save clockings</button></div>`;
}
async function payslipPdf(run, idx) {
  await H().loadLib("../lib/jspdf.umd.min.js"); await H().loadLib("../lib/jspdf.plugin.autotable.min.js");
  const { jsPDF } = window.jspdf, P = new jsPDF({ unit: "mm", format: "a4" }), W = 210, M = 14, GOLD = [212, 161, 42], BLACK = [17, 17, 17];
  let logo = null; try { const bl = await (await fetch("../icons/icon-192.png")).blob(); logo = await new Promise(res => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(bl); }); } catch {}
  const list = idx == null ? run.lines : [run.lines[idx]];
  list.forEach((l, n) => {
    if (n) P.addPage();
    P.setFillColor(...BLACK); P.rect(0, 0, W, 30, "F"); P.setFillColor(...GOLD); P.rect(0, 30, W, 1.6, "F");
    if (logo) P.addImage(logo, "PNG", M, 5, 20, 20);
    P.setTextColor(255, 255, 255); P.setFont("helvetica", "bold"); P.setFontSize(17); P.text("TKR OPERATIONS", M + 25, 14);
    P.setTextColor(...GOLD); P.setFontSize(10); P.text("PAYSLIP", M + 25, 21); P.setFontSize(12); P.text(monthLabel(run.month), W - M, 17, { align: "right" });
    P.setTextColor(...BLACK); P.setFont("helvetica", "normal"); P.setFontSize(10.5);
    P.text(`Employee: ${l.name}`, M, 42); P.text(`Employee number: ${l.empNo || "-"}`, M, 48); P.text(`Cost centre: ${l.cc || "-"}`, M, 54);
    P.autoTable({ startY: 62, margin: { left: M, right: M }, theme: "grid", head: [["Earnings", "", "Amount"]], headStyles: { fillColor: BLACK, textColor: GOLD },
      body: l.type === "month" ? [["Salary", "", H().money(l.rate)], ...(l.ot ? [["Overtime", `${l.ot} h`, H().money(l.gross - l.rate)]] : [])] : [["Normal time", `${l.normal} h × ${H().money(l.rate)}`, H().money(l.normal * l.rate)], ...(l.ot ? [["Overtime", `${l.ot} h`, H().money(l.gross - l.normal * l.rate)]] : [])],
      foot: [["Gross pay", "", H().money(l.gross)]], footStyles: { fillColor: [247, 244, 236], textColor: BLACK }, columnStyles: { 2: { halign: "right" } } });
    P.autoTable({ startY: P.lastAutoTable.finalY + 6, margin: { left: M, right: M }, theme: "grid", head: [["Deductions", "Amount"]], headStyles: { fillColor: BLACK, textColor: GOLD },
      body: [["PAYE", H().money(l.paye)], ["UIF", H().money(l.uif)]], foot: [["Net pay", H().money(l.net)]], footStyles: { fillColor: GOLD, textColor: BLACK, fontStyle: "bold" }, columnStyles: { 1: { halign: "right" } } });
    P.autoTable({ startY: P.lastAutoTable.finalY + 6, margin: { left: M, right: M }, theme: "plain", head: [["Company contributions", "Amount"]], body: [["UIF (company)", H().money(l.uifEr)], ["SDL", H().money(l.sdl)]], columnStyles: { 1: { halign: "right" } } });
  });
  P.save(idx == null ? `TKR Payslips ${run.month}.pdf` : `TKR Payslip ${run.lines[idx].name} ${run.month}.pdf`);
}

/* ---------- assets ---------- */
function assetsView(report) {
  const list = byKind("asset").sort((a, b) => (a.cc || "").localeCompare(b.cc || "") || a.name.localeCompare(b.name));
  return head("Asset register", "Every company asset with its cost, date, location and cost centre", xlsBtn("assets"))
    + (!report && C.roles.isFin() ? `<section class="card"><h3 style="margin-top:0">Add an asset</h3><div class="form"><label>Asset<input id="aName" maxlength="80" placeholder="e.g. Rockbreaker TKRH022"></label><label>Asset number or code<input id="aCode" maxlength="30"></label>
      <label>Cost (R)<input id="aCost" type="number" step="0.01" inputmode="decimal"></label><label>Date bought<input id="aDate" type="date"></label><label>Location<input id="aLoc" maxlength="60"></label><label>Cost centre<select id="aCc">${opt(ccs(), "", "Choose")}</select></label><label class="full">Serial number / notes<input id="aNote" maxlength="120"></label></div>
      <div class="row" style="justify-content:flex-end;margin-top:10px"><button class="primary" data-b="assetAdd">Add asset</button></div></section>` : "")
    + tbl("assets", ["Asset", "Code", "Date bought", "Cost", "Location", "Cost centre", "Notes"], list.map(a => [a.name, a.code || "", H().fmtD(a.date), a.cost, a.loc || "", a.cc || "", a.note || ""]),
      { money: [3], title: "Asset register", foot: ["Total", `${list.length} assets`, "", r2(list.reduce((s, a) => s + (a.cost || 0), 0)), "", "", ""], rowAttr: ri => !report && C.roles.isFin() ? ` data-b="assetDel" data-id="${list[ri].id}" class="click" title="Tap to remove"` : "" });
}

/* ---------- backup: all finance data as Excel, monthly to the TKR OneDrive ---------- */
function backupWorkbook() {
  const wb = XLSX.utils.book_new(), add = (n, rows) => XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.length ? rows : [{ "": "Nothing yet" }]), n);
  add("Purchase orders", C.pos().map(p => ({ PO: p.no, Date: p.date, Supplier: p.supplier, "Cost centre": p.costCentre, Machine: p.machine, Reason: p.reason, Total: p.total, Status: p.status, Invoice: p.invoiceNo || "", Paid: p.paidAmount ?? "", Ref: p.payRef || "" })));
  add("Supplier invoices", byKind("inv").map(i => ({ Date: i.date, Supplier: i.supplier, Invoice: i.no, PO: i.poNo || "", "Cost centre": i.cc, Account: i.acc, "Excl VAT": i.sub, VAT: i.vat, Total: i.total, Owed: owing(i) })));
  add("Payments", byKind("pay").map(p => ({ Date: p.date, Supplier: p.supplier, Amount: p.amount, Reference: p.ref, Invoices: (p.alloc || []).map(a => a.inv).join(" "), POP: p.pop ? "Yes" : "No" })));
  add("Tharisa invoices", byKind("tinv").map(t => ({ Date: t.date, Invoice: t.no, For: t.desc, "Excl VAT": t.sub, VAT: t.vat, Total: t.total, Received: recOn(t) })));
  add("General ledger", postings().map(e => ({ Date: e.date, Account: accName(e.acc), "Cost centre": e.cc, Description: e.desc, Debit: e.dr, Credit: e.cr })));
  add("Assets", byKind("asset").map(a => ({ Asset: a.name, Code: a.code, Date: a.date, Cost: a.cost, Location: a.loc, "Cost centre": a.cc })));
  add("Suppliers", C.suppliers().map(s => ({ Supplier: s.name, Contact: s.contact, Phone: s.phone, Email: s.email, VAT: s.vatNo })));
  add("All records", fin.map(r => ({ id: r.id, kind: r.kind, data: JSON.stringify(r).slice(0, 32000) })));
  return wb;
}
function backupView() {
  const last = C.cfg().lastBackup;
  return `<section class="card"><h2>Backup</h2><p class="muted">Every month a copy of all finance data (POs, invoices, payments, Tharisa invoices, ledger, assets, suppliers) is saved to the TKR OneDrive in the folder Finance/Backups, when someone from finance opens Finance with the OneDrive linked. You can also download a copy now.</p>
  <div class="kv"><div><span>Last backup</span><b>${last ? H().fmtD(last.date) + (last.where ? " · " + H().esc(last.where) : "") : "None yet"}</b></div><div><span>OneDrive</span><b>${C.sp.ready() ? "Linked (" + H().esc(C.sp.who()) + ")" : C.sp.configured() ? "Not signed in on this device" : "Not set up (GET Forecast → Settings)"}</b></div></div>
  <div class="row" style="justify-content:flex-end"><button data-b="bkDown">Download backup now</button>${C.sp.configured() && !C.sp.ready() ? `<button data-b="bkSign">Sign in to Microsoft</button>` : ""}${C.sp.ready() ? `<button class="primary" data-b="bkOne">Save backup to OneDrive now</button>` : ""}</div></section>`;
}
let bkTried = false;
async function maybeBackup() {
  if (bkTried || !C.roles.isFin() || !C.sp.ready()) return;
  const last = C.cfg().lastBackup; if (last && ym(last.date) === thisMonth()) return;
  bkTried = true; try { await backupOneDrive(); } catch (e) { console.warn("backup", e); }
}
async function backupOneDrive() {
  const wb = backupWorkbook(), out = XLSX.write(wb, { bookType: "xlsx", type: "array" }), name = `TKR Finance backup ${H().today()}.xlsx`;
  await C.sp.upload("Finance/Backups", name, new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  await setDoc(doc(C.db, "config", "finance"), { lastBackup: { date: H().today(), where: "OneDrive" } }, { merge: true });
  H().toast("Finance backup saved to OneDrive");
}

/* ======================================================================= actions */
const $ = id => document.getElementById(id);
const v = id => ($(id)?.value || "").trim();
async function saveFileTo(f, owner) { const id = "f-" + uid(); await setDoc(doc(C.db, "finFiles", id), { name: f.name, type: f.type, data: f.data, uid: C.user().uid, owner, at: Date.now() }); return { col: "finFiles", id, name: f.name }; }
async function readIn(id) { const f = $(id)?.files?.[0]; return f ? C.h.readFile(f) : null; }

export async function click(b) {
  const a = b.dataset.b, id = b.dataset.id;
  try {
    switch (a) {
      case "xls": return exportTable(b.dataset.t);
      case "file": return C.h.openFile(b.dataset.id, b.dataset.col);
      case "rep": ui.rep = b.dataset.k; break;
      case "payTab": ui.payTab = b.dataset.k; break;
      case "invNew": ui.invForm = true; break;
      case "invCancel": ui.invForm = false; break;
      case "invOpen": ui.invOpen = ui.invOpen === id ? "" : id; break;
      case "invClose": ui.invOpen = ""; break;
      case "invSave": {
        const sub = r2(v("iSub")), vat = r2(v("iVat")), supplier = v("iSup"), no = v("iNo"), cc = v("iCc");
        if (!supplier || !no || !cc || !(sub > 0)) { H().toast("Fill in the supplier, invoice number, cost centre and amount."); return; }
        if (byKind("inv").some(i => sup(i.supplier) === sup(supplier) && norm(i.no) === norm(no))) { H().toast("That invoice is captured already."); return; }
        const f = await readIn("iFile"); if (!f) { H().toast("Attach the invoice."); return; }
        b.disabled = true; const file = await saveFileTo(f, "inv");
        await save("inv-" + uid(), { kind: "inv", supplier, no, date: v("iDate"), poNo: "", cc, acc: v("iAcc"), sub, vat, total: r2(sub + vat), vatRate: rate(), file });
        ui.invForm = false; H().toast(Math.abs(vat - vatShould(sub)) > 0.99 ? `Saved. Check the VAT: at ${rate()}% it should be ${H().money(vatShould(sub))}.` : "Invoice saved"); break;
      }
      case "invDel": if (confirm("Delete this invoice?")) { await deleteDoc(doc(C.db, "fin", id)); ui.invOpen = ""; } break;
      case "payNew": ui.payForm = true; ui.paySup = ""; break;
      case "payCancel": ui.payForm = false; break;
      case "payOpen": ui.payOpen = ui.payOpen === id ? "" : id; break;
      case "payClose": ui.payOpen = ""; break;
      case "paySave": {
        const alloc = [...document.querySelectorAll("[data-pinv]:checked")].map(x => ({ inv: x.dataset.pinv, amt: r2(x.dataset.amt) }));
        if (!ui.paySup || !alloc.length || !v("pRef")) { H().toast("Choose the supplier, tick the invoices and type the payment reference."); return; }
        const f = await readIn("pFile"); if (!f) { H().toast("Attach the proof of payment."); return; }
        b.disabled = true; const pop = await saveFileTo(f, "pop"), inv0 = fin.find(r => r.id === alloc[0].inv);
        await save("pay-" + uid(), { kind: "pay", supplier: ui.paySup, date: v("pDate"), amount: r2(alloc.reduce((s, x) => s + x.amt, 0)), ref: v("pRef"), cc: inv0?.cc || "", alloc, pop });
        ui.payForm = false; H().toast("Payment saved"); break;
      }
      case "payDel": if (confirm("Delete this payment?")) { await deleteDoc(doc(C.db, "fin", id)); ui.payOpen = ""; } break;
      case "bankOpen": ui.bankOpen = id; break;
      case "bankBack": ui.bankOpen = ""; break;
      case "bankUn": await unallocate(+b.dataset.i); break;
      case "bankDel": if (confirm("Delete this bank statement? Payments that were made from it are removed too.")) {
        const bk = fin.find(r => r.id === ui.bankOpen); for (let i = 0; i < bk.lines.length; i++) if (bk.lines[i].a) await unallocate(i);
        await deleteDoc(doc(C.db, "fin", bk.id)); ui.bankOpen = ""; } break;
      case "stmtUp": b.disabled = true; await uploadStmt(); break;
      case "stmtOpen": ui.stmtOpen = id; break;
      case "stmtBack": ui.stmtOpen = ""; break;
      case "stmtDel": if (confirm("Delete this statement?")) { await deleteDoc(doc(C.db, "fin", ui.stmtOpen)); ui.stmtOpen = ""; } break;
      case "tinvNew": ui.tinvForm = true; break;
      case "tinvCancel": ui.tinvForm = false; break;
      case "tinvOpen": ui.tinvOpen = ui.tinvOpen === id ? "" : id; break;
      case "tinvClose": ui.tinvOpen = ""; break;
      case "tinvSave": {
        const sub = r2(v("tSub")), vat = r2(v("tVat")), no = v("tNo");
        if (!no || !(sub > 0)) { H().toast("Fill in the invoice number and amount."); return; }
        if (byKind("tinv").some(t => norm(t.no) === norm(no))) { H().toast("That invoice number is captured already."); return; }
        b.disabled = true; const f = await readIn("tFile"), file = f ? await saveFileTo(f, "tinv") : null;
        await save("tinv-" + uid(), { kind: "tinv", no, date: v("tDate"), desc: v("tDesc"), cc: v("tCc"), sub, vat, total: r2(sub + vat), file, rec: [] });
        ui.tinvForm = false; H().toast(Math.abs(vat - vatShould(sub)) > 0.99 ? `Saved. Check the VAT: at ${rate()}% it should be ${H().money(vatShould(sub))}.` : "Tharisa invoice saved"); break;
      }
      case "tinvRec": { const t = fin.find(r => r.id === id), amt = r2(v("rAmt")); if (!(amt > 0)) { H().toast("Type the amount received."); return; }
        await save(t.id, { rec: [...(t.rec || []), { date: v("rDate"), amount: amt, ref: v("rRef") }] }); H().toast("Saved"); break; }
      case "tinvDel": if (confirm("Delete this Tharisa invoice?")) { await deleteDoc(doc(C.db, "fin", id)); ui.tinvOpen = ""; } break;
      case "jrnlNew": ui.jrnl = { date: H().today(), desc: "", lines: [{ acc: "", cc: "", dr: "", cr: "" }, { acc: "", cc: "", dr: "", cr: "" }] }; break;
      case "jAdd": ui.jrnl.lines.push({ acc: "", cc: "", dr: "", cr: "" }); break;
      case "jDel": ui.jrnl.lines.splice(+b.dataset.i, 1); break;
      case "jCancel": ui.jrnl = null; break;
      case "jSave": { const j = ui.jrnl; j.date = v("jDate"); j.desc = v("jDesc");
        const L = j.lines.filter(l => l.acc && (Number(l.dr) || Number(l.cr))).map(l => ({ acc: l.acc, cc: l.cc, dr: r2(l.dr), cr: r2(l.cr) }));
        const dr = r2(L.reduce((s, l) => s + l.dr, 0)), cr = r2(L.reduce((s, l) => s + l.cr, 0));
        if (!j.desc || L.length < 2) { H().toast("Type a description and at least two lines."); return; }
        if (Math.abs(dr - cr) > 0.009) { H().toast(`Debits ${H().money(dr)} and credits ${H().money(cr)} must be the same.`); return; }
        await save("jrnl-" + uid(), { kind: "jrnl", date: j.date, desc: j.desc, lines: L }); ui.jrnl = null; H().toast("Journal entry saved"); break; }
      case "empAdd": { const name = v("eName"); if (!name || !(Number(v("eRate")) > 0)) { H().toast("Type the name and the rate."); return; }
        const eid = "emp-" + uid(); await save(eid, { kind: "emp", name, empNo: v("eNo"), cc: v("eCc") }); await save("emprate-" + eid, { kind: "emprate", empId: eid, type: v("eType"), rate: r2(v("eRate")) }); H().toast(name + " added"); break; }
      case "empEdit": ui.empEdit = id; break;
      case "empClose": ui.empEdit = ""; break;
      case "empSave": await save(ui.empEdit, { cc: v("xCc") }); await save("emprate-" + ui.empEdit, { kind: "emprate", empId: ui.empEdit, type: v("xType"), rate: r2(v("xRate")) }); ui.empEdit = ""; H().toast("Saved"); break;
      case "empDel": if (confirm("Remove this employee? Saved payrolls keep their payslips.")) { await deleteDoc(doc(C.db, "fin", ui.empEdit)); await deleteDoc(doc(C.db, "fin", "emprate-" + ui.empEdit)).catch(() => {}); ui.empEdit = ""; } break;
      case "clockSave": { const m = ui.month || thisMonth(), by = {};
        document.querySelectorAll("[data-ck]").forEach(x => { (by[x.dataset.ck] ||= {})[x.dataset.k] = x.value === "" ? null : Number(x.value); });
        b.disabled = true; for (const [empId, h] of Object.entries(by)) if (h.normal != null || h.ot != null) await save(`clock-${m}-${empId}`, { kind: "clock", month: m, empId, normal: h.normal ?? 0, ot: h.ot ?? 0 });
        H().toast("Clockings saved"); break; }
      case "runSave": { const m = ui.month || thisMonth(); if (!(taxCfg().brackets || []).length && !confirm("The PAYE tables are empty, so PAYE is 0. Save anyway?")) return;
        const lines = byKind("emp").sort((x, y) => x.name.localeCompare(y.name)).map(e => calcLine(e, byKind("clock").find(c => c.empId === e.id && c.month === m)));
        await save("payrun-" + m, { kind: "payrun", month: m, lines }); H().toast("Payroll saved. Payslips are ready."); break; }
      case "runRedo": if (confirm("Work this month's payroll out again from the clockings? The saved one is replaced.")) await deleteDoc(doc(C.db, "fin", "payrun-" + (ui.month || thisMonth()))); break;
      case "slip": return payslipPdf(byKind("payrun").find(p => p.month === (ui.month || thisMonth())), +b.dataset.i);
      case "slipAll": return payslipPdf(byKind("payrun").find(p => p.month === (ui.month || thisMonth())));
      case "assetAdd": { const name = v("aName"); if (!name) { H().toast("Type the asset."); return; }
        await save("asset-" + uid(), { kind: "asset", name, code: v("aCode"), cost: r2(v("aCost")), date: v("aDate"), loc: v("aLoc"), cc: v("aCc"), note: v("aNote") }); H().toast("Asset added"); break; }
      case "assetDel": if (confirm("Remove this asset from the register?")) await deleteDoc(doc(C.db, "fin", id)); break;
      case "bkDown": XLSX.writeFile(backupWorkbook(), `TKR Finance backup ${H().today()}.xlsx`);
        await setDoc(doc(C.db, "config", "finance"), { lastBackup: { date: H().today(), where: "Downloaded" } }, { merge: true }).catch(() => {}); return;
      case "bkSign": await C.sp.signIn(); break;
      case "bkOne": b.disabled = true; await backupOneDrive(); break;
      default: return;
    }
  } catch (e) { b.disabled = false; e?.code ? H().fail(e) : H().toast(e.message || String(e)); }
  C.render();
}
export async function change(el) {
  try {
    if (el.id === "bMonth") { ui.month = el.value; C.render(); return true; }
    if (el.id === "bFrom") { ui.from = el.value; C.render(); return true; }
    if (el.id === "bTo") { ui.to = el.value; C.render(); return true; }
    if (el.id === "bAsof") { ui.asof = el.value; C.render(); return true; }
    if (el.id === "bSup") { ui.sup = el.value; C.render(); return true; }
    if (el.id === "bAcc") { ui.acc = el.value; C.render(); return true; }
    if (el.id === "bCc") { ui.cc = el.value; C.render(); return true; }
    if (el.id === "pSup") { ui.paySup = el.value; C.render(); return true; }
    if (el.dataset.balloc != null) { await allocateLine(+el.dataset.balloc, el.value); C.render(); return true; }
    if (el.dataset.bpop) { const f = await C.h.readFile(el.files[0]); const pop = await saveFileTo(f, "pop"); await save(el.dataset.bpop, { pop }); H().toast("Proof of payment saved"); return true; }
    if (el.id === "bBankFile") { const f = el.files[0]; if (f) await uploadBank(f); C.render(); return true; }
    if (el.dataset.jl != null) { ui.jrnl.lines[+el.dataset.jl][el.dataset.k] = el.value; C.render(); return true; }
  } catch (e) { e?.code ? H().fail(e) : H().toast(e.message || String(e)); return true; }
  return false;
}
export function input(el) {
  if (el.dataset.jl != null && ui.jrnl) { ui.jrnl.lines[+el.dataset.jl][el.dataset.k] = el.value;
    const L = ui.jrnl.lines; $("jDr") && ($("jDr").textContent = H().money(L.reduce((s, l) => s + (Number(l.dr) || 0), 0))); $("jCr") && ($("jCr").textContent = H().money(L.reduce((s, l) => s + (Number(l.cr) || 0), 0))); return true; }
  if (el.id === "iSub" || el.id === "iVat") { const s = Number(v("iSub")), t = Number(v("iVat")); const c = $("iChk"); if (c && s) c.textContent = `Total ${H().money(s + (t || 0))}. VAT at ${rate()}% should be ${H().money(vatShould(s))}${t && Math.abs(t - vatShould(s)) > 0.99 ? " – the VAT on the invoice is different" : ""}.`; return true; }
  return false;
}
export const counts = () => ({ noPop: byKind("pay").filter(p => !p.pop).length, unalloc: byKind("bank").reduce((s, b) => s + b.lines.filter(l => !l.a).length, 0), unpaid: unpaid().length });
export { DEFAULT_ACCOUNTS as ACCOUNTS };
