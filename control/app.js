/* TKR Control Room – works with no signal on the control room PC.
   Controllers add themselves (name + 4-digit PIN) on this device. Breakdowns, standby, planned maintenance and
   "not in use" are logged with the exact start and end time; the documents checklist and the invoicing lists are
   ticked off. Everything is saved on this device at once, and goes to the TKR app when there is signal. */
import { tabBar, pageHead, sheet, sheetClick, afterRender, closeSheet, icon } from "../lib/ui.js";
import { bdData, chartPng as chartPng0 } from "../lib/metres-xlsx.js";
const pngMemo = new Map();   // drawing a graph as a picture is slow: the same graph with the same numbers is drawn once
const chartPng = (...a) => { const k = JSON.stringify(a); let v = pngMemo.get(k); if (v === undefined) { v = chartPng0(...a); try { const b64 = String(v.png).replace(/^data:[^,]*,/, ""), bin = atob(b64), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i); v = { ...v, url: URL.createObjectURL(new Blob([u8], { type: "image/png" })) }; } catch {}
  if (pngMemo.size > 60) { for (const x of pngMemo.values()) if (x?.url) URL.revokeObjectURL(x.url); pngMemo.clear(); } pngMemo.set(k, v); } return v; };   // on screen the graph is a short link to the picture, not the whole picture inside the page

const $ = id => document.getElementById(id);
const app = $("app");
const pad = n => String(n).padStart(2, "0");
const ymd = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const parse = s => { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); };
const addDays = (s, n) => { const d = parse(s); d.setDate(d.getDate() + n); return ymd(d); };
const fmt = s => s ? s.split("-").reverse().join("/") : "";
const dow = s => parse(s).toLocaleDateString("en-ZA", { weekday: "short" });
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const monthName = m => MONTHS[+m.slice(5, 7) - 1] + " " + m.slice(0, 4);
const monthEnd = m => ymd(new Date(+m.slice(0, 4), +m.slice(5, 7), 0));
const shiftMonth = (m, n) => ymd(new Date(+m.slice(0, 4), +m.slice(5, 7) - 1 + n, 1)).slice(0, 7);
const nowLocal = () => { const d = new Date(Date.now()); return `${ymd(d)}T${pad(d.getHours())}:${pad(d.getMinutes())}`; };
const msMemo = new Map();   // the same times are read thousands of times per screen: work each one out once
const toMs = s => { if (!s) return 0; let v = msMemo.get(s); if (v !== undefined) return v; const [d, t] = s.split("T"), [y, m, dd] = d.split("-").map(Number), [h, mi] = (t || "00:00").split(":").map(Number); v = new Date(y, m - 1, dd, h, mi).getTime(); if (msMemo.size > 50000) msMemo.clear(); msMemo.set(s, v); return v; };
const hhmm = s => s ? s.slice(11, 16) : "";
const hm = h => { const t = Math.round(h * 60); return `${Math.floor(t / 60)}:${pad(t % 60)}`; };
const h2 = h => hm(h || 0);   // hours always shown as hours:minutes
const today = () => ymd(new Date(Date.now()));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
function toast(m) { const t = $("toast"); t.textContent = m; t.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => t.hidden = true, 3200); }

/* ---------- what the control room tracks (from the November control room workbook) ---------- */
const TYPES = { BD: "Breakdown", SB: "Refuelling", PM: "Planned maintenance", NU: "Not in use" };
const DEFAULT_FLEET = [["Drill rigs", ["TDR013", "TDR014", "TDR015"]], ["Rockbreakers", ["TKRH011", "TKRH015", "TKRH017", "TKRH019", "TKRH020", "TKRH021", "TKRH022"]],
  ["Buses", ["TKR020", "TKR021", "TKR023", "TKR024", "TKR025", "TKR026", "TKR027"]], ["Lowbed", ["TKR06"]], ["Water bowser", ["TKR09"]], ["Bakkies", ["LDV011", "LDV012"]]];
const CHECK = [["Collect data", ["PTO", "Inspection reports", "SOP", "T Connect attendance", "Risk assessment", "Capture", "Pit licence expiring"]], ["Documents", ["Job cards", "Checklists", "Fleet reports", "Trip summary"]],
  ["Systems", ["Cartrack", "On / Off", "Planned maintenance"]], ["Cartrack", ["Predictive failures", "Mechanical inspections", "Operator behaviour", "Fuel consumption management system", "Geofences"]]];
const COLS = ["Rompad", "Drilling", "Buses"];
const SUPPORT = [["Drilling", ["Tally sheets / fleet report", "Job cards", "Checklists"], "Lebo / Godfrey"], ["Rompad", ["Job cards and checklists", "Fleet report"], "Refilwe"], ["Buses", ["Checklists", "Trip summary"], "Naledi"],
  ["Cementation", ["Checklist", "Trip summary"], "Zandile"], ["Pit Project", ["Job card", "Checklist", "Fleet report"], "Naledi"], ["Water cart", ["Checklist", "Trip summary", "Machine list"], "Zandile"],
  ["Lowbed", ["Checklist", "Trip summary"], "Zandile"], ["TLB operator", ["Clockings"], "Naledi"]];
const ADDITIONAL = [["HSEC compliance", "Tsholo (HSEC)"], ["Clockings", "Amogelang"], ["AWOP", "Amogelang"], ["Resignations & New Recruits", "Truly"], ["Attendance register", "Amogelang"],
  ["Update of Machine location", "Naledi"], ["Update of Checklists & Jobcards", "Muneer"], ["COF legals compliance", "Naledi"], ["Pit licence expiry dates", "Tsholo (HSEC)"], ["Leave register", "Zandi (Rom) / Riaan (Drilling)"],
  ["Planned Overtime", "Zandi (Rom) / Riaan (Drilling)"], ["Medicals", "Tsholo (HSEC)", "Everyone returning from leave must go for medicals"], ["Investigate overbookings for Oct", "Godfrey"], ["Planned Maintenance and servicing", "Grace"],
  ["Daily Machine Availability", "Grace"], ["SOPs and PTOs, Inspection Report, Tee connect attendance, attendance & risk assessment", "(Safety) Zane & Nico"], ["Pit licence", "Tsholo (HSEC)", "Everyone returning from leave must do the pit licence induction"]];

/* ---------- storage on this device ---------- */
let dbp = null;
const idb = () => dbp || (dbp = new Promise((res, rej) => { const r = indexedDB.open("tkr-control", 2);
  r.onupgradeneeded = () => { const d = r.result; if (!d.objectStoreNames.contains("rec")) { const s = d.createObjectStore("rec", { keyPath: "id" }); s.createIndex("ym", "ym"); }
    if (!d.objectStoreNames.contains("meta")) d.createObjectStore("meta", { keyPath: "k" }); if (!d.objectStoreNames.contains("files")) d.createObjectStore("files", { keyPath: "id" }); };
  r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }));
const tx = async (mode, fn) => { const d = await idb(); return new Promise((res, rej) => { const t = d.transaction(["rec", "meta"], mode); fn(t); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); };
const req = r => new Promise((res, rej) => { r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const all = async () => { const d = await idb(); return req(d.transaction("rec").objectStore("rec").getAll()); };
const metaGet = async k => { const d = await idb(); return (await req(d.transaction("meta").objectStore("meta").get(k)))?.v; };
const metaSet = (k, v) => tx("readwrite", t => t.objectStore("meta").put({ k, v }));
const fileGet = async id => { const d = await idb(); return (await req(d.transaction("files").objectStore("files").get(id)))?.data; };
const fileSet = async (id, data) => { const d = await idb(); return new Promise((res, rej) => { const t = d.transaction("files", "readwrite"); t.objectStore("files").put({ id, data }); t.oncomplete = res; t.onerror = () => rej(t.error); }); };

/* Every record: { id, kind, ym, editedAt, by, deleted?, ... } — kinds: user, ev, chk, day, log, inv, add, fleet */
let cvMemo = new Map(), idx = null, kindIdx = null, lkMemo = new Map(); const bump = () => { cvMemo.clear(); idx = null; kindIdx = null; lkMemo.clear(); };
/* quick look-ups (rebuilt after every change) so the dashboard doesn't search every record again for each box */
const byId = id => { if (!idx) { idx = new Map(); for (const r of recs) if (!r.deleted) idx.set(r.id, r); } return idx.get(id); };
const MNT = window.TKR_SECTION === "maintenance";   // the Maintenance section: its own page, same data as New Control
let recs = [], me = null, tab = MNT ? (location.hash === "#pre" ? "pre" : "mnt") : "now", date = today(), month = today().slice(0, 7), pinFor = null, addingMe = false;
const R = k => { if (!kindIdx) { kindIdx = new Map(); for (const r of recs) if (!r.deleted) { if (!kindIdx.has(r.kind)) kindIdx.set(r.kind, []); kindIdx.get(r.kind).push(r); } } return (kindIdx.get(k) || []).slice(); };
/* Locking: every filled box remembers the shift (session) that filled it. Once that controller logs out,
   the box is grey and locked for everyone else; empty boxes stay open. Locked boxes change only with admin approval. */
const CTRL_ADMIN = ["muneer@tkroperations.com"];
const ADM_EMAIL = { "muneer@tkroperations.com": "adm_muneer", "amogelang@tkroperations.com": "adm_amogelang", "amogelangmabilu56@gmail.com": "adm_amogelang" };   // a locked-out admin gets back in with their own TKR email and password
const TRACK = new Set(["hr", "ev", "chk", "inv", "add"]);
const META_K = new Set(["id", "kind", "ym", "editedAt", "by", "synced", "fs", "deleted", "date", "at", "group", "grid", "endBy", "sid", "item", "svc", "doc"]);
const filled = v => v != null && v !== "";
const fieldsOf = r => { const m = new Map(); for (const k in r) { if (META_K.has(k)) continue; if (k === "cells") { for (const h in r.cells || {}) m.set("h" + h, r.cells[h]); } else m.set(k, r[k]); } return m; };
function stamp(rec, old) {
  if (!TRACK.has(rec.kind) || !me) return rec;
  const fs = { ...(old?.fs || {}) }, O = old ? fieldsOf(old) : new Map();
  if (old && !old.fs) for (const [k, v] of O) if (filled(v)) fs[k] = "old";
  for (const [k, v] of fieldsOf(rec)) if (JSON.stringify(v ?? "") !== JSON.stringify(O.get(k) ?? "")) fs[k] = me.sid;
  return { ...rec, fs };
}
/* A box is locked only when it belongs to an earlier shift (before the current 06:00 / 18:00 change) and was not filled by the
   controller logged in now. Everything in the current shift stays open for the controller on duty, whoever filled it. */
function fieldTime(r, f) {
  if (r.kind === "hr" && /^h\d+$/.test(f)) return hStart(r.date, +f.slice(1));
  if (r.kind === "ev") return toMs(f === "end" ? (r.end || r.start) : r.start);
  if (r.kind === "chk") return toMs(r.date + "T23:59");
  return r.editedAt || 0;
}
function lockedF(r, f) { if (!r || !me || me.admin) return false; if (r.fs?.[f] && r.fs[f] === me.sid) return false; return fieldTime(r, f) < curShift().start; }
const valOf = (r, f) => /^h\d+$/.test(f) && r?.cells ? r.cells[f.slice(1)] : r?.[f];
const lockedV = (r, f) => !!r && filled(valOf(r, f)) && lockedF(r, f);
const evLocked = e => ["machine", "type", "start"].some(f => lockedV(e, f));
/* every change since the last Save, so Discard can put things back the way they were */
let undo = [];
function journal(id, old) { if (!me || undo.some(u => u.id === id)) return; undo.push({ id, prev: old ? JSON.parse(JSON.stringify(old)) : null }); metaSet("undo", undo).catch(() => {}); }
async function clearUndo() { undo = []; await metaSet("undo", []).catch(() => {}); }
async function discardChanges() {
  const now = Date.now(), L = undo.slice().reverse(), out = [];
  for (const u of L) { const cur = recs.find(x => x.id === u.id); if (!cur && !u.prev) continue;
    out.push(u.prev ? { ...u.prev, editedAt: now, synced: 0 } : { ...cur, deleted: true, editedAt: now, synced: 0 }); }
  await tx("readwrite", t => { for (const r of out) t.objectStore("rec").put(r); });
  for (const r of out) { const i = recs.findIndex(x => x.id === r.id); if (i >= 0) recs[i] = r; else recs.push(r); } bump();
  const n = undo.filter(u => recs.find(x => x.id === u.id)?.kind !== "log").length; await clearUndo(); syncSoon(); return n;
}
async function put(r, log, asBy) {
  if (me && !me.admin && !seeding && r.kind !== "duty" && r.kind !== "log" && !["doc", "pre", "svc"].includes(r.kind) && !(r.kind === "ev" && r.jc)) { const x = dutyLive(); if (x && x.sid !== me.sid) { if ((x.since || 0) < me.start) setDuty(true); else { dutyCheck(); throw new Error("not on duty"); } } }   // only the person on duty can change anything
  const old = recs.find(x => x.id === r.id); journal(r.id, old);
  if (r.kind === "hr") { const a0 = old?.cells || {}, b0 = r.cells || {}, ct = { ...(old?.ct || {}), ...(r.ct || {}) }, t0 = Date.now();   // when each hour box last changed (also when it was emptied), so PCs merge box by box
    for (const k of new Set([...Object.keys(a0), ...Object.keys(b0)])) if ((a0[k] || "") !== (b0[k] || "")) ct[k] = t0; r = { ...r, ct }; }
  const rec = { ...stamp(r, old), editedAt: Date.now(), by: asBy || me?.name || r.by || "", synced: 0 };
  const L = log ? { id: "log_" + uid(), kind: "log", ym: (r.date || r.start || today()).slice(0, 7), date: (r.date || r.start || today()).slice(0, 10), at: Date.now(), by: asBy || me?.name || "", what: log, editedAt: Date.now(), synced: 0 } : null;
  if (L) journal(L.id, null);
  await tx("readwrite", t => { t.objectStore("rec").put(rec); if (L) t.objectStore("rec").put(L); });
  const i = recs.findIndex(x => x.id === rec.id); if (i >= 0) recs[i] = rec; else recs.push(rec); if (L) recs.push(L); bump();
  syncSoon(); return rec;
}
/* decommissioned machines: on the system up to the day before, off it from this date (their November history stays in the reports) */
const RETIRED = { TDR013: "2026-12-01", TDR015: "2026-12-01", TDR014: "2026-12-01" };   // TDR014 taken off from December (06/12/2026)
const fleet = (onDay = today()) => { const k = "fleet|" + onDay; if (lkMemo.has(k)) return lkMemo.get(k); const G0 = fleetAll().map(([g, L]) => [g, L.filter(m => !RETIRED[m] || onDay < RETIRED[m])]).filter(([, L]) => L.length); lkMemo.set(k, G0); return G0; };
const fleetAll = () => { const k = "fleet|all"; if (lkMemo.has(k)) return lkMemo.get(k); const f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0], G = (f?.groups || DEFAULT_FLEET).map(([g, L]) => [g, [...L]]);
  const gone = new Set(R("log").filter(l => /^Removed machine /.test(l.what || "")).map(l => l.what.slice(16).trim()));   // a machine the admin removed stays removed
  for (const [g, L] of DEFAULT_FLEET) for (const m of L) if (!gone.has(m) && !G.some(([, X]) => X.includes(m))) { const t = G.find(([x]) => x === g); if (t) t[1].push(m); else G.push([g, [m]]); }   // every TKR machine always shows, even if this PC's machine list is behind
  lkMemo.set(k, G); return G; };
const groupOf = m => (fleetAll().find(([, L]) => L.includes(m)) || ["Other"])[0];

/* ---------- hours: events overlapping a time window ---------- */
const evs = () => R("ev");
/* speed: the events of one machine, worked out once per change (not a pass over every event for every hour box) */
const evsOf = mc => { const k = "evm|"; let M = lkMemo.get(k); if (!M) { M = new Map(); for (const e of R("ev")) { if (!M.has(e.machine)) M.set(e.machine, []); M.get(e.machine).push(e); } lkMemo.set(k, M); } return M.get(mc) || []; };
/* machines not on site: left out of availability, the board, the message and the documents check for that time */
const siteRec = () => byId("site") || { id: "site", kind: "site", ym: "setup", off: {} };
const offAt = (m, t) => (siteRec().off?.[m] || []).some(p => p.from <= t && (!p.to || t < p.to));
const offNow = m => offAt(m, Date.now());
const offShift = (m, d, sh) => { const [a, b] = shiftWin(d, sh); return offAt(m, a) && offAt(m, b - 1); };
const evEnd = e => e.end ? toMs(e.end) : Date.now();
/* a whole-hour breakdown made by picking boxes that overlaps times typed in for the same machine is replaced by those times */
const supersededGrid = g => { if (!g.grid) return false; const k = "sg|" + g.id; let v = lkMemo.get(k); if (v === undefined) { v = evsOf(g.machine).some(e => !e.grid && e.type === g.type && toMs(e.start) < evEnd(g) && evEnd(e) > toMs(g.start)); lkMemo.set(k, v); } return v; };
const gridGone = (mc, a) => evsOf(mc).some(g => g.grid && toMs(g.start) <= a && evEnd(g) > a && supersededGrid(g)) && !downEvs(mc).some(e => !e.grid && toMs(e.start) < a + 36e5 && evEnd(e) > a);
/* boxes picked BD/PM for a run of hours, then the real times typed in on that breakdown: the boxes after the typed back-up time are not down */
function boxAfterTimes(d, mc, h, C) { const a = hStart(d, h); if (downEvs(mc).some(e => toMs(e.start) < a + 36e5 && evEnd(e) > a)) return false;
  const H = HRS(h < 18 ? "Day" : "Night"); let k = H.indexOf(h); if (k < 0) return false; const t = C[h];
  for (k--; k >= 0 && C[H[k]] === t; k--) { const x = hStart(d, H[k]); if (downEvs(mc).some(e => !e.grid && e.type === t && e.end && toMs(e.start) < x + 36e5 && evEnd(e) > x && evEnd(e) <= a)) return true; }
  return false; }
function evSegs(machine, from, to) {   // down time inside [from, to): exact times typed in win over whole-hour boxes in the same hour; overlaps joined
  const E = evsOf(machine).filter(e => toMs(e.start) < to && evEnd(e) > from && !supersededGrid(e)), exact = E.filter(e => !e.grid), use = exact.length ? exact : E, S = [];
  for (const e of use.sort((p2, q2) => toMs(p2.start) - toMs(q2.start))) { const a = Math.max(toMs(e.start), from), b = Math.min(evEnd(e), to); if (b <= a) continue; const l = S.at(-1);
    if (l && l.t === e.type && a <= l.b) l.b = Math.max(l.b, b); else S.push({ t: e.type, a, b }); }
  return S; }
function hoursIn(machine, from, to) {
  const out = { BD: 0, SB: 0, PM: 0, NU: 0 };
  for (const g of evSegs(machine, from, to)) out[g.t] = (out[g.t] || 0) + (g.b - g.a) / 36e5;
  return out;
}
/* one machine, one date (06:00 to 06:00 next day), up to now */
/* first hour of the run of BD / PM that is going on now in the sheet */
function sheetSince(m, t) { const c = curShift(), [d, sh] = c.key.split("|"), C = cellsOf(d, m), now = Date.now(); const H = HRS(sh).filter(x => hStart(d, x) <= now);
  let k = H.length - 1; while (k >= 0 && !C[H[k]]) k--; if (k < 0 || C[H[k]] !== t) return ""; while (k > 0 && C[H[k - 1]] === t) k--; return pad(H[k] % 24) + ":00"; }
/* why a machine is not working now: the reason on its breakdown or maintenance, or the shift comment in the sheet */
function reasonNow(m) { const s = statusNow(m); if (s?.reason) return s.reason.trim();
  const c = curShift(), [d, sh] = c.key.split("|"), [a] = shiftWin(d, sh), now = Date.now();
  const e = evsOf(m).filter(e => toMs(e.start) <= now && evEnd(e) > a && e.reason).sort((x, y) => toMs(y.start) - toMs(x.start))[0];
  if (e) return e.reason.trim(); return (byId(`hr_${d}_${m}`)?.notes?.[sh] || "").trim(); }
const stateNow = m => { const v = stateNow0(m); return v === "SB" ? "OP" : v; };   // refuelling / standby is available: shown as operating (26/11)
function stateNow0(m) { if (offNow(m)) return "OFF"; const s = statusNow(m), c = curShift(), [d, sh] = c.key.split("|"), C = cellsOf(d, m), now = Date.now();
  const h = HRS(sh).filter(x => hStart(d, x) <= now && C[x] && C[x] !== "-").at(-1);   // a blank (cleared) box says nothing: the last box filled in counts
  if (s && (h == null || toMs(s.start) >= hStart(d, h))) return s.type;     // the newest of the logged time and the sheet wins
  if (h != null) {
    if (C[h] === "BD" || C[h] === "PM") { const x0 = hStart(d, h), ex = evsOf(m).filter(e => !e.grid && toMs(e.start) < x0 + 36e5 && evEnd(e) > x0);   // exact times typed for that hour: back up when the last one ended
      const realUp = e => e.end && toMs(e.end) <= now && Math.abs(toMs(e.end) - (x0 + 36e5)) > 3e4;   // a time that only ends with the box (end of the hour) is not "back up"
      if (ex.length && ex.every(realUp)) return "OP";
      const lastUp = evsOf(m).filter(e => !e.grid && realUp(e) && toMs(e.end) > x0).map(e => toMs(e.end)).sort((p2, q2) => q2 - p2)[0];   // logged back up after that box
      if (lastUp && !statusNow(m)) return "OP"; }
    return C[h]; } if (s) return s.type;
  return lastKnown(m) || "?"; }
/* nothing marked yet this shift: the machine's last marked status (up to 2 days back), so the dashboard and the message keep showing it */
function lastKnown(m, from = Date.now()) {
  const key = m + "|" + Math.floor(from / 6e4); if (lkMemo.has(key)) return lkMemo.get(key); const v = lastKnown0(m, from); lkMemo.set(key, v); return v; }
function lastKnown0(m, from) {
  const E = evsOf(m).filter(e => ["BD", "PM", "SB", "NU"].includes(e.type));
  for (let t = from - 36e5, i = 0; i < 24 * 14; i++, t -= 36e5) { const dt = new Date(t), hh = dt.getHours(), d0 = ymd(dt), d = hh < 6 ? addDays(d0, -1) : d0, h = hh < 6 ? hh + 24 : hh;
    const v = cellsOf(d, m)[h]; if (v && v !== "-") return v === "SB" ? "" : v;   // refuelling (old standby boxes too) does not carry into a later shift: it was available
    const e = E.filter(e => toMs(e.start) < t + 36e5 && evEnd(e) > t).sort((x, y) => toMs(y.start) - toMs(x.start))[0]; if (e) return e.type === "SB" ? "" : e.type; }   // up to 14 days back
  return ""; }   // nothing filled in this shift yet   // nothing marked this shift: working (clean slate)
/* when a machine went down: dates on or before 11/11 are not the real start (long-term breakdowns, real dates not given yet), so they are left out unless the metres show the last shift it drilled */
const BACKSTART = toMs("2026-11-12T00:00");
function metresLast(m, before) { const rig = m.replace(/\s+/g, ""); let best = null;
  for (const r of R("mtr")) { let L = []; try { L = JSON.parse(r.data || "[]"); } catch {} for (const x of L) { if (String(x.rig || "").replace(/\s+/g, "") !== rig || !(+x.metres > 0)) continue;
      const end = x.shift === "Night" ? toMs(addDays(x.date, 1) + "T06:00") : toMs(x.date + "T18:00"); if (end <= before + 6e4 && (best == null || end > best)) best = end; } }
  return best; }
function knownSince(m, t) { if (t == null) return null; if (t >= BACKSTART) return t; return metresLast(m, t); }
function downSince(m, t0 = stateNow(m)) { const now = Date.now(), e = statusNow(m); let since = e && e.type === t0 ? toMs(e.start) : null;   // walk back through the hour boxes while it stayed down
  for (let t = now, i = 0; i < 24 * 60; i++, t -= 36e5) { const dt = new Date(t), hh = dt.getHours(), d0 = ymd(dt), dd = hh < 6 ? addDays(d0, -1) : d0, h = hh < 6 ? hh + 24 : hh, v = cellsOf(dd, m)[h];
    const ev = downEvs(m).some(q => q.type === t0 && toMs(q.start) <= t && evEnd(q) > t - 36e5); if (v === t0 || ev) { const hs = hStart(dd, h), E = downEvs(m).filter(q => q.type === t0 && toMs(q.start) < hs + 36e5 && evEnd(q) > hs);
      const at = E.length ? Math.max(hs, Math.min(...E.map(q => toMs(q.start)))) : hs;   // the typed time inside the hour (PM 06:45), not the top of the hour
      since = since == null ? at : Math.min(since, at); if (at > hs) break; } else if (v && v !== "-") break; }
  return knownSince(m, since); }
function statusNow(m) { const t = Date.now(); return evsOf(m).filter(e => toMs(e.start) <= t && (!e.end || toMs(e.end) > t)).sort((a, b) => toMs(b.start) - toMs(a.start))[0] || null; }

/* ---------- controllers on this device ---------- */
async function pinHash(name, pin) {
  const s = "tkr-ctl|" + name.toLowerCase() + "|" + pin;
  try { const b = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)); return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, "0")).join(""); }
  catch { let h = 0; for (const c of s) h = (h * 31 + c.charCodeAt(0)) | 0; return "x" + h; }
}
const adminRec = () => R("admin").sort((a, b) => b.editedAt - a.editedAt)[0];
const ADMINS = [{ id: "adm_muneer", name: "Muneer" }, { id: "adm_amogelang", name: "Amogelang" }];   // general admins: name and PIN, no password (23/11/2026)
const admPin = id => byId(id + "_pin")?.pin || "", admSetup = id => byId(id + "_pin")?.setup || "";
let adminStep = "";
const okUser = u => !u.status || u.status === "approved";   // controllers added before 20/11/2026 stay approved
const pendingUsers = () => R("user").filter(u => u.status === "pending");
/* new controllers waiting: shown to the admins at the top of the dashboard, and an admin can add a controller by name (they choose their own PIN at their first sign-in) */
const pendCard = () => { const PU = me?.admin ? pendingUsers() : []; return `<section class="card" style="border:2px solid var(--gold)"><h2>Controllers${PU.length ? ` · ${PU.length} waiting for you to approve` : ""}</h2>${PU.map(u => `<div class="ri"><div class="rt"><b>${esc(u.name)}</b><small>asked ${fmt(ymd(new Date(u.addedAt || u.editedAt || Date.now())))}</small></div><div class="row" style="gap:6px"><button class="sm primary" data-uok="${u.id}">Approve</button><button class="sm danger" data-uno="${u.id}">Decline</button></div></div>`).join("")}
  <div class="row" style="gap:6px;margin-top:8px;flex-wrap:wrap"><input id="newCtl" placeholder="Add a controller: name and surname" style="max-width:300px"><button class="sm primary" data-addctl="1">+ Add controller</button><span class="muted" style="font-size:12px">They tap their name on their PC and choose their own PIN.</span></div></section>`; };
function gateView() {
  const users = R("user").filter(u => u.status !== "declined").sort((a, b) => a.name.localeCompare(b.name));
  if (!adminStep && (addingMe || !users.length)) return pageHead("New Control", "Ask to be a controller", "", "", "Type your name and choose a 4-digit PIN you will remember. The admin must approve you before you can sign in. The request sends when the PC has signal.")
    + `<form id="fAdd" class="card" style="max-width:460px" autocomplete="off"><label>Name and surname <input name="name" required autocapitalize="words"></label>
      <label style="margin-top:10px;display:block">Choose a 4-digit PIN <input name="pin" class="pin" inputmode="numeric" maxlength="4" pattern="\\d{4}" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" required></label>
      <label style="margin-top:10px;display:block">Type the PIN again <input name="pin2" class="pin" inputmode="numeric" maxlength="4" pattern="\\d{4}" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" required></label>
      <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Send to the admin</button>${users.length ? '<button type="button" class="ghost" id="cancelAdd">Back</button>' : ""}</div></form>`
      + (users.length ? "" : `<p style="margin-top:22px"><button class="ghost sm" id="adminIn">Admin</button></p>`);
  if (adminStep === "pick") return pageHead("New Control", "Admin", "", "", "Tap your name.")
    + `<div class="who-pick">${ADMINS.map(a => `<button data-adm="${a.id}"><b>${a.name}</b><small>${admPin(a.id) ? "admin" : "first time: choose your PIN"}</small></button>`).join("")}</div><div class="row" style="margin-top:14px"><button type="button" class="ghost" id="cancelAdm">Back</button></div>`;
  if (adminStep.startsWith("a:")) { const a = ADMINS.find(x => x.id === adminStep.slice(2)), set = !admPin(a.id);
    return pageHead("New Control", `${a.name} – admin`, "", "", set ? "Type the setup code the other admin gave you, then choose a 4-digit admin PIN and type it twice." : "Type your admin PIN. Forgot it? The other admin can reset it under Requests.")
      + `<form id="fAdm2" data-id="${a.id}" class="card" style="max-width:360px" autocomplete="off">${set && ADMINS.some(x => admPin(x.id)) ? `<input name="code" inputmode="numeric" maxlength="6" type="text" autocomplete="off" required placeholder="Setup code from the other admin" style="margin-bottom:10px">` : ""}<input name="pin" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" required placeholder="${set ? "New PIN" : "PIN"}">
        ${set ? `<input name="pin2" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc;margin-top:10px" required placeholder="Again">` : ""}
        <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Open as admin</button><button type="button" class="ghost" id="cancelAdm">Back</button></div><p class="flag" id="pinErr"></p>
        <p class="muted" style="margin-bottom:0">Forgot your PIN, or it asks for a setup code? <button type="button" class="sm ghost" id="admReset">Get back in with your TKR email</button></p></form>`; }
  if (adminStep === "pin") { const a = adminRec();
    return pageHead("New Control", "Admin", "", "", "Type your admin PIN. No signal needed.")
      + `<form id="fAdmPin" class="card" style="max-width:360px" autocomplete="off"><input name="pin" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" required>
        <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Open as admin</button><button type="button" class="ghost" id="cancelAdm">Back</button></div><p class="flag" id="pinErr"></p>
        <p class="muted" style="margin-bottom:0">Forgot it? <button type="button" class="sm ghost" id="admReset">Sign in with your TKR email again</button></p></form>`; }
  if (adminStep === "email") return pageHead("New Control", "Admin sign-in", "", "", "With signal: sign in with your TKR admin email and password, then choose your 4-digit admin PIN. That PIN is then your admin PIN everywhere in New Control, with no signal needed.")
    + `<form id="fAdm" class="card" style="max-width:460px" autocomplete="off"><label>TKR email <input name="e" type="email" autocapitalize="none" required></label>
      <label style="margin-top:10px;display:block">Password <input name="p" type="password" required></label>
      <label style="margin-top:10px;display:block">Choose a 4-digit admin PIN <input name="pin" class="pin" inputmode="numeric" maxlength="4" pattern="\\d{4}" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" required></label>
      <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Sign in</button><button type="button" class="ghost" id="cancelAdm">Back</button></div>
      <p class="flag" id="admErr"></p><button type="button" class="ghost sm" id="admForgot" style="margin-top:6px">Forgot password? Email me a reset link</button></form>`;
  if (pinFor) { const u = users.find(x => x.id === pinFor);
    if (u && !u.pin) return pageHead("New Control", `Hello ${esc(u.name)}`, "", "", "The admin reset your PIN. Choose a new 4-digit PIN and type it twice.")
      + `<form id="fNewPin" class="card" style="max-width:360px" autocomplete="off"><input name="pin" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" autofocus required placeholder="New PIN">
        <input name="pin2" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc;margin-top:10px" required placeholder="Again">
        <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Save and start</button><button type="button" class="ghost" id="cancelPin">Not me</button></div><p class="flag" id="pinErr"></p></form>`;
    return pageHead("New Control", `Hello ${esc(u?.name || "")}`, "", "", "Type your PIN.")
      + `<form id="fPin" class="card" style="max-width:360px" autocomplete="off"><input name="pin" class="pin" inputmode="numeric" maxlength="4" type="text" autocomplete="one-time-code" style="-webkit-text-security:disc" value="" autofocus required>
        <div class="row" style="margin-top:14px"><button class="primary" style="flex:1">Start</button><button type="button" class="ghost" id="cancelPin">Not me</button></div><p class="flag" id="pinErr"></p></form>`; }
  return pageHead("New Control", "Who is on shift?", "", `<button class="primary" id="addMe">+ Ask to be a controller</button>`, "Tap your name. New controller? Ask to be added – the admin approves it.")
    + `<div class="who-pick">${users.map(u => okUser(u) ? `<button data-who="${u.id}"><b>${esc(u.name)}</b><small>added ${fmt(ymd(new Date(u.addedAt || u.editedAt)))}</small></button>` : `<button disabled style="opacity:.6"><b>${esc(u.name)}</b><small>waiting for the admin to approve</small></button>`).join("")}</div>`
    + `<p style="margin-top:22px"><button class="ghost sm" id="adminIn">Admin</button></p>`;
}

/* ---------- views ---------- */
const TABS = [["now", "Machines", "deploy"], ["files", "Documents", "docs"], ["inv", "Invoicing", "money"], ["export", "Export & sync", "import"], ["settings", "Settings", "settings"]];
const pendingReqs = () => R("req").filter(q => q.status === "pending").length + R("user").filter(u => u.status === "pending").length;
const mntWaiting = () => { const from = Date.now() - 14 * 864e5; return evs().filter(e => (e.type === "BD" || e.type === "PM") && !e.deleted && evEnd(e) > from && !R("doc").some(x => x.type === "Job card" && (x.ev === e.id || (!x.ev && x.machine === e.machine && x.date === dayOfMs(toMs(e.start)))))).sort((x, y) => toMs(y.start) - toMs(x.start)); };
const MNT_TABS0 = [["mnt", "Breakdowns and job cards", "settings"], ["pre", "Pre-use checklists", "docs"]];
let MNT_TABS = MNT_TABS0;
const tabs = () => { if (MNT) { const n = mntWaiting().length; return MNT_TABS = [["mnt", `Breakdowns and job cards${n ? ` (${n} waiting)` : ""}`, "settings"], MNT_TABS0[1]]; } const n = pendingReqs(); const u = me?.admin ? pendingUsers().length : 0; return [TABS[0], TABS[1], ["req", `Change requests${n + u ? ` (${n + u})` : ""}`, "missing"], ...TABS.slice(2)]; };
let lastHtml = "";
/* the yellow sideways scroll bar also sits on top of each day-sheet table (day and night shift), moving together with the one at the bottom */
function topBars(root) { for (const w of root.querySelectorAll(".xlwrap")) { if (w.previousElementSibling?.classList.contains("xltop")) continue;
    const t = document.createElement("div"); t.className = "xltop"; t.innerHTML = "<div></div>"; w.before(t);
    let q = 0; const size = () => { if (q) return; q = requestAnimationFrame(() => { q = 0; t.firstChild.style.width = w.scrollWidth + "px"; t.hidden = w.scrollWidth <= w.clientWidth + 2; }); }; new ResizeObserver(size).observe(w);
    t.addEventListener("scroll", () => { if (Math.abs(w.scrollLeft - t.scrollLeft) > 1) w.scrollLeft = t.scrollLeft; }, { passive: true });
    w.addEventListener("scroll", () => { if (Math.abs(w.scrollLeft - t.scrollLeft) > 1) t.scrollLeft = w.scrollLeft; }, { passive: true }); } }
function render() {
  if (MNT && !["mnt", "pre"].includes(tab)) tab = "mnt";
  $("who").innerHTML = me ? `${esc(me.name)} · <button class="sm ghost" data-logout="swap" style="min-height:36px;padding:2px 12px">Change controller</button><button class="sm danger" data-logout style="min-height:36px;padding:2px 12px">Log out</button>` : "";
  if (!me && viewer) { $("who").innerHTML = `Viewing only · <button class="sm" data-unview="1" style="min-height:36px;padding:2px 12px">Controller sign-in</button>`;
    const ws = app.querySelector(".xlsheet")?.scrollTop, wl = app.querySelector(".xlsheet")?.scrollLeft; if (MNT) { if (!["mnt", "pre"].includes(tab)) tab = "mnt"; } else if (tab !== "files") tab = "now";
    const vh = MNT ? tabBar(MNT_TABS, tab) + `<div class="ro">${tab === "pre" ? preView() : maintView()}</div>` : tabBar([["now", "Dashboard", "deploy"], ["files", "Documents", "docs"]], tab) + `<div class="ro">${tab === "files" ? filesView() : (dashDay ? dashDayView(dashDay) : nowView()) + dashCal()}</div>`;
    if (vh === lastHtml && app.firstChild) return;   // nothing changed: leave the page alone (no redraw while someone is reading)
    lastHtml = vh; app.innerHTML = vh; afterRender(app); topBars(app);
    const w = app.querySelector(".xlsheet"); if (w && ws != null) { w.scrollTop = ws; w.scrollLeft = wl; } return; }
  if (!me) { lastHtml = ""; app.innerHTML = `<div class="card viewcard"><b>Just want to see the machines?</b><span class="muted">Anyone can view the live board and the hours. Only controllers can change them.</span><button class="primary" data-view="1">View the dashboard</button></div>` + gateView(); return; }
  let body = "";
  if (tab === "now") body = (me?.admin && pendingUsers().length ? pendCard() : "") + (dashDay ? dashDayView(dashDay) : nowView()) + dashCal(); if (tab === "avail") body = availView(); if (tab === "docs") body = docsView(); if (tab === "files") body = filesView();
  if (askMail && me && !me.admin) body = mailToView();
  else if (tab === "req") body = reqView();
  if (tab === "pre") body = preView(); if (tab === "mnt") body = maintView(); if (tab === "inv") body = invView(); if (tab === "export") body = exportView(); if (tab === "settings") body = settingsView();
  const tabsX = app.querySelector(".xltabs")?.scrollLeft ?? null, ws = app.querySelector(".xlsheet")?.scrollTop, wl = app.querySelector(".xlsheet")?.scrollLeft, py = scrollY, px = scrollX, XW = [...app.querySelectorAll(".xlwrap,.tbl")].map(e => [e.scrollLeft, e.scrollTop]);
  const html = tabBar(tabs(), tab) + body; if (html === lastHtml && app.firstChild) return;   // nothing changed: leave the page as it is (no redraw, no flicker)
  lastHtml = html; app.innerHTML = html; afterRender(app); topBars(app);
  const w = app.querySelector(".xlsheet"); if (w && ws != null) { w.scrollTop = ws; w.scrollLeft = wl; }
  [...app.querySelectorAll(".xlwrap,.tbl")].forEach((e, i) => { if (XW[i]) { e.scrollLeft = XW[i][0]; e.scrollTop = XW[i][1]; } });
  { const T = app.querySelector(".xltabs"); if (T) { if (tabsX != null) T.scrollLeft = tabsX; const on = T.querySelector(".xt.on"); if (on && (on.offsetLeft < T.scrollLeft || on.offsetLeft + on.offsetWidth > T.scrollLeft + T.clientWidth)) T.scrollLeft = on.offsetLeft - T.clientWidth / 2 + on.offsetWidth / 2; } }   // the day tabs stay where they were, and the picked day is always in view
  if (Math.abs(scrollY - py) > 2 || Math.abs(scrollX - px) > 2) scrollTo(px, py);   // the page stays where it was
}
let viewer = false;
const dateBar = () => `<div class="dnav"><button data-dnav="-1" aria-label="Day before">‹</button><input type="date" id="dPick" value="${date}" max="${today()}"><button data-dnav="1" aria-label="Next day" ${date >= today() ? "disabled" : ""}>›</button>${date !== today() ? '<button data-today class="sm">Today</button>' : ""}</div>`;
function statusBar() {
  const logs = R("log").filter(l => l.date === today()).sort((a, b) => b.at - a.at), last = logs[0];
  const dueAt = last ? last.at + 36e5 : 0, due = !last || Date.now() > dueAt, w = waiting();
  return `<div class="statusbar"><span>Last update <b>${last ? `${new Date(last.at).toTimeString().slice(0, 5)}</b> by ${esc(last.by)}` : "–</b> today"}</span>
    <span>${last ? `Next update by <b>${new Date(dueAt).toTimeString().slice(0, 5)}</b> ` : ""}<span class="${due ? "due" : "ok"}">${due ? "Update due" : "Up to date"}</span></span>
    <span>${w ? (navigator.onLine && Date.now() - (sync.last || 0) > 3 * 6e4 ? `<span class="due">${w} change${w === 1 ? "" : "s"} not sent since ${sync.last ? new Date(sync.last).toTimeString().slice(0, 5) : "this PC opened"} – reload the page; if it stays, tell the admin</span>` : `${w} change${w === 1 ? "" : "s"} waiting to send`) : (sync.last ? `Sent to the TKR app ${new Date(sync.last).toTimeString().slice(0, 5)}` : "Saved on this PC")}</span>
    <button class="danger" data-logout style="margin-left:auto;min-height:44px">Log out · end shift</button></div>`;
}
/* Breakdowns still open from an earlier shift: the new controller confirms each one at the start of the shift */
function curShift() { const n = new Date(Date.now()), h = n.getHours(), d = ymd(n);
  if (h >= 6 && h < 18) return { key: d + "|Day", start: toMs(d + "T06:00"), label: "06:00" };
  const dd = h >= 18 ? d : addDays(d, -1); return { key: dd + "|Night", start: toMs(dd + "T18:00"), label: "18:00" }; }
/* Clean slate: every new shift starts with all machines working. Anything still open from the shift before is closed
   at the shift change (06:00 or 18:00). If a machine is still down, the new controller logs it again for the new shift. */
let closing = false;
async function closeCarried() {
  return 0;   // switched off 09/12 (Muneer): no controllers re-log at shift change any more, so a breakdown stays open until the chat books it back
  if (closing) return 0; closing = true;
  try { const c = curShift(), L = evs().filter(e => !e.end && toMs(e.start) < c.start);
    for (const e of L) await put({ ...e, end: isoOf(c.start), endBy: "Shift change" }, `${e.machine}: ${TYPES[e.type].toLowerCase()} closed at ${c.label}, end of the shift`);
    return L.length; } finally { closing = false; }
}
/* the shift that is running now, and its totals for the whole fleet */
function shiftNow() { const c = curShift(), [d, sh] = c.key.split("|"); return { d, sh, win: shiftWin(d, sh) }; }
const pcOf = t => t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 1000) / 10 + "%" : "–";
function fleetSum(L, fn) { return L.reduce((a, m) => { const x = fn(m); if (x) for (const k of ["avail", "BD", "PM", "down"]) a[k] += x[k] || 0; return a; }, { avail: 0, BD: 0, PM: 0, down: 0 }); }
/* breakdowns and maintenance in the running shift: logged times, plus hours picked in the sheet without a time */
function shiftEvents() {
  const { d, sh, win: [a, b] } = shiftNow(), now = Date.now(), out = evs().filter(e => toMs(e.start) < Math.min(b, now) && evEnd(e) > a).sort((x, y) => toMs(y.start) - toMs(x.start)).map(e => ({ e }));
  for (const m of fleet().flatMap(([, L]) => L)) { const C = cellsOf(d, m);
    for (const t of ["BD", "PM"]) { const hrs = HRS(sh).filter(h => C[h] === t && hStart(d, h) <= now && !evsOf(m).some(e => e.type === t && toMs(e.start) < hStart(d, h) + 36e5 && evEnd(e) > hStart(d, h)));
      if (hrs.length) out.push({ sheet: { machine: m, type: t, hrs } }); } }
  return out;
}
/* main dashboard: checklists received this month for every machine (pre-use checklists captured or checklist files uploaded), one per shift */
function chkMonthCard() { const m0 = today().slice(0, 7), now = Date.now(), { d: cd, sh: csh } = shiftNow(), M = fleet().flatMap(([, L]) => L), got = new Map();
  for (const p of R("pre")) if (p.ym === m0 || p.date?.startsWith(m0)) got.set(`${p.machine}|${p.date}|${p.shift}`, 1);
  for (const x of R("doc")) if (x.date?.startsWith(m0) && x.machine && /checklist/i.test(x.type || "")) got.set(`${x.machine}|${x.date}|${x.shift}`, 1);
  const rows = M.map(m => { let due = 0, n = 0; for (let d = m0 + "-01"; d <= cd; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > now) continue; const has = got.has(`${m}|${d}|${sh}`); if (offShift(m, d, sh) && !has) continue; due++; if (has) n++; } return { m, n, due }; });
  const T = rows.reduce((a, r) => ({ n: a.n + r.n, due: a.due + r.due }), { n: 0, due: 0 }), pc = r => r.due ? Math.round(r.n / r.due * 100) : 0;
  return `<section class="card chkm"><div class="row" style="justify-content:space-between;align-items:baseline;flex-wrap:wrap;gap:6px"><h2 style="margin:0">Checklists received · ${monthName(m0)}</h2><span class="muted"><b>${T.n}</b> of ${T.due} machine shifts so far (${pc(T)}%)</span></div>
    <div class="chkm-grid">${rows.map(r => `<button class="chkm-t ${!r.due ? "" : pc(r) >= 90 ? "good" : pc(r) >= 60 ? "mid" : "low"}" data-tab="files" data-chkm="${esc(r.m)}"><b>${esc(r.m)}</b><span class="n">${r.n}<small>/${r.due}</small></span><i style="width:${pc(r)}%"></i><small>${r.due ? pc(r) + "% of shifts" : "not on site"}</small></button>`).join("")}</div></section>`; }
/* dashboard for any day: pick it in the calendar strip at the bottom; "Live" goes back to now */
let dashDay = "", dashM = "";
function dashCal() { const m = dashM || (dashDay || today()).slice(0, 7), days = []; for (let x = m + "-01"; x <= monthEnd(m); x = addDays(x, 1)) days.push(x);
  return `<div class="xltabs dashcal"><button data-ddm="-1" aria-label="Month before">‹</button><b>${monthName(m)}</b><button data-ddm="1" aria-label="Next month" ${m >= today().slice(0, 7) ? "disabled" : ""}>›</button>
    <label class="xtcal" title="Go to any date"><input type="date" data-dddate="1" value="${dashDay || today()}" max="${today()}"></label>
    <button class="xt ${!dashDay ? "on" : ""}" data-dd="live">● Live now</button>${days.map(x => `<button class="xt ${dashDay === x ? "on" : ""}" data-dd="${x}" ${x > today() ? "disabled" : ""}>${dow(x)} ${x.slice(8)}</button>`).join("")}</div>`; }
function dashDayView(d) {
  const F = fleet(d), ALL = F.flatMap(([, L]) => L), T = fleetSum(ALL, m => daySum(m, d)), TD = fleetSum(ALL, m => shiftSum(m, d, "Day")), TN = fleetSum(ALL, m => shiftSum(m, d, "Night"));
  const docs = R("doc").filter(x => x.date === d), chk = new Set([...R("pre").filter(p => p.date === d).map(p => p.machine + p.shift), ...docs.filter(x => /checklist/i.test(x.type || "")).map(x => x.machine + x.shift)]);
  const cell = (mc, sh) => { const s = shiftSum(mc, d, sh), E = evsIn(mc, d, sh).filter(e => e.type === "BD" || e.type === "PM"), M = meterOf(d, mc, sh), hrs = M.close !== undefined && M.close !== "" && M.open !== undefined && M.open !== "" ? +M.close - +M.open : null;
    return `<td class="${s.BD ? "bad" : ""}">${s.avail + s.down ? `<b>${pcOf(s)}</b><br><small>avail ${hm(s.avail)}${s.BD ? " · BD " + hm(s.BD) : ""}${s.PM ? " · PM " + hm(s.PM) : ""}${hrs != null ? " · " + hrs + " hrs" : ""}</small>` : "-"}${E.length ? `<br><small class="muted">${E.map(e => `${e.type} ${hhmm(e.start)}–${e.end ? hhmm(e.end) : "…"} ${esc(e.reason || "")}`).join("<br>")}</small>` : ""}</td><td style="text-align:center">${chk.has(mc + sh) ? "✓" : "-"}</td>`; };
  return pageHead("New Control · dashboard", `${dow(d)} ${fmt(d)}`, "Machine availability, breakdowns, job cards and checklists for this day", `${d < today() ? `<button class="primary" data-picdd="${d}|">⬇ Status picture · whole day</button><button data-picdd="${d}|Day">⬇ Day shift</button><button data-picdd="${d}|Night">⬇ Night shift</button>` : ""}<button data-dd="live">● Back to live</button>`, "")
    + `<div class="tiles ctiles"><div class="tile good"><div class="l">Available</div><div class="n">${pcOf(T)}</div><div class="s">whole day · day shift ${pcOf(TD)} · night shift ${pcOf(TN)}</div></div>
      <div class="tile ${T.BD ? "alert" : ""}"><div class="l">Breakdown</div><div class="n">${hm(T.BD)}</div><div class="s">hours lost to breakdowns</div></div>
      <div class="tile"><div class="l">Maintenance</div><div class="n">${hm(T.PM)}</div><div class="s">planned maintenance hours</div></div>
      <div class="tile"><div class="l">Documents</div><div class="n">${docs.length}</div><div class="s">${docs.filter(x => x.type === "Job card").length} job cards · ${chk.size} checklists</div></div></div>`
    + `<section class="card"><div style="overflow-x:auto"><table class="mini"><thead><tr><th>Machine</th><th>Day shift</th><th>Checklist</th><th>Night shift</th><th>Checklist</th></tr></thead><tbody>${F.map(([g, L]) => `<tr><td colspan="5" style="background:#262626;color:var(--gold);font-weight:700">${esc(g)}</td></tr>` + L.map(mc => `<tr><td><b>${esc(mc)}</b></td>${cell(mc, "Day")}${cell(mc, "Night")}</tr>`).join("")).join("")}</tbody></table></div></section>`
    + hourBoard(d, "Day") + hourBoard(d, "Night")
    + bdDayCard(d) + workbookSection(); }
/* the live board in four plain parts, one at a time, so it is easy to follow */
const NOW_PARTS = [["status", "Dashboard", "What is working, what is down and for how long"], ["hours", "Hour by hour", "This shift, hour by hour"], ["sheet", "Day sheets", "The workbook: fill in the hours, like the Excel"], ["reports", "Reports", "Checklists, breakdowns, job cards, availability"], ["rates", "Rates", "What each machine earns at the Tharisa rates"]];
let nowPart = (() => { try { return localStorage.getItem("cc-now-part") || "status"; } catch { return "status"; } })();
if (!NOW_PARTS.some(x => x[0] === nowPart)) nowPart = "status";
const nowSwitch = () => `<nav class="nowsw" aria-label="What to show">${NOW_PARTS.map(([k, t, s], i) => `<button type="button" data-nowpart="${k}" aria-pressed="${nowPart === k}"><span class="nn">${i + 1}</span><b>${t}</b><small>${s}</small></button>`).join("")}</nav>`;
/* the dashboard: one plain sentence, four numbers, what is down and for how long, and each group as a bar */
function dashTop(ALL, shT, dayT) {
  const now = Date.now(), F = fleet().map(([g, L]) => [g, L.filter(m => !offNow(m))]).filter(([, L]) => L.length);
  const down = ALL.map(m => { const st = stateNow(m); if (!["BD", "PM", "NU"].includes(st)) return null; const s0 = statusNow(m); return { m, st, k: downSince(m, st) || (s0 ? toMs(s0.start) : null), why: reasonNow(m) || "" }; }).filter(Boolean).sort((x, y) => (x.k || now) - (y.k || now));
  const n = t => down.filter(x => x.st === t).length, work = ALL.length - down.length, mtd = fleetSum(ALL, m => mtdSum(m));
  const pc = t => t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 100) : null;
  const long = h => h >= 24 ? `${Math.floor(h / 24)} day${Math.floor(h / 24) === 1 ? "" : "s"} ${hm(h % 24)} h` : `${hm(h)} h`;
  const when = k => k ? `${tOf(k)}${ymd(new Date(k)) !== today() ? " · " + fmt(ymd(new Date(k))).slice(0, 5) : ""}` : "–";
  const parts = [n("BD") && `${n("BD")} broken down`, n("PM") && `${n("PM")} on maintenance`, n("NU") && `${n("NU")} not in use`].filter(Boolean);
  const bar = (v, lbl) => `<div class="kbar"><span>${lbl}</span><div class="ktrack"><i style="width:${v ?? 0}%" class="${v == null ? "" : v >= 85 ? "g" : v >= 60 ? "a" : "r"}"></i></div><b>${v == null ? "–" : v + "%"}</b></div>`;
  return `<section class="dash">
    <p class="dhead"><b>${work} of ${ALL.length}</b> machines are working right now${parts.length ? ` · ${parts.join(" · ")}` : " · nothing is down"}.</p>
    <div class="dnums">
      <div class="dn g"><small>Working now</small><b>${work}<span>/${ALL.length}</span></b></div>
      <div class="dn ${n("BD") ? "r" : ""}"><small>Broken down</small><b>${n("BD")}</b></div>
      <div class="dn"><small>Available this shift</small><b>${pcOf(shT)}</b><em>today ${pcOf(dayT)}</em></div>
      <div class="dn"><small>Available this month</small><b>${pcOf(mtd)}</b><em>${monthName(today().slice(0, 7))}</em></div>
    </div>
    <div class="dcols">
      <div class="dcard"><h3>Down right now${down.length ? ` (${down.length})` : ""}</h3>
        ${down.length ? `<table class="dtab"><thead><tr><th>Machine</th><th>What</th><th>Since</th><th>Down for</th><th>Reason</th></tr></thead><tbody>${down.map(x => `<tr><td><b>${esc(x.m)}</b></td><td><span class="dtag ${x.st}">${TYPES[x.st]}</span></td><td>${when(x.k)}</td><td class="num">${x.k ? long((now - x.k) / 36e5) : "–"}</td><td class="why">${esc(x.why)}</td></tr>`).join("")}</tbody></table>` : '<p class="muted">Every machine is working.</p>'}
        <p class="muted" style="margin:8px 0 0">Longest down at the top.</p></div>
      <div class="dcard"><h3>Availability per group</h3><p class="muted" style="margin:-4px 0 10px">Top bar this shift, bottom bar this month. Green 85% and up · amber 60–84% · red under 60%.</p>
        ${F.map(([g, L]) => { const w = L.filter(m => ["OP", "?"].includes(stateNow(m))).length; return `<div class="kgrp"><div class="kgh"><b>${esc(g)}</b><span>${w} of ${L.length} working</span></div>${bar(pc(fleetSum(L, m => shiftSum(m, ...(() => { const c = shiftNow(); return [c.d, c.sh]; })()))), "Shift")}${bar(pc(fleetSum(L, m => mtdSum(m))), "Month")}</div>`; }).join("")}</div>
    </div></section>`;
}
function nowView() {
  const P = nowPart;
  const F = fleet(), ALL = F.flatMap(([, L]) => L).filter(m => !offNow(m)), nOff = F.flatMap(([, L]) => L).length - ALL.length, open = evs().filter(e => !e.end).sort((a, b) => toMs(a.start) - toMs(b.start));
  const { d: sd, sh: ssh } = shiftNow(), ssd = sd, sssh = ssh, shT = fleetSum(ALL, m => shiftSum(m, sd, ssh)), dayT = fleetSum(ALL, m => daySum(m, sd));
  const SE = shiftEvents(), logs = R("log").filter(l => l.date === today()).sort((a, b) => b.at - a.at);
  const cnt = k => ALL.filter(m => { const s = stateNow(m); return s === k || (k === "OP" && s === "?"); }).length;   // nothing captured: operational
  const seLine = x => x.e ? evLine(x.e, true) : `<div class="evrow"><span class="tag ${x.sheet.type}">${x.sheet.type}</span><div><b>${esc(x.sheet.machine)}</b> · ${TYPES[x.sheet.type]}<br><span class="t">${x.sheet.hrs.map(hLabel).join(", ")} · ${x.sheet.hrs.length} h, picked in the sheet</span></div></div>`;
  return pageHead("New Control · live", "Machine status", new Date(Date.now()).toLocaleDateString("en-ZA", { weekday: "long", day: "numeric", month: "long" }) + ` · ${ssh} shift`, "", "")   // the dashboard only shows: everything is captured in the day sheet below, Documents and Settings
    + statusBar() + nowSwitch()
    + (P === "status" ? ""
    + dashTop(ALL, shT, dayT)
    + `<h2 class="secth">Every machine</h2><p class="howto">Each block is one machine. <b class="k op">Green</b> working · <b class="k bd">Red</b> breakdown · <b class="k pm">Blue</b> planned maintenance · <b class="k nu">Grey</b> not in use.</p>`
    + `<div class="fleet">${F.map(([g, L]) => { const gT = fleetSum(L, m => shiftSum(m, sd, ssh)); return `<section class="grp"><h3>${esc(g)}<span>${L.every(offNow) ? "not on site" : `${L.filter(m => ["OP", "?"].includes(stateNow(m))).length}/${L.filter(m => !offNow(m)).length} working${L.some(m => stateNow(m) === "SB") ? ` · ${L.filter(m => stateNow(m) === "SB").length} refuelling` : ""} · ${pcOf(gT)}`}</span></h3><div class="mlist">${L.map(m => { const s0 = statusNow(m), st = stateNow(m), s = s0 && s0.type === st ? s0 : null; return `<div class="mach ${s ? s.type : st === "?" ? "UN" : st}"><b>${esc(m)}</b><small>${st === "OFF" ? "Not on site" : s ? `${TYPES[s.type]}${(() => { const k = downSince(m, s.type); return k ? ` since ${tOf(k)}${ymd(new Date(k)) !== today() ? " " + fmt(ymd(new Date(k))).slice(0, 5) : ""}` : ""; })()}` : st === "OP" ? "Operating" : st === "SB" ? "Refuelling" : st === "?" ? "Operational" : (TYPES[st] || st) + (() => { const k = ["BD", "PM"].includes(st) ? downSince(m, st) : null; return k ? ` since ${tOf(k)}${ymd(new Date(k)) !== today() ? " " + fmt(ymd(new Date(k))).slice(0, 5) : ""}` : ""; })()}</small>${st !== "OP" && st !== "?" && reasonNow(m) ? `<small class="why">${esc(reasonNow(m))}</small>` : ""}</div>`; }).join("")}</div>
        </section>`; }).join("")}</div>`

    + `<h2 class="secth">Rompad and Pit project</h2>` + areaCards() : "")
    + (P === "hours" ? `<p class="howto">This shift, one box per hour for every machine. The yellow box is the hour you are in now.</p>` + hourBoard() : "")
    + (P === "reports" ? `<p class="howto">Summaries for this shift and this month. Tap a card to open it.</p>` + chkMonthCard() + bdDayCard() + `<div class="openers">${sheet("mtd", `Month-to-date availability · ${monthName(today().slice(0, 7))}`, mtdCard(), { icon: icon("hours"), sub: "every machine from the 1st to now, times in h:mm" })}${(() => { const { d, sh } = shiftNow(), L = preOf(d, sh), due = preDue(d, sh), got = new Set(L.map(p => p.machine)), miss = due.filter(m => !got.has(m)), A = preOpen().filter(f => f.it[2] === "A" && f.v === "NG");
      return sheet("prechk", `Pre-use checklists · ${sh} shift`, `<p>Received <b>${due.filter(m => got.has(m)).length} of ${due.length}</b>${miss.length ? ` · missing: ${miss.map(esc).join(", ")}` : ""}</p>${A.length ? `<p style="color:#e0705f"><b>A-hazard NO GO – must not be used:</b> ${A.map(f => `${esc(f.p.machine)} (${esc(f.it[1])})`).join(", ")}</p>` : ""}`, { icon: icon("docs"), count: miss.length + A.length, cls: miss.length || A.length ? "alert" : "good", sub: "rockbreaker pre-use checklists this shift" }); })()}${sheet("svc", "Hours until next service", svcCard(), { icon: icon("hours"), sub: "a hyphen where the next service reading is not set yet" })}</div>`
    + `<div class="openers">${sheet("open", `Still down now (${open.length})`, open.map(e => evLine(e, true)).join("") || '<p class="muted">Nothing open with a logged time.</p>', { icon: "!", count: open.length, cls: open.length ? "alert" : "good", sub: "breakdowns, standby and maintenance not closed yet" })}
      ${sheet("todayev", "This shift's breakdowns and maintenance", `<div class="res">${SE.map(seLine).join("") || '<p class="muted">Nothing on this shift yet.</p>'}</div>`, { icon: icon("bd"), count: SE.length, sub: `${ssh.toLowerCase()} shift from ${ssh === "Day" ? "06:00" : "18:00"}, from the sheet and the logged times` })}
      ${sheet("delays", `Delay summary · ${monthName(today().slice(0, 7))}`, delaySummary(today().slice(0, 7)), { icon: icon("bd"), sub: "lost time per machine and per cause this month" })}

      ${sheet("ulog", "Update log", `<div class="res">${logs.map(l => `<div class="ri"><div class="rt"><b>${new Date(l.at).toTimeString().slice(0, 5)} · ${esc(l.by)}</b><small>${esc(l.what)}</small></div></div>`).join("") || '<p class="muted">No updates yet today.</p>'}</div>`, { icon: icon("hours"), count: logs.length, sub: "every change, with the time and who did it" })}</div>`
    + "" : "")
    + (P === "sheet" ? workbookSection() : "")
    + (P === "rates" ? ratesView() : "");
}
/* Appendix "A" schedule of rates (Tharisa, agreement 1, vendor TKR001), effective 2026/11/01, new 2026/7 rates. Every rockbreaker is priced at the machine-hour rate, every bus at the rate per shift. */
const RATE_RB = 1779.34, RATE_BUS = 2431.10, RATE_FROM = "2026-11-01";
/* what TKR pays the hire companies per machine hour (SA Support and Oberkwele payment summaries, November 2026) */
const HIRE = { TKRH011: ["SA Support", 1750], TKRH015: ["SA Support", 1750], TKRH016: ["Oberkwele", 900], TKRH017: ["Oberkwele", 1050], TKRH019: ["Oberkwele", 900], TKRH020: ["Oberkwele", 1250] };
const SCHED = [["Shift personnel carrier", [["Busses – shift personnel carrier TKR020 to TKR025", "Rate per shift", 2329.53, 2431.10]]],
  ["Labour hire (TLB operator)", [["TLB operator (Mon–Fri)", "Per month", 15500, 16175.80], ["TLB operator (Saturday)", "Per Saturday worked", 1000, 1043.60], ["TLB operator (Sunday)", "Per Sunday worked", 1500, 1565.40]]],
  ["Pecker rental for Pit (managing boulders)", [["Pit project – operator", "Per operator per month", 20000, 20872], ["Pit project – supervisor", "Per month", 35000, 36526], ["Pit project – mechanic", "Per month", 35000, 36526], ["Pit project – rockbreaker", "Per machine hour", 1705, 1779.34]]],
  ["Contract price", [["Genesis plant", "Per ton", 9.58, 10], ["Voyager plant", "Per ton", 9.58, 10]]]];
let rateYm = today().slice(0, 7);
const rands = v => "R " + v.toLocaleString("en-ZA", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
function ratesView() {
  const ym = rateYm, last = new Date(+ym.slice(0, 4), +ym.slice(5, 7), 0).getDate(), td = today(), days = [];
  for (let i = 1; i <= last; i++) { const d = `${ym}-${pad(i)}`; if (d <= td && d >= RATE_FROM) days.push(d); }
  const F = fleet(td), RB = F.filter(([g]) => /rock/i.test(g)).flatMap(([, L]) => L), BUS = F.filter(([g]) => /bus/i.test(g)).flatMap(([, L]) => L);
  const rb = RB.map(mc => { let h = 0, sh = 0, miss = 0; for (const d of days) { const r = byId(`hr_${d}_${mc}`), M = r && !r.deleted ? r.meter || {} : {};
      for (const s of ["Day", "Night"]) { const [, b] = shiftWin(d, s); if (b > Date.now()) continue; const m0 = M[s], o = m0 ? Number(m0.open) : NaN, c = m0 ? Number(m0.close) : NaN;
        if (m0 && m0.open !== "" && m0.close !== "" && Number.isFinite(o) && Number.isFinite(c) && c >= o) { h += c - o; sh++; } else miss++; } }
    return { mc, h, sh, miss, v: h * RATE_RB }; });
  const bus = BUS.map(mc => { let n = 0; for (const d of days) for (const s of ["Day", "Night"]) { const [, b] = shiftWin(d, s); if (b > Date.now()) continue; if (shiftSum(mc, d, s).avail > 0) n++; } return { mc, n, v: n * RATE_BUS }; });
  const tC = rb.reduce((a, x) => a + x.h * ((HIRE[x.mc] || [])[1] || 0), 0), tR = rb.reduce((a, x) => a + x.v, 0), tH = rb.reduce((a, x) => a + x.h, 0), tB = bus.reduce((a, x) => a + x.v, 0), tN = bus.reduce((a, x) => a + x.n, 0);
  const [y0, m0] = ym.split("-").map(Number), prev = m0 === 1 ? `${y0 - 1}-12` : `${y0}-${pad(m0 - 1)}`, next = m0 === 12 ? `${y0 + 1}-01` : `${y0}-${pad(m0 + 1)}`;
  return `<p class="howto">Tharisa schedule of rates (Appendix "A", effective 01/11/2026, new 2026/7 rates). Tharisa pays <b>${rands(RATE_RB)}</b> per machine hour for every rockbreaker (hour meters); the hire rate is what TKR pays SA Support or Oberkwele for that machine, every bus at <b>${rands(RATE_BUS)}</b> per shift it worked. Amounts exclude VAT.</p>
    <div class="rtnav"><button type="button" class="ghost sm" data-rateym="${prev}" ${prev < RATE_FROM.slice(0, 7) ? "disabled" : ""}>‹ ${monthName(prev)}</button><b>${monthName(ym)}${ym === td.slice(0, 7) ? " · to date" : ""}</b><button type="button" class="ghost sm" data-rateym="${next}" ${next > td.slice(0, 7) ? "disabled" : ""}>${monthName(next)} ›</button></div>
    <div class="dnums"><div class="dn g"><small>Rockbreakers earned</small><b style="font-size:22px">${rands(tR)}</b><em>${hm(tH)} machine hours</em></div><div class="dn"><small>Hire cost</small><b style="font-size:22px">${rands(tC)}</b><em>SA Support and Oberkwele</em></div><div class="dn ${tR - tC < 0 ? "r" : "g"}"><small>Rockbreakers difference</small><b style="font-size:22px">${rands(tR - tC)}</b><em>earned less hire</em></div><div class="dn g"><small>Buses</small><b style="font-size:22px">${rands(tB)}</b><em>${tN} shifts worked</em></div></div>
    <section class="card"><h3 style="margin:0 0 8px">Rockbreakers · what Tharisa pays and what the hire company costs</h3><div style="overflow-x:auto"><table class="mini rtab"><thead><tr><th>Machine</th><th>Hired from</th><th class="num">Machine hours</th><th class="num">Tharisa rate</th><th class="num">Earned</th><th class="num">Hire rate</th><th class="num">Hire cost</th><th class="num">Difference</th></tr></thead><tbody>
      ${["SA Support", "Oberkwele", ""].map(co => { const L = rb.filter(x => (HIRE[x.mc] || [""])[0] === co); if (!L.length) return ""; const h = L.reduce((a, x) => a + x.h, 0), v = L.reduce((a, x) => a + x.v, 0), c = L.reduce((a, x) => a + x.h * ((HIRE[x.mc] || [])[1] || 0), 0);
        return `<tr><td colspan="8" style="background:#262626;color:var(--gold);font-weight:700">${co || "TKR (not hired)"}</td></tr>` + L.map(x => { const hr = HIRE[x.mc], cost = hr ? x.h * hr[1] : 0; return `<tr><td><b>${esc(x.mc)}</b>${x.miss ? ` <small class="muted">(${x.miss} shifts without meter)</small>` : ""}</td><td>${hr ? esc(hr[0]) : "TKR"}</td><td class="num">${hm(x.h)}</td><td class="num">${rands(RATE_RB)}</td><td class="num">${rands(x.v)}</td><td class="num">${hr ? rands(hr[1]) : "–"}</td><td class="num">${hr ? rands(cost) : "–"}</td><td class="num"><b style="color:${x.v - cost < 0 ? "#e0705f" : "#6fcf8f"}">${rands(x.v - cost)}</b></td></tr>`; }).join("")
          + `<tr class="tot"><td colspan="2"><b>${co || "TKR"} total</b></td><td class="num"><b>${hm(h)}</b></td><td></td><td class="num"><b>${rands(v)}</b></td><td></td><td class="num"><b>${co ? rands(c) : "–"}</b></td><td class="num"><b>${rands(v - c)}</b></td></tr>`; }).join("")}
      <tr class="tot"><td colspan="2"><b>All rockbreakers</b></td><td class="num"><b>${hm(tH)}</b></td><td></td><td class="num"><b>${rands(tR)}</b></td><td></td><td class="num"><b>${rands(tC)}</b></td><td class="num"><b>${rands(tR - tC)}</b></td></tr></tbody></table></div>
      <p class="muted" style="margin:8px 0 0">Hire rates: SA Support R1 750,00 per hour (TKRH011, TKRH015); Oberkwele R1 050,00 (TKRH017), R900,00 (TKRH019), R1 250,00 (TKRH020). Hours from the hour meters. Excl. VAT.</p></section>
    <section class="card"><h3 style="margin:0 0 8px">Buses · per shift</h3><div style="overflow-x:auto"><table class="mini rtab"><thead><tr><th>Bus</th><th class="num">Rate per shift</th><th class="num">Shifts worked</th><th class="num">Amount</th></tr></thead><tbody>
      ${bus.map(x => `<tr><td><b>${esc(x.mc)}</b></td><td class="num">${rands(RATE_BUS)}</td><td class="num">${x.n}</td><td class="num"><b>${rands(x.v)}</b></td></tr>`).join("")}
      <tr class="tot"><td><b>Total</b></td><td></td><td class="num"><b>${tN}</b></td><td class="num"><b>${rands(tB)}</b></td></tr></tbody></table></div><p class="muted" style="margin:8px 0 0">A shift counts as worked when the bus was available for any part of it.</p></section>
    <section class="card"><h3 style="margin:0 0 8px">Schedule of rates</h3><div style="overflow-x:auto"><table class="mini rtab"><thead><tr><th>Description</th><th>Unit</th><th class="num">Rate 2025/6</th><th class="num">Rate 2026/7</th></tr></thead><tbody>
      ${SCHED.map(([g, L]) => `<tr><td colspan="4" style="background:#262626;color:var(--gold);font-weight:700">${esc(g)}</td></tr>` + L.map(([t, u, a, b]) => `<tr><td>${esc(t)}</td><td>${esc(u)}</td><td class="num">${rands(a)}</td><td class="num"><b>${rands(b)}</b></td></tr>`).join("")).join("")}</tbody></table></div></section>`;
}
/* this shift hour by hour: one big block per hour per machine, easy to read on a phone */
function hourBoard(d0, sh0) {
  const { d, sh } = d0 ? { d: d0, sh: sh0 } : shiftNow(), H = HRS(sh), now = Date.now(), lab = h => pad(h % 24);
  const cell = (mc, h, prev) => { const a = hStart(d, h), v = a <= now ? cellVal(d, mc, h) : "", cur = a <= now && now < a + 36e5;
    if (!v || v === "OFF") return `<div class="hb ${v || "fut"}${cur ? " now" : ""}"><i>${lab(h)}</i><b>${v || ""}</b></div>`;
    const q = hourParts(mc, d, h, v, prev), dn = q.BD + q.PM, t = dn >= q.len - 1 / 120 ? (q.BD >= q.PM ? "BD" : "PM") : dn > 0 ? "MIX" : v === "SB" ? "SB" : "OP";
    const x0 = hStart(d, h), y0 = x0 + 36e5, EV = downEvs(mc).filter(e => toMs(e.start) < y0 && evEnd(e) > x0);   // the clock time it changed inside this hour: went down at, or came back at
    const SGx = evSegs(mc, x0, y0), st0 = SGx.map(g => g.a).filter(z => z > x0)[0], en0 = SGx.map(g => g.b).filter(z => z > x0 && z < y0 && z <= Date.now() - 1e3).at(-1);
    const pct = Math.round(dn / 1 * 100), dt = q.BD >= q.PM ? "BD" : "PM", at = st0 && en0 && en0 > st0 ? `${dt} ${tOf(st0)}–${tOf(en0)}` : st0 ? `${dt} ${tOf(st0)}` : en0 ? `OP ${tOf(en0)}` : dt;
    const lbl = t === "MIX" ? at : t === "OP" ? t : t === "SB" ? "RF" : dn < 1 - 1 / 120 && cur ? at : t;
    const base = v === "SB" ? "#4d4116" : "#1f4d33", dc = dt === "BD" ? "#9b2c22" : "#2a4f8a", pas = Math.round(q.len * 100), up = cur ? pas : 100;   // filled as far as the hour has gone: down part first, then working
    const SG = evSegs(mc, x0, Math.min(y0, Date.now())), stops = []; let pos = 0;   // the hour drawn left to right: working, then the down part at the time it happened, then working, the rest not yet passed
    if (t === "MIX" || cur) { if (SG.length) { for (const g of SG) { const a1 = Math.round((g.a - x0) / 36e3), b1 = Math.round((g.b - x0) / 36e3); if (a1 > pos) stops.push(`${base} ${pos}% ${a1}%`); stops.push(`${g.t === "BD" ? "#9b2c22" : "#2a4f8a"} ${a1}% ${b1}%`); pos = b1; } }
      else if (dn > 0) { stops.push(`${dc} 0% ${Math.min(pct, up)}%`); pos = Math.min(pct, up); }
      const backUp = SG.length && SG.at(-1).b < Date.now() - 1e3;   // the breakdown has ended: the rest of the hour is working (green)
      if (backUp) { if (pos < 100) stops.push(`${base} ${pos}% 100%`); } else { if (pos < up) stops.push(`${base} ${pos}% ${up}%`); if (up < 100) stops.push(`#202220 ${up}% 100%`); } }
    const spl = false && (t === "OP" || t === "SB") && !SG.length ? byId(`hr_${d}_${mc}`)?.sp?.[h] : null;   // OP / RF changed inside the hour: old colour up to that minute
    if (spl) { const k1 = Math.round((spl.at - x0) / 36e3), pc = spl.v === "SB" ? "#4d4116" : "#1f4d33"; stops.length = 0; stops.push(`${pc} 0% ${k1}%`, `${base} ${k1}% ${cur ? up : 100}%`); if (cur && up < 100) stops.push(`#202220 ${up}% 100%`); }
    const lbl2 = spl ? `${t === "SB" ? "RF" : "OP"} ${tOf(spl.at)}` : lbl;
    const bg = stops.length ? `style="background:linear-gradient(to right,${stops.join(",")})"` : "";
    return `<div class="hb ${t}${t === "MIX" ? " " + dt : ""}${cur ? " now" : ""}" ${bg} title="${lab(h)}:00–${lab(h + 1)}:00 · ${dn ? `${dt === "BD" ? "breakdown" : "maintenance"} ${hm(dn)} of ${hm(q.len)}` : v === "SB" ? "refuelling" : "operating"}"><i>${lab(h)}</i><b>${lbl2}</b></div>`; };
  return `<section class="hboard"><div class="hbhead"><h2 class="sect" style="margin:0">${d0 ? sh + " shift" : "This shift"} hour by hour</h2><span class="muted">${sh} shift ${sh === "Day" ? "06:00 – 18:00" : "18:00 – 06:00"} · ${fmt(d)}</span>
      <span class="hbkey"><span class="hb OP"><b>OP</b></span> Operating <span class="hb BD"><b>BD</b></span> Breakdown <span class="hb PM"><b>PM</b></span> Planned maintenance <span class="hb OFF"><b>OFF</b></span> Not on site</span></div>
    ${fleet(d).map(([g, L]) => `<div class="hbgrp"><h3>${esc(g)}</h3>${L.map(mc => { if (d0) { const q = shiftSum(mc, d, sh), E = evsIn(mc, d, sh).filter(e => e.type === "BD" || e.type === "PM"), st = q.BD ? "BD" : q.PM ? "PM" : "OP";
        return `<div class="hbrow"><div class="hbm"><b>${esc(mc)}</b>${isRB(mc) && areaOf(d, mc, sh) === "Pit project" ? `<span class="pittag">PIT</span>` : ""}<small class="${st}">${q.avail + q.down ? `avail ${hm(q.avail)}${q.BD ? " · BD " + hm(q.BD) : ""}${q.PM ? " · PM " + hm(q.PM) : ""}` : "-"}</small>${E.length ? `<small class="why">${esc([...new Set(E.map(e => e.reason).filter(Boolean))].join("; "))}</small>` : ""}${mdocBtns(mc, d, sh)}</div><div class="hbcells">${(() => { let prev = ""; return H.map(h => { const c = cell(mc, h, prev); prev = hStart(d, h) <= now ? cellVal(d, mc, h) : ""; return c; }).join(""); })()}</div></div>`; }
      const st = stateNow(mc), why = st !== "OP" ? reasonNow(mc) : "";
      return `<div class="hbrow"><div class="hbm"><b>${esc(mc)}</b>${isRB(mc) && areaOf(d, mc, sh) === "Pit project" ? `<span class="pittag">PIT</span>` : ""}${svcFlag(mc) ? `<span class="svcdue">Service due ${pmText(mc)}</span>` : ""}<small class="${st === "?" ? "OP" : st}">${st === "?" ? "Operational" : st === "OP" ? "Operating" : st === "SB" ? "Refuelling" : st === "OFF" ? "Not on site" : TYPES[st] || st}</small>${why ? `<small class="why">${esc(why)}</small>` : ""}${mdocBtns(mc, d, sh)}</div><div class="hbcells">${(() => { let prev = ""; return H.map(h => { const c = cell(mc, h, prev); prev = hStart(d, h) <= now ? cellVal(d, mc, h) : ""; return c; }).join(""); })()}</div></div>`; }).join("")}</div>`).join("")}</section>`;
}
/* dashboard: a machine with a breakdown or planned maintenance this shift shows its job card, quotation and requisition to download (uploaded in Maintenance), or "none so far" */
/* one button per kind of document: several files (pages photographed one by one) come down as one PDF */
function docBtn(X, t, mark) { if (!X.length) return ""; if (X.length === 1) return `<button class="sm ghost" data-dview="${esc(X[0].id)}" title="${esc(X[0].name)}">${mark} ${esc(t)}</button>`;
  const x0 = X[0]; return `<button class="sm ghost" data-dmerge="${X.map(x => esc(x.id)).join(",")}" data-dname="${esc(`${x0.machine || "TKR"} ${t} ${fmt(x0.date).slice(0, 5).replace("/", "-")}`)}" title="All ${X.length} files as one PDF">${mark} ${esc(t)} (${X.length})</button>`; }
async function docsPdf(ids, name) { const L = ids.map(id => R("doc").find(x => x.id === id)).filter(Boolean).sort((a, b) => (a.editedAt || 0) - (b.editedAt || 0)); if (!L.length) return;
  await new Promise((res, rej) => { if (window.PDFLib) return res(); const sc = document.createElement("script"); sc.src = "../lib/pdf-lib.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const { PDFDocument } = window.PDFLib, pdf = await PDFDocument.create(), A4 = [595.28, 841.89]; let n = 0, miss = 0;
  for (const x of L) { const v = await docData(x); if (!v || !/^data:(image\/(jpeg|png)|application\/pdf)/.test(v)) { miss++; continue; } const bytes = Uint8Array.from(atob(v.split(",")[1]), ch => ch.charCodeAt(0));
    if (/^data:application\/pdf/.test(v)) { try { const src = await PDFDocument.load(bytes, { ignoreEncryption: true }); for (const pg of await pdf.copyPages(src, src.getPageIndices())) pdf.addPage(pg); n++; } catch (e) { console.warn(e); miss++; } continue; }
    const img = /^data:image\/png/.test(v) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes), sz = img.width > img.height ? [A4[1], A4[0]] : A4, pg = pdf.addPage(sz), k = Math.min((sz[0] - 40) / img.width, (sz[1] - 40) / img.height);
    pg.drawImage(img, { x: (sz[0] - img.width * k) / 2, y: (sz[1] - img.height * k) / 2, width: img.width * k, height: img.height * k }); n++; }
  if (!n) { toast("These files aren't on this PC yet. Open the app where they were uploaded, with signal."); return; }
  const { deliver } = await import("../lib/deliver.js"); deliver(new Blob([await pdf.save()], { type: "application/pdf" }), name.replace(/[^\w\- ]+/g, "").replace(/\s+/g, "_") + ".pdf");
  toast(`One PDF with ${n} file${n === 1 ? "" : "s"}${miss ? ` (${miss} Word/Excel or not on this PC, left out)` : ""}.`); }
function mdocBtns(mc, d, sh) { const [a, b] = shiftWin(d, sh), E = downEvs(mc).filter(e => (e.type === "BD" || e.type === "PM") && !e.deleted && toMs(e.start) < b && evEnd(e) > a), C = cellsOf(d, mc);
  if (!E.length) { const J = R("doc").filter(x => MDOCS.includes(x.type) && x.machine === mc && x.date === d && (!x.shift || x.shift === sh)); if (!J.length) return "";   // no stop: only show documents that were uploaded for it (e.g. a service job card while it kept working)
    return `<div class="mdocs">${MDOCS.map(t => { const X = J.filter(q => q.type === t); return X.length ? docBtn(X, t, "⬇") : ""; }).join("")}</div>`; }
  const D = R("doc").filter(x => MDOCS.includes(x.type) && (E.some(e => x.ev === e.id) || (x.machine === mc && x.date === d))).sort((p, q) => (q.editedAt || 0) - (p.editedAt || 0));
  return `<div class="mdocs">${[["Job card", "Job card"], ["Quotation", "Quote"], ["Requisition", "Req"]].map(([t, l]) => { const X = D.filter(q => q.type === t); return X.length > 1 ? `<button class="sm" data-dmerge="${X.map(x => esc(x.id)).join(",")}" data-dname="${esc(`${mc} ${t} ${fmt(d).slice(0, 5).replace("/", "-")}`)}" title="All ${X.length} as one PDF">⬇ ${l} (${X.length})</button>` : X.length ? `<button class="sm" data-ddl="${esc(X[0].id)}" title="Download the ${t.toLowerCase()} for ${esc(mc)}">⬇ ${l}</button>` : `<span class="none">${l}: none so far</span>`; }).join("")}</div>`; }
function evLine(e, ro) {
  const dur = (evEnd(e) - toMs(e.start)) / 36e5;
  return `<div class="evrow"><span class="tag ${e.type}">${e.type}</span><div><b>${esc(e.machine)}</b> · ${TYPES[e.type]}<br><span class="t">${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)} → ${e.end ? `${e.end.slice(0, 10) !== e.start.slice(0, 10) ? fmt(e.end.slice(0, 10)).slice(0, 5) + " " : ""}${hhmm(e.end)}` : "still going"} · ${hm(dur)} h</span>${e.action || e.owner || e.eta ? `<br><small class="t">${[e.action && "Action: " + esc(e.action), e.owner && "Who: " + esc(e.owner), e.eta && "ETA " + fmt(e.eta)].filter(Boolean).join(" · ")}</small>` : e.end ? "" : `<br><small class="t" style="color:var(--gold)">No action or ETA logged – tap Change to add</small>`}${e.reason ? `<br><small class="muted">${esc(e.reason)}</small>` : ""}<br><small class="muted">by ${esc(e.by)}${e.endBy && e.endBy !== e.by ? `, closed by ${esc(e.endBy)}` : ""}</small></div>
    ${ro ? "" : `<div class="row" style="flex-direction:column;gap:6px">${e.end ? "" : `<button class="sm primary" data-up="${e.id}">Back up now</button>`}<button class="sm" data-edit="${e.id}">Change</button><button class="sm ghost" data-mail="${e.id}">Email</button></div>`}</div>`;
}
const ckMemo = new Map(), chkKey = (d, item) => { let k = ckMemo.get(item); if (k === undefined) { k = item.replace(/\W+/g, ""); ckMemo.set(item, k); } return `chk_${d}_${k}`; };
const chkDone = d => R("chk").filter(c => c.date === d).reduce((n, c) => n + COLS.filter(k => c[k] === "✓").length, 0);
function checklist(d) {
  const get = item => byId(chkKey(d, item)) || {};
  return `<p class="muted" style="margin-top:0">Tap a box: empty → ✓ received → ✗ not received → empty. The time and your name are saved with it.</p><div class="tbl card" style="padding:0"><table class="chk"><thead><tr><th>Section</th><th>Item</th>${COLS.map(c => `<th>${c}</th>`).join("")}<th>Updated</th><th>Comment</th></tr></thead><tbody>
    ${CHECK.flatMap(([sec, items]) => items.map((it, i) => { const c = get(it); return `<tr><td>${i ? "" : `<b>${esc(sec)}</b>`}</td><td>${esc(it)}</td>${COLS.map(k => `<td><button class="tick ${c[k] === "✓" ? "y" : c[k] === "✗" ? "n" : ""}${lockedV(c, k) ? ` lk" data-lockf="${esc(c.id)}|${k}` : `" data-chk="${esc(d)}|${esc(it)}|${k}`}">${c[k] || " "}</button></td>`).join("")}
      <td class="muted" style="white-space:nowrap">${c.editedAt ? `${new Date(c.editedAt).toTimeString().slice(0, 5)} ${esc(c.by)}` : ""}</td><td>${lockedV(c, "comment") ? `<input class="lk" readonly data-lockf="${esc(c.id)}|comment" value="${esc(c.comment)}" style="min-width:160px">` : `<input data-chkc="${esc(d)}|${esc(it)}" value="${esc(c.comment || "")}" placeholder="…" style="min-width:160px">`}</td></tr>`; })).join("")}</tbody></table></div>`;
}
function availView() {
  const F = fleet(date), d = date, rowsFor = L => L.map(m => [m, daySum(m, d)]);
  const pc = v => v == null ? "–" : Math.round(v * 100) + "%";
  return pageHead("Machine availability", fmt(d), dow(d), "", "From the logged times: a day runs 06:00 to 06:00. Refuelling and standby count as operating; not in use is left out.")
    + `<div class="mhead">${dateBar()}</div>`
    + F.map(([g, L]) => { const rows = rowsFor(L), tot = rows.reduce((a, [, s]) => { if (s) for (const k of ["avail", "BD", "PM", "SB", "NU", "down"]) a[k] = (a[k] || 0) + s[k]; return a; }, {});
      return `<section class="card"><h2>${esc(g)}</h2><div class="tbl"><table class="avt"><thead><tr><th>Machine</th><th>Available h</th><th>Breakdown h</th><th>Planned maint. h</th><th>Refuelling h</th><th>Not in use h</th><th>Availability</th></tr></thead><tbody>
        ${rows.map(([m, s]) => `<tr><td><b>${esc(m)}</b></td>${s ? `<td class="num">${h2(s.avail)}</td><td class="num ${s.BD ? "hot" : ""}">${h2(s.BD)}</td><td class="num">${h2(s.PM)}</td><td class="num">${h2(s.SB)}</td><td class="num">${h2(s.NU)}</td><td class="num pct">${pc(s.pct)}</td>` : '<td colspan="6" class="muted">not started</td>'}</tr>`).join("")}
        <tr class="tot"><td>Total</td><td class="num">${h2(tot.avail || 0)}</td><td class="num">${h2(tot.BD || 0)}</td><td class="num">${h2(tot.PM || 0)}</td><td class="num">${h2(tot.SB || 0)}</td><td class="num">${h2(tot.NU || 0)}</td><td class="num pct">${pc((tot.avail || 0) + (tot.down || 0) ? tot.avail / (tot.avail + tot.down) : null)}</td></tr></tbody></table></div></section>`; }).join("")
    + delaySummary(d.slice(0, 7))
    + `<div class="openers">${sheet("month", `Month: ${monthName(d.slice(0, 7))}`, monthGrid(d.slice(0, 7)), { icon: icon("shifts"), sub: "available hours per machine per day, with month totals" })}</div>`;
}
/* delay summary for the month, per machine and per cause (like the Delay summary sheet in the metres workbook) */
const CAUSES = [["Waiting for GET / drill bits", /\bget\b|\bbits?\b|drill bit/], ["Stuck rods / retrieving rods", /stuck|retriev|recover/], ["Service and maintenance", /service|maint|250\s*hr|weekly|daily/],
  ["Tyres", /tyre|tire|puncture|flat/], ["Engine", /engine|overheat|starter|stater|battery|alternator/], ["Hydraulics", /hydr|hose|pipe|burst|leak|oil|cylinder/], ["Electrical", /electric|wiring|fuse|light|radio|power|sensor/],
  ["Brakes and steering", /brake|steer/], ["Compressor", /compressor|air/], ["Diesel / refuelling", /diesel|refuel|refill|fuel/], ["Waiting for parts or mechanic", /waiting|parts|spares|mechanic|fitter|boilermaker/],
  ["Tramming", /tram/], ["Blasting", /blast/], ["No operator", /operator|driver/]];
function causeOf(e) { const t = String(e.reason || "").toLowerCase().trim(); if (e.type === "PM" && !t) return "Planned maintenance"; if (!t) return "No reason written";
  for (const [n, rx] of CAUSES) if (rx.test(t)) return n; return e.reason.trim().replace(/^./, c => c.toUpperCase()); }
/* metres and tally-sheet delays per drill rig, shared by the Metres section (same figures as its Delay summary) */
const rigKey = r => String(r || "").replace(/\s+/g, "").toUpperCase();
/* targets set by the admin over a period of months: drilling metres for the period, and machine hours per machine for the period.
   What was achieved each month is kept in the targets record, so months older than the ones on this PC still count. */
const tgtRec = () => byId("targets") || null;
const monthsIn = (a, b) => { const L = []; for (let m = a; m <= b; m = shiftMonth(m, 1)) L.push(m); return L; };
function metresIn(ym) { let t = 0, any = false; for (const r of R("mtr").filter(r => r.ym === ym)) { let L = []; try { L = JSON.parse(r.data || "[]"); } catch {} for (const x of L) { const v = +x.metres; if (v) { t += v; any = true; } else if (x.metres !== undefined && x.metres !== "") any = true; } } return any ? t : null; }
function machHrsIn(ym, mc) { let t = 0, any = false; const end = ym === today().slice(0, 7) ? today() : monthEnd(ym);   // hour meter movement (shiftMachHrs), otherwise the OP boxes
  for (let d = ym + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { const m = meterOf(d, mc, sh), C = cellsOf(d, mc); if (mv(m.close) != null || HRS(sh).some(h => C[h] === "OP")) { t += shiftMachHrs(d, mc, sh); any = true; } }
  return any ? t : null; }
async function keepAchieved() { const T0 = tgtRec(); if (!T0 || !me) return; const A = { ...(T0.ach || {}) }; let ch = false;
  for (const ym of monthsIn(T0.from, T0.to).filter(m => m <= today().slice(0, 7))) { const have = R("mtr").some(r => r.ym === ym) || R("hr").some(r => r.ym === ym); if (!have) continue;
    const mt = metresIn(ym), hrs = {}; for (const mc of Object.keys(T0.hrs || {})) { const v = machHrsIn(ym, mc); if (v != null) hrs[mc] = Math.round(v * 100) / 100; }
    const nx = { metres: mt, hrs }; if (JSON.stringify(A[ym] || {}) !== JSON.stringify(nx)) { A[ym] = nx; ch = true; } }
  if (ch) await put({ ...T0, ach: A }); }
function shiftsLeft(to) { const now = Date.now(); let n = 0; for (let d = today(); d <= monthEnd(to); d = addDays(d, 1)) for (const sh of ["Day", "Night"]) if (shiftWin(d, sh)[1] > now) n++; return n; }
function targetLines() { const T0 = tgtRec(); if (!T0 || T0.to < today().slice(0, 7)) return [];
  const months = monthsIn(T0.from, T0.to), cur = today().slice(0, 7), done = months.filter(m => m <= cur), left = months.filter(m => m >= cur).length, sl = shiftsLeft(T0.to), A = T0.ach || {};
  const per = `${fmtM(T0.from)} to ${fmtM(T0.to)} (${months.length} month${months.length === 1 ? "" : "s"}, ${left} to go incl. this one, ${sl} shifts left)`;
  const L = ["", `*Targets – ${per}*`], plan = [];
  if (+T0.metres > 0) { const got = done.reduce((t, m) => t + ((m === cur ? metresIn(m) : A[m]?.metres ?? metresIn(m)) || 0), 0), need = Math.max(0, +T0.metres - got);
    const rigs = fleet().flatMap(([, M]) => M).filter(mc => /^TDR/.test(mc) && ["OP", "?", "SB"].includes(stateNow(mc))).length;
    L.push(`Drilling metres: ${Math.round(got).toLocaleString("en-ZA")} m of ${Math.round(+T0.metres).toLocaleString("en-ZA")} m (${Math.round(got / +T0.metres * 100)}%) · ${Math.round(need).toLocaleString("en-ZA")} m still needed`);
    if (need > 0) { L.push(`Needed: ${Math.ceil(need / Math.max(1, left)).toLocaleString("en-ZA")} m per month · ${sl ? Math.ceil(need / sl).toLocaleString("en-ZA") : "–"} m per shift${rigs ? ` · ${sl ? Math.ceil(need / sl / rigs).toLocaleString("en-ZA") : "–"} m per rig per shift with ${rigs} rig${rigs === 1 ? "" : "s"} available` : ""}`);
      plan.push(rigs ? `Drilling: ${sl ? Math.ceil(need / sl).toLocaleString("en-ZA") : "–"} m per shift from now to reach the metres target` : `Drilling: no rig available – a rig must be back on site to start closing the ${Math.round(need).toLocaleString("en-ZA")} m gap`); } }
  const H = Object.entries(T0.hrs || {}).filter(([, v]) => +v > 0);
  if (H.length) { L.push("Machine hours (target for the period):");
    for (const [mc, tg] of H) { const got = done.reduce((t, m) => t + ((m === cur ? machHrsIn(m, mc) : A[m]?.hrs?.[mc] ?? machHrsIn(m, mc)) || 0), 0), need = Math.max(0, +tg - got), ps = sl ? need / sl : 0;
      L.push(`${mc}: ${hm(got)} of ${hm(+tg)} h${need > 0 ? ` · ${hm(ps)} h per shift needed${ps > 12 ? " – not reachable in the time left" : ""}` : " · target reached"}`);
      if (need > 0 && ["BD", "PM"].includes(stateNow(mc))) plan.push(`${mc}: back in service needed – ${hm(need)} h still to work`); else if (ps > 10) plan.push(`${mc}: ${hm(ps)} h per shift needed – keep downtime to a minimum`); } }
  if (plan.length) L.push("", "*Action plan*", ...plan.map((x, i) => `${i + 1}. ${x}`));
  return L; }
const fmtM = ym => monthName(ym).replace(/ (\d{4})$/, " $1");
function mtrSlots(from, to) { const S = new Map();
  for (const r of R("mtr")) { if (r.ym < from.slice(0, 7) || r.ym > to.slice(0, 7)) continue; let L = []; try { L = JSON.parse(r.data || "[]"); } catch {}
    for (const x of L) if (x.date >= from && x.date <= to) S.set(`${x.date}|${x.shift}|${x.rig}`, x); }
  return S; }
function dsData(from, to) { const k = `ds|${from}|${to}`; if (lkMemo.has(k)) return lkMemo.get(k); const v = dsData0(from, to); lkMemo.set(k, v); return v; }
function dsData0(from, to) {
  const a = toMs(from + "T06:00"), b = Math.min(toMs(addDays(to, 1) + "T06:00"), Date.now()), ALL = fleet(from).flatMap(([, L]) => L);
  const days = []; for (let x = from; x <= to && x <= today(); x = addDays(x, 1)) days.push(x);
  const per = ALL.map(mc => { const t = days.reduce((o, x) => { const z = daySum(mc, x); if (z) for (const k of ["avail", "BD", "PM", "down"]) o[k] += z[k]; return o; }, { avail: 0, BD: 0, PM: 0, down: 0 });
    const E = evsOf(mc).filter(e => (e.type === "BD" || e.type === "PM") && toMs(e.start) < b && evEnd(e) > a);
    return { mc, g: groupOf(mc), ...t, nBD: E.filter(e => e.type === "BD").length, nPM: E.filter(e => e.type === "PM").length }; });
  const lines = evs().filter(e => (e.type === "BD" || e.type === "PM") && toMs(e.start) < b && evEnd(e) > a).map(e => ({ e, h: (Math.min(evEnd(e), b) - Math.max(toMs(e.start), a)) / 36e5, cause: causeOf(e) }))
    .sort((x, y) => toMs(x.e.start) - toMs(y.e.start));
  const C = new Map(); for (const l of lines) { const c = C.get(l.cause) || { cause: l.cause, h: 0, n: 0, M: new Map() }; c.h += l.h; c.n++; c.M.set(l.e.machine, (c.M.get(l.e.machine) || 0) + l.h); C.set(l.cause, c); }
  const T = per.reduce((o, x) => { for (const k of ["avail", "BD", "PM", "down", "nBD", "nPM"]) o[k] += x[k]; return o; }, { avail: 0, BD: 0, PM: 0, down: 0, nBD: 0, nPM: 0 });
  const tdr = ALL.filter(mc => /^TDR/i.test(mc)), slots = mtrSlots(from, to);
  const B = bdData(slots, from, to, [...new Set([...slots.values()].map(x => x.rig))].sort((x, y) => tdr.findIndex(t => rigKey(t) === rigKey(x)) - tdr.findIndex(t => rigKey(t) === rigKey(y))));
  return { from, to: days.at(-1) || from, days, per, lines, causes: [...C.values()].sort((x, y) => y.h - x.h), T, B, avOf: rig => per.find(p => rigKey(p.mc) === rigKey(rig)) };
}
/* the graphs, the same on screen and in the Excel */
function dsCharts(D) {
  const out = [], per = D.per.filter(x => x.avail + x.down > 0), B = D.B, col = ["#d4a12a", "#111111", "#2e7d4f"];
  if (per.length) {
    out.push(chartPng("Availability per machine (%)", per.map(x => x.mc), [{ name: "Availability %", color: "#2e7d4f", vals: per.map(x => Math.round(x.avail / (x.avail + x.down) * 1000) / 10) }], { unit: "%" }));
    const dn = per.filter(x => x.BD + x.PM > 0);
    if (dn.length) out.push(chartPng("Hours down per machine (New Control)", dn.map(x => x.mc), [{ name: "Breakdown", color: "#b3261e", vals: dn.map(x => Math.round(x.BD * 60) / 60) }, { name: "Planned maintenance", color: "#1f4e78", vals: dn.map(x => Math.round(x.PM * 60) / 60) }], { unit: " h" })); }
  if (D.causes.length) out.push(chartPng("Hours down per cause (New Control)", D.causes.map(c => c.cause), [{ name: "Hours", color: "#d4a12a", vals: D.causes.map(c => Math.round(c.h * 60) / 60) }], { unit: " h" }));
  if (B.cats.length) out.push(chartPng("Drill rigs: hours lost per cause (shift reports)", B.cats.map(c => c.cat), B.rigs.map((x, k) => ({ name: x, color: col[k % 3], vals: B.cats.map(c => c.per[k]) })), { unit: " h" }));
  if (B.mach.length) { out.push(chartPng("Drill rigs: metres drilled", B.mach.map(m => m.rig), [{ name: "Metres", color: "#d4a12a", vals: B.mach.map(m => m.metres) }], { unit: " m" }));
    out.push(chartPng("Drill rigs: shifts working and not working", B.mach.map(m => m.rig), [{ name: "Working", color: "#2e7d4f", vals: B.mach.map(m => m.working) }, { name: "Not working", color: "#b3261e", vals: B.mach.map(m => m.down) }], { dec: 0 })); }
  return out;
}
const pcOfT = t => t && t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 1000) / 10 + "%" : "–";
function delaySummary(m) {
  const D = dsData(m + "-01", monthEnd(m)), { per, causes, lines, T, B } = D, h1 = v => hm(v || 0);
  const drill = B.all.length ? `<h3 style="margin:16px 0 6px">Drill rigs · metres and delays from the Metres section</h3>
    <div class="tbl"><table class="avt"><thead><tr><th>Machine</th><th>Shifts working</th><th>Shifts not working</th><th>Metres</th><th>Delay time (shift reports)</th><th>Available (New Control)</th><th>Availability</th></tr></thead><tbody>
      ${B.mach.map(x => { const av = D.avOf(x.rig); return `<tr><td><b>${esc(x.rig)}</b></td><td class="num">${x.working}</td><td class="num">${x.down}</td><td class="num">${(+x.metres || 0).toFixed(1)}</td><td class="num">${h1(x.hours)}</td><td class="num">${av ? hm(av.avail) : "–"}</td><td class="num pct">${pcOfT(av)}</td></tr>`; }).join("")}</tbody></table></div>
    <div class="tbl" style="margin-top:10px"><table class="avt"><thead><tr><th>Delay</th>${B.rigs.map(r => `<th>${esc(r)} time</th>`).join("")}<th>Total time</th>${B.rigs.map(r => `<th>Times recorded ${esc(r)}</th>`).join("")}</tr></thead><tbody>
      ${B.cats.map(c => `<tr><td>${esc(c.cat)}</td>${c.per.map(v => `<td class="num">${h1(v)}</td>`).join("")}<td class="num"><b>${h1(c.total)}</b></td>${c.times.map(v => `<td class="num">${v}</td>`).join("")}</tr>`).join("")}
      <tr class="tot"><td>Total</td>${B.rigs.map((r, i) => `<td class="num">${h1(B.cats.reduce((n, c) => n + c.per[i], 0))}</td>`).join("")}<td class="num">${h1(B.total)}</td>${B.rigs.map((r, i) => `<td class="num">${B.cats.reduce((n, c) => n + c.times[i], 0)}</td>`).join("")}</tr></tbody></table></div>
    <details style="margin-top:8px"><summary style="cursor:pointer;font-weight:600">Every delay on the shift reports (${B.lines.length})</summary><div class="tbl"><table class="avt"><thead><tr><th>Delay (as written on the shift report)</th><th>Date</th><th>Shift</th><th>Machine</th><th>Category</th><th>Time</th></tr></thead><tbody>
      ${B.lines.map(l => `<tr><td>${esc(l.text)}</td><td>${fmt(l.date)}</td><td>${l.shift}</td><td>${esc(l.rig)}</td><td>${esc(l.cat || "")}</td><td class="num">${l.hours == null ? "" : h1(l.hours)}</td></tr>`).join("")}</tbody></table></div></details>`
    : `<p class="muted" style="margin-top:14px">Drill rig metres and shift-report delays show here once the Metres section has synced this month.</p>`;
  return `<section class="card"><h2>Delay summary · ${monthName(m)}</h2><p class="muted" style="margin-top:0">${fmt(D.from)} to ${fmt(D.to)} · times are hours:minutes (0:58 = 58 minutes).</p>
    <div class="tbl"><table class="avt"><thead><tr><th>Group</th><th>Machine</th><th>Available</th><th>Breakdown</th><th>Planned maint.</th><th>Down</th><th>Availability</th><th>Times broken down</th><th>Times in maintenance</th></tr></thead><tbody>
      ${per.map(x => `<tr><td class="muted">${esc(x.g)}</td><td><b>${esc(x.mc)}</b></td><td class="num">${hm(x.avail)}</td><td class="num ${x.BD ? "hot" : ""}">${hm(x.BD)}</td><td class="num">${hm(x.PM)}</td><td class="num">${hm(x.down)}</td><td class="num pct">${pcOfT(x)}</td><td class="num">${x.nBD}</td><td class="num">${x.nPM}</td></tr>`).join("")}
      <tr class="tot"><td></td><td>Total</td><td class="num">${hm(T.avail)}</td><td class="num">${hm(T.BD)}</td><td class="num">${hm(T.PM)}</td><td class="num">${hm(T.down)}</td><td class="num pct">${pcOfT(T)}</td><td class="num">${T.nBD}</td><td class="num">${T.nPM}</td></tr></tbody></table></div>
    <div class="tbl" style="margin-top:12px"><table class="avt"><thead><tr><th>Cause</th><th>Time</th><th>Times recorded</th><th>Machines</th></tr></thead><tbody>
      ${causes.map(c => `<tr><td>${esc(c.cause)}</td><td class="num">${hm(c.h)}</td><td class="num">${c.n}</td><td>${[...c.M].sort((x, y) => y[1] - x[1]).map(([k, v]) => `${esc(k)} ${hm(v)}`).join(" · ")}</td></tr>`).join("") || '<tr><td colspan="4" class="muted">No breakdowns or maintenance logged this month.</td></tr>'}</tbody></table></div>
    <details style="margin-top:10px"><summary style="cursor:pointer;font-weight:600">Every breakdown and maintenance, one by one (${lines.length})</summary><div class="tbl"><table class="avt"><thead><tr><th>Date</th><th>Machine</th><th>Type</th><th>From</th><th>To</th><th>Time</th><th>Cause</th><th>Reason / comments</th></tr></thead><tbody>
      ${lines.map(l => `<tr><td>${fmt(l.e.start.slice(0, 10))}</td><td><b>${esc(l.e.machine)}</b></td><td>${TYPES[l.e.type]}</td><td>${hhmm(l.e.start)}</td><td>${l.e.end ? (l.e.end.slice(0, 10) !== l.e.start.slice(0, 10) ? fmt(l.e.end.slice(0, 10)).slice(0, 5) + " " : "") + hhmm(l.e.end) : "still going"}</td><td class="num">${hm(l.h)}</td><td>${esc(l.cause)}</td><td>${esc(l.e.reason || "")}</td></tr>`).join("")}</tbody></table></div></details>
    ${drill}
    <details style="margin-top:12px" open><summary style="cursor:pointer;font-weight:600">Graphs</summary><div style="display:grid;gap:12px;margin-top:8px">${(() => { try { return dsCharts(D).map(c => `<img src="${c.url || c.png}" decoding="async" alt="" style="width:100%;max-width:900px;height:auto;border:1px solid #e6e0d2;border-radius:6px">`).join(""); } catch { return ""; } })()}</div></details></section>`;
}
function monthGrid(m) {
  const days = []; for (let x = m + "-01"; x <= monthEnd(m); x = addDays(x, 1)) days.push(x);
  return `<div class="card grid30" style="padding:0"><table><thead><tr><th>Machine</th>${days.map(x => `<th>${+x.slice(8)}</th>`).join("")}<th>Avail h</th><th>BD h</th><th>PM h</th><th>SB h</th><th>Avail %</th></tr></thead><tbody>
    ${fleet(m + "-01").map(([g, L]) => `<tr><td colspan="${days.length + 6}" style="color:var(--gold);font-weight:700">${esc(g)}</td></tr>` + L.map(mc => { const S = days.map(x => daySum(mc, x)), t = S.reduce((a, s) => { if (s) for (const k of ["avail", "BD", "PM", "SB", "down"]) a[k] += s[k]; return a; }, { avail: 0, BD: 0, PM: 0, SB: 0, down: 0 });
      return `<tr><td><b>${esc(mc)}</b></td>${S.map(s => `<td class="${s && s.BD ? "hot" : ""}">${s ? hm(s.avail) : ""}</td>`).join("")}<td>${h2(t.avail)}</td><td>${h2(t.BD)}</td><td>${h2(t.PM)}</td><td>${h2(t.SB)}</td><td><b>${t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 100) + "%" : "–"}</b></td></tr>`; }).join("")).join("")}</tbody></table></div>`;
}
function docsView() {
  return pageHead("Data and documents", fmt(date), dow(date), "", "The daily checklist. It saves as you tap.") + `<div class="mhead">${dateBar()}</div>` + checklist(date);
}
const invKey = (m, svc, doc) => `inv_${m}_${(svc + "_" + doc).replace(/\W+/g, "")}`;
const addKey = (m, item) => `add_${m}_${item.replace(/\W+/g, "")}`;
function invView() {
  const m = month, mb = `<div class="mbar"><button data-mnav="-1">‹</button><b>${monthName(m)}</b><button data-mnav="1" ${m >= today().slice(0, 7) ? "disabled" : ""}>›</button></div>`;
  const rec = id => byId(id) || {};
  const sup = SUPPORT.map(([svc, docs, person]) => { const D = docs.map(dc => ({ dc, r: rec(invKey(m, svc, dc)) })), ready = D.every(x => x.r.done === "✓");
    return `<tr class="${ready ? "" : ""}"><td><b>${esc(svc)}</b><br><small class="muted">${esc(rec(invKey(m, svc, "_person")).person || person)}</small></td><td>${D.map(x => `<div class="row" style="gap:8px;margin:3px 0"><button class="tick ${x.r.done === "✓" ? "y" : x.r.done === "✗" ? "n" : ""}${lockedV(x.r, "done") ? ` lk" data-lockf="${esc(x.r.id)}|done` : `" data-inv="${esc(svc)}|${esc(x.dc)}`}">${x.r.done || " "}</button>${esc(x.dc)}</div>`).join("")}</td><td>${ready ? '<span class="tag OP">READY</span>' : ""}</td></tr>`; }).join("");
  const add = ADDITIONAL.map(([it, person, note]) => { const r = rec(addKey(m, it));
    return `<tr><td>${esc(it)}${note ? `<br><small class="muted">${esc(note)}</small>` : ""}</td><td><button class="tick ${r.done === "✓" ? "y" : r.done === "✗" ? "n" : ""}${lockedV(r, "done") ? ` lk" data-lockf="${esc(r.id)}|done` : `" data-add="${esc(it)}`}">${r.done || " "}</button></td><td>${esc(r.person || person)}</td>${["collector", "notes"].map(k => `<td>${lockedV(r, k) ? `<input class="lk" readonly data-lockf="${esc(r.id)}|${k}" value="${esc(r[k])}">` : `<input data-addc="${esc(it)}|${k}" value="${esc(r[k] || "")}" placeholder="${k === "collector" ? "name" : "…"}">`}</td>`).join("")}</tr>`; }).join("");
  const nDone = ADDITIONAL.filter(([it]) => rec(addKey(m, it)).done === "✓").length;
  return pageHead("Invoicing", "Supporting documents", monthName(m), "", "Tick each document when it is received. A service shows READY when all its documents are in.") + `<div class="mhead">${mb}</div>`
    + `<div class="tiles">${(() => { const r = SUPPORT.filter(([svc, docs]) => docs.every(dc => rec(invKey(m, svc, dc)).done === "✓")).length; return `<div class="tile ${r === SUPPORT.length ? "good" : ""}"><div class="l">Services ready to invoice</div><div class="n">${r} of ${SUPPORT.length}</div></div><div class="tile ${nDone === ADDITIONAL.length ? "good" : ""}"><div class="l">Additional documents</div><div class="n">${nDone} of ${ADDITIONAL.length}</div></div>`; })()}</div>`
    + `<div class="openers">${sheet("sup", `Supporting documents per service – ${monthName(m)}`, `<div class="tbl card" style="padding:0"><table><thead><tr><th>Service / machine</th><th>Supporting documents</th><th>Ready</th></tr></thead><tbody>${sup}</tbody></table></div>`, { icon: icon("docs"), sub: "per service, with the person responsible" })}
      ${sheet("add", `Additional documents – ${monthName(m)}`, `<div class="tbl card" style="padding:0"><table><thead><tr><th>Additional document</th><th>Done</th><th>Person responsible</th><th>New Control collector</th><th>Notes</th></tr></thead><tbody>${add}</tbody></table></div>`, { icon: icon("missing"), sub: `${nDone} of ${ADDITIONAL.length} received` })}</div>`;
}
function exportView() {
  const m = month, mb = `<div class="mbar"><button data-mnav="-1">‹</button><b>${monthName(m)}</b><button data-mnav="1" ${m >= today().slice(0, 7) ? "disabled" : ""}>›</button></div>`;
  return pageHead("Export and sync", "One file when you need it", "", "", "")
    + `<section class="card dl-card"><h2>Download Excel (date to date)</h2><div class="mhead">${mb}</div><p class="muted">The same sheets as the control room workbook: the invoicing lists, Monthly Availability and one sheet per day with the documents, the day and night shift times, the 24-hour summary and the hourly update log.</p><div class="row" style="align-items:flex-end;margin-top:10px"><label style="flex:1 1 150px">From <input type="date" id="cxFrom" value="${m}-01" max="${today()}"></label><label style="flex:1 1 150px">To <input type="date" id="cxTo" value="${monthEnd(m) < today() ? monthEnd(m) : today()}" max="${today()}"></label><button class="primary" id="xl" style="min-height:52px;flex:1 1 200px">Download Excel for these dates</button></div><p class="muted" style="margin-bottom:0">Pick a month with ‹ › or set your own From and To dates.</p></section>`
    + `<section class="card dl-card"><h2>Availability and breakdown report (Excel)</h2><p class="muted">Every machine: hours available, breakdown and planned maintenance (h:mm), availability %, each machine's share of all breakdown time, the reasons with their share, and every breakdown shift by shift.</p><div class="row" style="align-items:flex-end;margin-top:10px"><label>From <input type="date" id="brFrom" value="${addDays(today(), -1)}"></label><label>To <input type="date" id="brTo" value="${addDays(today(), -1)}"></label><button class="ghost" id="brMonth">This month</button><button class="primary" id="brGo">Download the report</button></div></section>`
    + syncCard()
    + `<section class="card"><h2>Backup</h2><p class="muted" style="margin-top:0">Only needed if this PC never gets signal: save a backup file and load it on another PC.</p><div class="row"><button id="bk">Save a backup file</button><label class="btn" style="display:inline-flex;align-items:center;gap:8px;border:1px solid var(--line);border-radius:10px;padding:8px 14px;cursor:pointer">Load a backup <input type="file" id="rs" accept=".json" hidden></label></div></section>`;
}
function pmCard() { const P0 = pmRec() || {}, M = fleet().flatMap(([, L]) => L);
  return `<section class="card"><h2>Next maintenance</h2><p class="muted" style="margin-top:0">Type each machine's service interval in hours (for example 250). The controllers log the hour meter reading at each service on the day sheet (Last service). Next service = last service + interval; hours left = that minus the latest hour meter. Rockbreakers turn red from 50 hours left and go into minus until the service is logged. Until a service is logged you can type the due reading instead. Empty = hyphen.</p>
    <form id="fPM" autocomplete="off"><div class="grid" style="grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px">${M.map(mc => `<label>${esc(mc)} <input name="e_${esc(mc)}" inputmode="decimal" value="${P0.every?.[mc] ?? ""}" placeholder="service every (h)" title="Service interval in hours, e.g. 250"><input name="p_${esc(mc)}" inputmode="decimal" value="${P0.at?.[mc] ?? ""}" placeholder="or due at (reading)" title="Only used until a service is logged"><small class="muted">last service: ${lastSvc(mc) ? mtxt(lastSvc(mc).reading) + " · " + fmt(lastSvc(mc).date).slice(0, 5) : "-"} · now: ${lastMeter(mc, today()) ?? "-"} · left: <span${svcFlag(mc) ? ' style="color:#c0392b;font-weight:700"' : ""}>${pmText(mc)}</span></small></label>`).join("")}</div>
      <div class="row" style="margin-top:12px"><button class="primary">Save</button></div></form></section>`; }
function targetsCard() { const T0 = tgtRec() || {}, cur = today().slice(0, 7), M = fleet();
  return `<section class="card"><h2>Targets</h2><p class="muted" style="margin-top:0">Set by the admin. The shift message shows progress, what is still needed per month and per shift, and an action plan. Leave a box empty for no target.</p>
    <form id="fTgt" autocomplete="off"><div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px">
      <label>From month <input type="month" name="from" value="${T0.from || cur}" required></label><label>To month <input type="month" name="to" value="${T0.to || cur}" required></label>
      <label>Drilling metres for the whole period <input name="metres" inputmode="numeric" value="${T0.metres || ""}" placeholder="e.g. 12000"></label></div>
      <p style="margin:14px 0 6px"><b>Machine hours for the whole period</b></p>
      <div class="grid" style="grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:8px">${M.flatMap(([, L]) => L).map(mc => `<label>${esc(mc)} <input name="h_${esc(mc)}" inputmode="decimal" value="${T0.hrs?.[mc] || ""}" placeholder="hours"></label>`).join("")}</div>
      <div class="row" style="margin-top:12px"><button class="primary">Save targets</button>${T0.id ? '<button type="button" class="ghost" data-tgtclear="1">Remove targets</button>' : ""}</div></form></section>`; }
function settingsView() {
  const F = fleet(), users = R("user");
  return pageHead("Settings", "Machines and controllers", "", "", "Changes here go to every control room device with the next sync. You can also add or remove a machine on the live board.")
    + `<section class="card"><h2>Machines</h2>${F.map(([g, L], gi) => `<div style="margin-bottom:12px"><b>${esc(g)}</b><div class="row" style="margin-top:6px">${L.map(m => `<span class="tag" style="font-size:13px;padding:4px 10px">${esc(m)} <button class="sm ghost" data-rmm="${gi}|${esc(m)}" style="min-height:28px;padding:0 6px">×</button></span>`).join("")}</div>
      <div class="row" style="margin-top:6px"><input data-newm="${gi}" placeholder="Add a machine to ${esc(g)}" style="max-width:260px"><button class="sm" data-addm="${gi}">+ Add</button></div></div>`).join("")}</section>
    ${me.admin ? pendCard() + targetsCard() + pmCard() : ""}
    <section class="card"><h2>Controllers</h2><div class="res">${users.filter(u => u.status !== "declined").map(u => `<div class="ri"><div class="rt"><b>${esc(u.name)}</b><small>${u.status === "pending" ? '<span style="color:var(--gold);font-weight:600">waiting for the admin to approve</span>' : "added " + fmt(ymd(new Date(u.addedAt || u.editedAt)))}</small></div><div class="row" style="gap:6px">${u.status === "pending" && me.admin ? `<button class="sm primary" data-uok="${u.id}">Approve</button><button class="sm danger" data-uno="${u.id}">Decline</button>` : `${me.admin && u.id !== me.id ? `<button class="sm" data-rpin="${u.id}">Reset PIN</button>` : ""}${u.id === me.id || me.admin ? `<button class="sm danger" data-rmu="${u.id}">${u.id === me.id ? "Remove me" : "Remove"}</button>` : ""}`}</div></div>`).join("")}</div></section>`;
}


/* ---------- the control room workbook, as in Excel: Monthly Availability, then one sheet per day ---------- */
let sheetSel = "", sheetDirty = false;
const shiftWin = (d, sh) => sh === "Day" ? [toMs(d + "T06:00"), toMs(d + "T18:00")] : [toMs(d + "T18:00"), toMs(addDays(d, 1) + "T06:00")];
const isoAt = (d, sh, t) => sh === "Day" || t >= "18:00" ? `${d}T${t}` : `${addDays(d, 1)}T${t}`;
const tOf = ms => { const x = new Date(ms); return `${pad(x.getHours())}:${pad(x.getMinutes())}`; };
function evsIn(m, d, sh) { const [a, b] = shiftWin(d, sh); return evsOf(m).filter(e => toMs(e.start) < b && evEnd(e) > a).sort((x, y) => toMs(x.start) - toMs(y.start)); }
const n2 = v => v == null ? "" : hm(v);
function sheetTabs() {
  const m = (sheetSel && sheetSel !== "month" ? sheetSel : date).slice(0, 7), days = []; for (let x = m + "-01"; x <= monthEnd(m); x = addDays(x, 1)) days.push(x);
  return `<div class="xltabs"><button data-wbm="-1" aria-label="Month before">‹</button><b>${monthName(m)}</b><button data-wbm="1" aria-label="Next month" ${m >= today().slice(0, 7) ? "disabled" : ""}>›</button>
    <label class="xtcal" title="Go to any date"><input type="date" data-shdate="1" value="${sheetSel && sheetSel !== "month" ? sheetSel : date}" max="${today()}"></label>
    <button class="xt ${sheetSel === "month" ? "on" : ""}" data-sh="month">Monthly Availability</button>${days.map(x => `<button class="xt ${sheetSel === x ? "on" : ""}" data-sh="${x}" ${x > today() ? "disabled" : ""}>${x.slice(8)} ${MONTHS[+x.slice(5, 7) - 1].slice(0, 3)}</button>`).join("")}</div>`;
}
let wbOpen = true;   // the day sheets show on the dashboard straight away, for everyone
function workbookSection() {
  if (!sheetSel) sheetSel = date;
  if (!me && !wbOpen) return `<h2 class="sect" style="margin-top:26px">New Control workbook</h2><p class="muted" style="margin-top:-4px">The day sheets with every hour box, as the controllers fill them in.</p><button class="primary" data-wbopen="1">Show the day sheets</button>`;   // viewers: the big sheet is only drawn when asked for, so the dashboard stays quick on a phone
  return `<h2 class="sect" style="margin-top:26px">New Control workbook</h2>${!me ? '<p class="muted" style="margin-top:-4px"><b>Viewing only.</b> The hours are filled in by the controller on shift.</p>' : ""}`
    + `<p class="muted ctl-only" style="margin-top:-4px">The same sheets as the Excel. Pick OP, BD or PM in each hour box, like on the Excel. When you pick BD or PM the exact time is logged by itself, and again when you pick OP. At the end of the shift tap <b>Save and upload</b>.</p>`
    + `<div class="xlwin"><div class="xlsheet">${sheetSel === "month" ? monthSheet(date.slice(0, 7)) : daySheet(sheetSel)}</div>${sheetTabs()}</div>`;
}
function monthSheet(m) {
  const days = []; for (let x = m + "-01"; x <= monthEnd(m); x = addDays(x, 1)) days.push(x);
  const T = () => ({ avail: 0, BD: 0, PM: 0, SB: 0, down: 0, per: days.map(() => 0) });
  const add = (t, S) => { S.forEach((s, i) => { if (s) { t.per[i] += s.avail; for (const k of ["avail", "BD", "PM", "SB", "down"]) t[k] += s[k]; } }); };
  const line = (lab, t, cls = "") => `<tr class="${cls}"><td colspan="2">${lab}</td>${t.per.map(v => `<td>${v ? hm(v) : ""}</td>`).join("")}<td>${n2(t.avail)}</td><td>${n2(t.BD)}</td><td>${n2(t.PM)}</td><td>${n2(t.down)}</td><td><b>${t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 100) + "%" : ""}</b></td></tr>`;
  const fleetT = T(); let body = "";
  for (const [g, L] of fleet()) { const gt = T();
    L.forEach((mc, i) => { const S = days.map(x => daySum(mc, x)), t = T(); add(t, S); add(gt, S);
      body += `<tr>${i ? "" : `<td rowspan="${L.length}" class="grpc">${esc(g)}</td>`}<td class="lt"><b>${esc(mc)}</b></td>${S.map(s => `<td class="${s && s.BD ? "hot" : ""}">${s ? hm(s.avail) : ""}</td>`).join("")}<td>${n2(t.avail)}</td><td>${n2(t.BD)}</td><td>${n2(t.PM)}</td><td>${n2(t.down)}</td><td><b>${t.avail + t.down ? Math.round(t.avail / (t.avail + t.down) * 100) + "%" : ""}</b></td></tr>`; });
    body += line(`${esc(g)} total`, gt, "gt"); for (const k of ["avail", "BD", "PM", "SB", "down"]) fleetT[k] += gt[k]; gt.per.forEach((v, i) => fleetT.per[i] += v); }
  body += line("Fleet total", fleetT, "ft");
  return `<div class="xlhead"><b>Monthly Availability – ${monthName(m)}</b><span>TKR OPERATIONS · THARISA MINE</span><small>Available hours per machine per day (06:00 to 06:00), with month totals. Filled in by itself from the day sheets.</small></div>
    <div class="xlwrap"><table class="xl"><thead><tr><th colspan="2"></th><th colspan="${days.length}">Available time per day (hours:minutes)</th><th colspan="5">Month totals</th></tr>
    <tr><th>Group</th><th>Machine</th>${days.map(x => `<th>${+x.slice(8)}</th>`).join("")}<th>Available hrs</th><th>Breakdown hrs</th><th>Planned maint. hrs</th><th>Down hrs</th><th>Availability %</th></tr></thead><tbody>${body}</tbody></table></div>`;
}
const TSEL = v => `<option value=""></option>${Object.keys(TYPES).map(k => `<option ${k === v ? "selected" : ""}>${k}</option>`).join("")}`;
/* hourly grid, as on the Excel day sheet: one drop-down per machine per hour (OP / BD / PM).
   Hours are numbered 6..29 from 06:00 (24..29 = 00:00–06:00 the next morning). */
const HRS = sh => sh === "Day" ? [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17] : [18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29];
const hStart = (d, h) => toMs(d + "T06:00") + (h - 6) * 36e5;
const hLabel = h => `${pad(h % 24)}–${pad((h + 1) % 24)}`;
const isoOf = ms => { const x = new Date(ms); return `${ymd(x)}T${pad(x.getHours())}:${pad(x.getMinutes())}`; };
const cellsOf = (d, mc) => byId(`hr_${d}_${mc}`)?.cells || {};
const downEvs = mc => { const k = "dev|" + mc; let v = lkMemo.get(k); if (!v) { v = evsOf(mc).filter(e => e.type === "BD" || e.type === "PM"); lkMemo.set(k, v); } return v.slice(); };
/* a shift the control room worked in: every hour that has passed and has no BD or PM counts as OP (clean slate: machines are working unless marked) */
const usedCache = new Map();
function shiftUsed(d, sh) { if (curShift().key === d + "|" + sh) return true;
  const k = d + "|" + sh + "|" + recs.length; if (usedCache.has(k)) return usedCache.get(k);
  const [a, b] = shiftWin(d, sh), H = HRS(sh);
  const u = recs.some(r => !r.deleted && ((r.kind === "hr" && !r.seed && r.date === d && H.some(h => r.cells?.[h])) || (r.kind === "ev" && toMs(r.start) < b && evEnd(r) > a)));
  usedCache.set(k, u); return u; }
function cellVal(d, mc, h, C = cellsOf(d, mc)) {
  if (offAt(mc, hStart(d, h))) return hStart(d, h) <= Date.now() ? "OFF" : "";
  if (hStart(d, h) > Date.now()) return "";   // an hour that hasn't started: blank
  if (C[h] === "-") { const a0 = hStart(d, h), ex = downEvs(mc).filter(e => !e.grid && toMs(e.start) < a0 + 36e5 && evEnd(e) > a0);   // cleared box, but exact times were typed in that hour: they show
    return ex.length ? (ex.some(x => x.type === "BD") ? "BD" : "PM") : ""; }
  if ((C[h] === "BD" || C[h] === "PM") && (gridGone(mc, hStart(d, h)) || boxAfterTimes(d, mc, h, C))) return "OP";   // box picked before the real times were typed in: the times win, the machine was working
  if (C[h]) return C[h] === "SB" ? "OP" : C[h];   // refuelling / standby counts as operating
  const a = hStart(d, h), b = a + 36e5, s0 = shiftWin(d, h < 18 ? "Day" : "Night")[0];
  if (a > Date.now()) return "";
  const e = downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a && (e.end || toMs(e.start) >= s0));   // a breakdown still open from an earlier shift does not fill the new shift's boxes
  if (e.length) return e.some(x => x.type === "BD") ? "BD" : "PM";
  return "";   // nothing filled in: the box stays blank until the controller fills it
}
/* the hour before: was the machine left on breakdown or maintenance? (a timed breakdown that was closed does not carry on) */
const prevHour = (d, h) => h === 6 ? [addDays(d, -1), 29] : [d, h - 1];
function carryFrom(d, mc, h, depth = 0) {
  const k = `${d}|${mc}|${h}`; if (cvMemo.has(k)) return cvMemo.get(k); if (depth > 48) return "";
  const [d2, h2] = prevHour(d, h), a = hStart(d2, h2), b = a + 36e5; let v = "";
  if (!offAt(mc, a)) { const C = cellsOf(d2, mc);
    if (C[h2]) v = C[h2] === "BD" || C[h2] === "PM" ? C[h2] : "";   // "-" (cleared) and OP stop it
    else { const E = downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a);
      if (E.length) { const g = E.filter(e => e.grid && evEnd(e) <= b); v = g.length === E.length ? (E.some(x => x.type === "BD") ? "BD" : "PM") : (E.some(e => evEnd(e) >= b) ? (E.some(x => x.type === "BD") ? "BD" : "PM") : ""); }
      else v = carryFrom(d2, mc, h2, depth + 1); } }
  cvMemo.set(k, v); return v; }
/* one hour box: how much of it has passed, and how much of that was breakdown or maintenance (to the minute) */
function hourParts(mc, d, hr, v, inT) {
  const x = hStart(d, hr), y = Math.min(x + 36e5, Date.now()), out = { len: 0, BD: 0, PM: 0 }; if (y <= x || !v || v === "OFF") return out;
  out.len = (y - x) / 36e5; const e = hoursIn(mc, x, y);
  if ((e.BD || 0) + (e.PM || 0) > 0) { out.BD = Math.min(e.BD || 0, out.len); out.PM = Math.min(e.PM || 0, out.len - out.BD);
    if (inT === "BD" || inT === "PM") { const f = downEvs(mc).filter(q => toMs(q.start) < y && evEnd(q) > x).map(q => toMs(q.start)).sort((p2, q2) => p2 - q2)[0];   // still down from the hour before
      if (f > x) out[inT] += (Math.min(f, y) - x) / 36e5; } }
  else if (v === "BD" || v === "PM") out[v] = out.len;
  if (out.BD + out.PM > out.len) { const k = out.len / (out.BD + out.PM); out.BD *= k; out.PM *= k; }
  return out; }
/* the clock times a machine was down in a shift, worked out hour by hour exactly like shiftSum counts them */
function downTimes(mc, d, sh) {
  const [, b0] = shiftWin(d, sh), H = HRS(sh), C = cellsOf(d, mc), V = H.map(h => cellVal(d, mc, h, C)), iv = [];
  H.forEach((hr, k) => { const x = hStart(d, hr), y = Math.min(x + 36e5, Date.now(), b0); if (y <= x) return; const v = V[k], inT = k ? V[k - 1] : ""; if (!v || v === "OFF") return;
    const segs = evSegs(mc, x, y).filter(q => q.t === "BD" || q.t === "PM");
    if (segs.length) { segs.forEach(q => iv.push({ a: Math.max(q.a, x), b: Math.min(q.b, y), t: q.t }));
      if (inT === "BD" || inT === "PM") { const f = Math.min(...segs.map(q => q.a)); if (f > x) iv.push({ a: x, b: f, t: inT }); } }
    else if (v === "BD" || v === "PM") iv.push({ a: x, b: y, t: v }); });
  iv.sort((p2, q2) => p2.a - q2.a); const out = []; for (const q of iv) { const l = out.at(-1); if (l && q.a - l.b < 6e4) l.b = Math.max(l.b, q.b); else out.push({ ...q }); }
  return out; }
function shiftSum(mc, d, sh) {
  const [, b0] = shiftWin(d, sh), H = HRS(sh), C = cellsOf(d, mc), V = H.map(h => cellVal(d, mc, h, C)), filled = V.filter(v => v && v !== "OFF").length;
  let BD = 0, PM = 0, span = 0;
  H.forEach((hr, k) => { if (hStart(d, hr) >= b0) return; const q = hourParts(mc, d, hr, V[k], k ? V[k - 1] : ""); span += q.len; BD += q.BD; PM += q.PM; });
  const down = BD + PM;
  return { filled, BD, PM, down, avail: Math.max(0, span - down), SB: 0, NU: 0 };
}
function daySum(mc, d) {
  const x = shiftSum(mc, d, "Day"), y = shiftSum(mc, d, "Night"), filled = x.filled + y.filled, BD = x.BD + y.BD, PM = x.PM + y.PM, down = BD + PM;
  if (!filled && !down) return null; const avail = x.avail + y.avail;
  return { total: avail + down, avail, BD, PM, SB: 0, NU: 0, down, pct: avail + down > 0 ? avail / (avail + down) : null };
}
/* hour meter: opening and closing hours per machine per shift */
const meterOf = (d, mc, sh) => byId(`hr_${d}_${mc}`)?.meter?.[sh] || {};
/* hours to next maintenance: the hour meter reading the next maintenance is due at (set by the admin) minus the latest closing reading */
const pmRec = () => byId("pmnext") || null;
function lastMeter(mc, upTo) { const lk = "lm|" + mc + "|" + upTo; if (lkMemo.has(lk)) return lkMemo.get(lk); let best = null; for (const r of R("hr")) { if (r.kind !== "hr" || r.deleted || r.machine !== mc || r.date > upTo) continue;
    for (const sh of ["Day", "Night"]) { const M = r.meter?.[sh] || {}, v = M.close !== undefined && M.close !== "" ? +M.close : M.open !== undefined && M.open !== "" ? +M.open : null;
      if (v != null && !isNaN(v)) { const k = r.date + (sh === "Night" ? "2" : "1"); if (!best || k > best.k) best = { k, v }; } } } lkMemo.set(lk, best ? best.v : null); return best ? best.v : null; }
/* services: the hour meter reading at each service is logged (day sheet "Last service"); next service = last service + the machine's service interval (Settings).
   Without an interval or a logged service, the due reading typed in Settings is used; without that, a hyphen. */
const lastSvc = (mc, upTo = today()) => R("svc").filter(x => x.machine === mc && x.date <= upTo).sort((a, b) => (+b.reading - +a.reading) || (b.date > a.date ? 1 : -1))[0] || null;
const svcEvery = mc => { const v = pmRec()?.every?.[mc]; return v === undefined || v === "" || v === null || isNaN(+v) || +v <= 0 ? null : +v; };
function dueAt(mc, upTo = today()) { const L = lastSvc(mc, upTo), e = svcEvery(mc); if (L && e) return +L.reading + e; const at = pmRec()?.at?.[mc]; return at === undefined || at === "" || at === null ? null : +at; }
function toNextPM(mc, upTo = today()) { const at = dueAt(mc, upTo); if (at == null) return null; const m0 = lastMeter(mc, upTo); return m0 == null ? null : at - m0; }
const pmText = (mc, upTo) => { const v = toNextPM(mc, upTo); return v == null ? "-" : v < 0 ? `-${hm(-v)} h` : `${hm(v)} h`; };
const SVC_FLAG = 50;   // rockbreakers: maintenance needed from 50 hours before the service is due (red), going into minus until the service is logged
const svcFlag = mc => { const v = toNextPM(mc); return v != null && v <= SVC_FLAG && /^TKRH/.test(mc); };
const prevShift = (d, sh) => sh === "Day" ? [addDays(d, -1), "Night"] : [d, "Day"];
/* month to date: availability per machine from the 1st of the month to now (same rules as the day sheets) */
function mtdSum(mc, ym = today().slice(0, 7)) { const k = `mtd|${mc}|${ym}`; if (lkMemo.has(k)) return lkMemo.get(k);
  let avail = 0, down = 0, BD = 0, PM = 0; const end = ym === today().slice(0, 7) ? today() : monthEnd(ym);
  for (let d = ym + "-01"; d <= end; d = addDays(d, 1)) { const x = daySum(mc, d); if (x) { avail += x.avail; down += x.down; BD += x.BD; PM += x.PM; } }
  const r = { avail, down, BD, PM }; lkMemo.set(k, r); return r; }
/* rockbreakers: where each machine worked each shift – Rompad (Voyager, Genesis) or the Pit project. Carried on from the shift before until it is changed. */
const AREAS = ["Rompad", "Pit project"];
const isRB = mc => fleet().some(([g, L]) => /rock/i.test(g) && L.includes(mc));
function areaOf(d, mc, sh) { const k = `area|${d}|${mc}|${sh}`; if (lkMemo.has(k)) return lkMemo.get(k); let [d2, s2] = [d, sh], v = null;
  for (let i = 0; i < 120 && !v; i++) { v = byId(`hr_${d2}_${mc}`)?.area?.[s2] || null; [d2, s2] = prevShift(d2, s2); }
  v = v || (mc === "TKRH017" ? "Pit project" : "Rompad"); lkMemo.set(k, v); return v; }
/* machine hours of one shift, straight from the hour meter: closing reading minus the highest closing before it this month, so a machine's month always equals its last closing minus its first opening (a mis-typed opening cannot add or lose hours).
   First reading of the month: closing minus opening. No closing typed: the OP boxes. */
const mv = v => v === undefined || v === null || v === "" ? null : +v;
function meterRun(mc, ym) { const k = `mrun|${mc}|${ym}`; if (lkMemo.has(k)) return lkMemo.get(k); const out = {}, end = ym === today().slice(0, 7) ? today() : monthEnd(ym); let base = null;
  for (let d = ym + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { const m = meterOf(d, mc, sh), c = mv(m.close), o = mv(m.open); let h = 0;
    if (c != null) { const b = base ?? o; h = b != null ? Math.max(0, Math.min(12, c - b)) : 0; base = base == null ? c : Math.max(base, c); }
    else { const C = cellsOf(d, mc); h = HRS(sh).filter(x => C[x] === "OP").length; if (base != null) base += h; }
    out[`${d}|${sh}`] = h; }
  lkMemo.set(k, out); return out; }
function shiftMachHrs(d, mc, sh) { return meterRun(mc, d.slice(0, 7))[`${d}|${sh}`] || 0; }
function areaMonth(ym = today().slice(0, 7)) { const out = Object.fromEntries(AREAS.map(a => [a, { hrs: 0, avail: 0, down: 0, BD: 0, PM: 0, per: {} }])), end = ym === today().slice(0, 7) ? today() : monthEnd(ym);
  const RB = fleet().flatMap(([g, L]) => /rock/i.test(g) ? L : []);
  for (let d = ym + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > Date.now()) continue;
    for (const mc of RB) { const A = out[areaOf(d, mc, sh)] || out.Rompad, x = shiftSum(mc, d, sh), h = shiftMachHrs(d, mc, sh), p = A.per[mc] = A.per[mc] || { hrs: 0, shifts: 0, avail: 0, down: 0 };
      if (!x.filled && !x.down && !h) continue; A.hrs += h; A.avail += x.avail; A.down += x.down; A.BD += x.BD; A.PM += x.PM; p.hrs += h; p.shifts++; p.avail += x.avail; p.down += x.down; } }
  return out; }
/* each shift the controller ticks which rockbreakers are in the Pit (they move): saved per machine per shift, and a confirmation for the shift */
function pitTicks(compact) { const { d, sh } = shiftNow(), RB = fleet().flatMap(([g, L]) => /rock/i.test(g) ? L : []).filter(mc => !offNow(mc)), ok = byId(`areaok_${d}_${sh}`);
  if (!RB.length) return "";
  return `<section class="card pitticks${ok ? "" : " need"}"><h3 style="margin:0 0 4px">${ok ? "Rockbreakers in the Pit this shift" : "Confirm: which rockbreakers are in the Pit this shift?"}</h3>
    <p class="muted" style="margin:0 0 8px">${sh} shift ${fmt(d)}. Tick the ones in the Pit; the rest are at Rompad. ${ok ? `Confirmed by ${esc(ok.by || "")} at ${tOf(ok.at)}. Change a tick any time a machine moves.` : "It carries on from the last shift until you confirm or change it."}</p>
    <div class="row" style="gap:14px;flex-wrap:wrap;align-items:center">${RB.map(mc => `<label class="pt"><input type="checkbox" data-pit="${esc(mc)}" ${areaOf(d, mc, sh) === "Pit project" ? "checked" : ""} ${me ? "" : "disabled"}> <b>${esc(mc)}</b></label>`).join("")}
    ${me && !ok ? `<button class="primary sm" data-pitok="1">Confirm</button>` : ""}</div></section>`; }
/* the Pit tick beside each rockbreaker (day sheet and hour board): ticked = in the Pit that shift (highlighted), not ticked = Rompad. Carries on to the next shift until changed. */
const pitTick = (mc, d, sh) => { const on = areaOf(d, mc, sh) === "Pit project";
  return `<label class="pittick${on ? " on" : ""}" title="Tick if ${esc(mc)} is in the Pit this shift"><input type="checkbox" data-pitd="${esc(mc)}|${d}|${sh}" ${on ? "checked" : ""} ${me ? "" : "disabled"}>Pit</label>`; };
function areaCards() { const ym = today().slice(0, 7), M = areaMonth(ym), { d, sh } = shiftNow(), RB = fleet().flatMap(([g, L]) => /rock/i.test(g) ? L : []);
  return `<div class="areas">${AREAS.map(a => { const A = M[a], now = RB.filter(mc => !offNow(mc) && areaOf(d, mc, sh) === a), per = Object.entries(A.per).filter(([, p]) => p.shifts).sort((x, y) => y[1].hrs - x[1].hrs);
    return `<section class="card area"><h3>${a === "Pit project" ? "Pit project" : "Rompad"} <small class="muted">· ${monthName(ym)} to date</small></h3>
      <div class="tiles ctiles"><div class="tile"><div class="l">Machine hours</div><div class="n">${hm(A.hrs)}</div><div class="s">month to date</div></div><div class="tile good"><div class="l">Availability</div><div class="n">${pcOf(A)}</div><div class="s">available ÷ counted hours, 1st to now</div></div><div class="tile ${A.BD ? "alert" : ""}"><div class="l">Breakdown</div><div class="n">${hm(A.BD)}</div><div class="s">h:mm this month</div></div></div>
      <p class="muted" style="margin:6px 0">${sh} shift now: ${now.length ? now.map(esc).join(", ") : "-"}</p>
      <table class="mini"><thead><tr><th>Machine</th><th>Shifts</th><th>Machine hrs</th><th>Availability</th></tr></thead><tbody>${per.map(([mc, p]) => `<tr><td>${esc(mc)}</td><td>${p.shifts}</td><td>${hm(p.hrs)}</td><td>${pcOf(p)}</td></tr>`).join("") || `<tr><td colspan="4">-</td></tr>`}</tbody></table></section>`; }).join("")}</div><p class="muted" style="margin:4px 0 0">Machine hours come straight from the hour meters: each shift is its closing reading minus the machine's last closing before it, so a machine's month equals its last closing minus its first opening. Shifts with no closing typed use the OP boxes.</p>`; }
function mtdCard() { const ym = today().slice(0, 7), F = fleet();
  return `<p><button class="primary" data-mtdxl="">Download availability and breakdown report (Excel, ${monthName(ym)} to date)</button></p><p class="muted" style="margin-top:0">Availability month to date = available hours ÷ (available + breakdown + maintenance hours), from the 1st at 06:00 up to now. Available is every OP hour (working, refuelling, standby). Breakdown (BD) and planned maintenance (PM) are the down hours. Empty boxes and hours not on site are left out. A group's figure adds its machines' hours together.</p><table class="mini"><thead><tr><th>Machine</th><th>Available</th><th>Breakdown</th><th>Maintenance</th><th>Availability</th><th>Machine hrs</th></tr></thead><tbody>${F.map(([g, L]) => { const G = L.map(mc => mtdSum(mc, ym)), T0 = G.reduce((a, x) => ({ avail: a.avail + x.avail, down: a.down + x.down }), { avail: 0, down: 0 });
    return `<tr class="gh"><td colspan="4"><b>${esc(g)}</b></td><td><b>${pcOf(T0)}</b></td><td></td></tr>` + L.map((mc, i) => { const x = G[i], mh = machHrsIn(ym, mc); return `<tr><td>${esc(mc)}</td><td>${hm(x.avail)}</td><td>${hm(x.BD)}</td><td>${hm(x.PM)}</td><td><b>${pcOf(x)}</b></td><td>${mh == null ? "-" : hm(mh)}</td></tr>`; }).join(""); }).join("")}</tbody></table>`; }
function svcCard() { const F = fleet(), P = pmRec()?.at || {};
  return `<p class="muted" style="margin-top:0">Next service = last service logged + service interval. Hours left = next service minus the latest hour meter. Rockbreakers turn red at 50 hours left and go into minus until the service is logged on the day sheet (Last service). A hyphen means the last service or interval is not known yet.</p><table class="mini"><thead><tr><th>Machine</th><th>Last service</th><th>Interval</th><th>Next service at</th><th>Latest hour meter</th><th>Hours left</th></tr></thead><tbody>${F.map(([g, L]) => `<tr class="gh"><td colspan="6"><b>${esc(g)}</b></td></tr>` + L.map(mc => { const lm = lastMeter(mc, today()), at = dueAt(mc), v = toNextPM(mc), ls = lastSvc(mc), fl = svcFlag(mc);
    return `<tr${fl ? ' class="bad"' : ""}><td>${esc(mc)}</td><td>${ls ? `${mtxt(ls.reading)} · ${fmt(ls.date).slice(0, 5)}` : "-"}</td><td>${svcEvery(mc) ? svcEvery(mc) + " h" : "-"}</td><td>${at == null ? "-" : mtxt(at)}</td><td>${lm == null ? "-" : mtxt(lm)}</td><td${fl || (v != null && v < 0) ? ' style="color:#c0392b;font-weight:700"' : ""}>${fl ? "Service due " : ""}${pmText(mc)}</td></tr>`; }).join("")).join("")}</tbody></table>`; }
function lastClose(d, mc, sh) { let [d2, s2] = prevShift(d, sh); for (let i = 0; i < 60; i++) { const m = meterOf(d2, mc, s2); if (m.close != null && m.close !== "") return +m.close; if (m.open != null && m.open !== "") return null; [d2, s2] = prevShift(d2, s2); } return null; }
const meterHrs = m => m.open !== undefined && m.open !== "" && m.close !== undefined && m.close !== "" && +m.close >= +m.open ? +m.close - +m.open : null;
const mtxt = v => v == null || v === "" ? "" : String(Math.round(+v * 10) / 10).replace(".", ",");
async function setMeter(mc, d, sh, k, raw) {
  const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
  const v = String(raw).trim().replace(/\s/g, "").replace(",", "."), dsl = k === "dopen" || k === "dclose"; if (v !== "" && !/^\d+(\.\d+)?$/.test(v)) { toast(dsl ? "Type the diesel as a number, e.g. 250" : "Type the hour meter reading as a number, e.g. 12345,6"); return false; }
  const m = { ...(rec.meter?.[sh] || {}), [k]: v === "" ? "" : +v };
  if (!dsl && m.open !== undefined && m.open !== "" && m.close !== undefined && m.close !== "" && +m.close < +m.open) { toast("The closing hours can't be lower than the opening hours."); return false; }
  await put({ ...rec, deleted: false, meter: { ...(rec.meter || {}), [sh]: m } }, `${mc} ${sh.toLowerCase()} shift ${{ open: "opening hours", close: "closing hours", dopen: "opening diesel", dclose: "closing diesel" }[k]}: ${v ? mtxt(v) : "cleared"}`); return true; }
/* closing diesel of the shift before (up to a week back), shown faintly in an empty opening diesel box */
function lastDiesel(d, mc, sh) { let [d2, s2] = prevShift(d, sh); for (let i = 0; i < 14; i++) { const m = meterOf(d2, mc, s2); if (m.dclose != null && m.dclose !== "") return +m.dclose; if (m.dopen != null && m.dopen !== "") return null; [d2, s2] = prevShift(d2, s2); } return null; }
/* ---------- Pre-use checklists: the Tharisa "Pre-use checklist – mobile rock breaker" (THA-ENG-OCL-012), captured from the photo ----------
   Every item starts as GO; the controller taps only the NO GO and GO BUT ones. A-hazard NO GO = machine must not be used; B-hazard GO BUT = repair within 48 hours. */
const PRE_ITEMS = [
  ["fat", "Fatigued or on medication", "A", "no"], ["stop", "Will stop at all stop signs", "A", "yes"], ["lic", "Operator licence valid", "A", "yes"], ["brk", "Brakes", "A"],
  ["ctl", "Controls", "A"], ["belt", "Seat belts working", "A"], ["eoil", "Engine oil levels / leaks", "A"], ["split", "Splitter box oil levels", "A"], ["hyd", "Hydraulic oil leaks", "A"],
  ["rot", "Rotating light working", "A"], ["hand", "Handrails / steps", "A"], ["radio", "Two-way radio working", "A"], ["vds", "Vehicle detection system (VDS)", "A"], ["talarm", "Travel alarm", "A"],
  ["doors", "Doors secured and lockable", "A"], ["rockp", "Rock protector (windscreen)", "A"], ["fire", "Fire extinguisher / tagged", "A"], ["hoot", "Hooter working", "A"], ["estop", "Emergency stop", "A"],
  ["lock", "Lock out", "A"], ["mirr", "Mirrors condition", "A"], ["air", "Aircon system working", "A"], ["fuel", "Fuel leaks", "A"], ["cool", "Engine coolant leaks", "A"],
  ["track", "Tracks – missing grouser shoes", "B"], ["wind", "Windscreen (visibility)", "B"], ["ems", "EMS / CMS check", "B"], ["light", "Working lights", "B"], ["seat", "Seats condition", "B"],
  ["boom", "Boom / stick / slew / rockbreaker", "B"], ["bpin", "Boom pins", "B"], ["win", "Windows", "C"], ["wipe", "Wipers", "C"], ["seal", "Door / window seals", "C"]];
const PRE_BY = Object.fromEntries(PRE_ITEMS.map(x => [x[0], x]));
const PRE_CLS = { A: "A-hazard – machine must not be used until fixed", B: "B-hazard – repair within 48 hours", C: "C-hazard – repair during planned maintenance" };
let preDay = null, preSh = null;
const preRB = () => fleet().flatMap(([g, L]) => /rock/i.test(g) ? L : []);
const preOf = (d, sh) => R("pre").filter(p => p.date === d && p.shift === sh);
const preFinds = p => Object.entries(p.items || {}).filter(([, v]) => v === "NG" || v === "GB").map(([k, v]) => ({ k, v, it: PRE_BY[k] || [k, k, "C"], p }));
const preWhen = p => toMs(p.date + (p.shift === "Night" ? "T18:00" : "T06:00"));
/* machines a checklist was due for: on site and working at some point in the shift (the shift running now: every machine on site that is not down) */
function preDue(d, sh) { const [a, b] = shiftWin(d, sh), now = Date.now();
  return preRB().filter(mc => { if (offAt(mc, Math.min(now, a + 36e5))) return false; if (a <= now && now < b) return !["BD", "PM"].includes(stateNow(mc));
    return HRS(sh).some(h => cellVal(d, mc, h) === "OP"); }); }
function preOpen() { const out = []; for (const p of R("pre")) for (const f of preFinds(p)) { if (p.closed?.[f.k]) continue;
    const same = out.find(o => o.p.machine === p.machine && o.k === f.k); if (same) { if (preWhen(p) > preWhen(same.p)) Object.assign(same, f); same.n++; continue; } out.push({ ...f, n: 1 }); }
  return out.sort((x, y) => (x.it[2] > y.it[2] ? 1 : x.it[2] < y.it[2] ? -1 : 0) || preWhen(x.p) - preWhen(y.p)); }
const preSmrCheck = p => { const o = meterOf(p.date, p.machine, p.shift).open; if (p.smr === "" || p.smr == null || o === undefined || o === "") return ""; const dlt = +p.smr - +o; return Math.abs(dlt) <= 1 ? "matches" : `differs by ${mtxt(Math.abs(dlt))} h (opening ${mtxt(o)})`; };
function preStats(from, to) { const S = {}; for (const mc of preRB()) S[mc] = { due: 0, got: 0 };
  const first = R("pre").reduce((m, p) => !m || p.date < m ? p.date : m, ""); if (!first) return S; if (from < first) from = first;   // counted from the first checklist captured in the app
  for (let d = from; d <= to; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > Date.now()) continue; const got = new Set(preOf(d, sh).map(p => p.machine));
    for (const mc of preDue(d, sh)) { S[mc] = S[mc] || { due: 0, got: 0 }; S[mc].due++; if (got.has(mc)) S[mc].got++; } }
  return S; }
const pcTxt = (a, b) => b ? Math.round(a / b * 100) + "%" : "-";
/* checklist check: pre-use checklists saved with no deviations and no comments, and checklist files with nothing captured from them */
const tAt = ms => ms ? `${dow(ymd(new Date(ms)))} ${fmt(ymd(new Date(ms)))} ${tOf(ms)}` : "-";
const dlsOf = id => R("log").filter(l => l.doc === id).sort((a, b) => a.at - b.at);
function chkEmpty() { const P = R("pre"), linked = new Set(P.map(p => p.doc).filter(Boolean)), out = [];
  for (const p of P) if (!preFinds(p).length && !p.other && !p.artisan) out.push({ k: "pre", id: p.id, doc: p.doc || "", m: p.machine || "", d: p.date, sh: p.shift, at: p.at || p.editedAt, by: p.by || "", dev: false, com: false, extra: [p.no && "checklist no.", p.operator && "operator", p.smr !== "" && p.smr != null && "SMR"].filter(Boolean) });
  for (const x of R("doc")) if (/checklist/i.test(x.type || "") && !linked.has(x.id)) out.push({ k: "doc", id: x.id, doc: x.id, m: x.machine || "", d: x.date, sh: x.shift, at: x.at || x.editedAt, by: x.by || "", dev: false, com: false, extra: [], file: x.name });
  return out.sort((a, b) => (b.at || 0) - (a.at || 0)); }
function chkAudit() { const L = chkEmpty(); if (!L.length) return "";
  return `<section class="card" style="border:2px solid var(--bad)"><div class="row" style="justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap"><h2 style="margin:0;color:var(--bad)">${L.length} checklist${L.length === 1 ? "" : "s"} with no deviations and no comments</h2>${me?.admin ? `<button class="danger" data-chkdel="all">Delete all ${L.length}</button>` : ""}</div>
    <p class="muted" style="margin:4px 0 10px">Saved without any GO BUT / NO GO ticked and without comments, or uploaded as a file with nothing captured from it.</p>
    <div style="overflow-x:auto"><table class="mini"><thead><tr><th>Machine</th><th>Shift</th><th>Uploaded</th><th>By</th><th>Deviations</th><th>Comments</th><th>Downloaded / opened</th><th></th></tr></thead><tbody>${L.map(c => { const D = c.doc ? dlsOf(c.doc) : [];
      return `<tr><td>${c.m ? esc(c.m) : '<b style="color:var(--bad)">No machine selected</b>'}</td><td>${fmt(c.d).slice(0, 5)} ${esc(c.sh || "")}</td><td>${tAt(c.at)}</td><td>${esc(c.by)}</td>
        <td style="color:var(--bad)">${c.k === "doc" ? "None captured (file only)" : "None ticked"}</td><td style="color:var(--bad)">None</td>
        <td>${D.length ? D.map(l => `${tAt(l.at)} · ${esc(l.by || "")}`).join("<br>") : "-"}</td>
        <td style="white-space:nowrap">${c.doc ? `<button class="sm ghost" data-dview="${esc(c.doc)}">Photo</button>` : ""}${me?.admin ? ` <button class="sm ghost" data-chkdel="${esc(c.k + "|" + c.id)}">Delete</button>` : ""}</td></tr>`; }).join("")}</tbody></table></div></section>`; }
async function chkDelete(keys) { let n = 0;
  for (const k of keys) { const [kind, id] = k.split("|"), r = recs.find(x => x.id === id && !x.deleted); if (!r) continue;
    await put({ ...r, deleted: true }, `Deleted empty checklist: ${r.machine || "no machine"} ${fmt(r.date).slice(0, 5)} ${r.shift || ""} (uploaded ${tAt(r.at || r.editedAt)} by ${r.by || "-"})`); n++;
    if (kind === "pre" && r.doc) { const d = recs.find(x => x.id === r.doc && !x.deleted); if (d) await put({ ...d, deleted: true }); } }
  syncSoon(); render(); toast(`${n} empty checklist${n === 1 ? "" : "s"} deleted.`); }
function preView(embed) { const { d: d0, sh: s0 } = shiftNow(); const d = preDay || d0, sh = preSh || s0, L = preOf(d, sh), due = preDue(d, sh), got = new Set(L.map(p => p.machine)), miss = due.filter(m => !got.has(m)), OP = preOpen(), now = Date.now();
  const wk = preStats(addDays(today(), -6), today()), mo = preStats(today().slice(0, 8) + "01", today()), tot = S => Object.values(S).reduce((a, x) => ({ due: a.due + x.due, got: a.got + x.got }), { due: 0, got: 0 });
  const rep = {}; for (const p of R("pre").filter(p => p.date >= addDays(today(), -6))) for (const f of preFinds(p)) { const k = p.machine + "|" + f.k; rep[k] = (rep[k] || 0) + 1; }
  const repL = Object.entries(rep).filter(([, n]) => n >= 2).sort((a, b) => b[1] - a[1]);
  const top = {}; for (const p of R("pre").filter(p => p.ym === today().slice(0, 7))) for (const f of preFinds(p)) top[f.k] = (top[f.k] || 0) + 1;
  const ageTxt = f => { const t = preWhen(f.p), h = (now - t) / 36e5; if (f.it[2] === "B") { const left = 48 - h; return left >= 0 ? `due in ${hm(left)} h` : `<b style="color:#c0392b">overdue by ${hm(-left)} h</b>`; } return h >= 48 ? `open ${Math.floor(h / 24)} days` : `open ${hm(h)} h`; };
  const cls = f => f.it[2] === "A" && f.v === "NG" ? "bad" : f.it[2] === "A" ? "warn" : f.it[2] === "B" ? "warn" : "";
  const acts = `<button class="primary" data-precap="">+ Capture checklist</button> <button data-prexl="">Download Excel</button> <button data-prewa="">Copy WhatsApp summary</button>`;
  return (embed ? `${lastPreBar()}<div class="row" style="gap:8px;flex-wrap:wrap;margin:0 0 12px">${acts.replace(`<button class="primary" data-precap="">+ Capture checklist</button> `, "")}</div>` : pageHead("Maintenance", "Pre-use checklists", "Mobile rock breaker pre-use checklist: capture it from the photo, the app works out the findings", `<button class="primary" data-precap="">+ Capture checklist</button> <button data-prexl="">Download Excel</button> <button data-prewa="">Copy WhatsApp summary</button>`)
    + `<div class="dnav"><button data-preday="-1" aria-label="Shift before">‹</button><b style="padding:0 10px">${fmt(d)} · ${sh} shift</b><button data-preday="1" aria-label="Next shift" ${d === d0 && sh === s0 ? "disabled" : ""}>›</button></div>`)
    + `<div class="tiles ctiles"><div class="tile ${miss.length ? "alert" : "good"}"><div class="l">Received this shift</div><div class="n">${due.filter(m => got.has(m)).length}<small>/${due.length}</small></div><div class="s">${miss.length ? "missing: " + miss.map(esc).join(", ") : "all in"}</div></div>
      <div class="tile ${OP.some(f => f.it[2] === "A" && f.v === "NG") ? "alert" : ""}"><div class="l">A-hazard NO GO open</div><div class="n">${OP.filter(f => f.it[2] === "A" && f.v === "NG").length}</div><div class="s">machine must not be used</div></div>
      <div class="tile"><div class="l">GO BUT / B open</div><div class="n">${OP.filter(f => !(f.it[2] === "A" && f.v === "NG")).length}</div><div class="s">${OP.filter(f => f.it[2] === "B" && (now - preWhen(f.p)) > 48 * 36e5).length} past 48 hours</div></div>
      <div class="tile good"><div class="l">Completion</div><div class="n">${pcTxt(tot(wk).got, tot(wk).due)}</div><div class="s">last 7 days · month ${pcTxt(tot(mo).got, tot(mo).due)}</div></div></div>`
    + (embed ? "" : chkAudit() + pdfBar("", "Checklist"))
    + `<section class="card"><h3>${sh} shift ${fmt(d)}</h3><table class="mini"><thead><tr><th>Machine</th><th>Checklist</th><th>Operator</th><th>SMR</th><th>SMR vs opening hrs</th><th>Findings</th><th></th></tr></thead><tbody>${due.concat(L.map(p => p.machine).filter(m => !due.includes(m))).map(mc => { const p = L.find(x => x.machine === mc);
      if (!p) return `<tr><td>${esc(mc)}</td><td colspan="5" style="color:#c0392b"><b>Missing</b></td><td><button class="sm" data-precap="${esc(mc)}">Capture</button></td></tr>`;
      const F = preFinds(p), ck = preSmrCheck(p); return `<tr><td>${esc(mc)}</td><td>${esc(p.no || "-")}</td><td>${esc(p.operator || "-")}</td><td>${p.smr === "" || p.smr == null ? "-" : mtxt(p.smr)}</td><td${ck && ck !== "matches" ? ' style="color:#c0392b"' : ""}>${ck || "-"}</td><td>${F.length ? F.map(f => `<span class="pf ${f.v === "NG" && f.it[2] === "A" ? "bad" : "warn"}">${f.v === "NG" ? "NO GO" : "GO BUT"}: ${esc(f.it[1])}</span>`).join(" ") : "All GO"}${p.other ? `<br><small>Other: ${esc(p.other)}</small>` : ""}</td><td>${p.doc ? `<button class="sm ghost" data-dview="${esc(p.doc)}">Photo</button>` : ""} <button class="sm ghost" data-precap="${esc(mc)}" data-preid="${esc(p.id)}">Edit</button></td></tr>`; }).join("") || `<tr><td colspan="7">-</td></tr>`}</tbody></table></section>`
    + `<section class="card"><h3>Open defects</h3><table class="mini"><thead><tr><th>Machine</th><th>Item</th><th>Class</th><th>First / last seen</th><th>Status</th><th></th></tr></thead><tbody>${OP.map(f => `<tr class="${cls(f)}"><td>${esc(f.p.machine)}</td><td><b>${f.v === "NG" ? "NO GO" : "GO BUT"}</b> · ${esc(f.it[1])}${f.n > 1 ? ` <small>(${f.n} checklists)</small>` : ""}</td><td>${f.it[2] === "A" && f.v === "NG" ? "<b>A – must not be used</b>" : f.it[2] + "-hazard"}</td><td>${fmt(f.p.date).slice(0, 5)} ${f.p.shift}</td><td>${ageTxt(f)}</td><td><button class="sm" data-prefix="${esc(f.p.id)}|${f.k}">Fixed</button></td></tr>`).join("") || `<tr><td colspan="6">No open defects.</td></tr>`}</tbody></table></section>`
    + `<!--pe--><section class="card"><h3>Last 7 days</h3><table class="mini"><thead><tr><th>Machine</th><th>Checklists</th><th>Completion</th><th>Month</th></tr></thead><tbody>${preRB().map(mc => `<tr><td>${esc(mc)}</td><td>${wk[mc]?.got || 0} of ${wk[mc]?.due || 0}</td><td>${pcTxt(wk[mc]?.got || 0, wk[mc]?.due || 0)}</td><td>${pcTxt(mo[mc]?.got || 0, mo[mc]?.due || 0)}</td></tr>`).join("")}</tbody></table>
      <h3 style="margin-top:14px">Repeat defects (same item, same machine, 2 or more times in 7 days)</h3>${repL.length ? `<table class="mini"><tbody>${repL.map(([k, n]) => { const [mc, it] = k.split("|"); return `<tr><td>${esc(mc)}</td><td>${esc(PRE_BY[it]?.[1] || it)}</td><td>${n} times</td></tr>`; }).join("")}</tbody></table>` : '<p class="muted">-</p>'}
      <h3 style="margin-top:14px">Most common defects · ${monthName(today().slice(0, 7))}</h3>${Object.keys(top).length ? `<table class="mini"><tbody>${Object.entries(top).sort((a, b) => b[1] - a[1]).slice(0, 10).map(([k, n]) => `<tr><td>${esc(PRE_BY[k]?.[1] || k)}</td><td>${PRE_BY[k]?.[2] || ""}-hazard</td><td>${n}</td></tr>`).join("")}</tbody></table>` : '<p class="muted">-</p>'}</section><!--/pe-->`
; }
function preForm(mc, id, d1, s1) { const { d: d0, sh: s0 } = shiftNow(), p = id ? R("pre").find(x => x.id === id) : null, d = p?.date || d1 || preDay || d0, sh = p?.shift || s1 || preSh || s0, I = p?.items || {};
  const row = ([k, l, c, yn]) => { const v = I[k] || "", nm = "i_" + k;
    const opts = yn ? [["", yn === "no" ? "No" : "Yes"], ["NG", yn === "no" ? "Yes" : "No"]] : [["", "GO"], ["NG", "NO GO"], ["GB", "GO BUT"]];
    return `<div class="prow c${c}"><span>${esc(l)}</span><span class="pseg">${opts.map(([o, t]) => `<label class="${o === "NG" ? "ng" : o === "GB" ? "gb" : "go"}"><input type="radio" name="${nm}" value="${o}" ${v === o ? "checked" : ""}><b>${t}</b></label>`).join("")}</span></div>`; };
  return `<form id="fPre" class="form" data-id="${esc(id || "")}">
    ${id ? "" : `<label>Document <select data-preswitch="1">${DOC_TYPES.map(t => `<option ${t === "Checklist" ? "selected" : ""}>${t}</option>`).join("")}</select></label><small class="muted" style="margin-top:-6px">For a job card, quotation or requisition, pick it here.</small>`}
    <label>Photo of the checklist <input type="file" name="ph" accept="image/*" capture="environment"></label>${p?.doc ? `<small class="muted">A photo is saved. Choose a new one only to replace it.</small>` : ""}
    <div class="grid2"><label>Date <input type="date" name="d" value="${d}" max="${today()}" required></label><label>Shift <select name="sh">${["Day", "Night"].map(x => `<option ${x === sh ? "selected" : ""}>${x}</option>`).join("")}</select></label>
    <label>Equipment no. <select name="m" required>${(() => { const cur = p?.machine || mc, G = fleet().filter(([, L]) => L.length), all = G.flatMap(([, L]) => L);   // every machine on the fleet, by group (rockbreakers first)
      return G.sort(([a], [b]) => (/rock/i.test(b) ? 1 : 0) - (/rock/i.test(a) ? 1 : 0)).map(([g, L]) => `<optgroup label="${esc(g)}">${L.map(x => `<option ${x === cur ? "selected" : ""}>${esc(x)}</option>`).join("")}</optgroup>`).join("") + (cur && !all.includes(cur) ? `<option selected>${esc(cur)}</option>` : ""); })()}</select></label><label>Checklist no. <input name="no" value="${esc(p?.no || "")}" inputmode="numeric" placeholder="e.g. 62695"></label>
    <label>SMR / hour meter reading <input name="smr" value="${p?.smr ?? ""}" inputmode="decimal" placeholder="e.g. 7281"></label><label>Operator <input name="op" value="${esc(p?.operator || "")}"></label>
    <label>COY no. <input name="coy" value="${esc(p?.coy || "")}"></label><label>Previous 4 checklists' deviations closed out <select name="prev4"><option value="">-</option><option ${p?.prev4 === "Yes" ? "selected" : ""}>Yes</option><option ${p?.prev4 === "No" ? "selected" : ""}>No</option></select></label></div>
    <p class="muted" style="margin:10px 0 4px">Everything starts as GO. Tap only what is marked NO GO or GO BUT on the sheet.</p>
    ${["A", "B", "C"].map(c => `<h4 class="pcls c${c}">${PRE_CLS[c]}</h4>` + PRE_ITEMS.filter(x => x[2] === c).map(row).join("")).join("")}
    <label>Other defects or safety concerns <textarea name="other" rows="2">${esc(p?.other || "")}</textarea></label><label>Artisan comments <textarea name="art" rows="2">${esc(p?.artisan || "")}</textarea></label>
    <button class="primary" style="width:100%;min-height:52px;margin-top:12px">Save checklist</button></form>`; }
/* the last checklist saved on this PC: open it again to finish, or undo the save */
let lastPre = null;
function lastPreBar() { const L = lastPre, p = L && recs.find(x => x.id === L.id && !x.deleted); if (!me || !p || Date.now() - L.at > 12 * 36e5) return "";
  return `<div class="card" style="border:2px solid var(--gold);display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px"><div style="flex:1;min-width:220px"><b>Last checklist saved:</b> ${esc(p.machine)} · ${p.shift} shift ${fmt(p.date).slice(0, 5)} · at ${new Date(L.at).toTimeString().slice(0, 5)}${L.prev ? " (changes to one saved before)" : ""}</div>
    <button class="primary" data-preedit="${esc(p.id)}">Open it to finish</button><button class="danger" data-preundo="1">↶ Undo this save</button></div>`; }
async function undoPre() { const L = lastPre; if (!L) return; const p = recs.find(x => x.id === L.id); if (!p) { lastPre = null; render(); return; }
  if (L.prev) await put({ ...L.prev }, `Undid the last save of the ${p.machine} pre-use checklist ${fmt(p.date).slice(0, 5)} ${p.shift}`);
  else await put({ ...p, deleted: true }, `Undid the ${p.machine} pre-use checklist ${fmt(p.date).slice(0, 5)} ${p.shift} (taken off)`);
  if (L.doc) { const dd = recs.find(x => x.id === L.doc && !x.deleted); if (dd) await put({ ...dd, deleted: true }); }
  lastPre = null; syncSoon(); render(); toast(L.prev ? "Undone: the checklist is back to how it was before." : "Undone: the checklist is taken off."); }
async function savePre(f) { const E = f.elements, id = f.dataset.id || "pre_" + uid(), old = R("pre").find(x => x.id === id), d = E.d.value, sh = E.sh.value, mc = E.m.value, prev = old && !old.deleted ? JSON.parse(JSON.stringify(old)) : null;
  const items = {}; for (const [k] of PRE_ITEMS) { const v = f.querySelector(`input[name="i_${k}"]:checked`)?.value || ""; if (v) items[k] = v; }
  const smr = String(E.smr.value).trim().replace(/\s/g, "").replace(",", "."); if (smr && !/^\d+(\.\d+)?$/.test(smr)) { toast("Type the SMR reading as a number."); return; }
  const btn = f.querySelector("button.primary"); btn.disabled = true; btn.textContent = "Saving…"; let doc = old?.doc || "";
  const file = E.ph.files[0]; if (file) { try { const fp = await fpOf(file), same = sameDoc(fp, "", 0); if (same && await askSame(same, file) === "skip") throw "skip"; const data = await shrinkImg(file), fid = uid(), parts = Math.max(1, Math.ceil(data.length / 700000));
      for (let i = 0; i < parts; i++) await fileSet(`${fid}_${i}`, data.slice(i * 700000, (i + 1) * 700000));
      doc = "doc_" + fid; await put({ id: doc, kind: "doc", at: Date.now(), ym: d.slice(0, 7), date: d, shift: sh, machine: mc, group: groupOf(mc), type: "Pre-use checklist", name: `Pre-use checklist ${mc} ${d} ${sh}.jpg`, mime: "image/jpeg", fid, parts, size: Math.round(data.length * 0.75), ...(fp ? { fp } : {}) }); }
    catch (e) { if (e !== "skip") { console.warn(e); toast("The photo couldn't be read. The checklist is saved without it."); } } }
  const F = Object.entries(items).map(([k, v]) => `${v === "NG" ? "NO GO" : "GO BUT"} ${PRE_BY[k][1]}`);
  await put({ ...(old || {}), id, kind: "pre", at: old?.at || Date.now(), ym: d.slice(0, 7), date: d, shift: sh, machine: mc, no: E.no.value.trim(), smr: smr === "" ? "" : +smr, operator: E.op.value.trim(), coy: E.coy.value.trim(), prev4: E.prev4.value, items, other: E.other.value.trim(), artisan: E.art.value.trim(), doc, closed: old?.closed || {} },
    `Pre-use checklist ${mc} ${sh.toLowerCase()} shift ${fmt(d).slice(0, 5)}: ${F.length ? F.join(", ") : "all GO"}`);
  if (smr !== "") { const m0 = meterOf(d, mc, sh); if (m0.open === undefined || m0.open === "") await setMeter(mc, d, sh, "open", smr); }   // the SMR reading fills the opening hours when they are still empty
  lastPre = { id, prev, doc: doc && doc !== (old?.doc || "") ? doc : "", at: Date.now() };
  closeEv(); preDay = d; preSh = sh; render(); toast(Object.entries(items).some(([k, v]) => v === "NG" && PRE_BY[k][2] === "A") ? `Saved. ${mc} has an A-hazard NO GO: it must not be used until fixed.` : "Checklist saved."); }
async function preFixed(v) { const [id, k] = v.split("|"), p = R("pre").find(x => x.id === id); if (!p) return;
  await put({ ...p, closed: { ...(p.closed || {}), [k]: { at: Date.now(), by: me?.name || "" } } }, `${p.machine}: ${PRE_BY[k]?.[1] || k} fixed (pre-use checklist ${fmt(p.date).slice(0, 5)} ${p.shift})`);
  for (const q of R("pre").filter(q => q.machine === p.machine && q.id !== p.id && q.items?.[k] && !q.closed?.[k] && preWhen(q) <= preWhen(p))) await put({ ...q, closed: { ...(q.closed || {}), [k]: { at: Date.now(), by: me?.name || "" } } });
  render(); toast("Marked as fixed."); }
/* one message a day to the mechanics: every breakdown still without a job card, instead of chasing each one */
function mntWhatsApp() { const W = mntWaiting();
  return [`*TKR Operations – job cards needed*`, `${fmt(today())}`, ``, `Please scan or photograph the job card for each of these and send it to the control room / maintenance:`, ``,
    ...W.map(e => `• ${e.machine} – ${e.type === "BD" ? "breakdown" : "planned maintenance"} ${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)}${e.end ? "" : " (still down)"} – ${e.reason || hrNote(e) || "-"}`),
    ``, `Job card needs: machine number, date, fault, work done, parts used, start and finish time, mechanic's name and signature.`].join("\n"); }
function preWhatsApp() { const { d: d0, sh: s0 } = shiftNow(), d = preDay || d0, sh = preSh || s0, L = preOf(d, sh), due = preDue(d, sh), got = new Set(L.map(p => p.machine)), miss = due.filter(m => !got.has(m)), OP = preOpen();
  const A = OP.filter(f => f.it[2] === "A" && f.v === "NG"), B = OP.filter(f => !(f.it[2] === "A" && f.v === "NG")), flag = L.map(p => [p, preSmrCheck(p)]).filter(([, c]) => c && c !== "matches");
  return [`*TKR Operations – pre-use checklists*`, `${fmt(d)} · ${sh} shift`, ``, `Received: ${due.filter(m => got.has(m)).length} of ${due.length}${miss.length ? ` (missing: ${miss.join(", ")})` : ""}`, ``,
    `*A-hazard NO GO – must not be used*`, ...(A.length ? A.map(f => `• ${f.p.machine} – ${f.it[1]} (${fmt(f.p.date).slice(0, 5)} ${f.p.shift})`) : ["-"]), ``,
    `*GO BUT / B-hazard – repair within 48 hours*`, ...(B.length ? B.map(f => `• ${f.p.machine} – ${f.it[1]} (${fmt(f.p.date).slice(0, 5)} ${f.p.shift})`) : ["-"]),
    ...(flag.length ? [``, `*SMR reading vs opening hours*`, ...flag.map(([p, c]) => `• ${p.machine} – SMR ${mtxt(p.smr)} ${c}`)] : [])].join("\n"); }
async function preExcel() { await new Promise((res, rej) => { if (window.ExcelJS) return res(); const s = document.createElement("script"); s.src = "../lib/exceljs.min.js"; s.onload = res; s.onerror = rej; document.head.appendChild(s); });
  const wb = new window.ExcelJS.Workbook(); wb.creator = "TKR Operations"; const ym = today().slice(0, 7), GOLD = "FFC9A227", BLK = "FF111111";
  const sheet = (name, title, cols, rows, widths) => { const ws = wb.addWorksheet(name, { views: [{ showGridLines: false, state: "frozen", ySplit: 4 }] });
    ws.mergeCells(1, 1, 1, cols.length); ws.getCell(1, 1).value = "TKR OPERATIONS · " + title; ws.getCell(1, 1).font = { bold: true, size: 14, color: { argb: "FFFFFFFF" } }; ws.getCell(1, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: BLK } }; ws.getRow(1).height = 26;
    ws.mergeCells(2, 1, 2, cols.length); ws.getCell(2, 1).value = `Tharisa Mine · ${monthName(ym)} · downloaded ${fmt(today())} ${tOf(Date.now())}`; ws.getCell(2, 1).font = { color: { argb: GOLD }, size: 10 }; ws.getCell(2, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: BLK } };
    ws.getRow(4).values = cols; ws.getRow(4).eachCell(c => { c.font = { bold: true, color: { argb: "FFFFFFFF" } }; c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: BLK } }; c.alignment = { wrapText: true, vertical: "middle" }; c.border = { bottom: { style: "medium", color: { argb: GOLD } } }; });
    rows.forEach((r, i) => { const R0 = ws.getRow(5 + i); R0.values = r; R0.eachCell(c => { c.alignment = { wrapText: true, vertical: "top" }; c.border = { bottom: { style: "thin", color: { argb: "FFDDDDDD" } } }; }); });
    widths.forEach((w, i) => ws.getColumn(i + 1).width = w); return ws; };
  const all = R("pre").filter(p => p.ym === ym).sort((a, b) => preWhen(a) - preWhen(b) || a.machine.localeCompare(b.machine));
  sheet("Checklists", "Pre-use checklists", ["Date", "Shift", "Machine", "Checklist no.", "Operator", "SMR", "SMR vs opening hrs", "A-hazard NO GO", "GO BUT / B and C", "Other defects", "Artisan comments", "Previous 4 closed out"],
    all.map(p => { const F = preFinds(p); return [fmt(p.date), p.shift, p.machine, p.no || "-", p.operator || "-", p.smr === "" ? "-" : p.smr, preSmrCheck(p) || "-", F.filter(f => f.it[2] === "A" && f.v === "NG").map(f => f.it[1]).join(", ") || "-", F.filter(f => !(f.it[2] === "A" && f.v === "NG")).map(f => `${f.v === "NG" ? "NO GO" : "GO BUT"} ${f.it[1]}`).join(", ") || "-", p.other || "-", p.artisan || "-", p.prev4 || "-"]; }),
    [11, 8, 11, 12, 16, 9, 22, 30, 34, 26, 26, 12]);
  sheet("Open defects", "Open defects from pre-use checklists", ["Machine", "Item", "Marked", "Class", "First seen", "Times seen"], preOpen().map(f => [f.p.machine, f.it[1], f.v === "NG" ? "NO GO" : "GO BUT", f.it[2] === "A" && f.v === "NG" ? "A – must not be used" : f.it[2] + "-hazard", `${fmt(f.p.date)} ${f.p.shift}`, f.n]), [12, 34, 10, 22, 18, 11]);
  const S = preStats(ym + "-01", today()); sheet("Completion", "Checklist completion", ["Machine", "Shifts worked", "Checklists received", "Completion"], preRB().map(mc => [mc, S[mc]?.due || 0, S[mc]?.got || 0, pcTxt(S[mc]?.got || 0, S[mc]?.due || 0)]), [12, 14, 18, 12]);
  const blob = new Blob([await wb.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }); const { deliver } = await import("../lib/deliver.js"); deliver(blob, `TKR_Pre-use_Checklists_${ym}.xlsx`); }
function svcCell(mc, d) { const L = lastSvc(mc, d), v = toNextPM(mc, d), fl = svcFlag(mc) && d === today();
  return `<td class="svc${fl ? " due" : ""}"><button type="button" class="svcb" data-svclog="${esc(mc)}" title="Log a service for ${esc(mc)} (hour meter reading at the service)">${L ? `<b>${mtxt(L.reading)}</b><small>${fmt(L.date).slice(0, 5)}</small>` : "<small>+ log</small>"}</button>${v != null ? `<small class="left">${fl ? "Service due " : "next "}${v < 0 ? "-" + hm(-v) : hm(v)} h</small>` : ""}</td>`; }
function svcForm(mc) { const L = lastSvc(mc), { d, sh } = shiftNow(), m = meterOf(d, mc, sh), now = m.close !== undefined && m.close !== "" ? m.close : m.open !== undefined && m.open !== "" ? m.open : lastMeter(mc, today());
  const H = R("svc").filter(x => x.machine === mc).sort((a, b) => +b.reading - +a.reading).slice(0, 8);
  return `<form id="fSvc" class="form" data-mc="${esc(mc)}"><p class="muted" style="margin-top:0">Log the hour meter reading when ${esc(mc)} was serviced. The next service is worked out from it${svcEvery(mc) ? ` (every ${svcEvery(mc)} h)` : " once the admin sets the service interval in Settings"}.</p>
    <div class="grid2"><label>Hour meter at the service <input name="r" inputmode="decimal" value="${now ?? ""}" required></label><label>Date <input type="date" name="d" value="${d}" max="${today()}" required></label>
    <label>Service <input name="n" placeholder="e.g. 250 h service, 1000 h service" value=""></label></div>
    <button class="primary" style="width:100%;min-height:52px;margin-top:12px">Save service</button></form>
    <h4 style="margin-top:16px">Services logged</h4>${H.length ? `<table class="mini"><tbody>${H.map(x => `<tr><td>${fmt(x.date)}</td><td>${mtxt(x.reading)}</td><td>${esc(x.note || "")}</td><td>${esc(x.by || "")}</td></tr>`).join("")}</tbody></table>` : '<p class="muted">-</p>'}`; }
/* ---------- Maintenance: every breakdown and planned maintenance with its job card, quotation and requisition ---------- */
const MDOCS = ["Job card", "Quotation", "Requisition"];
let mntDay = null, mntFrom = null, mntTo = null;
async function storeDocs(files, { m, t, d, sh, ev, by }) { let n = 0;
  for (const file of files) { try { const photo = /^image\/(jpeg|png|webp|bmp)$/.test(file.type); if (!photo && file.size > 15 * 1024 * 1024) { toast(file.name + " is bigger than 15 MB."); continue; }
      let data = photo ? await shrinkImg(file).catch(() => "") : ""; const mime = data ? "image/jpeg" : (file.type || mimeOf(file.name)); if (!data) data = await dataUrlOf(new Blob([file], { type: mime }));
      const fp = await fpOf(file), same = sameDoc(fp, file.name, Math.round(data.length * 0.75)); if (same && await askSame(same, file) === "skip") continue;
      const fid = uid(), parts = Math.max(1, Math.ceil(data.length / 700000)); for (let i = 0; i < parts; i++) await fileSet(`${fid}_${i}`, data.slice(i * 700000, (i + 1) * 700000));
      await put({ id: "doc_" + fid, kind: "doc", at: Date.now(), ym: d.slice(0, 7), date: d, shift: sh, machine: m, group: groupOf(m), type: t, name: data.startsWith("data:image/jpeg") && photo && !/\.jpe?g$/i.test(file.name) ? file.name.replace(/\.[^.]+$/, "") + ".jpg" : file.name, mime, fid, parts, size: Math.round(data.length * 0.75), ...(fp ? { fp } : {}), ...(ev ? { ev } : {}) }, `${t} uploaded for ${m} (${fmt(d).slice(0, 5)} ${sh})`, by); n++; }
    catch (e) { console.warn(e); toast(file.name + " couldn't be read."); } }
  return n; }
const shOf = ms => { const h = new Date(ms).getHours(); return h >= 6 && h < 18 ? "Day" : "Night"; };
const dayOfMs = ms => { const t = new Date(ms); if (t.getHours() < 6) t.setDate(t.getDate() - 1); return ymd(t); };
/* breakdowns and maintenance that touch a day (06:00 to 06:00), one line per stop */
/* dashboard: today's breakdowns and planned maintenance with their job cards. The controller uploads, anyone downloads */
function bdDayCard(d0) { const d = d0 || dayOfMs(Date.now()), E = mntEvents(d), miss = E.filter(e => !mntDocs(e, d).some(x => x.type === "Job card")).length;
  return `<h2 class="secth">Breakdowns and job cards · ${fmt(d)}</h2><section class="card bdday">
    <div class="row" style="gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:8px"><b>${E.filter(e => e.type === "BD").length} breakdown${E.filter(e => e.type === "BD").length === 1 ? "" : "s"} · ${E.filter(e => e.type === "PM").length} planned maintenance · job cards ${E.length - miss}/${E.length}</b>
      ${E.length || mntDocsDay(d).length ? `<button class="sm primary" data-mntpdf="Job card" data-mntd="${d}">⬇ Job cards ${fmt(d).slice(0, 5)} (PDF)</button><button class="sm" data-mntpdf="Job card" data-mntd="${d}" data-mnts="Day">⬇ Day shift</button><button class="sm" data-mntpdf="Job card" data-mntd="${d}" data-mnts="Night">⬇ Night shift</button><button class="sm" data-mntpdf="" data-mntd="${d}">⬇ Job cards, quotes and reqs (PDF)</button>` : ""}</div>
    <table class="mini mnt"><thead><tr><th>Machine</th><th>Type</th><th>From – to</th><th>Reason</th>${MDOCS.map(t => `<th>${t}</th>`).join("")}</tr></thead><tbody>${E.map(e => { const D = mntDocs(e, d), a = toMs(e.start), sh = shOf(Math.max(a, hStart(d, 6)));
      return `<tr class="${e.type === "BD" ? "bad" : ""}"><td><b>${esc(e.machine)}</b></td><td>${e.type === "BD" ? "Breakdown" : "Planned maintenance"}</td><td>${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)} – ${e.end ? hhmm(e.end) : "still down"}</td><td>${esc(e.reason || hrNote(e) || "-")}</td>
        ${MDOCS.map(t => { const X = D.filter(x => x.type === t); return `<td>${docBtn(X, t, "⬇")}${me ? `<button class="sm${t === "Job card" && !X.length ? " primary" : ""}" data-mntup="${esc(e.id)}|${t}|${d}|${sh}">+ ${t === "Job card" ? "job card" : t.toLowerCase()}</button>` : X.length ? "" : `<span class="muted">none so far</span>`}</td>`; }).join("")}</tr>`; }).join("")}${(() => { const used = new Set(E.flatMap(e => mntDocs(e, d).map(x => x.id))), F = R("doc").filter(x => MDOCS.includes(x.type) && x.date === d && !used.has(x.id)), M = [...new Set(F.map(x => x.machine))];   // documents for machines that kept working (no stop)
      return M.map(m => `<tr><td><b>${esc(m)}</b></td><td>No stop</td><td>Operational</td><td>-</td>${MDOCS.map(t => `<td>${docBtn(F.filter(x => x.machine === m && x.type === t), t, "⬇")}</td>`).join("")}</tr>`).join(""); })() || (E.length ? "" : `<tr><td colspan="7" class="muted">No breakdowns or planned maintenance on this day.</td></tr>`)}</tbody></table>
    <p class="muted" style="margin:8px 0 0">${me ? "Tap + job card to upload a photo or scan from the mechanic. " : ""}Earlier days: the Maintenance section.</p></section>`; }
function mntEvents(d) { const a = hStart(d, 6), b = a + 864e5;
  return evs().filter(e => (e.type === "BD" || e.type === "PM") && !e.deleted && toMs(e.start) < b && evEnd(e) > a).sort((x, y) => toMs(x.start) - toMs(y.start)); }
const mntDocs = (e, d) => R("doc").filter(x => MDOCS.includes(x.type) && (x.ev === e.id || (!x.ev && x.machine === e.machine && x.date === d)));
const mntDocsDay = d => R("doc").filter(x => MDOCS.includes(x.type) && (x.date === d || mntEvents(d).some(e => x.ev === e.id)));
function maintView() { const d = mntDay || today(), E = mntEvents(d), all = mntDocsDay(d), jc = all.filter(x => x.type === "Job card");
  const miss = E.filter(e => !mntDocs(e, d).some(x => x.type === "Job card"));
  return pageHead("Maintenance", "Breakdowns and job cards", "Every breakdown and planned maintenance logged in New Control, with its job card, quotation and requisition", "")
    + `<section class="card"><h3 style="margin-top:0">Download as one PDF</h3><div class="row" style="gap:10px;flex-wrap:wrap;align-items:end"><label>From <input type="date" id="mntFrom" value="${mntFrom || d}" max="${today()}"></label><label>To <input type="date" id="mntTo" value="${mntTo || d}" max="${today()}"></label>
      <button class="primary" data-mntpdf="Job card">Job cards (PDF)</button><button data-mntpdf="">Job cards, quotations and requisitions (PDF)</button>${me?.admin && !recs.some(r => r.id === PACK_30NOV.key) ? `<label class="btn" style="cursor:pointer">Import scanned pack 24–30 Nov (PDF)<input type="file" data-mntimp="1" accept="application/pdf" hidden></label>` : ""}</div><p class="muted" style="margin:6px 0 0">One PDF with a TKR cover page listing every stop and document, then the documents in date order. Word and Excel files are listed on the cover (they can't go inside a PDF).</p></section>`
    + (() => { const W = mntWaiting(); return `<section class="card mntwait${W.length ? " need" : ""}"><h3 style="margin-top:0">${W.length ? `Waiting for a job card (${W.length})` : "Nothing waiting"}</h3>${W.length ? `<p class="muted" style="margin:0 0 8px">Breakdowns and planned maintenance logged by the control room in the last 14 days with no job card yet. Upload the job card, quotation and requisition here.</p><div class="row" style="gap:8px;margin:0 0 10px;flex-wrap:wrap"><button class="primary" data-mntwa="wa">WhatsApp the list to the mechanics</button><button data-mntwa="copy">Copy the list</button></div><table class="mini mnt"><tbody>${W.map(e => { const a = toMs(e.start), dd = dayOfMs(a), sh = shOf(a); return `<tr class="${e.type === "BD" ? "bad" : ""}"><td><b>${esc(e.machine)}</b></td><td>${e.type === "BD" ? "Breakdown" : "Planned maintenance"}</td><td>${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)} – ${e.end ? hhmm(e.end) : "still down"}</td><td>${esc(e.reason || hrNote(e) || "-")}</td><td>${me ? `<button class="sm primary" data-mntup="${esc(e.id)}|Job card|${dd}|${sh}">Upload documents</button>` : ""}</td></tr>`; }).join("")}</tbody></table>` : `<p class="muted" style="margin:0">Every breakdown and planned maintenance in the last 14 days has a job card.</p>`}</section>`; })()
    + `<div class="dnav"><button data-mntday="-1" aria-label="Day before">‹</button><input type="date" id="mntPick" value="${d}" max="${today()}"><button data-mntday="1" aria-label="Next day" ${d >= today() ? "disabled" : ""}>›</button></div>`
    + `<div class="tiles ctiles"><div class="tile ${E.filter(e => e.type === "BD").length ? "alert" : ""}"><div class="l">Breakdowns</div><div class="n">${E.filter(e => e.type === "BD").length}</div><div class="s">${fmt(d)}</div></div>
      <div class="tile"><div class="l">Planned maintenance</div><div class="n">${E.filter(e => e.type === "PM").length}</div><div class="s">${fmt(d)}</div></div>
      <div class="tile ${miss.length ? "alert" : "good"}"><div class="l">Job cards</div><div class="n">${E.length - miss.length}<small>/${E.length}</small></div><div class="s">${miss.length ? "missing: " + [...new Set(miss.map(e => e.machine))].map(esc).join(", ") : "all in"}</div></div>
      <div class="tile"><div class="l">Quotations · requisitions</div><div class="n">${all.filter(x => x.type === "Quotation").length} · ${all.filter(x => x.type === "Requisition").length}</div><div class="s">uploaded for this day</div></div></div>`
    + `<section class="card"><table class="mini mnt"><thead><tr><th>Machine</th><th>Type</th><th>From – to</th><th>Reason</th>${MDOCS.map(t => `<th>${t}</th>`).join("")}</tr></thead><tbody>${E.map(e => { const D = mntDocs(e, d), a = toMs(e.start), sh = shOf(Math.max(a, hStart(d, 6)));
      return `<tr class="${e.type === "BD" ? "bad" : ""}"><td><b>${esc(e.machine)}</b></td><td>${e.type === "BD" ? "Breakdown" : "Planned maintenance"}</td><td>${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)} – ${e.end ? fmt(e.end.slice(0, 10)).slice(0, 5) + " " + hhmm(e.end) : "still down"}</td><td>${esc(e.reason || hrNote(e) || "-")}</td>
        ${MDOCS.map(t => { const X = D.filter(x => x.type === t); return `<td>${docBtn(X, t, "✓")}${me ? `<button class="sm${t === "Job card" && !X.length ? " primary" : ""}" data-mntup="${esc(e.id)}|${t}|${d}|${sh}">+ ${t === "Job card" ? "job card" : t.toLowerCase()}</button>` : ""}</td>`; }).join("")}</tr>`; }).join("") || `<tr><td colspan="7">No breakdowns or planned maintenance logged for ${fmt(d)}.</td></tr>`}</tbody></table></section>`; }
const hrNote = e => { const d = dayOfMs(toMs(e.start)), sh = shOf(toMs(e.start)); return (byId(`hr_${d}_${e.machine}`)?.notes?.[sh] || "").trim(); };
/* job cards work hand in hand with the breakdown log: a job card with its start and end time is linked to the breakdown or maintenance logged for that machine at that time,
   and when the control room didn't log one, the stop is logged from the job card (backdated) so the job card is the evidence for it */
function jcMatch(m, a, b) { return downEvs(m).filter(e => (e.type === "BD" || e.type === "PM") && toMs(e.start) < b + 30 * 6e4 && evEnd(e) > a - 30 * 6e4).sort((x, y) => Math.abs(toMs(x.start) - a) - Math.abs(toMs(y.start) - a))[0] || null; }
async function jcLink(m, d, s, e, type = "PM", note = "", by) { if (!m || !d || !s) return ""; const a = toMs(`${d}T${s}`); let b = e ? toMs(`${d}T${e}`) : a + 36e5; if (b <= a) b += 864e5;
  const hit = jcMatch(m, a, b); if (hit) { if (note && !hit.reason) await put({ ...hit, reason: note }, `${m}: reason from the job card – ${note}`, by).catch(() => {}); return hit.id; }
  if (!e) return "";   // no end time on the job card: attach it to the day, don't guess how long it was
  const ev = { id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: m, group: groupOf(m), type, start: isoOf(a), end: isoOf(b), endBy: me?.name || "", reason: note || (type === "PM" ? "Service" : ""), jc: 1 };
  await put(ev, `${m}: ${TYPES[type].toLowerCase()} ${fmt(d).slice(0, 5)} ${s}–${e} logged from the job card${note ? " – " + note : ""}`, by); return ev.id; }
/* the job cards of 24–30 Nov backdated into the breakdown log straight away (only the times and work done; the scanned pages go up with the import) */
/* 30/11: TKRH021 worked the whole day (it only came in for a wash and its daily service), so it is operational: no stop on it today */
async function fix21() { const KEY = "seed_fix_tkrh021_2026-11-30"; if (recs.some(r => r.id === KEY)) return; if (!recs.some(r => r.id === PACK_30NOV.key || r.id === "seed_jc_stops_2026-11-30")) return;
  const keep = undo.slice(), AD = "Admin", mc = "TKRH021", a = toMs("2026-11-30T06:00"), b = a + 864e5; let n = 0;
  for (const e of downEvs(mc).filter(e => (e.type === "BD" || e.type === "PM") && toMs(e.start) >= a && toMs(e.start) < b)) { await put({ ...e, deleted: true }, null, AD); n++;
    for (const x of R("doc").filter(x => x.ev === e.id)) { const { ev, ...rest } = x; await put({ ...rest, date: "2026-11-30", shift: "Day" }, null, AD); } }
  const hr = recs.find(r => r.id === "hr_2026-11-30_" + mc && !r.deleted); if (hr) { const cells = { ...hr.cells }; for (const h in cells) if (cells[h] === "BD" || cells[h] === "PM") cells[h] = "OP"; await put({ ...hr, cells, sp: {} }, null, AD); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `TKRH021 30/11 set back to operational by Admin: it worked the whole day, it only came in for a wash and its daily service (${n} stop${n === 1 ? "" : "s"} taken off; the job card stays on the day)`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function jcStops30() { const KEY = "seed_jc_stops_2026-11-30"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", before = R("ev").length; let linked = 0;
  for (const [, m, d, , t, s, e, note] of PACK_30NOV.list) { if (t !== "Job card" || !s || !e) continue; const n0 = R("ev").length; await jcLink(m, d, s, e, "PM", note, AD); if (R("ev").length === n0) linked++; }
  const made = R("ev").length - before;
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Job cards 24–30 Nov backdated by Admin: ${made} service stops logged from the job cards, ${linked} matched stops the control room had already logged`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* the scanned pack of 30/11/2026 (job cards and pre-use checklists 24–30 Nov): which pages belong to which machine, date and time */
const PACK_30NOV = { pages: 50, key: "import_pack_2026-11-30", list: [
  [[1], "TKR026", "2026-11-28", "Night", "Checklist"], [[2], "TKR026", "2026-11-30", "Day", "Checklist"], [[3], "TKR026", "2026-11-29", "Day", "Checklist"], [[4], "TKR026", "2026-11-29", "Night", "Checklist"],
  [[5], "TKR026", "2026-11-28", "Night", "Checklist"], [[6], "TKR026", "2026-11-28", "Day", "Checklist"], [[7], "TKR026", "2026-11-27", "Night", "Checklist"],
  [[12], "TKRH015", "2026-11-30", "Day", "Checklist"], [[13], "LDV011", "2026-11-30", "Day", "Checklist"],
  [[8, 9], "TKRH021", "2026-11-30", "Day", "Job card", "", "", "Daily service"], [[10, 11], "TKRH020", "2026-11-30", "", "Job card", "07:15", "08:10", "Daily service"],
  [[14, 15], "TKRH019", "2026-11-24", "", "Job card", "06:30", "06:52", "Daily service"], [[16, 17], "TKRH011", "2026-11-24", "", "Job card", "07:05", "07:15", "Daily service"],
  [[18, 19], "TKRH020", "2026-11-24", "", "Job card", "07:25", "07:40", "Daily service"], [[20, 21], "TKRH015", "2026-11-24", "", "Job card", "08:00", "08:40", "Daily service"],
  [[22, 23, 24, 25], "TKRH021", "2026-11-24", "", "Job card", "14:45", "16:34", "Weekly service"], [[26, 27], "TKRH017", "2026-11-25", "Day", "Job card", "", "", "Daily service"],
  [[28, 29], "TKRH019", "2026-11-25", "", "Job card", "10:05", "10:37", "Daily service – installed a hammer pin"], [[30, 31], "TKRH015", "2026-11-25", "", "Job card", "09:13", "09:57", "Daily service"],
  [[32, 33], "TKRH020", "2026-11-25", "", "Job card", "08:15", "11:00", "Daily service"], [[34, 35], "TKRH011", "2026-11-25", "", "Job card", "14:48", "16:27", "Weekly service"],
  [[36, 37], "TKRH021", "2026-11-25", "", "Job card", "16:00", "16:32", "Daily service – tightened hammer bolt and nut"], [[38, 39, 40], "TKRH020", "2026-11-26", "", "Job card", "07:30", "10:00", "Weekly service"],
  [[41, 42], "TKRH019", "2026-11-26", "", "Job card", "10:00", "10:30", "Daily service – replaced centre bolts"], [[43, 44], "TKRH020", "2026-11-26", "", "Job card", "06:52", "07:00", "Daily service"],
  [[45, 46], "TKRH021", "2026-11-26", "", "Job card", "11:00", "11:50", "Daily service"], [[47, 48], "TKRH011", "2026-11-26", "", "Job card", "09:10", "09:50", "Daily service – replaced worn out bolts"],
  [[49, 50], "TKRH015", "2026-11-30", "", "Job card", "08:55", "", "Daily service – replaced nail bush pin, tightened hammer pin bolts"]] };
/* this once: the scanned pack of 30/11 goes into the app by itself (the pages ship with the app in pack30/), each on its breakdown or service */
let packBusy = false;
const PACK_30NOV_B = { pages: 10, key: "import_pack_2026-11-30_b", dir: "pack30b", list: [
  [[1], "TKRH015", "2026-11-30", "Day", "Job card", "08:10", "", "Breakdown – moil lock put back", "BD"], [[2, 3], "TKRH017", "2026-11-18", "", "Job card", "07:15", "07:39", "Daily service"],
  [[4, 5], "TKRH021", "2026-11-18", "", "Job card", "06:35", "07:08", "Daily service"], [[6, 7], "TKRH020", "2026-11-18", "Day", "Job card", "", "", "Daily service"],
  [[8, 9], "TKRH011", "2026-11-18", "", "Job card", "11:00", "11:30", "Daily service – greased, inspected oil levels"], [[10], "TKRH019", "2026-11-18", "", "Job card", "08:00", "12:00", "Weekly service – tightened hammer, greased"]] };
const PACK_30NOV_C = { pages: 9, key: "import_pack_2026-11-30_c", dir: "pack30c", list: [
  [[1, 2], "TKRH020", "2026-11-22", "Day", "Job card", "", "", "Daily service"], [[3, 4], "TKRH019", "2026-11-22", "", "Job card", "13:00", "13:30", "Daily service – hammer"],
  [[5, 6], "TKRH015", "2026-11-22", "", "Job card", "06:30", "07:00", "Daily service – greased, oil topped up"], [[7, 8, 9], "TKRH011", "2026-11-22", "", "Job card", "07:10", "07:51", "Daily service"]] };
/* 05/12/2026 night shift (18:00–06:00) from the evidence: openings and closings and the breakdown messages (WhatsApp), and the job cards of that night */
const N05 = { key: "seed_night_2026-12-05", d: "2026-12-05", A: "2026-12-05T18:00", B: "2026-12-06T06:00", m: {
  TKRH011: { o: 8397, c: 8406, st: [["BD", "2026-12-05T21:00", "2026-12-05T22:00", "Burst hydraulic hose on the hammer – D16 hose replaced (job card 21534), daily service done"], ["BD", "2026-12-06T03:20", "2026-12-06T04:12", "Broken dipper to linkage pin locking bolt – M22x150 bolt and nut replaced (job card 21536)"]], note: "Burst hammer hose 21:00–22:00 (job card 21534). Broken dipper to linkage pin locking bolt 03:20–04:12 (job card 21536), booked back 04:12" },
  TKRH015: { o: 71, c: 81, st: [["PM", "2026-12-05T20:00", "2026-12-05T21:00", "Daily service – boom light (1) not working, arm rest broken"]], note: "Daily service 20:00–21:00: boom light (1) not working, arm rest broken. Operator on fatigue at 03:00" },
  TKRH020: { o: 11045, c: 11051, st: [["BD", "", "2026-12-05T20:00", "Burst hydraulic hose on the hammer – D16 hose replaced (job card 21532), daily service done"]], note: "Burst hammer hose from day shift, D16 hose replaced 19:22–20:00 (job card 21532), booked back 20:00" },
  TKRH021: { o: 1258, c: 1268, st: [["PM", "2026-12-05T22:00", "2026-12-05T23:00", "Daily service"]], note: "Daily service 22:00–23:00. Failed to tag at 03:00, second bowser called, diesel refilled 04:13" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "", "Leaking hydraulic oil inside the joystick/controller – O-ring to be replaced; control box stripped, waiting for the new O-ring"]], note: "Hydraulic oil leaking inside the joystick/controller, control box stripped 22:11, waiting for the new O-ring" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", "Leaking hydraulic oil inside the hammer – hammer to be stripped for internal inspection"]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
async function night05() { if (recs.some(r => r.id === N05.key)) return; if (!R("hr").some(r => r.date >= "2026-12-04")) return;   // wait until this PC has the recent days
  const keep = undo.slice(), AD = "Admin", A = toMs(N05.A), B = toMs(N05.B), d = N05.d, lines = [];
  for (const [mc, X] of Object.entries(N05.m)) { const all = X.st[0][1] === "" && X.st[0][2] === "", carry = X.st[0][1] === "";
    let keepEv = null;
    for (const e of downEvs(mc).filter(e => toMs(e.start) < B && evEnd(e) > A)) { const s0 = toMs(e.start), e0 = e.end ? toMs(e.end) : null;
      if (carry && !keepEv && e.type === "BD" && s0 <= A + 6e4) { keepEv = e; continue; }   // the breakdown already going at 18:00 carries on
      if (s0 < A) await put({ ...e, end: isoOf(A), endBy: AD }, null, AD); else if (e0 && e0 > B) await put({ ...e, start: isoOf(B) }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    for (const [t, s, en, why] of X.st) {
      if (s === "") { const ev = keepEv ? { ...keepEv } : { id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: t, start: N05.A };
        await put({ ...ev, end: en, endBy: en ? AD : "", reason: why }, null, AD); continue; }
      await put({ id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: t, start: s, end: en, endBy: AD, reason: why }, null, AD); }
    const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }, sp = { ...(rec.sp || {}) };
    for (const h of HRS("Night")) { const a = hStart(d, h), b = a + 36e5; let v = "OP";
      for (const [t, s, en] of X.st) { const s1 = s ? toMs(s) : A, e1 = en ? toMs(en) : B; if (Math.min(b, e1) - Math.max(a, s1) >= 30 * 6e4) v = t; }
      cells[h] = v; delete sp[h]; }
    await put({ ...rec, deleted: false, cells, sp, meter: { ...(rec.meter || {}), Night: { ...(rec.meter?.Night || {}), open: X.o, close: X.c } }, notes: { ...(rec.notes || {}), Night: X.note } }, null, AD);
    lines.push(`${mc} ${X.o}–${X.c}`); }
  await put({ id: N05.key, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `05/12 night shift filled in by Admin from the openings and closings, breakdown messages and job cards: ${lines.join(", ")}`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* 05/12/2026 night shift, buses, lowbed and water bowser, from the TKR Support Fleet chat: bus update 05/12 06:48, TKR06 down 08:37, TKR027 aircon 11:45–14:41 */
const B05 = { key: "seed_night_support_2026-12-05_v2", d: "2026-12-05", A: "2026-12-05T18:00", B: "2026-12-06T06:00", m: {
  TKR025: ["OP", "", "Operational"], TKR026: ["OP", "", "Operational"], TKR09: ["OP", "", "Operational"],
  TKR06: ["BD", "Brake system warning light on", "Down since 08:37 on 05/12: brake system warning light on"],
  TKR020: ["BD", "Wheel drum worn out", "Breakdown: wheel drum worn out"],
  TKR021: ["BD", "Aircon not working – going to Bosch on Monday for an aircon rebuild", "Breakdown: aircon not working, going to Bosch on Monday for an aircon rebuild"],
  TKR023: ["BD", "Engine overhaul", "Breakdown: engine overhaul"],
  TKR024: ["BD", "Drag link needs to be repaired; batteries", "Breakdown: drag link needs to be repaired, batteries"],
  TKR027: ["BD", "Aircon not working – smoke from the aircon box; Isuzu to repair it under warranty on Monday", "Down since 11:45 on 05/12: aircon not working, smoke from the aircon box at the back. Isuzu checked it, back on Monday (under warranty)"] } };
async function supportNight05() { if (recs.some(r => r.id === B05.key)) return; if (!R("hr").some(r => r.date >= "2026-12-04")) return;
  const keep = undo.slice(), AD = "Admin", A = toMs(B05.A), B = toMs(B05.B), d = B05.d, lines = [];
  for (const [mc, [st, why, note]] of Object.entries(B05.m)) { let keepEv = null;
    for (const e of downEvs(mc).filter(e => toMs(e.start) < B && evEnd(e) > A)) { const s0 = toMs(e.start), e0 = e.end ? toMs(e.end) : null;
      if (st === "BD" && !keepEv && e.type === "BD" && s0 <= A + 6e4) { keepEv = e; continue; }
      if (s0 < A) await put({ ...e, end: isoOf(A), endBy: AD }, null, AD); else if (e0 && e0 > B) await put({ ...e, start: isoOf(B) }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    if (st === "BD") { const ev = keepEv || { id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: "BD", start: B05.A };
      await put({ ...ev, end: "", endBy: "", reason: why }, null, AD); }
    const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }, sp = { ...(rec.sp || {}) };
    for (const h of HRS("Night")) { cells[h] = st; delete sp[h]; }
    await put({ ...rec, deleted: false, cells, sp, notes: { ...(rec.notes || {}), Night: note } }, null, AD); lines.push(`${mc} ${st === "OP" ? "operational" : "breakdown"}`); }
  await put({ id: B05.key, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `05/12 night shift support fleet filled in by Admin from the bus updates: ${lines.join(", ")}`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* 05/12: TKR06 went down at 08:37 and TKR021 was already down at the 06:48 bus update, not at 18:00, so "out … h" on the board and the picture is right */
async function fixStarts05() { const KEY = "seed_fix_starts_2026-12-05"; if (recs.some(r => r.id === KEY)) return; if (!recs.some(r => r.id === B05.key)) return;
  const keep = undo.slice(), AD = "Admin", d = "2026-12-05", A = toMs(d + "T18:00");
  for (const [mc, st, h0] of [["TKR06", "2026-12-05T08:37", 8], ["TKR021", "2026-12-05T06:00", 6]]) {
    const E = downEvs(mc).filter(e => e.type === "BD" && toMs(e.start) <= A + 6e4 && evEnd(e) > A).sort((a, b) => toMs(a.start) - toMs(b.start)), main = E[0]; if (!main) continue;
    for (const e of downEvs(mc).filter(e => e.id !== main.id && toMs(e.start) >= toMs(st) && toMs(e.start) < A)) await put({ ...e, deleted: true }, null, AD);
    if (toMs(main.start) > toMs(st)) await put({ ...main, start: st }, null, AD);
    const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }, sp = { ...(rec.sp || {}) };
    for (let h = h0; h < 18; h++) { cells[h] = "BD"; delete sp[h]; } await put({ ...rec, deleted: false, cells, sp, notes: { ...(rec.notes || {}), Day: mc === "TKR06" ? "Down from 08:37: brake system warning light on" : "Breakdown: aircon not working" } }, null, AD); }
  const tidy = { TKRH017: "Hydraulic oil leaking inside the joystick/controller, control box stripped 22:11, waiting for the new O-ring", TKRH019: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection", TKR024: "Breakdown: drag link needs to be repaired, batteries" };
  for (const [mc, t] of Object.entries(tidy)) { const r = recs.find(x => x.id === `hr_${d}_${mc}` && !x.deleted); if (r) await put({ ...r, notes: { ...(r.notes || {}), Night: t } }, null, AD); }
  for (const e of downEvs("TKR024").filter(e => /bus update 04\/12/.test(e.reason || ""))) await put({ ...e, reason: "Drag link needs to be repaired; batteries" }, null, AD);
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "05/12 by Admin: TKR06 down from 08:37 and TKR021 from the start of day shift (bus update 06:48), not from 18:00", AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* 05/12: every hour box still empty on that day (LDV011 night shift, TKR024 day shift…) gets the status the machine was on: breakdown or maintenance where one was logged, otherwise operating */
async function fillEmpty05() { const KEY = "seed_fill_empty_2026-12-05"; if (recs.some(r => r.id === KEY)) return; if (!recs.some(r => r.id === B05.key)) return;
  const keep = undo.slice(), AD = "Admin", d = "2026-12-05", done = [];
  for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
    for (const h of [...HRS("Day"), ...HRS("Night")]) { const v = cells[h]; if (v && v !== "-") continue; const a = hStart(d, h), b = a + 36e5; let t = "OP";
      for (const e of downEvs(mc)) { if (Math.min(b, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } }
      cells[h] = t; n++; }
    if (n) { await put({ ...rec, deleted: false, cells }, null, AD); done.push(`${mc} ${n}`); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `05/12 by Admin: empty hour boxes filled with the status each machine was on (${done.join(", ") || "none"})`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* a shift filled from the evidence (openings and closings, breakdown reports, job cards): the rockbreakers get the hours, stops and notes the reports give;
   breakdowns already going at the start carry on. Machines not in the reports keep what is there, and only their empty boxes get the status they were on */
let seeding = false;   // a fill-in from the evidence goes in whoever is signed in on this PC (or nobody)
const shiftIn = S => Object.keys(S.m).every(mc => recs.find(r => r.id === `hr_${S.d}_${mc}` && !r.deleted)?.notes?.[S.sh]);
async function seedShiftFrom(S) { if (recs.some(r => r.id === S.key) && shiftIn(S)) return; if (!sync.fullAt || seeding) return; seeding = true; try { await seedShift0(S); } finally { seeding = false; } }
async function seedShift0(S) {
  const keep = undo.slice(), AD = "Admin", d = S.d, sh = S.sh, [A, B] = shiftWin(d, sh), lines = [];
  for (const [mc, X] of Object.entries(S.m)) { const carry = X.st.some(q => q[1] === ""); let keepEv = null;
    for (const e of downEvs(mc).filter(e => toMs(e.start) < B && evEnd(e) > A)) { const s0 = toMs(e.start), e0 = e.end ? toMs(e.end) : null;
      if (carry && !keepEv && e.type === "BD" && s0 <= A + 6e4) { keepEv = e; continue; }
      if (s0 < A) await put({ ...e, end: isoOf(A), endBy: AD }, null, AD); else if (e0 && e0 > B) await put({ ...e, start: isoOf(B) }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    for (const [qi, [t, st, en, why]] of X.st.entries()) {
      if (st === "") { const ev = keepEv ? { ...keepEv } : { id: `ev_${S.key}_${mc}_c`, kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: t, start: isoOf(A) };
        await put({ ...ev, end: en, endBy: en ? AD : "", reason: why }, null, AD); continue; }
      await put({ id: `ev_${S.key}_${mc}_${qi}`, kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: t, start: st, end: en, endBy: AD, reason: why }, null, AD); }
    const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }, sp = { ...(rec.sp || {}) };
    for (const h of HRS(sh)) { const a = hStart(d, h), b = a + 36e5; let v = "OP";
      for (const [t, st, en] of X.st) { const s1 = st ? toMs(st) : A, e1 = en ? toMs(en) : B; if (Math.min(b, e1) - Math.max(a, s1) >= 30 * 6e4) v = t; }
      cells[h] = v; delete sp[h]; }
    const mt = X.o === undefined ? (rec.meter || {}) : { ...(rec.meter || {}), [sh]: { ...(rec.meter?.[sh] || {}), open: X.o, close: X.c } };
    await put({ ...rec, deleted: false, cells, sp, meter: mt, notes: { ...(rec.notes || {}), [sh]: X.note } }, null, AD); lines.push(`${mc}${X.o !== undefined ? " " + X.o + "–" + X.c : ""}`); }
  for (const mc of fleet(d).flatMap(([, L]) => L).filter(m => !S.m[m])) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
    for (const h of HRS(sh)) { const a = hStart(d, h), b = a + 36e5; if (a > Date.now()) continue; let t = "OP";   // every box goes by the chat, also boxes already filled
      for (const e of downEvs(mc)) if (Math.min(b, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; }
      if (cells[h] !== t) { cells[h] = t; n++; } }
    if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
  await put({ id: S.key, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `${fmt(d)} ${sh.toLowerCase()} shift filled in by Admin from the openings and closings, breakdown reports and job cards: ${lines.join(", ")}`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
const RB_BD17 = "Leaking hydraulic oil inside the joystick/controller – O-ring to be replaced, ERT upon new O-ring arrival", RB_BD19 = "Leaking hydraulic oil inside the hammer – hammer to be stripped for internal inspection, ERT to be confirmed";
const SH_06D = { key: "seed_day_2026-12-06", d: "2026-12-06", sh: "Day", m: {
  TKRH011: { o: 8407, c: 8415, st: [["PM", "2026-12-06T10:00", "2026-12-06T10:25", "Daily maintenance and pre-checks – greased machine, checked leaks and bolts"]], note: "Booked for daily maintenance at 07:57. Daily service 10:00–10:25 (job card)" },
  TKRH021: { o: 1268, c: 1277, st: [["PM", "2026-12-06T08:30", "2026-12-06T09:15", "Daily machine checklist and maintenance – greased machine, checked all bolts"]], note: "Daily service 08:30–09:15 (job card)" },
  TKRH015: { o: 83, c: 91, st: [["PM", "2026-12-06T11:13", "2026-12-06T11:34", "Daily service"]], note: "UG1 stockpile at Genesis. Daily service 11:13–11:34 (job card)" },
  TKRH020: { o: 11051, c: 11056, st: [], note: "Working in the Pit" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "", RB_BD17]], note: "Hydraulic oil leaking inside the joystick/controller, O-ring to be replaced" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
const SH_06N = { key: "seed_night_2026-12-06_v2", d: "2026-12-06", sh: "Night", m: {
  TKRH011: { o: 8416, c: 8426, st: [["PM", "2026-12-06T20:00", "2026-12-06T21:00", "Daily service"], ["BD", "2026-12-07T02:05", "2026-12-07T02:11", "M16 bolt and nut dislodged causing the hammer pin to detach – pin repositioned, 1x M16 bolt and nut used"]], note: "Daily service 20:00–21:00 (job card). 02:05 M16 bolt and nut dislodged, hammer pin detached – pin repositioned, booked back 02:11 (1x M16 bolt and nut from stores)" },
  TKRH021: { o: 1278, c: 1288, st: [], note: "Operational. Daily service done (job card, Kudzai Marto)" },
  TKRH015: { st: [["PM", "2026-12-06T22:00", "2026-12-06T23:00", "Daily service – one boom light not working, arm rest broken"]], note: "Daily service 22:00–23:00 (job card): one boom light not working, arm rest broken. Operator on fatigue at 03:00. Hour meter given as 0009–0010, 10 hrs" },
  TKRH020: { o: 11055, c: 11062, st: [["PM", "2026-12-06T19:00", "2026-12-06T20:00", "Daily service – right and top cab lights not lighting properly"]], note: "Pit. Daily service 19:00–20:00 (job card): right and top cab lights not lighting properly. 19:28 waiting for the safety declaration from the pit foreman" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "", RB_BD17]], note: "Hydraulic oil leaking inside the joystick/controller, O-ring to be replaced" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
/* 07/12 and 08/12, from the BREAKDOWN REPORTS and Rompad Supervisor chats (openings and closings, availability reports, bookings); a status stays as the last report left it until the next one */
const RB_017 = "Leaking hydraulic oil inside the joystick/controller – O-ring to be replaced, ERT upon new O-ring arrival", RB_021C = "Hydraulic cylinder leakage – ERT to be confirmed", RB_011M = "Moil point fell inside the grizzly/tipping bin – moil taken out and re-installed, booked back 21:26, nothing taken from stores";
const SH_07D = { key: "seed_day_2026-12-07", d: "2026-12-07", sh: "Day", m: {
  TKRH011: { o: 8427, c: 8434, st: [["PM", "2026-12-07T07:49", "2026-12-07T08:45", "Daily inspection at the workshop"], ["BD", "2026-12-07T10:58", "2026-12-07T12:04", "Hydraulic oil pipe loose/leaking – new pipe fitted (Westernhose)"]], note: "07:49 daily inspection at the workshop, booked back 08:45, tramming to Voyager. 10:58 hydraulic oil pipe leaking, new pipe fitted, booked back 12:04. Voyager grizzly" },
  TKRH015: { o: 102, c: 111, st: [["PM", "2026-12-07T08:45", "2026-12-07T10:35", "Greasing and inspection at the workshop"]], note: "Voyager grizzly. 08:45 to the workshop for greasing and inspection, done 10:35, tramming back to Voyager grizzly" },
  TKRH021: { o: 1289, c: 1299, st: [], note: "Genesis grizzly" },
  TKRH020: { o: 11062, c: 11069, st: [], note: "Pit, working at block 1717. Fleet report: 3 hrs service/maintenance (no times given)" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "", RB_017]], note: "Hydraulic oil leaking inside the joystick/controller, O-ring to be replaced" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
const SH_07N = { key: "seed_night_2026-12-07", d: "2026-12-07", sh: "Night", m: {
  TKRH011: { o: 8436, c: 8444, st: [["PM", "2026-12-07T21:49", "2026-12-08T00:12", "Daily maintenance"]], note: "Genesis grizzly, then MG4 stockpile. Booked for daily maintenance in the 21:49 report, working again in the 00:12 report" },
  TKRH015: { o: 111, c: 120, st: [], note: "Voyager grizzly" },
  TKRH021: { o: 1299, c: 1309, st: [], note: "UG1 stockpile at Genesis, then mix ore stockpile. Genesis crusher stopped 22:24 (stockpile full); Voyager stopped 00:11 to 01:30 (stockpile full)" },
  TKRH020: { o: 11070, c: 11077, st: [], note: "Pit" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "", RB_017]], note: "Hydraulic oil leaking inside the joystick/controller, O-ring to be replaced" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
const SH_08D = { key: "seed_day_2026-12-08", d: "2026-12-08", sh: "Day", m: {
  TKRH011: { o: 8444, c: 8450, st: [["BD", "2026-12-08T16:28", "2026-12-08T21:26", RB_011M]], note: "Voyager grizzly, then Voyager stockpile. 16:28 moil fell inside the grizzly (reported first as TKRH021, corrected 16:37); moil out 17:30, booked back 21:26 on night shift" },
  TKRH015: { o: 120, c: 125, st: [["PM", "2026-12-08T08:44", "2026-12-08T14:25", "Daily inspection, refuelling diesel (15%)"]], note: "Daily inspection and refuelling in the 08:44 report; back on the Voyager grizzly in the 14:25 report" },
  TKRH021: { o: 1309, c: 1310, st: [["PM", "2026-12-08T09:48", "2026-12-08T12:50", "Daily inspection at the workshop"], ["BD", "2026-12-08T12:50", "", RB_021C]], note: "Voyager stockpile. 09:48 booked for daily inspection at the workshop. 12:50 hydraulic cylinder leaking, ERT to be confirmed" },
  TKRH020: { o: 11077, c: 11084, st: [], note: "Pit, block 1717, operator David. 1.7 hrs lost at start and 1.3 hrs daily service (no times given). 1x boom light installed (breakdown report 20:42)" },
  TKRH017: { o: 13372, c: 13372, st: [["BD", "", "2026-12-08T17:02", RB_017 + " – new joystick installed, booked back 17:02"]], note: "New joystick installed, booked back to production 17:02, ready for night shift" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
const SH_08N = { key: "seed_night_2026-12-08", d: "2026-12-08", sh: "Night", m: {
  TKRH011: { o: 8451, c: 8459, st: [["BD", "", "2026-12-08T21:26", RB_011M]], note: "Moil coming out (ERT 22:00), moil point re-installed, booked back 21:26. Genesis grizzly, then UG1 stockpile. Operator on fatigue break in the 03:55 report" },
  TKRH015: { o: 126, c: 135, st: [], note: "Voyager grizzly" },
  TKRH017: { o: 13379, c: 13388, st: [["PM", "2026-12-08T21:55", "2026-12-09T00:37", "Inspection and greasing"]], note: "Genesis grizzly. Booked for inspection and greasing in the 21:55 report; UG1 stockpile at Voyager in the 00:37 report" },
  TKRH021: { o: 1310, c: 1310, st: [["BD", "", "", RB_021C]], note: "Hydraulic cylinder leaking, ERT to be confirmed" },
  TKRH020: { o: 11084, c: 11092, st: [], note: "Pit" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hydraulic oil leaking inside the hammer, hammer to be stripped for internal inspection" } } };
/* support fleet bus update 09/12 06:41: TKR027 and TKR06 operational, TKR09 down (water pump), TKR021 out for aircon repair; TKR024 and the LDVs not mentioned, so they stay as they were */
async function bus09() { const KEY = "seed_bus_update_2026-12-09"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_08N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", T = "2026-12-09T06:41", A = toMs(T), now = Date.now();
    for (const mc of ["TKR027", "TKR06"]) for (const e of downEvs(mc).filter(e => e.type === "BD" && toMs(e.start) < A && evEnd(e) > A)) await put({ ...e, end: T, endBy: AD, action: "Operational in the bus update 09/12 06:41" }, null, AD);
    const t21 = downEvs("TKR021").find(e => e.type === "BD" && !e.end); if (t21) await put({ ...t21, reason: "Aircon not working – went out for aircon repair (bus update 09/12)" }, null, AD);
    if (!downEvs("TKR09").some(e => e.type === "BD" && !e.end)) await put({ id: "ev_bus09_TKR09", kind: "ev", ym: "2026-12", machine: "TKR09", group: groupOf("TKR09"), type: "BD", start: T, end: "", reason: "Water pump shifted" }, null, AD);
    for (const mc of ["TKR027", "TKR06", "TKR09"]) { const d = "2026-12-09", id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now || (cells[h] && cells[h] !== "-")) continue; let t = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } cells[h] = t; n++; }
      if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Bus update 09/12 06:41: TKR027 and TKR06 operational, TKR09 down (water pump shifted), TKR021 out for aircon repair", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* the buses go by the support fleet chat on every box from 06/12 to now (boxes already marked working are corrected too): TKR020, TKR021, TKR023, TKR024 down all along; TKR027 and TKR06 down until the 09/12 06:41 update; TKR09 down from then; TKR025 and TKR026 working */
async function busFix09() { const KEY = "seed_bus_chat_2026-12-06_09"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_bus_update_2026-12-09") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now(), A0 = toMs("2026-12-06T06:00"), T = "2026-12-09T06:41";
    const WHY = { TKR020: "Wheel drum worn out", TKR021: "Aircon not working – went out for aircon repair", TKR023: "Engine overhaul", TKR024: "Drag link needs to be repaired; batteries" };
    for (const mc of Object.keys(WHY)) { const E = downEvs(mc).filter(e => e.type === "BD").sort((x, y) => toMs(y.start) - toMs(x.start)), open = E.find(e => !e.end);
      if (!open) { const b = E.find(e => toMs(e.start) <= A0); if (b) await put({ ...b, end: "", endBy: "" }, null, AD); else await put({ id: `ev_busfix_${mc}`, kind: "ev", ym: "2026-12", machine: mc, group: groupOf(mc), type: "BD", start: "2026-12-06T06:00", end: "", reason: WHY[mc] }, null, AD); }
      for (const e of downEvs(mc).filter(e => e.type === "BD" && e !== open && toMs(e.start) > A0)) if (open || E.find(x => toMs(x.start) <= A0)) await put({ ...e, deleted: true }, null, AD); }
    for (const mc of ["TKR027", "TKR06"]) { const b = downEvs(mc).filter(e => e.type === "BD" && toMs(e.start) <= A0).sort((x, y) => toMs(y.start) - toMs(x.start))[0];
      if (b) await put({ ...b, end: T, endBy: AD }, null, AD); }
    for (const mc of ["TKR025", "TKR026", "TKR09"]) for (const e of downEvs(mc).filter(e => e.id !== "ev_bus09_TKR09" && toMs(e.start) >= A0 && toMs(e.start) < toMs(T))) await put({ ...e, deleted: true }, null, AD);   // working in every support fleet update: no stop the chat doesn't give
    for (const mc of ["TKR020", "TKR021", "TKR023", "TKR024", "TKR027", "TKR06", "TKR09", "TKR025", "TKR026"]) for (const d of ["2026-12-06", "2026-12-07", "2026-12-08", "2026-12-09"]) {
      const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; }
        if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Buses set from the support fleet chat for 06/12 to 09/12: TKR020, TKR021, TKR023, TKR024 breakdown; TKR027 and TKR06 breakdown until 09/12 06:41; TKR09 breakdown from 09/12 06:41", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* 09/12 day shift so far, from the 07:43 report: TKRH011 daily inspection 07:43, booked back 07:57; every box up to now set from the stops */
async function today09() { const KEY = "seed_day_so_far_2026-12-09"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_bus_chat_2026-12-06_09") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", d = "2026-12-09", now = Date.now();
    if (!downEvs("TKRH011").some(e => e.start === "2026-12-09T07:43")) await put({ id: "ev_today09_TKRH011", kind: "ev", ym: "2026-12", machine: "TKRH011", group: groupOf("TKRH011"), type: "PM", start: "2026-12-09T07:43", end: "2026-12-09T07:57", endBy: AD, reason: "Daily inspection – door seals to be replaced, 1 boom light to be replaced, 4 centre bolts to be replaced" }, null, AD);
    for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      const notes = mc === "TKRH011" ? { ...(rec.notes || {}), Day: "Daily inspection 07:43, booked back 07:57, tramming to Genesis. Door seals, 1 boom light and 4 centre bolts to be replaced" } : rec.notes;
      if (n || mc === "TKRH011") await put({ ...rec, deleted: false, cells, ...(notes ? { notes } : {}) }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "09/12 day shift so far set from the chats (TKRH011 daily inspection 07:43–07:57)", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* the shift-change close (every 20 s on every PC) had ended the open breakdowns at 09/12 06:00; reopen the ones the chats still have down, then set today's boxes again */
async function reopen09() { const KEY = "seed_reopen_2026-12-09"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_day_so_far_2026-12-09") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", d = "2026-12-09", now = Date.now(), DOWN = ["TKR020", "TKR021", "TKR023", "TKR024", "TKRH019", "TKRH021"];
    for (const e of evs().filter(e => !e.deleted && e.endBy === "Shift change" && e.end === "2026-12-09T06:00" && DOWN.includes(e.machine))) await put({ ...e, end: "", endBy: "" }, null, AD);
    bump();
    for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Breakdowns closed by the 06:00 shift change put back open (TKR020, TKR021, TKR023, TKR024, TKRH019, TKRH021): the chats still have them down", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* corrections given in the support fleet chat 09/12 10:39: TKR09 down from 08/12 11:00, TKR027 operational from Monday 07/12 13:00 */
async function fix0809() { const KEY = "seed_fix_tkr09_tkr027_2026-12-09"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_reopen_2026-12-09") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now();
    const b9 = evs().find(e => !e.deleted && e.machine === "TKR09" && e.type === "BD" && !e.end);
    await put({ ...(b9 || { id: "ev_bus09_TKR09", kind: "ev", machine: "TKR09", group: groupOf("TKR09"), type: "BD", end: "" }), ym: "2026-12", start: "2026-12-08T11:00", reason: "Water pump shifted" }, null, AD);
    for (const e of evs().filter(e => !e.deleted && e.machine === "TKR027" && e.type === "BD" && toMs(e.start) < toMs("2026-12-07T13:00") && evEnd(e) > toMs("2026-12-07T13:00"))) await put({ ...e, end: "2026-12-07T13:00", endBy: AD, action: "Operational from Monday 07/12 13:00 (support fleet chat 09/12)" }, null, AD);
    for (const e of evs().filter(e => !e.deleted && e.machine === "TKR027" && toMs(e.start) >= toMs("2026-12-07T13:00"))) await put({ ...e, deleted: true }, null, AD);
    bump();
    for (const mc of ["TKR09", "TKR027"]) for (const d of ["2026-12-07", "2026-12-08", "2026-12-09"]) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Support fleet corrections 09/12: TKR09 breakdown from 08/12 11:00 (water pump), TKR027 operational from 07/12 13:00", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* TKRH022 on the fleet (Muneer 10/12), also if it was taken off before */
async function add22() { const KEY = "seed_add_tkrh022_2026-12-10"; if (recs.some(r => r.id === KEY) || !sync.fullAt) return;
  const keep = undo.slice(), f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0], mc = "TKRH022";
  if (f && !f.groups.some(([, L]) => L.includes(mc))) await put({ ...f, groups: f.groups.map(([g, L]) => [g, /rock/i.test(g) ? [...L, mc] : L]) }, "Added machine TKRH022");
  else if (!f && R("log").some(l => (l.what || "").trim() === "Removed machine TKRH022")) await put({ id: "fleet", kind: "fleet", ym: "setup", groups: fleetAll().map(([g, L]) => [g, /rock/i.test(g) && !L.includes(mc) ? [...L, mc] : L]) }, "Added machine TKRH022");
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, "TKRH022 added to the rockbreakers");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* 09/12 day to 14/12, from the BREAKDOWN REPORTS, Rompad Supervisor and TKR Support Fleet chats (status reports, bookings, openings and closings).
   A status stays as the last report left it until the next one. Hour meters only where the chats give them. */
const R14 = { h19: "Hammer maintenance – hammer stripped and re-installed", c21: "Hydraulic cylinder leakage", m15: "Moil lock protector broken", s15: "Hammer seized – mechanic to do fault finding, ERT to be updated",
  v19: "No VDS control (VDS dislodged) – ERT TBC", b20: "Bracket cracked – mechanics attended", w20: "Cracks on the hammer adapter – boilermaker welded them (4x M26 bolts and nuts from stores)",
  l22: "Hydraulic oil leaking on the pipes to the hammer – mechanics closed the pipe for inspection", t17: "Track dislodged – mechanic fixed it", a17: "Aircon not working properly – mechanic attended (15 min)" };
const SH_09D = { key: "seed_day_2026-12-09_full", d: "2026-12-09", sh: "Day", m: {
  TKRH011: { st: [["PM", "2026-12-09T07:43", "2026-12-09T07:57", "Daily inspection – door seals, 1 boom light and 4 centre bolts to be replaced"]], note: "Daily inspection 07:43, booked back 07:57, tramming to Genesis. Genesis grizzly" },
  TKRH015: { st: [["SB", "2026-12-09T11:07", "2026-12-09T14:44", "Refuelling diesel"]], note: "Voyager grizzly. Refuelling diesel in the 11:07 update, back on the Voyager grizzly in the 14:44 report" },
  TKRH017: { st: [["PM", "2026-12-09T07:57", "2026-12-09T18:00", "Daily service, then waiting to be washed (machine full of oil on the outside)"]], note: "Came off the Genesis grizzly for daily service (07:57). Inspection 10:00: undercarriage leak fixed, 3 centre bolts to be replaced, track plate to be fixed. Waiting to be washed in the 10:35 and 14:44 reports, washed by end of shift" },
  TKRH020: { o: 11092, c: 11099, st: [["BD", "2026-12-09T10:12", "2026-12-09T10:20", "Mechanic attending the chain"]], note: "Pit, block 1717, operator Dikgang. Mechanic on the chain 10:12, booked back 10:20. Trammed out of the blast radius 12:36, back to block 1717 14:47" },
  TKRH021: { st: [["BD", "", "", R14.c21]], note: "Hydraulic cylinder leaking, ERT 11/12" },
  TKRH019: { st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 11/12" },
  TKRH022: { st: [["NU", "", "2026-12-09T14:44", "VDS installed – COF and diesel tag being completed"], ["SB", "2026-12-09T14:44", "2026-12-09T15:33", "Waiting for diesel"]], note: "COF done 08:19, diesel tag activated 14:35, refuelled 15:33. Genesis stockpile at end of shift" } } };
const SH_09N = { key: "seed_night_2026-12-09", d: "2026-12-09", sh: "Night", m: {
  TKRH011: { st: [], note: "Voyager stockpile" },
  TKRH015: { st: [], note: "Voyager grizzly" },
  TKRH017: { st: [["PM", "2026-12-09T18:00", "2026-12-09T23:59", "Daily inspection at the workshop"]], note: "Daily inspection at the workshop (19:29 report); operator helped the mechanics take off the TKRH021 cylinder. Genesis grizzly from the 23:59 report, Genesis stockpile at end of shift" },
  TKRH020: { st: [["SB", "2026-12-10T05:07", "2026-12-10T05:36", "Refuelling diesel"]], note: "Pit. Refuelling diesel 05:07" },
  TKRH021: { st: [["BD", "", "", R14.c21]], note: "Hydraulic cylinder leaking, cylinder taken off by the mechanics 21:57. ERT 11/12" },
  TKRH019: { st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 11/12" },
  TKRH022: { st: [["BD", "2026-12-10T04:08", "2026-12-10T05:36", R14.l22]], note: "Genesis grizzly. 04:08 hydraulic oil leaking on the pipes to the hammer, mechanics closed the pipe; back on the Genesis grizzly in the 05:36 report" } } };
const SH_10D = { key: "seed_day_2026-12-10", d: "2026-12-10", sh: "Day", m: {
  TKRH011: { st: [], note: "Genesis grizzly" },
  TKRH015: { st: [], note: "Voyager grizzly" },
  TKRH017: { st: [["SB", "2026-12-10T07:43", "2026-12-10T09:35", "Waiting for diesel (5%) – refuelled 09:21 to 09:35"], ["PM", "2026-12-10T10:09", "2026-12-10T14:59", "Daily service – waited for M16 bolts"]], note: "Waiting for diesel, refuelled 09:21–09:35. Daily service from 10:09, waiting for M16 bolts 12:41, booked back by the 14:59 report. To be trammed to the pit" },
  TKRH020: { o: 11108, c: 11114, st: [["BD", "2026-12-10T07:23", "2026-12-10T10:00", R14.b20]], note: "Pit, block 1717, operator Dikgang. Bracket cracked, booked back 10:00. Evacuated for the blast and the lightning alert" },
  TKRH021: { st: [["BD", "", "2026-12-10T12:40", R14.c21 + " – fixed, booked back"]], note: "Booked back in the 12:40 report, tramming to Voyager. Voyager at end of shift" },
  TKRH019: { st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 11/12" },
  TKRH022: { st: [["PM", "2026-12-10T07:43", "2026-12-10T08:51", "Daily service – leak on the hydraulic pipe, no spares used"]], note: "Daily service, booked back 08:51. Genesis stockpile" } } };
const SH_10N = { key: "seed_night_2026-12-10", d: "2026-12-10", sh: "Night", m: {
  TKRH011: { st: [], note: "Voyager stockpile" },
  TKRH015: { st: [], note: "Voyager grizzly. Booked for daily inspection at end of shift (1x M20x180 bolt and nut from stores)" },
  TKRH017: { st: [["NU", "2026-12-10T18:00", "2026-12-11T06:00", "Standby"]], note: "Standby the whole shift" },
  TKRH020: { st: [], note: "Pit" },
  TKRH021: { st: [], note: "Genesis stockpile. Needs a hydraulic top-up – no hydraulic oil at Rompad stores (22:14)" },
  TKRH019: { st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 11/12" },
  TKRH022: { st: [], note: "Genesis grizzly. Needs a hydraulic top-up – no hydraulic oil at Rompad stores (22:14)" } } };
const SH_11D = { key: "seed_day_2026-12-11", d: "2026-12-11", sh: "Day", m: {
  TKRH011: { o: 8493, c: 8500, st: [["PM", "2026-12-11T07:55", "2026-12-11T09:36", "Greasing the hammer"]], note: "Greasing the hammer (07:55 report), Voyager grizzly from the 09:36 report" },
  TKRH015: { o: 175, c: 183, st: [["PM", "2026-12-11T09:36", "2026-12-11T11:54", "Greasing the hammer"]], note: "Voyager grizzly, greasing the hammer in the 09:36 report, booked back 11:54. Voyager stockpile from 12:08" },
  TKRH017: { o: 13399, c: 13405, st: [], note: "Trammed to the pit at start of shift, then pit block 1717. Operator report: rotation light 30 min, two-way radio 30 min, tramming 3 hrs (no times given)" },
  TKRH020: { o: 11123, c: 11126, st: [["BD", "2026-12-11T07:18", "2026-12-11T14:40", R14.w20]], note: "Trammed from block 1717 to the workshop (07:18) for the boilermaker to weld cracks on the hammer adapter, booked back 14:40. Voyager stockpile at end of shift" },
  TKRH021: { st: [["PM", "2026-12-11T07:55", "2026-12-11T09:30", "Daily inspection"]], note: "Daily inspection, booked back 09:30. Genesis grizzly. Openings report gives 132–142, 10 hrs" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 11/12" },
  TKRH022: { st: [], note: "Genesis grizzly, Voyager stockpile from 12:08. 3x hydraulic oil from stores to top up (15:13)" } } };
const SH_11N = { key: "seed_night_2026-12-11", d: "2026-12-11", sh: "Night", m: {
  TKRH011: { st: [["PM", "2026-12-11T19:39", "2026-12-11T20:14", "Hammer inspection – greasing gun not working, door seals, 1 light and 3 centre bolts to be replaced, leak on the hydraulic pipe"]], note: "Hammer inspection, booked back 20:14. Genesis stockpile" },
  TKRH015: { st: [], note: "Voyager grizzly, Voyager stockpile in the 23:01 report, Voyager grizzly from 02:39" },
  TKRH017: { st: [], note: "Pit" },
  TKRH020: { st: [["PM", "2026-12-11T19:39", "2026-12-11T20:40", "Hammer inspection – greasing gun not working, leak on the hydraulic pipe"]], note: "Hammer inspection, booked back 20:40. Voyager grizzly" },
  TKRH021: { st: [["NU", "2026-12-11T19:39", "2026-12-12T06:00", "Reserve"]], note: "Reserve" },
  TKRH019: { st: [["BD", "", "", RB_BD19]], note: "Hammer maintenance, ERT 12/12" },
  TKRH022: { st: [], note: "Genesis grizzly" } } };
const SH_12D = { key: "seed_day_2026-12-12", d: "2026-12-12", sh: "Day", m: {
  TKRH011: { o: 8511, c: 8516, st: [["NU", "2026-12-12T09:12", "2026-12-12T15:10", "Reserve"]], note: "Voyager stockpile, reserve in the 09:12 report, Voyager stockpile again in the 15:10 report" },
  TKRH015: { st: [["NU", "2026-12-12T07:25", "2026-12-12T18:00", "Reserve"]], note: "Reserve" },
  TKRH017: { o: 13412, c: 13419, st: [["BD", "2026-12-12T11:04", "2026-12-12T11:19", R14.a17]], note: "Pit, block 1717. Aircon not working 11:04, fixed in 15 min. Lightning alert 3 hrs" },
  TKRH019: { st: [["BD", "", "2026-12-12T13:27", R14.h19], ["NU", "2026-12-12T15:10", "2026-12-12T18:00", "Reserve"]], note: "Hammer installed, booked back 13:27. Reserve from the 15:10 report. Openings report gives 4585–4586" },
  TKRH020: { o: 11136, c: 11142, st: [["SB", "2026-12-12T15:10", "2026-12-12T18:00", "No diesel – diesel requested"]], note: "Voyager grizzly, no diesel from the 15:10 report (diesel requested)" },
  TKRH021: { o: 1333, c: 1341, st: [["NU", "", "2026-12-12T07:25", "Reserve"]], note: "Genesis grizzly" },
  TKRH022: { o: 61, c: 67, st: [["PM", "2026-12-12T09:37", "2026-12-12T10:19", "Grunwalds technician changing the lock-out isolation"]], note: "Voyager stockpile, Voyager grizzly from the 15:10 report. Grunwalds changed the lock-out isolation 09:37–10:19" } } };
const SH_12N = { key: "seed_night_2026-12-12", d: "2026-12-12", sh: "Night", m: {
  TKRH011: { st: [["PM", "2026-12-12T23:15", "2026-12-13T03:32", "Hammer inspection"], ["NU", "2026-12-13T03:32", "2026-12-13T06:00", "Reserve"]], note: "Genesis grizzly, hammer inspection in the 23:15 report, reserve from the 03:32 report" },
  TKRH015: { st: [["BD", "2026-12-12T22:29", "", R14.m15]], note: "Voyager grizzly. Moil lock protector broken 22:29, operator moved to TKRH022" },
  TKRH017: { st: [], note: "Pit" },
  TKRH019: { st: [["NU", "2026-12-12T18:00", "2026-12-13T06:00", "Reserve"]], note: "Reserve" },
  TKRH020: { st: [["SB", "2026-12-12T18:00", "2026-12-12T19:50", "No diesel – diesel requested"], ["PM", "2026-12-12T19:50", "2026-12-12T21:50", "Daily inspection"]], note: "Daily inspection and waiting for diesel, booked back and refuelled 21:50. Voyager grizzly, Voyager stockpile from the 03:32 report" },
  TKRH021: { st: [["NU", "2026-12-12T19:50", "2026-12-13T03:32", "Reserve"]], note: "Reserve, Genesis grizzly from the 03:32 report" },
  TKRH022: { st: [["NU", "2026-12-12T19:50", "2026-12-12T22:29", "Reserve"]], note: "Reserve, TKRH015's operator moved to it 22:29. Genesis grizzly, Voyager grizzly from the 03:32 report" } } };
const SH_13D = { key: "seed_day_2026-12-13", d: "2026-12-13", sh: "Day", m: {
  TKRH011: { o: 8521, c: 8529, st: [], note: "Genesis grizzly, UG1 stockpile at Genesis from the 15:52 report" },
  TKRH015: { o: 198, c: 204, st: [["BD", "", "2026-12-13T10:31", R14.m15]], note: "Moil lock broken (ERT 10:00), back on the Voyager grizzly in the 10:31 report" },
  TKRH017: { o: 13424, c: 13432, st: [["BD", "2026-12-13T14:41", "2026-12-13T17:03", R14.t17]], note: "Pit, block 1717. Track dislodged 14:41, booked back 17:03. Operator report: hammer pin bolt missing 30 min, tracks out of alignment 1:30" },
  TKRH019: { o: 4576, c: 4576, st: [["NU", "2026-12-13T06:00", "2026-12-13T10:31", "Reserve"], ["BD", "2026-12-13T10:31", "", R14.v19]], note: "Reserve, then no VDS control from the 10:31 report, ERT TBC" },
  TKRH020: { o: 11150, c: 11155, st: [["PM", "2026-12-13T08:10", "2026-12-13T12:36", "Daily inspection and maintenance"]], note: "Daily inspection and maintenance (08:10 and 10:31 reports). Mix ore stockpile at Voyager from 12:36, trammed to the pit, block 1717 at end of shift" },
  TKRH021: { o: 1347, c: 1347, st: [["NU", "2026-12-13T08:10", "2026-12-13T10:31", "Reserve"], ["SB", "2026-12-13T10:31", "2026-12-13T18:00", "Waiting for diesel at Genesis"]], note: "Reserve, waiting for diesel at Genesis from 10:31 (0 hrs)" },
  TKRH022: { st: [], note: "Voyager grizzly, Genesis stockpile in the 10:31 report, UG1 stockpile at Genesis from 12:36" } } };
const SH_13N = { key: "seed_night_2026-12-13", d: "2026-12-13", sh: "Night", m: {
  TKRH011: { o: 8529, c: 8539, st: [], note: "Voyager stockpile, Voyager grizzly at end of shift" },
  TKRH015: { o: 204, c: 213, st: [["BD", "2026-12-14T04:43", "", R14.s15]], note: "Voyager grizzly. Hammer seized 04:43, mechanic to do fault finding" },
  TKRH017: { o: 13432, c: 13432, st: [["NU", "2026-12-13T18:00", "2026-12-14T06:00", "Standby in the pit – to be trammed to Rompad"]], note: "Standby in the pit, to be trammed to Rompad. The mining safety officer stopped the tramming (no tramming declaration) – to be trammed on day shift" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", R14.v19]], note: "VDS dislodged, ERT TBC" },
  TKRH020: { o: 11155, c: 11162, st: [], note: "Pit. Openings report gives 11150–11162, 6 hrs" },
  TKRH021: { o: 1347, c: 1350, st: [["SB", "2026-12-13T18:00", "2026-12-14T01:06", "No diesel – drilling diesel bowser requested"]], note: "No diesel, refuelled 01:06. Voyager stockpile, Genesis grizzly at end of shift" },
  TKRH022: { st: [], note: "Genesis grizzly, Genesis stockpile at end of shift" } } };
/* support fleet chat 09/12 to 14/12: TKR06 brake failure 09/12 08:57, TKR09 operational in the 10/12 07:02 update, TKR027 rear diff 10/12 11:35 to 12/12 11:06 */
async function bus14() { const KEY = "seed_bus_chat_2026-12-14"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin";
    for (const e of downEvs("TKR06").filter(e => toMs(e.start) >= toMs("2026-12-09T06:41"))) await put({ ...e, deleted: true }, null, AD);
    await put({ id: "ev_bus14_TKR06", kind: "ev", ym: "2026-12", machine: "TKR06", group: groupOf("TKR06"), type: "BD", start: "2026-12-09T08:57", end: "", reason: "Brake failure – wheel drums taken to Rustenburg Trailers centre for inspection" }, null, AD);
    for (const e of downEvs("TKR09").filter(e => e.type === "BD" && toMs(e.start) < toMs("2026-12-10T07:02") && evEnd(e) > toMs("2026-12-10T07:02"))) await put({ ...e, end: "2026-12-10T07:02", endBy: AD, action: "Operational in the bus update 10/12 07:02" }, null, AD);
    for (const e of downEvs("TKR09").filter(e => toMs(e.start) >= toMs("2026-12-10T07:02"))) await put({ ...e, deleted: true }, null, AD);
    for (const e of downEvs("TKR027").filter(e => toMs(e.start) >= toMs("2026-12-10T00:00"))) await put({ ...e, deleted: true }, null, AD);
    await put({ id: "ev_bus14_TKR027", kind: "ev", ym: "2026-12", machine: "TKR027", group: groupOf("TKR027"), type: "BD", start: "2026-12-10T11:35", end: "2026-12-12T11:06", endBy: AD, reason: "Rear diff making a bad sound when turning – to the Isuzu workshop; aircon also fixed. Back to production 12/12 11:06" }, null, AD);
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Support fleet 09/12 to 14/12 from the chat: TKR06 brake failure from 09/12 08:57, TKR09 operational 10/12 07:02, TKR027 rear diff 10/12 11:35 to 12/12 11:06", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
/* 14/12 day shift so far: TKRH015 hammer seized (from 04:43), TKRH017 standby in the pit, TKRH019 no VDS control, TKRH011 failed to tag for diesel 08:45 */
async function now14() { const KEY = "seed_day_so_far_2026-12-14_v3"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_13N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", d = "2026-12-14", now = Date.now();
    for (const e of evsOf("TKRH022").filter(e => !e.deleted && e.type === "NU" && !e.end && e.start < "2026-12-09T06:00")) await put({ ...e, end: "2026-12-09T06:00", endBy: AD, action: "In production from 09/12 (COF done, refuelled 15:33)" }, null, AD);   // the old COF standby was still open
    if (!evsOf("TKRH017").some(e => e.id === "ev_now14_TKRH017" && !e.deleted)) await put({ id: "ev_now14_TKRH017", kind: "ev", ym: "2026-12", machine: "TKRH017", group: groupOf("TKRH017"), type: "NU", start: "2026-12-14T06:00", end: "", reason: "Standby in the pit – to be trammed to Rompad on day shift" }, null, AD);
    if (!evsOf("TKRH011").some(e => e.id === "ev_now14_TKRH011" && !e.deleted)) await put({ id: "ev_now14_TKRH011", kind: "ev", ym: "2026-12", machine: "TKRH011", group: groupOf("TKRH011"), type: "SB", start: "2026-12-14T08:45", end: "", reason: "Failed to tag for diesel" }, null, AD);
    bump();
    const N = { TKRH011: "Voyager grizzly. Failed to tag for diesel 08:45", TKRH015: "Hammer seized (from 04:43), mechanic to do fault finding", TKRH017: "Standby in the pit, to be trammed to Rompad", TKRH019: "VDS dislodged, ERT TBC", TKRH020: "Pit", TKRH021: "Genesis grizzly", TKRH022: "Genesis stockpile" };
    for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 18; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of evsOf(mc).filter(e => !e.deleted)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n || N[mc]) await put({ ...rec, deleted: false, cells, ...(N[mc] ? { notes: { ...(rec.notes || {}), Day: N[mc] } } : {}) }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "14/12 day shift so far set from the chats", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* the old shift-change close (still running on PCs with an old version open) ended these at 09/12 06:00. The chats keep TKR020, TKR021 and TKR023 down
   (every bus update since), TKR024 is not mentioned again so it stays down, TKR09 is operational from the 10/12 07:02 update. Put right whenever it shows up again. */
async function fixClose14() { if (!sync.fullAt || seeding) return;
  const OPEN = ["TKR020", "TKR021", "TKR023", "TKR024"], bad = evs().filter(e => !e.deleted && e.endBy === "Shift change" && e.end === "2026-12-09T06:00" && [...OPEN, "TKR09"].includes(e.machine));
  if (!bad.length) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now(), touched = new Set();
    for (const e of bad) { touched.add(e.machine);
      if (e.machine === "TKR09") await put({ ...e, end: "2026-12-10T07:02", endBy: AD, action: "Operational in the bus update 10/12 07:02" }, null, AD);
      else await put({ ...e, end: "", endBy: "" }, null, AD); }
    bump();
    for (const mc of touched) for (let t = toMs("2026-12-09T00:00"); t < now; t += 864e5) { const d = isoOf(t).slice(0, 10), id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 30; h++) { const a = hStart(d, h); if (a > now) continue; let ty = "OP"; for (const e of downEvs(mc)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { ty = e.type; break; } if (cells[h] !== ty) { cells[h] = ty; n++; } }
      if (n) await put({ ...rec, deleted: false, cells }, null, AD); }
    await put({ id: "seed_fixclose_" + Date.now(), kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Buses put back as the support fleet chat has them: ${[...touched].join(", ")} (closed at 09/12 06:00 by an old version)`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
async function chats14() { const W = e => console.warn(e);
  if (!recs.some(r => r.id === "seed_add_tkrh022_2026-12-10")) return;
  await bus14().catch(W);
  if (!recs.some(r => r.id === "seed_bus_chat_2026-12-14")) return;
  for (const S of [SH_09D, SH_09N, SH_10D, SH_10N, SH_11D, SH_11N, SH_12D, SH_12N, SH_13D, SH_13N]) await seedShiftFrom(S).catch(W);
  await now14().catch(W); await fixClose14().catch(W); await chats15().catch(W); await chats17().catch(W); await metersFR17().catch(W); await metersFR17b().catch(W); await fill0108().catch(W); await rb0105().catch(W); await chats21().catch(W); }
/* 01/12 06:00 to 05/12 06:00, rockbreakers, from the BREAKDOWN REPORTS and Rompad Supervisor chats (every status report, booking and booking back).
   Every hour box and stop in that window is set from the chat. A machine reported operational with 0 hours on standby is standby (not in use), not a breakdown.
   Breakdowns still going at 05/12 06:00 (TKRH017 joystick from 04/12 10:17, TKRH019 hammer from 04/12 10:24) stay as they are. */
const RB0105 = { A: "2026-12-01T06:00", B: "2026-12-05T06:00", ev: {
  TKRH011: [["BD", "2026-12-01T06:00", "2026-12-05T00:19", "Track dislodged – booked back to production 00:19 on 05/12"]],
  TKRH015: [["PM", "2026-12-02T08:25", "2026-12-02T09:31", "Daily inspection, booked back 09:31 and trammed to the Voyager stockpile"],
    ["BD", "2026-12-03T07:33", "2026-12-04T00:30", "Leaking hydraulic oil on the pipe connected to the hammer – new pipe made at Western Hose, e-stop cable positioned and lined; booked back 00:30"],
    ["BD", "2026-12-04T07:52", "2026-12-04T09:40", "Broken arm rest, unstable brake pedal and e-stop – fixed, booked back 09:40"]],
  TKRH017: [["BD", "2026-12-01T06:00", "2026-12-01T07:50", "O-ring burst/worn out (from 01:53) – mechanic busy on the machine"],
    ["PM", "2026-12-01T07:50", "2026-12-01T12:05", "Daily service, then weekly service – booked back 12:05"],
    ["BD", "2026-12-01T15:56", "2026-12-01T19:40", "Moil lock pin protector dislodged – boilermaker welded it, booked back 19:40"],
    ["NU", "2026-12-01T19:40", "2026-12-02T06:00", "Standby"], ["NU", "2026-12-02T18:00", "2026-12-03T06:00", "Standby (fleet report: operational, 0 hours)"],
    ["PM", "2026-12-03T19:50", "2026-12-04T02:19", "Daily inspections"], ["NU", "2026-12-04T02:19", "2026-12-04T08:14", "Standby"],
    ["PM", "2026-12-04T08:14", "2026-12-04T10:17", "Daily service"]],
  TKRH019: [["BD", "2026-12-02T11:12", "2026-12-02T15:29", "Hammer has no breaking power – mechanics attended, operational 15:29"],
    ["BD", "2026-12-03T23:04", "2026-12-04T10:24", "Leaking hydraulic oil inside the hammer"]],
  TKRH020: [["NU", "2026-12-01T06:00", "2026-12-01T18:00", "Standby"], ["NU", "2026-12-02T06:00", "2026-12-02T18:00", "Standby"],
    ["PM", "2026-12-03T07:39", "2026-12-03T15:57", "1000-hour service"], ["PM", "2026-12-04T19:35", "2026-12-04T20:45", "Daily inspection – booked back 20:45"],
    ["BD", "2026-12-05T03:22", "2026-12-05T03:57", "Leaking hydraulic oil on the pipe connected to the hammer – booked back 03:57"]],
  TKRH021: [["PM", "2026-12-01T19:42", "2026-12-01T23:11", "Moil changed at the workshop, boilermaker welding"],
    ["PM", "2026-12-02T08:25", "2026-12-02T14:38", "Hammer greasing, hammer bolts tightened"],
    ["PM", "2026-12-03T08:42", "2026-12-03T09:34", "Edge tech busy with the COC"]] } };
async function rb0105() { const KEY = "seed_rb_chat_0105_2026-12-17"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_fill_0108_2026-12-17") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", A = toMs(RB0105.A), B = toMs(RB0105.B), lines = [];
    for (const [mc, L] of Object.entries(RB0105.ev)) {
      for (const e of evsOf(mc).filter(e => ["BD", "PM", "SB", "NU"].includes(e.type) && !e.deleted)) { const s0 = toMs(e.start), e0 = e.end ? toMs(e.end) : Infinity;
        if (e0 <= A || s0 >= B) continue;
        if (s0 < A) { await put({ ...e, end: isoOf(A), endBy: AD }, null, AD); continue; }
        if (e0 > B) continue;   // still going after 05/12 06:00: kept as it is
        await put({ ...e, deleted: true }, null, AD); }
      for (const [qi, [t, st, en, why]] of L.entries()) await put({ id: `ev_rb0105_${mc}_${qi}`, kind: "ev", ym: st.slice(0, 7), machine: mc, group: groupOf(mc), type: t, start: st, end: en, endBy: AD, reason: why }, null, AD);
      lkMemo.clear(); const E = evsOf(mc).filter(e => ["BD", "PM", "NU", "SB"].includes(e.type) && !e.deleted);
      for (let d = "2026-12-01"; d <= "2026-12-04"; d = addDays(d, 1)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) };
        for (const h of [...HRS("Day"), ...HRS("Night")]) { const a = hStart(d, h), b = a + 36e5; if (a < A || a >= B) continue; let t = "OP", best = 0;
          for (const e of E) { const o = Math.min(b, evEnd(e)) - Math.max(a, toMs(e.start)); if (o >= 30 * 6e4 && o > best) { best = o; t = e.type; } }
          cells[h] = t; }
        await put({ ...rec, deleted: false, cells }, null, AD); }
      lines.push(`${mc} ${L.length} stops`); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `01/12 06:00–05/12 06:00 rockbreakers set from the BREAKDOWN REPORTS and Rompad Supervisor chats by Admin (${lines.join(", ")}); standby with 0 hours is not in use, not breakdown`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); availSent.at = 0; lkMemo.clear(); bump(); render(); } finally { seeding = false; } }
/* 01/12 to 08/12: every hour box still empty gets the status the machine was on – breakdown or maintenance where a logged stop covers the hour
   (from the BREAKDOWN REPORTS, Rompad Supervisor and Support Fleet chats), otherwise working, as the fleet reports and checklists show
   (rockbreakers marked operational with hours on the meters). TKRH022 only arrived on site later, so it is not on site until its first hours. */
async function fill0108() { const KEY = "seed_fill_0108_2026-12-17"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", done = [];
    const firstMs = mc => { let f = Infinity; for (const r of recs) if (r.kind === "hr" && !r.deleted && r.machine === mc && r.date >= "2026-12-01") for (const [h, v] of Object.entries(r.cells || {})) if (v && v !== "-") f = Math.min(f, hStart(r.date, +h)); return f; };
    const f22 = firstMs("TKRH022"), D1 = toMs("2026-12-01T06:00");
    if (f22 > D1 && f22 < Infinity && !offAt("TKRH022", D1)) { const r = structuredClone(siteRec()); r.off = r.off || {}; (r.off.TKRH022 = r.off.TKRH022 || []).push({ from: D1, to: f22 });
      await put(r, null, AD); lkMemo.clear(); done.push(`TKRH022 not on site until ${fmt(ymd(new Date(f22)))} ${tOf(f22)}`); }
    for (let d = "2026-12-01"; d <= "2026-12-08"; d = addDays(d, 1)) for (const mc of fleet(d).flatMap(([, L]) => L)) {
      const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (const h of [...HRS("Day"), ...HRS("Night")]) { const v = cells[h]; if (v && v !== "-") continue; const a = hStart(d, h), b = a + 36e5; if (offAt(mc, a)) continue; let t = "OP";
        for (const e of downEvs(mc)) { if (Math.min(b, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } }
        cells[h] = t; n++; }
      if (n) { await put({ ...rec, deleted: false, cells }, null, AD); done.push(`${mc} ${fmt(d)} ${n}`); } }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `01/12–08/12 by Admin: empty hour boxes filled with the status each machine was on (${done.length} machine-days)`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); availSent.at = 0; bump(); render(); } finally { seeding = false; } }
/* 15/12 and 16/12 fleet reports: TKRH022 15/12 night closed 131 (the openings report's 136 was wrong, day shift opened 132), TKRH020 16/12 night 11201–11201 (broken down), TKRH020 15/12 day closed 11185 */
async function metersFR17b() { const KEY = "seed_meters_fleetreports_2026-12-17b"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_night_2026-12-16") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin";
    for (const [d, sh, mc, o, c] of [["2026-12-15", "Night", "TKRH022", 122, 131], ["2026-12-16", "Night", "TKRH020", 11201, 11201], ["2026-12-15", "Day", "TKRH020", 11178, 11185]]) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
      await put({ ...rec, deleted: false, meter: { ...(rec.meter || {}), [sh]: { ...(rec.meter?.[sh] || {}), open: o, close: c } } }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Hour meters 15/12 and 16/12 checked against the fleet reports and pre-use checklists: TKRH022 15/12 night 122–131, TKRH020 16/12 night 11201–11201, TKRH020 15/12 day 11178–11185", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* hour meters from the signed rockbreaker fleet reports (start hr / stop hr) for the shifts the chats have no openings and closings for, checked against the pre-use checklist SMR readings */
const MFR = `01D 015 12 20|01D 017 13364 13367|01D 019 4562 4563|01D 021 1176 1184|01N 015 21 29|01N 019 4564 4571|01N 020 10992 11001|01N 021 1185 1193
|02D 011 8380 8380|02D 015 29 34|02D 017 13367 13372|02D 019 4571 4572|02D 020 11001 11001|02D 021 1193 1201|02N 011 8380 8380|02N 015 34 41|02N 017 13372 13372|02N 019 4571 4576|02N 020 11001 11008|02N 021 1202 1208
|03D 011 8380 8380|03D 015 41 42|03D 017 13372 13377|03D 019 4576 4580|03D 020 11009 11011|03D 021 1208 1218|03N 015 42 46|03N 019 4580 4582|03N 020 11012 11022|03N 021 1219 1228
|04D 011 8380 8380|04D 015 47 53|04D 017 13372 13372|04D 019 4576 4576|04D 020 11029 11030|04D 021 1229 1238|04N 011 8383 8388|04N 015 54 63|04N 017 13372 13372|04N 019 4583 4584|04N 020 11031 11040|04N 021 1240 1249
|09D 011 8460 8468|09D 015 136 144|09D 017 13389 13390|09D 020 11092 11099|09D 022 16 17|09N 011 8468 8477|09N 015 145 155|09N 017 13390 13397|09N 020 11099 11108|09N 022 17 27
|10D 011 8478 8484|10D 015 156 164|10D 017 13398 13398|10D 020 11108 11114|10D 021 1313 1315|10D 022 27 35|10N 011 8484 8493|10N 015 164 174|10N 017 13398 13398|10N 020 11114 11123|10N 021 1315 1324|10N 022 35 44
|11D 011 8493 8500|11D 015 175 183|11D 017 13399 13405|11D 019 4576 4576|11D 020 11123 11126|11D 021 1324 1333|11D 022 45 52|11N 011 8501 8509|11N 015 187 196|11N 017 13405 13412|11N 020 11126 11136|11N 022 52 61
|12D 011 8511 8516|12D 017 13412 13419|12D 019 4585 4586|12D 020 11136 11142|12D 021 1333 1341|12D 022 61 67|12N 011 8516 8521|12N 015 192 195|12N 017 13419 13424|12N 020 11142 11151|12N 021 1341 1347|12N 022 68 74
|13D 022 74 86|13N 022 86 92|14D 022 92 101`.split("|").map(s => s.trim().split(" "));
async function metersFR17() { const KEY = "seed_meters_fleetreports_2026-12-17"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin"; let n = 0;
    for (const [k, m3, o, c] of MFR) { const d = `2026-12-${k.slice(0, 2)}`, sh = k[2] === "D" ? "Day" : "Night", mc = "TKRH" + m3, id = `hr_${d}_${mc}`;
      const rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, mt = { ...(rec.meter || {}) }, cur = mt[sh] || {};
      if (+cur.open === +o && +cur.close === +c && cur.open !== "" && cur.close !== "") continue;
      mt[sh] = { ...cur, open: +o, close: +c }; await put({ ...rec, deleted: false, meter: mt }, null, AD); n++; }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Hour meters set by Admin from the signed fleet reports and checked against the pre-use checklists (${n} shifts, 01/12 to 14/12)`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* 14/12 day and night and 15/12 day so far, from the Rompad Supervisor, BREAKDOWN REPORTS, Crusher and TKR Support Fleet chats; a status stays as the last report left it */
const RB15 = ["TKRH011", "TKRH015", "TKRH017", "TKRH019", "TKRH020", "TKRH021", "TKRH022"];
const SH_14D = { key: "seed_day_2026-12-14", d: "2026-12-14", sh: "Day", m: {
  TKRH011: { o: 8540, c: 8549, st: [["SB", "2026-12-14T08:32", "2026-12-14T08:51", "Refuelling diesel – failed to tag for diesel 08:45"]], note: "Voyager grizzly, mix ore stockpile in the 10:24 report, Voyager grizzly from 12:17. Went to refuel 08:32, failed to tag for diesel 08:45, back at the Voyager grizzly in the 08:51 report (Voyager downtime: rockbreaker refill diesel 0.31 hrs)" },
  TKRH015: { o: 214, c: 219, st: [["BD", "", "2026-12-14T10:24", R14.s15]], note: "Hammer seized (from 04:43), mechanic busy on the machine in the 08:51 report. Off the breakdown list from the 10:24 report (breakdown 1/1, TKRH019). 12:17 operator on fatigue break. The openings report gives status Breakdown, the availability reports do not" },
  TKRH017: { o: 13432, c: 13434, st: [["NU", "2026-12-14T06:00", "2026-12-14T08:51", "Standby in the pit – to be trammed to Rompad"], ["PM", "2026-12-14T10:24", "2026-12-14T12:17", "Daily maintenance"], ["NU", "2026-12-14T12:17", "2026-12-14T18:00", "Reserve"]], note: "Standby in the pit, tramming back to Rompad in the 08:51 report. Booked for daily maintenance in the 10:24 report, reserve from 12:17. Openings report: Standby, 2 hrs" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", R14.v19]], note: "VDS dislodged, ERT TBC" },
  TKRH020: { o: 11162, c: 11170, st: [], note: "Pit, block 1717" },
  TKRH021: { o: 1350, c: 1359, st: [], note: "UG1 stockpile at Genesis, mix ore stockpile from the 10:24 report" },
  TKRH022: { st: [], note: "Genesis grizzly. No hour meter in the openings report. Voyager stopped 12:08–15:00 (stockpile high)" } } };
const SH_14N = { key: "seed_night_2026-12-14", d: "2026-12-14", sh: "Night", m: {
  TKRH011: { o: 8550, c: 8559, st: [], note: "Voyager grizzly, Voyager mix ore stockpile at end of shift" },
  TKRH015: { o: 219, c: 219, st: [["NU", "2026-12-14T18:00", "2026-12-15T06:00", "Reserve"]], note: "Reserve all shift (0 hrs)" },
  TKRH017: { o: 13436, c: 13444, st: [], note: "Voyager mix ore stockpile, Voyager grizzly at end of shift. Opening given as 13436 (day shift closed 13434)" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "", R14.v19]], note: "VDS dislodged, ERT TBC" },
  TKRH020: { o: 11170, c: 11176, st: [], note: "Pit. Opening typed as 111670 in the openings report (day shift closed 11170), 6 hrs" },
  TKRH021: { o: 1359, c: 1369, st: [], note: "Genesis grizzly. Openings report gives 8 hrs" },
  TKRH022: { o: 103, c: 112, st: [], note: "Voyager mix ore stockpile" } } };
/* the 14/12 so-far seed left TKRH017 standby and TKRH011 waiting for diesel open: the shift seeds above replace them */
async function pre15() { const KEY = "seed_pre_2026-12-15"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", A = toMs("2026-12-14T06:00");
    for (const mc of RB15) for (const e of evsOf(mc).filter(e => !e.deleted && (e.type === "NU" || e.type === "SB") && evEnd(e) > A)) {
      if (toMs(e.start) < A) await put({ ...e, end: "2026-12-14T06:00", endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Open standby events on the rockbreakers closed at 14/12 06:00 – 14/12 and 15/12 go by the chats", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
async function bus15() { const KEY = "seed_bus_chat_2026-12-15"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin";
    for (const e of downEvs("TKR06").filter(e => e.type === "BD" && toMs(e.start) < toMs("2026-12-15T06:40") && evEnd(e) > toMs("2026-12-15T06:40"))) await put({ ...e, end: "2026-12-15T06:40", endBy: AD, action: "Operational in the fleet update 15/12 06:40" }, null, AD);
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Support fleet 15/12 from the chat: TKR06 operational in the 06:40 fleet update; TKR020, TKR021, TKR023 still down, TKR024 stays down", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
/* 15/12 day shift so far: TKRH020 waiting for diesel 07:19, the 10:56 report has TKRH015 at the Voyager MG2 stockpile and TKRH017 and TKRH019 reserve (availability 7/5) */
async function now15() { const KEY = "seed_day_so_far_2026-12-15_v1"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_14N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", d = "2026-12-15", now = Date.now(), ev = (mc, n, type, start, end, reason) => put({ id: `ev_now15_${mc}_${n}`, kind: "ev", ym: "2026-12", machine: mc, group: groupOf(mc), type, start, end, endBy: end ? AD : "", reason }, null, AD);
    for (const mc of RB15) for (const e of evsOf(mc).filter(e => !e.deleted && !String(e.id).startsWith("ev_now15_") && toMs(e.start) >= toMs("2026-12-15T06:00") && toMs(e.start) <= toMs("2026-12-15T10:56"))) await put({ ...e, deleted: true }, null, AD);
    for (const e of downEvs("TKRH019").filter(e => e.type === "BD" && !e.end)) await put({ ...e, end: "2026-12-15T10:56", endBy: AD, action: "Listed as reserve, not breakdown, in the 15/12 10:56 report (availability 7/5)" }, null, AD);
    await ev("TKRH015", 1, "NU", "2026-12-15T06:00", "2026-12-15T10:56", "Reserve");
    await ev("TKRH020", 1, "SB", "2026-12-15T07:19", "2026-12-15T10:56", "Waiting for diesel");
    await ev("TKRH017", 1, "NU", "2026-12-15T10:56", "", "Reserve");
    await ev("TKRH019", 1, "NU", "2026-12-15T10:56", "", "Reserve");
    bump();
    const N = { TKRH011: "At the Deliza stockpile (10:56 report)", TKRH015: "Reserve, at the Voyager MG2 stockpile in the 10:56 report", TKRH017: "Voyager grizzly at end of night shift. Reserve in the 10:56 report (Voyager grizzly on short maintenance)",
      TKRH019: "VDS dislodged, ERT TBC. Listed as reserve, not breakdown, in the 10:56 report (availability 7/5)", TKRH020: "Pit. Waiting for diesel 07:19, in the pit with 20% diesel in the 10:56 report", TKRH021: "Genesis grizzly", TKRH022: "Voyager MG2 stockpile" };
    for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 18; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of evsOf(mc).filter(e => !e.deleted)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n || N[mc]) await put({ ...rec, deleted: false, cells, ...(N[mc] ? { notes: { ...(rec.notes || {}), Day: N[mc] } } : {}) }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "15/12 day shift so far set from the chats (reports up to 10:56)", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
async function chats15() { const W = e => console.warn(e);
  if (!recs.some(r => r.id === "seed_day_so_far_2026-12-14_v3")) return;
  await pre15().catch(W); if (!recs.some(r => r.id === "seed_pre_2026-12-15")) return;
  await bus15().catch(W); if (!recs.some(r => r.id === "seed_bus_chat_2026-12-15")) return;
  for (const S of [SH_14D, SH_14N]) await seedShiftFrom(S).catch(W);
  await now15().catch(W); }
/* 15/12 day to 17/12 day so far, from the BREAKDOWN REPORTS, Rompad Supervisor, Crusher and TKR Support Fleet chats (support fleet unchanged: TKR020, TKR021, TKR023 and TKR024 still down) */
const R17 = { v19: "No VDS control (VDS dislodged) – ERT TBC", l22: "Hydraulic oil leaking on the hammer – booked back to production 21:30", c20: "Bucket cylinder broken – machine barricaded, mechanic's report requested", m15: "1 moil lock broken – mechanics busy with it" };
const SH_15D = { key: "seed_day_2026-12-15", d: "2026-12-15", sh: "Day", m: {
  TKRH011: { o: 8559, c: 8565, st: [], note: "At the Deliza stockpile" },
  TKRH015: { o: 219, c: 226, st: [["NU", "2026-12-15T06:00", "2026-12-15T10:56", "Reserve"]], note: "Reserve from night shift, at the Voyager MG2 stockpile in the 10:56 report, Voyager stockpile 14:11, Voyager grizzly at end of shift" },
  TKRH017: { o: 13444, c: 13444, st: [["NU", "2026-12-15T10:56", "2026-12-15T18:00", "Reserve"]], note: "Voyager grizzly at end of night shift, reserve from the 10:56 report. 0 hrs on the meter (Voyager on planned maintenance most of the shift)" },
  TKRH019: { o: 4576, c: 4576, st: [["BD", "", "2026-12-15T10:56", R17.v19], ["NU", "2026-12-15T10:56", "2026-12-15T18:00", "Reserve"]], note: "VDS dislodged, listed as reserve (not breakdown) from the 10:56 report, availability 7/5" },
  TKRH020: { o: 11178, c: 11186, st: [["SB", "2026-12-15T07:19", "2026-12-15T09:19", "Waiting for diesel"]], note: "Pit. Waiting for diesel from 07:19, 2 hrs (pit supervisor's end of shift report), operational 15:55. Meter 11178–11186 from the pit supervisor; the openings report gives 11178–11185" },
  TKRH021: { o: 1370, c: 1380, st: [], note: "Genesis grizzly. Operator on fatigue break in the 14:11 report. Openings report gives 7 hrs" },
  TKRH022: { o: 112, c: 120, st: [], note: "Voyager MG2 stockpile, Genesis grizzly at end of shift" } } };
const SH_15N = { key: "seed_night_2026-12-15", d: "2026-12-15", sh: "Night", m: {
  TKRH011: { o: 8565, c: 8565, st: [], note: "Deliza stockpile, Checkers stockpile at end of shift (no lighting plant on the Checkers stockpile, 21:28). 0 hrs on the meter" },
  TKRH015: { o: 227, c: 236, st: [], note: "Voyager grizzly. Refuelling 20:57, tramming back 21:11. Operator on fatigue break in the 00:19 report. Mix ore stockpile at end of shift. Day shift closed 226" },
  TKRH017: { o: 13444, c: 13450, st: [["NU", "2026-12-15T18:00", "2026-12-16T00:19", "Reserve"]], note: "Reserve, Voyager grizzly from the 00:19 report" },
  TKRH019: { o: 4576, c: 4576, st: [["NU", "2026-12-15T18:00", "2026-12-16T06:00", "Reserve"]], note: "Reserve (standby)" },
  TKRH020: { o: 11186, c: 11194, st: [], note: "Pit" },
  TKRH021: { o: 1380, c: 1389, st: [], note: "Mix ore stockpile, went to assist at Genesis 20:29, UG1 stockpile at end of shift. Operator on fatigue break in the 00:19 report" },
  TKRH022: { o: 122, c: 136, st: [["BD", "2026-12-15T20:29", "2026-12-15T21:30", R17.l22]], note: "Genesis grizzly. Hydraulic oil leaking on the hammer 20:29, booked back 21:30. Day shift closed 120; openings report gives 9 hrs" } } };
const SH_16D = { key: "seed_day_2026-12-16", d: "2026-12-16", sh: "Day", m: {
  TKRH011: { o: 8566, c: 8572, st: [], note: "Deliza stockpile" },
  TKRH015: { o: 236, c: 244, st: [], note: "Voyager grizzly. 06:49 key report: operator left with the key (key 41), operator arrived 06:53. Refuelling 15:09, swapping rockbreakers at Genesis 15:43" },
  TKRH017: { o: 13450, c: 13450, st: [["NU", "2026-12-16T06:00", "2026-12-16T18:00", "Reserve"]], note: "Reserve" },
  TKRH019: { o: 4576, c: 4576, st: [["NU", "2026-12-16T06:00", "2026-12-16T18:00", "Reserve"]], note: "Reserve (standby)" },
  TKRH020: { o: 11194, c: 11201, st: [["PM", "2026-12-16T14:24", "2026-12-16T14:54", "Daily service"], ["BD", "2026-12-16T17:16", "", R17.c20]], note: "Pit, block 1717, tramming to block 1417 from 12:14. Daily service 14:24, booked back 14:54 (10 min safety pause). Bucket cylinder broken 17:16. Pit supervisor gives 11193–11201" },
  TKRH021: { o: 1389, c: 1398, st: [["PM", "2026-12-16T07:24", "2026-12-16T11:13", "Daily inspection at the workshop"]], note: "Daily inspection at the workshop in the 07:24 report, Genesis grizzly from 11:13, Genesis stockpile at end of shift" },
  TKRH022: { o: 132, c: 140, st: [], note: "Genesis grizzly, Genesis stockpile 11:13, Genesis grizzly at end of shift. Opening given as 132 (night shift closed 136)" } } };
const SH_16N = { key: "seed_night_2026-12-16", d: "2026-12-16", sh: "Night", m: {
  TKRH011: { o: 8572, c: 8579, st: [], note: "Deliza stockpile, tramming to the pit in the 22:00 report, Pit from 02:34" },
  TKRH015: { o: 245, c: 253, st: [["PM", "2026-12-16T19:31", "2026-12-16T22:00", "Daily inspection"]], note: "Booked for daily inspection in the 19:31 report, Voyager grizzly from 22:00. End of shift: 1 moil lock broken, morning shift to give update" },
  TKRH017: { o: 13450, c: 13451, st: [["NU", "2026-12-16T18:00", "2026-12-17T06:00", "Reserve"]], note: "Reserve. 1 hr on the meter" },
  TKRH019: { o: 4576, c: 4576, st: [["NU", "2026-12-16T18:00", "2026-12-17T06:00", "Reserve"]], note: "Reserve (standby)" },
  TKRH020: { st: [["BD", "", "", R17.c20]], note: "Bucket cylinder broken, to be trammed to the workshop. The openings report repeats the day shift meter (11194–11201)" },
  TKRH021: { o: 1398, c: 1407, st: [], note: "Genesis grizzly. Operator on fatigue break in the 02:34 report" },
  TKRH022: { o: 142, c: 151, st: [], note: "Voyager grizzly, UG1 stockpile 22:00, Genesis grizzly 02:34, Voyager grizzly at end of shift. Closing typed as 1451 in the openings report (9 hrs given); day shift closed 140" } } };
async function pre17() { const KEY = "seed_pre_2026-12-17"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", A = toMs("2026-12-15T06:00");
    for (const mc of RB15) for (const e of evsOf(mc).filter(e => !e.deleted && (e.type === "NU" || e.type === "SB") && evEnd(e) > A)) {
      if (toMs(e.start) < A) await put({ ...e, end: "2026-12-15T06:00", endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Standby and reserve on the rockbreakers from 15/12 06:00 set again from the chats", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
/* 17/12 day shift so far (07:34 report): TKRH015 moil lock broken, TKRH020 bucket cylinder still broken, TKRH017 at the Genesis stockpile, TKRH019 reserve */
async function now17() { const KEY = "seed_day_so_far_2026-12-17_v1"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_16N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", d = "2026-12-17", now = Date.now(), ev = (mc, n, type, start, end, reason) => put({ id: `ev_now17_${mc}_${n}`, kind: "ev", ym: "2026-12", machine: mc, group: groupOf(mc), type, start, end, endBy: end ? AD : "", reason }, null, AD);
    for (const mc of RB15) for (const e of evsOf(mc).filter(e => !e.deleted && !String(e.id).startsWith("ev_now17_") && toMs(e.start) >= toMs("2026-12-17T06:00") && toMs(e.start) <= toMs("2026-12-17T07:34"))) await put({ ...e, deleted: true }, null, AD);
    await ev("TKRH015", 1, "BD", "2026-12-17T06:00", "", R17.m15);
    await ev("TKRH017", 1, "NU", "2026-12-17T06:00", "2026-12-17T07:34", "Reserve");
    await ev("TKRH019", 1, "NU", "2026-12-17T06:00", "", "Reserve");
    bump();
    const N = { TKRH011: "Pit", TKRH015: "1 moil lock broken (end of night shift report), mechanics busy with it in the 07:34 report", TKRH017: "Reserve, at the Genesis stockpile in the 07:34 report", TKRH019: "Reserve (standby)",
      TKRH020: "Bucket cylinder broken (from 16/12 17:16). Blasting today, TKRH020 must be moved (07:14)", TKRH021: "Genesis grizzly", TKRH022: "Voyager grizzly" };
    for (const mc of fleet(d).flatMap(([, L]) => L)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
      for (let h = 6; h < 18; h++) { const a = hStart(d, h); if (a > now) continue; let t = "OP"; for (const e of evsOf(mc).filter(e => !e.deleted)) if (Math.min(a + 36e5, evEnd(e)) - Math.max(a, toMs(e.start)) >= 30 * 6e4) { t = e.type; break; } if (cells[h] !== t) { cells[h] = t; n++; } }
      if (n || N[mc]) await put({ ...rec, deleted: false, cells, ...(N[mc] ? { notes: { ...(rec.notes || {}), Day: N[mc] } } : {}) }, null, AD); }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "17/12 day shift so far set from the chats (reports up to 07:34)", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
async function chats17() { const W = e => console.warn(e);
  if (!recs.some(r => r.id === "seed_day_so_far_2026-12-15_v1")) return;
  await pre17().catch(W); if (!recs.some(r => r.id === "seed_pre_2026-12-17")) return;
  for (const S of [SH_15D, SH_15N, SH_16D, SH_16N]) await seedShiftFrom(S).catch(W);
  await now17().catch(W); }
/* 17/12 06:00 to 21/12 06:00 from the BREAKDOWN REPORTS, Rompad Supervisor and TKR Support Fleet chats (sent 21/12). After 17/12 day shift the supervisors posted no openings and closings,
   so only TKRH011 (pit end of shift reports) has hour meters. Reserve = not in use; waiting for diesel = refuelling. */
const R21 = { c20: "Bucket cylinder broken on the piston rod – cylinder sent for repair, replacement fitted 18/12, booked back on the 15:32 report", m15: "1 moil lock broken – mechanics busy with it, back on production 08:50",
  p15: "Hammer pin dislodged, then booked down 11:48 with the aircon not working – Grunwalds technician fixed the aircon, booked back to production 19/12 12:36",
  h19: "Hydraulic cylinder pipe burst at the Voyager grizzly – boom stuck high, ladder borrowed from mining, no hydraulic oil on site; new pipe made at Western Hose, booked back 20/12 11:07 (3×20L hydraulic oil used, still low)" };
const SH_17D = { key: "seed_day_2026-12-17", d: "2026-12-17", sh: "Day", m: {
  TKRH011: { o: 8579, c: 8584, st: [], note: "Pit, block 1417. Safety pause 15:00, engine overheating 15:26, lightning alert 16:03–17:31. Operator assisted tramming TKRH020" },
  TKRH015: { o: 253, c: 258, st: [["BD", "", "2026-12-17T08:50", R21.m15]], note: "1 moil lock broken (end of night shift report), back on production 08:50. Voyager stockpile 12:26, Voyager grizzly 15:06, Voyager stockpile at end of shift" },
  TKRH017: { st: [["NU", "2026-12-17T06:00", "2026-12-17T18:00", "Reserve"]], note: "Reserve. The openings report repeats an old meter (13444–13444, 0 hrs); night shift closed 13451" },
  TKRH019: { st: [["NU", "2026-12-17T06:00", "2026-12-17T10:03", "Reserve"], ["PM", "2026-12-17T11:23", "2026-12-17T12:01", "Daily inspection at the workshop"]], note: "Reserve, Voyager grizzly from the 10:03 report. Daily inspection 11:23, booked back 12:01. Meter typed as 14586–14594 in the openings report" },
  TKRH020: { st: [["BD", "", "", R21.c20]], note: "Bucket cylinder broken. Trammed from the pit to Rompad 10:02–11:11 (blasting). Faulty cylinder removed and sent for repairs (Godfrey 18:35)" },
  TKRH021: { o: 1407, c: 1417, st: [], note: "Genesis grizzly" },
  TKRH022: { o: 152, c: 156, st: [["BD", "2026-12-17T08:41", "2026-12-17T10:03", "Hammer pipe loose – trammed to the workshop, booked back"], ["NU", "2026-12-17T10:03", "2026-12-17T18:00", "Reserve"]], note: "Voyager grizzly at start of shift. Hammer pipe loose 08:41, booked back 10:03 and put on reserve (replaced by TKRH015)" } } };
const SH_17N = { key: "seed_night_2026-12-17", d: "2026-12-17", sh: "Night", m: {
  TKRH011: { st: [], note: "Pit" },
  TKRH015: { st: [], note: "Voyager grizzly. Production stopped for lightning 21:23–23:05" },
  TKRH017: { st: [["NU", "2026-12-17T18:00", "2026-12-18T06:00", "Reserve"]], note: "Reserve" },
  TKRH019: { st: [], note: "Voyager stockpile" },
  TKRH020: { st: [["BD", "", "", R21.c20]], note: "Cylinder broken on the piston rod, sent out for repair. Replacement cylinder to be delivered 18/12, ERT 13:00" },
  TKRH021: { st: [], note: "Genesis grizzly, operator on fatigue break 00:04, Genesis stockpile at end of shift" },
  TKRH022: { st: [["PM", "2026-12-17T19:53", "2026-12-18T00:04", "Daily inspection at the workshop"]], note: "Workshop for daily inspection in the 19:53 report, topped up with 2 hydraulic oils 23:58, Genesis grizzly from 00:04" } } };
const SH_18D = { key: "seed_day_2026-12-18", d: "2026-12-18", sh: "Day", m: {
  TKRH011: { o: 8584, c: 8591, st: [], note: "Pit, block 1516. Tramming out and in for blast 11:51–14:54" },
  TKRH015: { st: [["BD", "2026-12-18T08:06", "", R21.p15]], note: "Hammer pin dislodged in the 08:06 report. Booked back 11:48 and booked down with the aircon not working; Grunwalds technician on his way" },
  TKRH017: { st: [["NU", "2026-12-18T06:00", "2026-12-18T11:48", "Reserve"], ["PM", "2026-12-18T11:48", "2026-12-18T12:12", "Daily inspection at the workshop"], ["BD", "2026-12-18T14:56", "2026-12-18T16:44", "Steel pipe leaking from a crack – pipe welded, nothing taken from stores"], ["NU", "2026-12-18T16:44", "2026-12-18T18:00", "Reserve"]], note: "Reserve. Daily inspection 11:48, booked back 12:12. Steel pipe leaking 14:56, welded, booked back 16:44. Reserve at end of shift" },
  TKRH019: { st: [], note: "Voyager grizzly" },
  TKRH020: { st: [["BD", "", "2026-12-18T15:32", R21.c20], ["NU", "2026-12-18T15:32", "2026-12-18T18:00", "Reserve"]], note: "Mechanic replacing the cylinder 14:50, booked back on production in the 15:32 report. Reserve at end of shift" },
  TKRH021: { st: [], note: "Genesis grizzly" },
  TKRH022: { st: [["PM", "2026-12-18T08:06", "2026-12-18T09:38", "Daily inspection"]], note: "Daily inspection in the 08:06 report (M24 bolts, nuts and washers x2 issued), Genesis stockpile from 09:38" } } };
const SH_18N = { key: "seed_night_2026-12-18", d: "2026-12-18", sh: "Night", m: {
  TKRH011: { st: [], note: "Pit" },
  TKRH015: { st: [["BD", "", "", R21.p15]], note: "Aircon not working, Grunwalds technician notified" },
  TKRH017: { st: [["NU", "2026-12-18T18:00", "2026-12-19T06:00", "Reserve"]], note: "Reserve" },
  TKRH019: { st: [], note: "Voyager grizzly, Voyager stockpile 02:05, Voyager grizzly at end of shift" },
  TKRH020: { st: [["PM", "2026-12-18T19:47", "2026-12-18T23:25", "Greasing and inspection at the workshop – topped up with 60L hydraulic oil"]], note: "Workshop for greasing and inspection (60L hydraulic oil), Voyager stockpile from 23:25, Voyager grizzly 02:05. 04:34: steel pipe moved out of position, needs a clamp" },
  TKRH021: { st: [], note: "Genesis stockpile, Genesis grizzly 02:05, Genesis stockpile at end of shift" },
  TKRH022: { st: [], note: "Genesis grizzly, operator on fatigue break 02:05" } } };
const SH_19D = { key: "seed_day_2026-12-19", d: "2026-12-19", sh: "Day", m: {
  TKRH011: { o: 8597, c: 8604, st: [], note: "Pit, block 1516. Booked back 09:40, overheating 14:34. Delay: waiting for declaration. Night shift closed 8591, day opened 8597" },
  TKRH015: { st: [["BD", "", "2026-12-19T12:36", R21.p15], ["NU", "2026-12-19T15:00", "2026-12-19T18:00", "Reserve"]], note: "Aircon not working, Grunwalds technician fixing it, booked back to production 12:36. Reserve in the 15:00 report" },
  TKRH017: { st: [["PM", "2026-12-19T08:30", "2026-12-19T08:53", "Daily service"]], note: "Daily service in the 08:30 report, booked back 08:53. Voyager stockpile, Voyager grizzly from 12:02" },
  TKRH019: { st: [["BD", "2026-12-19T07:43", "", R21.h19]], note: "Hydraulic cylinder pipe burst at the Voyager grizzly 07:43, machine stuck near the grizzly. Mechanic could not attend during the fatigue break (crusher running)" },
  TKRH020: { st: [["NU", "2026-12-19T06:00", "2026-12-19T18:00", "Reserve"]], note: "Reserve. 09:56: the hydraulic steel pipe on the boom has come off its bracket – boilermaker needed to weld and secure the bracket" },
  TKRH021: { st: [], note: "Genesis grizzly" },
  TKRH022: { st: [], note: "Trammed to the Voyager static grizzly 07:43, Voyager stockpile from 12:02. 4 M24 hammer bolts and nuts issued (4 hammer bolts were missing)" } } };
const SH_19N = { key: "seed_night_2026-12-19", d: "2026-12-19", sh: "Night", m: {
  TKRH011: { st: [], note: "Pit" },
  TKRH015: { st: [], note: "Voyager grizzly, operator on fatigue break 00:10, Voyager stockpile from 03:19" },
  TKRH017: { st: [], note: "Voyager stockpile, Voyager grizzly from 00:10" },
  TKRH019: { st: [["BD", "", "", R21.h19]], note: "Hydraulic cylinder pipe burst, machine stuck near the grizzly" },
  TKRH020: { st: [["NU", "2026-12-19T18:00", "2026-12-20T06:00", "Reserve"]], note: "Reserve" },
  TKRH021: { st: [["SB", "2026-12-19T19:44", "2026-12-19T21:55", "Waiting for diesel – failed to tag on VF1260, drilling bowser called"]], note: "Waiting for diesel (5%) at start of shift, booked back 21:55. Genesis stockpile" },
  TKRH022: { st: [], note: "Genesis grizzly" } } };
const SH_20D = { key: "seed_day_2026-12-20", d: "2026-12-20", sh: "Day", m: {
  TKRH011: { o: 8604, c: 8609, st: [], note: "Pit, block 1516. Refuelled and washed, back on production 09:31. Delays: waiting for diesel, lightning alert" },
  TKRH015: { st: [], note: "Voyager stockpile, refuelling at the Voyager 11:22, Voyager grizzly at end of shift" },
  TKRH017: { st: [["NU", "2026-12-20T06:00", "2026-12-20T18:00", "Reserve"]], note: "Reserve" },
  TKRH019: { st: [["BD", "", "2026-12-20T11:07", R21.h19], ["NU", "2026-12-20T11:07", "2026-12-20T18:00", "Reserve"]], note: "Mechanic removing the burst pipe from 06:53 (ladder from mining); new pipe from Western Hose; delayed by TLDV012's VDS 09:38–10:06. Booked back 11:07, reserve from the 12:22 report. Needs 3×20L hydraulic oil" },
  TKRH020: { st: [["NU", "2026-12-20T06:00", "2026-12-20T18:00", "Reserve"]], note: "Reserve" },
  TKRH021: { st: [], note: "Not named in the day shift reports (TKRH022 written twice – Genesis grizzly and Voyager stockpile); availability 7/5 with 3 on reserve" },
  TKRH022: { st: [], note: "Genesis grizzly. Hammer centre bolt missing (06:38)" } } };
const SH_20N = { key: "seed_night_2026-12-20", d: "2026-12-20", sh: "Night", m: {
  TKRH011: { st: [], note: "Pit" },
  TKRH015: { st: [], note: "Voyager grizzly, operator on fatigue break 00:04, Voyager stockpile from 03:05" },
  TKRH017: { st: [], note: "Voyager stockpile, Voyager grizzly 00:04, Voyager stockpile at end of shift" },
  TKRH019: { st: [["NU", "2026-12-20T18:00", "2026-12-21T06:00", "Reserve"]], note: "Reserve" },
  TKRH020: { st: [["NU", "2026-12-20T18:00", "2026-12-21T06:00", "Reserve"]], note: "Reserve" },
  TKRH021: { st: [], note: "Genesis grizzly" },
  TKRH022: { st: [["NU", "2026-12-20T18:00", "2026-12-21T06:00", "Reserve"]], note: "Reserve" } } };
async function pre21() { const KEY = "seed_pre_2026-12-21"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", A = toMs("2026-12-17T06:00");
    for (const mc of RB15) for (const e of evsOf(mc).filter(e => !e.deleted && (e.type === "NU" || e.type === "SB") && evEnd(e) > A)) {
      if (toMs(e.start) < A) await put({ ...e, end: "2026-12-17T06:00", endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
    for (const e of downEvs("TKRH020").filter(e => e.type === "BD" && e.start >= "2026-12-16T17:00" && e.start <= "2026-12-16T17:30")) await put({ ...e, start: "2026-12-16T17:00" }, null, AD);   // Eddie: cylinder broke at 17:00
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Reserve and refuelling on the rockbreakers from 17/12 06:00 set again from the chats; TKRH020 cylinder from 16/12 17:00", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
async function bus21() { const KEY = "seed_bus_chat_2026-12-21"; if (recs.some(r => r.id === KEY) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin";
    for (const e of downEvs("TKR026").filter(e => toMs(e.start) >= toMs("2026-12-17T06:00"))) await put({ ...e, deleted: true }, null, AD);
    for (const e of downEvs("TKR025").filter(e => toMs(e.start) >= toMs("2026-12-17T06:00"))) await put({ ...e, deleted: true }, null, AD);
    await put({ id: "ev_bus21_TKR026", kind: "ev", ym: "2026-12", machine: "TKR026", group: groupOf("TKR026"), type: "BD", start: "2026-12-17T14:12", end: "2026-12-17T16:05", endBy: AD, reason: "Rear left tyre puncture (28,131 km) – back to production 16:05" }, null, AD);
    await put({ id: "ev_bus21_TKR025", kind: "ev", ym: "2026-12", machine: "TKR025", group: groupOf("TKR025"), type: "BD", start: "2026-12-19T16:08", end: "", reason: "Tyre puncture – no spare tyres; tyres to be picked up 21/12 07:00, ERT 22/12" }, null, AD);
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Support fleet 17/12 to 21/12 from the chats: TKR026 tyre puncture 17/12 14:12–16:05, TKR025 tyre puncture from 19/12 16:08; TKR020, TKR021, TKR023 still down. TKR027 aircon regassed 18/12, back to Harrack Automotive 05/01/2027 for an aircon rebuild", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } finally { seeding = false; } }
async function chats21() { const W = e => console.warn(e);
  if (!recs.some(r => r.id === SH_16N.key)) return;
  await pre21().catch(W); if (!recs.some(r => r.id === "seed_pre_2026-12-21")) return;
  for (const S of [SH_17D, SH_17N, SH_18D, SH_18N, SH_19D, SH_19N, SH_20D, SH_20N]) await seedShiftFrom(S).catch(W);
  await bus21().catch(W); }
const PACK_06DEC = { pages: 16, key: "import_pack_2026-12-05_06", dir: "pack06", label: "job cards 05/12 day, 06/12 day and night", list: [
  [[1, 2], "TKRH020", "2026-12-05", "Day", "Job card", "07:24", "07:48", "Daily service – greased machine and hammer, checked bolts, engine oil, hydraulic oil and coolant", "PM", "", "match"],
  [[3, 4], "TKRH011", "2026-12-05", "Day", "Job card", "08:10", "08:34", "Daily service – greased machine, tightened loose bolts, loose cylinder pin fixed", "PM", "", "match"],
  [[5, 6], "TKRH021", "2026-12-05", "Day", "Job card", "09:14", "09:28", "Daily service – PM pre-checks, machine greased and ready to work", "PM", "", "match"],
  [[7, 8], "TKRH015", "2026-12-05", "Day", "Job card", "12:00", "12:18", "Daily service – greased machine and hammer, levels in good condition", "PM", "", "match"],
  [[9, 10], "TKRH021", "2026-12-06", "Day", "Job card", "08:30", "09:15", "Daily machine checklist and maintenance – greased machine, checked all bolts", "PM"],
  [[11, 12], "TKRH011", "2026-12-06", "Day", "Job card", "10:00", "10:25", "Daily maintenance and pre-checks – greased machine, checked leaks and bolts", "PM"],
  [[13, 14], "TKRH015", "2026-12-06", "Day", "Job card", "11:13", "11:34", "Daily service", "PM"],
  [[15, 16], "TKRH015", "2026-12-06", "Night", "Job card", "22:00", "23:00", "Daily service – one boom light not working, arm rest broken", "PM"]] };
const SINCE04 = [["TKRH017", "2026-12-04T10:17", RB_BD17], ["TKRH019", "2026-12-04T10:24", RB_BD19]];   // BREAKDOWN REPORTS 04/12 10:17 and 10:24, still down in every update since
async function since04() { const KEY = "seed_rb_down_since_2026-12-04"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_06N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now();
    for (const [mc, st, why] of SINCE04) { const A = toMs(st), E = downEvs(mc).filter(e => evEnd(e) > A).sort((x, y) => toMs(x.start) - toMs(y.start)), base = E.find(e => e.type === "BD" && toMs(e.start) >= A - 6 * 36e5);
      for (const e of E) if (e !== base) { if (toMs(e.start) < A) await put({ ...e, end: st, endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD); }
      await put({ ...(base || { id: `ev_since04_${mc}`, kind: "ev", ym: st.slice(0, 7), machine: mc, group: groupOf(mc), type: "BD" }), ym: st.slice(0, 7), start: st, end: "", endBy: "", reason: why }, null, AD);
      for (let d = "2026-12-04"; d <= today(); d = addDays(d, 1)) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
        for (let h = 6; h < 30; h++) { const a = hStart(d, h), b = a + 36e5; if (a > now) continue; if (Math.min(b, now) - Math.max(a, A) >= Math.min(30 * 6e4, Math.max(1, now - a)) && cells[h] !== "BD") { cells[h] = "BD"; n++; } }
        if (n) await put({ ...rec, deleted: false, cells }, null, AD); } }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "TKRH017 down since 04/12 10:17 and TKRH019 since 04/12 10:24 (leaking hydraulic oil), one breakdown each, from the BREAKDOWN REPORTS group", AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* buses down in the last support fleet update (05/12) and never booked back: the breakdown carries on through 06/12 and today (the 06/12 fill-in had put them as working) */
const BUS06 = [["TKR06", "Brake system warning light on"], ["TKR020", "Wheel drum worn out"], ["TKR021", "Aircon not working – going to Bosch on Monday 07/12 for an aircon rebuild"], ["TKR023", "Engine overhaul"], ["TKR024", "Drag link needs to be repaired; batteries"], ["TKR027", "Aircon not working – smoke from the aircon box; Isuzu to repair it under warranty on Monday 07/12"]];
async function busDown06() { const KEY = "seed_bus_down_2026-12-06"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === SH_06N.key) || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now(), A = toMs("2026-12-05T23:00"), lines = [];
    for (const [mc, why] of BUS06) { const E = downEvs(mc).sort((x, y) => toMs(x.start) - toMs(y.start)), base = E.find(e => e.type === "BD" && toMs(e.start) <= A && evEnd(e) >= A - 6e4);
      for (const e of E) if (e !== base && toMs(e.start) > (base ? toMs(base.start) : A) && evEnd(e) > toMs("2026-12-06T06:00")) await put({ ...e, deleted: true }, null, AD);
      const ev = { ...(base || { id: `ev_bus06_${mc}`, kind: "ev", ym: "2026-12", machine: mc, group: groupOf(mc), type: "BD", start: "2026-12-05T18:00", reason: why }), end: "", endBy: "" }; if (!ev.reason) ev.reason = why;
      await put(ev, null, AD); lines.push(`${mc} since ${fmt(ev.start.slice(0, 10)).slice(0, 5)} ${hhmm(ev.start)}`);
      for (const d of ["2026-12-06", today()]) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }, notes = { ...(rec.notes || {}) }; let n = 0;
        const mine = d === "2026-12-06";   // 06/12 was filled in by Admin; today only the boxes nobody has filled yet
        for (let h = 6; h < 30; h++) { if (hStart(d, h) > now) continue; if (!mine && cells[h] && cells[h] !== "-") continue; if (cells[h] !== "BD") { cells[h] = "BD"; n++; } }
        for (const sh of ["Day", "Night"]) if (hStart(d, sh === "Day" ? 6 : 18) <= now && (mine || !notes[sh])) notes[sh] = `Breakdown: ${why.toLowerCase()}`;
        await put({ ...rec, deleted: false, cells, notes }, null, AD); } }
    for (const mc of ["LDV011", "LDV012"]) { const id = `hr_2026-12-06_${mc}`, rec = recs.find(r => r.id === id);   // nothing in any chat about the bakkies on 06/12: the boxes the fill-in put as working are taken off
      if (rec) { const cells = { ...(rec.cells || {}) }; for (let h = 6; h < 30; h++) if (cells[h] === "OP") cells[h] = "-"; await put({ ...rec, cells }, null, AD); } }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Buses still on breakdown from the 05/12 support fleet update (never booked back), 06/12 and today put as breakdown: ${lines.join(", ")}`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
/* LDV011/LDV012: no update in the support fleet chat, so they stay as they were at the end of 05/12 (carried), on 06/12 and in today's empty boxes */
async function ldvCarry06() { const KEY = "seed_ldv_carry_2026-12-06"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_bus_down_2026-12-06") || !sync.fullAt || seeding) return; seeding = true;
  try { const keep = undo.slice(), AD = "Admin", now = Date.now(), lines = [];
    for (const mc of ["LDV011", "LDV012"]) { const c5 = recs.find(r => r.id === `hr_2026-12-05_${mc}` && !r.deleted)?.cells || {}; let last = "OP";
      for (let h = 29; h >= 6; h--) if (c5[h] && c5[h] !== "-") { last = c5[h]; break; }
      if (downEvs(mc).some(e => !e.end && e.type === "BD")) last = "BD"; lines.push(`${mc} ${last}`);
      for (const d of ["2026-12-06", today()]) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, cells = { ...(rec.cells || {}) }; let n = 0;
        for (let h = 6; h < 30; h++) { if (hStart(d, h) > now) continue; if (cells[h] && cells[h] !== "-") continue; cells[h] = last; n++; }
        if (n) await put({ ...rec, deleted: false, cells }, null, AD); } }
    await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `LDVs carried from the end of 05/12 (no support fleet update since): ${lines.join(", ")}`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); } finally { seeding = false; } }
const PACK_06N_B = { pages: 6, key: "import_pack_2026-12-06_night_b", dir: "pack06b", label: "job cards 06/12 night shift (TKRH020, TKRH011, TKRH021)", list: [
  [[1, 2], "TKRH020", "2026-12-06", "Night", "Job card", "19:00", "20:00", "Daily service – right and top cab lights not lighting properly", "PM", "", "match"],
  [[3, 4], "TKRH011", "2026-12-06", "Night", "Job card", "20:00", "21:00", "Daily service", "PM", "", "match"],
  [[5, 6], "TKRH021", "2026-12-06", "Night", "Job card", "", "", "Daily service", "PM"]] };
const PACK_05DEC_N = { pages: 11, key: "import_pack_2026-12-05_night", dir: "pack05n", label: "job cards 05/12 night shift", list: [
  [[1], "TKRH020", "2026-12-05", "Night", "Job card", "19:22", "20:00", "Burst hydraulic hose on the hammer – D16 hose replaced (job card 21532)", "BD"],
  [[2, 3], "TKRH020", "2026-12-05", "Night", "Job card", "19:00", "20:00", "Daily service", "PM"],
  [[4, 5], "TKRH015", "2026-12-05", "Night", "Job card", "20:00", "21:00", "Daily service – boom light (1) not working, arm rest broken", "PM"],
  [[6], "TKRH011", "2026-12-05", "Night", "Job card", "21:00", "22:00", "Burst hydraulic hose on the hammer – D16 hose replaced (job card 21534)", "BD"],
  [[7, 8], "TKRH011", "2026-12-05", "Night", "Job card", "21:00", "22:00", "Daily service", "PM"],
  [[9, 10], "TKRH021", "2026-12-05", "Night", "Job card", "22:00", "23:00", "Daily service", "PM"],
  [[11], "TKRH011", "2026-12-06", "Night", "Job card", "03:20", "04:12", "Broken dipper to linkage pin locking bolt – M22x150 bolt and nut replaced (job card 21536)", "BD", "2026-12-05"]] };
async function autoPack30() { return; /* document packs archived 11/12/2026 (archive/control-room-uploads-2026-12-11.zip) */ await autoPack(PACK_30NOV, "pack30"); await autoPack(PACK_30NOV_B, "pack30b"); await autoPack(PACK_30NOV_C, "pack30c"); if (recs.some(r => r.id === N05.key)) await autoPack(PACK_05DEC_N, "pack05n"); if (recs.some(r => r.id === SH_06N.key)) { await autoPack(PACK_06DEC, "pack06"); await autoPack(PACK_06N_B, "pack06b"); } }
async function autoPack(P, dir) { if (packBusy || recs.some(r => r.id === P.key) || !navigator.onLine) return; packBusy = true;
  try { const files = []; for (let i = 0; i < P.list.length; i++) { const r = await fetch(new URL(`../control/${dir}/${String(i + 1).padStart(2, "0")}.pdf`, location.href), { cache: "no-store" }); if (!r.ok) return; files.push(await r.blob()); }
    const keep = undo.slice(), AD = "Admin", before = R("ev").length; let n = 0;
    for (let i = 0; i < P.list.length; i++) { const [, m, d0, sh0, t, s, e, note, ty, dd, how] = P.list[i], d = dd || d0, sh = sh0 || shOf(toMs(`${d0}T${s || "12:00"}`)), ev = t !== "Job card" ? "" : how === "match" ? (() => { const a0 = toMs(`${d0}T${s}`), b0 = toMs(`${d0}T${e}`); return jcMatch(m, a0, b0)?.id || ""; })() : await jcLink(m, d0, s, e, ty || "PM", note, AD);
      if (R("doc").some(x => x.pack === P.key && x.packNo === i + 1)) continue;
      const name = `${m} ${t.toLowerCase()} ${fmt(d).slice(0, 5).replace("/", "-")}${s ? " " + s.replace(":", "h") : " " + sh.toLowerCase()}.pdf`;
      n += await storeDocs([new File([files[i]], name, { type: "application/pdf" })], { m, t, d, sh, ev, by: AD });
      const doc = R("doc").filter(x => x.name === name && x.machine === m && x.date === d).sort((a, b) => (b.editedAt || 0) - (a.editedAt || 0))[0]; if (doc) await put({ ...doc, pack: P.key, packNo: i + 1 }, null, AD); }
    await put({ id: P.key, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Scanned ${P.label ? P.label : P === PACK_30NOV ? "job cards and pre-use checklists 24–30 Nov" : P === PACK_30NOV_B ? "job cards 18 and 30 Nov" : "job cards 22 Nov"} put on the app by Admin: ${n} documents, each on its breakdown or service (${R("ev").length - before} stops logged from the job cards)`, AD);
    undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
  finally { packBusy = false; } }
async function importPack(file) { const P = PACK_30NOV;
  if (recs.some(r => r.id === P.key)) { toast("This pack was already imported."); return; }
  await new Promise((res, rej) => { if (window.PDFLib) return res(); const sc = document.createElement("script"); sc.src = "../lib/pdf-lib.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const { PDFDocument } = window.PDFLib, src = await PDFDocument.load(await file.arrayBuffer(), { ignoreEncryption: true });
  if (src.getPageCount() !== P.pages) { toast(`This isn't the job card pack of 30/11 (it has ${src.getPageCount()} pages, the pack has ${P.pages}).`); return; }
  let n = 0, made = 0; const before = R("ev").length;
  for (const [pages, m, d, sh0, t, s, e, note] of P.list) { const out = await PDFDocument.create(); for (const pg of await out.copyPages(src, pages.map(x => x - 1))) out.addPage(pg);
    const bytes = await out.save(), sh = sh0 || shOf(toMs(`${d}T${s || "12:00"}`)), ev = t === "Job card" ? await jcLink(m, d, s, e, "PM", note) : "";
    const name = `${m} ${t.toLowerCase()} ${fmt(d).slice(0, 5).replace("/", "-")}${s ? " " + s.replace(":", "h") : " " + sh.toLowerCase()}.pdf`;
    n += await storeDocs([new File([bytes], name, { type: "application/pdf" })], { m, t, d, sh, ev }); toast(`Importing… ${n} of ${P.list.length}`); }
  made = R("ev").length - before;
  await put({ id: P.key, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Scanned pack imported by ${me?.name || "Admin"}: ${n} documents (job cards 24–30 Nov and pre-use checklists), ${made} services logged from the job cards where the control room had none`);
  render(); popupMsg("Pack imported", `${n} documents saved. ${made} service stop${made === 1 ? "" : "s"} logged from the job cards where the control room had none; the others were linked to the breakdown or maintenance already logged.`); }
function mntForm(evId, t, d, sh) { const e = recs.find(x => x.id === evId) || {};
  return `<form id="fMnt" class="form" data-ev="${esc(evId)}" data-m="${esc(e.machine || "")}" data-d="${d}" data-sh="${sh}"><p class="muted" style="margin-top:0">${esc(e.machine || "")} · ${e.type === "BD" ? "breakdown" : "planned maintenance"} ${e.start ? fmt(e.start.slice(0, 10)).slice(0, 5) + " " + hhmm(e.start) : ""}${e.reason ? " · " + esc(e.reason) : ""}</p>
    ${MDOCS.map(x => `<label class="pick" style="display:flex;flex-direction:column;gap:6px;margin-top:10px">${x} <input type="file" name="${x}" multiple accept="image/*,application/pdf,.doc,.docx,.xls,.xlsx" ${x === t ? "autofocus" : ""}></label>`).join("")}
    <button class="primary" style="width:100%;min-height:52px;margin-top:14px">Save</button></form>`; }
async function saveMnt(f) { const ev = f.dataset.ev, m = f.dataset.m, d = f.dataset.d, sh = f.dataset.sh, btn = f.querySelector("button.primary"); let n = 0; btn.disabled = true; btn.textContent = "Saving…";
  for (const t of MDOCS) { const files = [...(f.elements[t]?.files || [])]; if (files.length) n += await storeDocs(files, { m, t, d, sh, ev }); }
  closeEv(); render(); toast(n ? `${n} document${n === 1 ? "" : "s"} saved for ${m}.` : "Nothing chosen."); }
async function mntZip(d, only) { const L = mntDocsDay(d).filter(x => !only || x.type === only); if (!L.length) { toast(`No ${only ? only.toLowerCase() + "s" : "maintenance documents"} for ${fmt(d)} yet.`); return; }
  await new Promise((res, rej) => { if (window.JSZip) return res(); const sc = document.createElement("script"); sc.src = "../lib/jszip.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const zip = new window.JSZip(), root = `${only ? only + "s" : "Maintenance documents"} ${fmt(d).replace(/\//g, "-")}`; let n = 0, skip = 0;
  for (const r of L) { const x = await docData(r); if (!x) { skip++; continue; } zip.file(`${root}/${r.machine}/${docName(r)}`, x.split(",")[1], { base64: true }); n++; }
  if (!n) { toast("These documents are on another PC. Try again with signal."); return; }
  const { deliver } = await import("../lib/deliver.js"); deliver(await zip.generateAsync({ type: "blob" }), `${root.replace(/\s+/g, "_")}.zip`); toast(`${n} downloaded${skip ? ` · ${skip} not on this PC yet` : ""}.`); }
/* after a breakdown or maintenance is logged: a bar offering the job card, quotation and requisition (no need to tap it) */
function mntNudge(evId) { const e = recs.find(x => x.id === evId); if (!e || !me) return; document.getElementById("mntBar")?.remove(); const a = toMs(e.start), d = dayOfMs(a), sh = shOf(a);
  const b = document.createElement("div"); b.id = "mntBar"; b.className = "mntbar"; b.innerHTML = `<span>${esc(e.machine)} ${e.type === "BD" ? "breakdown" : "maintenance"} logged. Upload the job card, quotation or requisition?</span><button class="sm primary" data-mntup="${esc(e.id)}|Job card|${d}|${sh}">Upload</button><button class="sm ghost" data-mntclose="">Later</button>`;
  b.addEventListener("click", clickH); document.body.appendChild(b); clearTimeout(mntNudge.t); mntNudge.t = setTimeout(() => b.remove(), 15000); }
async function mntPdf(from, to, only, sh = "") {
  const E = [], seen = new Set(); for (let d = from; d <= to; d = addDays(d, 1)) for (const e of mntEvents(d)) if (!seen.has(e.id)) { seen.add(e.id); E.push(e); }
  const L = R("doc").filter(x => (only ? x.type === only : MDOCS.includes(x.type)) && ((x.date >= from && x.date <= to) || (x.ev && seen.has(x.ev))) && (!sh || x.shift === sh)).sort((a, b) => (a.date + (a.shift === "Night" ? "2" : "1")).localeCompare(b.date + (b.shift === "Night" ? "2" : "1")) || a.machine.localeCompare(b.machine));
  const what = only ? only.toLowerCase() + "s" : "maintenance documents"; if (!L.length) { toast(`No ${what} for ${fmt(from)}${to !== from ? " to " + fmt(to) : ""}${sh ? " " + sh.toLowerCase() + " shift" : ""}.`); return; }
  await new Promise((res, rej) => { if (window.PDFLib) return res(); const sc = document.createElement("script"); sc.src = "../lib/pdf-lib.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const { PDFDocument, StandardFonts, rgb } = window.PDFLib, pdf = await PDFDocument.create(), hv = await pdf.embedFont(StandardFonts.Helvetica), hb = await pdf.embedFont(StandardFonts.HelveticaBold);
  pdf.setTitle(`TKR ${only ? only + "s" : "Maintenance documents"} ${from}${to !== from ? " to " + to : ""}${sh ? " " + sh + " shift" : ""}`); pdf.setAuthor("TKR Operations");
  let logo = null; try { logo = await pdf.embedPng(await (await fetch("../icons/logo-96.png")).arrayBuffer()); } catch {}
  const A4 = [595.28, 841.89], GOLD = rgb(0.83, 0.63, 0.16), INK = rgb(0.07, 0.07, 0.07), GREY = rgb(0.4, 0.4, 0.4), stopOf = x => E.find(e => e.id === x.ev) || null;
  const cut = (t, f, sz, w) => { t = String(t || ""); while (t && f.widthOfTextAtSize(t, sz) > w) t = t.slice(0, -2); return t; };
  const data = [], skipped = [], notPdf = []; for (const x of L) { const v = await docData(x); if (!v) skipped.push(x); else if (/^data:image\/(jpeg|png)/.test(v) || /^data:application\/pdf/.test(v)) data.push([x, v]); else notPdf.push(x); }
  // cover: TKR header, the period, every stop and every document
  let pg = pdf.addPage(A4), y = 800; const head = (p, t2) => { p.drawRectangle({ x: 0, y: 770, width: A4[0], height: 72, color: INK }); p.drawRectangle({ x: 0, y: 766, width: A4[0], height: 4, color: GOLD }); if (logo) p.drawImage(logo, { x: 28, y: 780, width: 50, height: 50 });
    p.drawText("TKR OPERATIONS · THARISA MINE", { x: 90, y: 815, size: 9, font: hb, color: GOLD }); p.drawText(t2, { x: 90, y: 795, size: 15, font: hb, color: rgb(1, 1, 1) }); };
  head(pg, `${only ? only + "s" : "Job cards, quotations and requisitions"} – ${fmt(from)}${to !== from ? " to " + fmt(to) : ""}`); y = 740;
  const line = (t, f = hv, sz = 9, c = INK, x0 = 36) => { if (y < 50) { pg = pdf.addPage(A4); head(pg, "Contents (continued)"); y = 740; } pg.drawText(cut(t, f, sz, A4[0] - x0 - 30), { x: x0, y, size: sz, font: f, color: c }); y -= sz + 5; };
  line(`${E.filter(e => e.type === "BD").length} breakdowns and ${E.filter(e => e.type === "PM").length} planned maintenance stops · ${L.length} documents · downloaded ${fmt(today())} ${tOf(Date.now())}`, hv, 9, GREY); y -= 6;
  line("Documents in this PDF", hb, 11); let n = 1; const idx = new Map();
  for (const [x] of data) { const e = stopOf(x); idx.set(x.id, n); line(`${n++}. ${fmt(x.date).slice(0, 5)} ${x.shift} · ${x.machine} · ${x.type}${e ? ` · ${e.type === "BD" ? "breakdown" : "maintenance"} from ${hhmm(e.start)}${e.reason ? " – " + e.reason : ""}` : ""}`); }
  if (notPdf.length) { y -= 6; line("Not inside this PDF (Word or Excel – download from Documents)", hb, 10); for (const x of notPdf) line(`${fmt(x.date).slice(0, 5)} ${x.machine} · ${x.type} · ${x.name}`); }
  if (skipped.length) { y -= 6; line("On another PC, not downloaded yet (open the app there with signal)", hb, 10, rgb(0.6, 0.15, 0.13)); for (const x of skipped) line(`${fmt(x.date).slice(0, 5)} ${x.machine} · ${x.type} · ${x.name}`); }
  const noJc = E.filter(e => !R("doc").some(x => x.type === "Job card" && (x.ev === e.id || (!x.ev && x.machine === e.machine && x.date === dayOfMs(toMs(e.start))))));
  if (noJc.length) { y -= 6; line("Stops with no job card yet", hb, 10, rgb(0.6, 0.15, 0.13)); for (const e of noJc) line(`${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)} · ${e.machine} · ${e.type === "BD" ? "breakdown" : "maintenance"}${e.reason ? " – " + e.reason : ""}`); }
  // the documents, in order: photos one per page with a heading line, PDFs page by page
  for (const [x, v] of data) { const e = stopOf(x), cap = `${idx.get(x.id)}. ${fmt(x.date)} ${x.shift} · ${x.machine} · ${x.type}${e ? ` · ${e.type === "BD" ? "breakdown" : "maintenance"} ${hhmm(e.start)}${e.reason ? " – " + e.reason : ""}` : ""}`;
    const bytes = Uint8Array.from(atob(v.split(",")[1]), ch => ch.charCodeAt(0));
    if (/^data:application\/pdf/.test(v)) { try { const src = await PDFDocument.load(bytes, { ignoreEncryption: true }); for (const p of await pdf.copyPages(src, src.getPageIndices())) pdf.addPage(p); } catch (er) { console.warn(er); } continue; }
    const img = /^data:image\/png/.test(v) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes), land = img.width > img.height, sz = land ? [A4[1], A4[0]] : A4, p = pdf.addPage(sz);
    p.drawText(cut(cap, hb, 10, sz[0] - 60), { x: 30, y: sz[1] - 26, size: 10, font: hb, color: INK }); p.drawRectangle({ x: 30, y: sz[1] - 34, width: sz[0] - 60, height: 1.5, color: GOLD });
    const W = sz[0] - 60, H = sz[1] - 80, k = Math.min(W / img.width, H / img.height); p.drawImage(img, { x: (sz[0] - img.width * k) / 2, y: 30 + (H - img.height * k) / 2, width: img.width * k, height: img.height * k }); }
  const blob = new Blob([await pdf.save()], { type: "application/pdf" }), { deliver } = await import("../lib/deliver.js");
  deliver(blob, `TKR_${only ? only.replace(/\s+/g, "_") + "s" : "Maintenance_documents"}_${from}${to !== from ? "_to_" + to : ""}.pdf`); toast(`PDF ready: ${data.length} document${data.length === 1 ? "" : "s"}.`); }
function firstDay(mc) { const k = "first|" + mc; if (lkMemo.has(k)) return lkMemo.get(k); let f = today();
  for (const r of recs) if (r.kind === "hr" && !r.deleted && r.machine === mc && r.date < f && (Object.values(r.cells || {}).some(v => v && v !== "-") || Object.values(r.meter || {}).some(m => meterHrs(m) != null))) f = r.date;
  for (const e of downEvs(mc)) { const d0 = String(e.start).slice(0, 10); if (d0 < f) f = d0; } lkMemo.set(k, f); return f; }
function shiftTable(d, sh) {
  const [a, b] = shiftWin(d, sh), now = Date.now(), fut = a > now, H = HRS(sh);
  const tot = () => ({ avail: 0, BD: 0, PM: 0, down: 0 }), shT = tot(); let body = "";
  const opt = v => ["", "OP", "BD", "PM"].map(o => `<option value="${o}" ${o === v ? "selected" : ""}>${o === "SB" ? "RF" : o}</option>`).join("");
  for (const [g, L0] of fleet(d)) { const L = L0.filter(mc => d >= firstDay(mc)); if (!L.length) continue; const gt = tot(), opCount = H.map(() => 0);   // a machine shows from the first day anything was captured for it, so empty rows don't look like missing days
    L.forEach((mc, i) => { const hr = byId(`hr_${d}_${mc}`), C = cellsOf(d, mc), E = downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a).sort((x, y) => toMs(x.start) - toMs(y.start)), s = shiftSum(mc, d, sh);
      const reason = [...new Set([...E.map(e => e.reason), hr?.notes?.[sh]].filter(Boolean))].join("; ");
      const cells = H.map((h, k) => { const v = cellVal(d, mc, h, C); if (v === "OP") opCount[k]++;
        if (C[h] && lockedV(hr, "h" + h)) return `<td class="hc lk" data-lockcell="${esc(mc)}|${h}" title="Filled on an earlier shift (${esc(hr.by)}). Tap to ask the admin to change it."><span class="lkv ${v}">${v || "–"} <small>🔒</small></span></td>`;
        const carry = !C[h] && v && v !== "OP", auto = !C[h] && v === "OP";
        const x0 = hStart(d, h), y0 = x0 + 36e5, SG = v ? evSegs(mc, x0, Math.min(y0, Date.now())).filter(g => !(g.a <= x0 && g.b >= Math.min(y0, Date.now()) - 1e3)) : [];   // part of the hour down: drawn where it happened
        let st2 = "", lb = v === "SB" ? "RF" : v || "–";
        if (SG.length) { const LC = { BD: "#f4b8b0", PM: "#b9d3f0" }, base = v === "SB" ? "#fff2cc" : "#e2f0d9", stops = []; let pos = 0;
          for (const g of SG) { const a1 = Math.round((g.a - x0) / 36e3), b1 = Math.round((g.b - x0) / 36e3); if (a1 > pos) stops.push(`${base} ${pos}% ${a1}%`); stops.push(`${LC[g.t] || "#ddd"} ${a1}% ${b1}%`); pos = b1; }
          const ended = SG.at(-1).b < Date.now() - 1e3; if (pos < 100) stops.push(`${ended || y0 <= Date.now() ? base : "#fff"} ${pos}% 100%`);
          st2 = `style="background:linear-gradient(to right,${stops.join(",")})!important;color:#222"`; lb = `<span style="font-size:9.5px;line-height:1.15;display:block">${SG.map(g => `<b>${g.t}</b><br>${tOf(g.a)}–${g.b >= Date.now() - 1e3 ? "now" : tOf(g.b)}`).join("<br>")}</span>`; }
        const spl = null;   // refuelling is shown as operating now: no OP / RF split
        if (spl) { const k1 = Math.round((spl.at - x0) / 36e3), pc = spl.v === "SB" ? "#fff2cc" : "#e2f0d9", nc = v === "SB" ? "#fff2cc" : "#e2f0d9", done = Math.min(100, Math.round((Math.min(y0, Date.now()) - x0) / 36e3));
          st2 = `style="background:linear-gradient(to right,${pc} 0% ${k1}%,#888 ${k1}% ${k1 + 1}%,${nc} ${k1 + 1}% ${done}%,#fff ${done}% 100%)!important;color:#222"`; lb = `<span style="font-size:9.5px;line-height:1.15;display:block"><b>${spl.v === "SB" ? "RF" : "OP"}</b> → <b>${v === "SB" ? "RF" : "OP"}</b><br>${tOf(spl.at)}</span>`; }
        return `<td class="hc"><button type="button" data-hcell="${esc(mc)}|${h}" data-v="${v}" ${st2} class="hbtn ty ${v}${carry ? " carry" : ""}${auto ? " auto" : ""}" title="${carry ? "Carried on from a breakdown that has not been closed. Tap and pick OP if it was working." : "Tap to pick OP, RF, BD or PM. Tap the same one again to clear it."}">${lb}</button></td>`; }).join("");
      const tm = (e, end) => end ? (e.end ? (toMs(e.end) <= b ? hhmm(e.end) : "") : "") : (toMs(e.start) < a ? `${fmt(e.start.slice(0, 10)).slice(0, 5)} ${hhmm(e.start)}` : hhmm(e.start));
      body += `<tr data-mach="${esc(mc)}">${i ? "" : `<td rowspan="${L.length}" class="grpc">${esc(g)}</td>`}<td class="lt"><button type="button" class="mbtn" data-mdocs="${esc(mc)}" title="Tap to see and upload the documents for ${esc(mc)}">${esc(mc)}</button>${isRB(mc) ? pitTick(mc, d, sh) : ""}</td>${(() => { const m = meterOf(d, mc, sh), lc = lastClose(d, mc, sh), mh = meterHrs(m);
          return `<td class="mt"><input data-meter="${esc(mc)}|open" inputmode="decimal" value="${mtxt(m.open)}" placeholder="${lc != null ? mtxt(lc) : "opening"}" title="Hour meter at the start of the shift${lc != null ? ". Last closing: " + mtxt(lc) : ""}"></td><td class="mt"><input data-meter="${esc(mc)}|close" inputmode="decimal" value="${mtxt(m.close)}" placeholder="closing" title="Hour meter at the end of the shift"></td>${(() => { const ld = lastDiesel(d, mc, sh); return `<td class="mt"><input data-meter="${esc(mc)}|dopen" inputmode="decimal" value="${mtxt(m.dopen)}" placeholder="${ld != null ? mtxt(ld) : "opening"}" title="Diesel at the start of the shift${ld != null ? ". Last closing: " + mtxt(ld) : ""}"></td><td class="mt"><input data-meter="${esc(mc)}|dclose" inputmode="decimal" value="${mtxt(m.dclose)}" placeholder="closing" title="Diesel at the end of the shift"></td>`; })()}${svcCell(mc, d)}<td>${mh != null ? hm(mh) : ""}</td>`; })()}${cells}
        <td class="tm">${E.length ? E.map(e => `<span data-edit="${e.id}" class="${evLocked(e) ? "lk" : ""}" title="Tap to correct">${tm(e)}</span>`).join("<br>") : `<span data-newev="${esc(mc)}" title="Log a breakdown with exact times" style="color:#999">+ time</span>`}</td><td class="tm">${E.map(e => `<span data-edit="${e.id}" class="${lockedV(e, "end") ? "lk" : ""}" title="Tap to correct">${tm(e, 1) || "…"}</span>`).join("<br>")}</td>
        <td>${(() => { const lr = E.find(e => lockedV(e, "reason")); return lr ? `<input readonly class="rsn lk" data-edit="${lr.id}" value="${esc(reason)}" title="${esc(reason)}">` : `<input data-reason="${esc(mc)}" value="${esc(reason)}" title="${esc(reason)}" class="rsn" placeholder="${E.length ? "" : "comment"}">`; })()}</td><td>${s.filled ? n2(s.avail) : ""}</td><td class="${s.BD ? "hot" : ""}">${s.filled || s.BD ? n2(s.BD) : ""}</td><td>${s.filled || s.PM ? n2(s.PM) : ""}</td><td>${s.filled || s.down ? n2(s.down) : ""}</td></tr>`;
      for (const k of ["avail", "BD", "PM", "down"]) gt[k] += s[k]; });
    body += `<tr class="gt"><td colspan="2">${esc(g)} total</td><td></td><td></td><td></td><td></td><td></td><td>${(() => { const t = L.reduce((x, mc) => x + (meterHrs(meterOf(d, mc, sh)) || 0), 0); return t ? hm(t) : ""; })()}</td>${opCount.map(n => `<td>${n}/${L.length}</td>`).join("")}<td></td><td></td><td></td><td>${n2(gt.avail)}</td><td>${n2(gt.BD)}</td><td>${n2(gt.PM)}</td><td>${n2(gt.down)}</td></tr>`;
    for (const k of ["avail", "BD", "PM", "down"]) shT[k] += gt[k]; }
  body += `<tr class="ft"><td colspan="${H.length + 9}">${sh} shift total</td><td>${n2(shT.avail)}</td><td>${n2(shT.BD)}</td><td>${n2(shT.PM)}</td><td>${n2(shT.down)}</td></tr>`;
  const sv = R("log").filter(l => l.date === d && l.shiftSave === sh).sort((x, y) => y.at - x.at)[0];
  return `<div class="xlband">Machine availability – ${sh} shift (${sh === "Day" ? "06:00 to 18:00" : "18:00 to 06:00"}) &nbsp; OP = Operating (working, refuelling, standby) · BD = Breakdown · PM = Planned maintenance · the exact time is logged when you pick BD or PM, and when you pick OP again · grey = filled on an earlier shift (tap it to ask the admin)</div>
    <div class="xlwrap"><table class="xl av" data-shift="${sh}"><thead><tr><th>Group</th><th>Machine</th><th>Opening hrs</th><th>Closing hrs</th><th>Opening diesel</th><th>Closing diesel</th><th>Last service</th><th>Machine hrs</th>${H.map(h => `<th>${hLabel(h)}</th>`).join("")}<th>Down at</th><th>Back up</th><th>Reason / comments</th><th>Avail hrs</th><th>BD hrs</th><th>PM hrs</th><th>Down hrs</th></tr></thead><tbody>${body}</tbody></table></div>
    <div class="savebar"><button type="button" data-saveonly="${sh}">Save</button><button type="button" class="primary" data-saveshift="${sh}">Save and upload ${sh.toLowerCase()} shift</button><button type="button" data-msg="${sh}">Status picture</button><button type="button" data-mgr="${sh}">Manager message (short)</button>${undo.length ? `<button type="button" class="danger" data-discard="1" title="Put everything back the way it was at the last Save">Discard changes</button>` : ""}<span class="muted">${sv ? `Saved ${new Date(sv.at).toTimeString().slice(0, 5)}` : ""}</span></div>`;
}
/* one hour box changed: keep it, and log the exact time for a breakdown or planned maintenance */
/* Clear: the box goes blank (stored as "-"), the grid time in it is taken away and nothing carries into it */
async function clearRest(d, mc, h) {
  const a = hStart(d, h), b = a + 36e5;
  for (const e of downEvs(mc).filter(e => e.grid && toMs(e.start) < b && evEnd(e) > a)) { const s0 = toMs(e.start), e0 = evEnd(e);
    if (s0 >= a && e0 <= b) await put({ ...e, deleted: true }); else if (s0 >= a) await put({ ...e, start: isoOf(b) }); else if (e0 <= b) await put({ ...e, end: isoOf(a) });
    else { await put({ ...e, end: isoOf(a) }); await put({ ...e, id: "ev_" + uid(), start: isoOf(b) }); } }
  bump(); }
/* a breakdown that was really planned maintenance (or the other way round): the logged time and its hour boxes change together */
async function retypeBoxes(mc, from, to, oldT, newT) { if (!oldT || oldT === newT) return; const end = Math.min(to || Date.now(), Date.now());
  for (let t = from - (from % 36e5 + 864e5) % 36e5; t < end; t += 36e5) { const dt = new Date(t), hh = dt.getHours(), d0 = ymd(dt), dd = hh < 6 ? addDays(d0, -1) : d0, h = hh < 6 ? hh + 24 : hh;
    const r = recs.find(x => x.id === `hr_${dd}_${mc}` && !x.deleted); if (r?.cells?.[h] === oldT) await put({ ...r, cells: { ...r.cells, [h]: newT } }); } }
async function retypeEvent(e, val) { await put({ ...e, type: val }, `${e.machine}: ${TYPES[e.type].toLowerCase()} from ${hhmm(e.start)} changed to ${TYPES[val].toLowerCase()}`); await retypeBoxes(e.machine, toMs(e.start), e.end ? toMs(e.end) : 0, e.type, val); toast(`${e.machine}: changed to ${TYPES[val].toLowerCase()} from ${hhmm(e.start)}.`); }
async function setCell(d, mc, h, val, opt = {}) {
  if (val && hStart(d, h) > Date.now()) { toast("That hour hasn't started yet. Fill it in when it starts."); return; }   // no boxes filled ahead of time
  const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
  const a = hStart(d, h), b = a + 36e5, now = Date.now(), current = now >= a && now < b, cells = { ...rec.cells }; if (val) cells[h] = val; else if (a > now) delete cells[h]; else cells[h] = "-";   // a box ahead of time cleared: as if never touched
  const sp = { ...(rec.sp || {}) }, was = ["OP", "SB"].includes(rec.cells?.[h]) ? rec.cells[h] : ["OP", "SB"].includes(opt.prev) ? opt.prev : "";
  if (current && ["OP", "SB"].includes(val) && was && was !== val && now - a > 6e4) sp[h] = { v: was, at: now }; else if (!val || !current || val !== rec.cells?.[h]) delete sp[h];   // changed inside the running hour: the box shows the old status up to this minute
  await put({ ...rec, deleted: false, cells, sp }, `${mc} ${hLabel(h)}: ${val || "cleared"}${sp[h] ? ` from ${tOf(now)} (${sp[h].v === "SB" ? "RF" : sp[h].v} before)` : ""}`);
  if (a > now) return;
  if (!val) await clearRest(d, mc, h);
  if (!val && current) {   // cleared in the hour that is running: take away the breakdown or maintenance picked by mistake
    for (const e of downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a && !lockedV(e, "start"))) {
      if (toMs(e.start) >= a) await put({ ...e, deleted: true }, `${mc}: ${TYPES[e.type].toLowerCase()} from ${hhmm(e.start)} taken away`); else await put({ ...e, end: isoOf(a), endBy: me.name }); }
    return; }
  if (!current) for (const e of downEvs(mc).filter(e => (e.grid || !val) && e.type !== val && toMs(e.start) < b && evEnd(e) > a && !(!e.grid && lockedV(e, "start")))) {   // an hour box changed: take that hour off the old grid time
    const s0 = toMs(e.start), e0 = evEnd(e);
    if (s0 >= a && e0 <= b) await put({ ...e, deleted: true }); else if (s0 >= a) await put({ ...e, start: isoOf(b) }); else if (e0 <= b) await put({ ...e, end: isoOf(a) });
    else { await put({ ...e, end: isoOf(a) }); await put({ ...e, id: "ev_" + uid(), start: isoOf(b) }); } }
  const open = downEvs(mc).filter(e => !e.end && toMs(e.start) <= now).sort((x, y) => toMs(y.start) - toMs(x.start))[0];
  if (val === "BD" || val === "PM") {
    if (current) { if (open && open.type === val) return;
      if (open && (open.type === "BD" || open.type === "PM") && open.type !== opt.prev && toMs(open.start) >= a) { await retypeEvent(open, val); return; }   // picked the wrong one in this hour: it becomes the other, from the same start time
      const prevH = prevHour(d, h), cont = downEvs(mc).filter(e => e.type === val && e.end && Math.abs(toMs(e.end) - a) <= 3e4).sort((x, y) => toMs(y.start) - toMs(x.start))[0];   // it was already down at the end of the last hour: it carries on from there, not from now
      if (cont && !open) { await put({ ...cont, end: "", endBy: "" }, `${mc}: ${TYPES[val].toLowerCase()} still going from ${hhmm(cont.start)}`); toast(`${mc}: still on ${TYPES[val].toLowerCase()} from ${hhmm(cont.start)}.`); return; }
      const back = !open && downEvs(mc).filter(e => e.type === val && e.end && toMs(e.end) >= a - 6e4 && toMs(e.end) <= now && toMs(e.start) < a).sort((x, y) => toMs(y.end) - toMs(x.end))[0];   // put back up earlier this hour, now down again
      if (back && confirm(`${mc} was on ${TYPES[val].toLowerCase()} since ${fmt(ymd(new Date(toMs(back.start)))).slice(0, 5)} ${hhmm(back.start)}${back.reason ? ` (${back.reason})` : ""} until ${hhmm(back.end)}.\n\nIs this the same ${TYPES[val].toLowerCase()} (it never came back up)?\n\nOK = same one, it carries on · Cancel = a new one from now`)) {
        await put({ ...back, end: "", endBy: "" }, `${mc}: ${TYPES[val].toLowerCase()} from ${hhmm(back.start)} carries on (it never came back up)`); toast(`${mc}: still on ${TYPES[val].toLowerCase()} from ${hhmm(back.start)}.`); return; }
      if (!open && cellsOf(prevH[0], mc)[prevH[1]] === val) { await put({ id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: val, start: isoOf(a), end: "", reason: "" }, `${mc}: ${TYPES[val]} from ${tOf(a)}`); toast(`${mc}: still on ${TYPES[val].toLowerCase()} from ${tOf(a)}.`); return; }
      if (open) await put({ ...open, grid: 0, end: nowLocal(), endBy: me.name });
      await put({ id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: val, start: nowLocal(), end: "", reason: "" }, `${mc}: ${TYPES[val]} from ${hhmm(nowLocal())}`);
      toast(`${mc}: ${TYPES[val].toLowerCase()} logged at ${hhmm(nowLocal())}.`);
      return; }
    const other = downEvs(mc).find(e => !e.grid && (e.type === "BD" || e.type === "PM") && e.type !== val && toMs(e.start) < b && evEnd(e) > a);
    if (other && other.type === opt.prev) {   // it was on breakdown before the maintenance: the breakdown stops at this hour, the maintenance starts here
      const s0 = toMs(other.start), e0 = evEnd(other);
      if (s0 < a) await put({ ...other, end: isoOf(a), endBy: me.name }, `${mc}: ${TYPES[other.type].toLowerCase()} from ${hhmm(other.start)} until ${tOf(a)}, then ${TYPES[val].toLowerCase()}`); else await put({ ...other, deleted: true });
      if (e0 > b) await put({ ...other, id: "ev_" + uid(), start: isoOf(b), end: other.end || "" }); }
    else if (other) { await retypeEvent(other, val); return; }   // the hour is inside a breakdown with typed times: that breakdown becomes planned maintenance (or the other way round)
    const E = downEvs(mc).filter(e => e.type === val);
    if (E.some(e => toMs(e.start) < b && evEnd(e) > a)) return;                                   // that hour is already inside a logged time
    const before = E.find(e => e.end && toMs(e.end) === a), after = E.find(e => toMs(e.start) === b);
    if (before && !lockedV(before, "end")) await put({ ...before, end: isoOf(b) }); else if (after && !lockedV(after, "start")) await put({ ...after, start: isoOf(a) });
    else await put({ id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: val, start: isoOf(a), end: isoOf(b), reason: "", grid: 1 });
    return;
  }
  if (val === "OP" || val === "SB") {
    if (current && open && (opt.prev === "OP" || opt.prev === "SB") && toMs(open.start) >= a && !lockedV(open, "start")) { await put({ ...open, deleted: true }, `${mc}: ${TYPES[open.type].toLowerCase()} from ${hhmm(open.start)} taken away – it was working`); toast(`${mc}: the ${TYPES[open.type].toLowerCase()} from ${hhmm(open.start)} is taken away.`); return; }
    if (current && open) {
      const hh = new Date(a).getHours(), ss = a - (hh >= 6 && hh < 18 ? hh - 6 : (hh + 6) % 24) * 36e5, s0 = toMs(open.start);   // ss = start of this shift
      if (s0 < ss && !confirm(`${mc} has been on ${TYPES[open.type].toLowerCase()} since ${fmt(ymd(new Date(s0))).slice(0, 5)} ${hhmm(open.start)}${open.reason ? ` (${open.reason})` : ""}.\n\nIs it working now?\n\nOK = it is back up now · Cancel = it is still down`)) {   // down from an earlier shift: don't let a quick OP end it by mistake
        await setCell(d, mc, h, open.type); return; }
      await put({ ...open, end: nowLocal(), endBy: me.name }, `${mc} back up ${hhmm(nowLocal())}`); toast(`${mc}: back up logged at ${hhmm(nowLocal())}.`); return; }
    if (open && toMs(open.start) < a) { await put({ ...open, end: isoOf(a), endBy: me.name }); toast(`${mc}: back up at ${tOf(a)}. Tap Back up to type the exact time.`); }
  }
}
async function setReason(mc, d, sh, reason) {
  const [a, b] = shiftWin(d, sh), E = downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a);
  for (const e of E) if ((e.reason || "") !== reason && !lockedV(e, "reason")) await put({ ...e, reason }, `${mc}: ${reason}`);
  if (!E.length) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };   // no breakdown on this shift: keep it as a comment
    if ((rec.notes?.[sh] || "") !== reason) await put({ ...rec, deleted: false, notes: { ...(rec.notes || {}), [sh]: reason } }, `${mc} ${sh.toLowerCase()} shift comment: ${reason || "cleared"}`); }
}
function shiftMessage(d, sh, short = false) {   // simple: every machine, its status, available or not
  const [a, b] = shiftWin(d, sh), day = byId("day_" + d) || {}, ctl = (sh === "Day" ? day.dayCtl : day.nightCtl) || me?.name || "", now = Date.now();
  const cur = now >= a && now < b, T = cur ? now : Math.min(b, now) - 1, hr = HRS(sh).filter(h => hStart(d, h) <= T).at(-1);
  const stateAt = mc => cur ? stateNow(mc) : offAt(mc, T) ? "OFF" : (hr != null && cellVal(d, mc, hr)) || lastKnown(mc, T + 1) || "?";
  const why = mc => { const n = (byId(`hr_${d}_${mc}`)?.notes?.[sh] || "").trim();   // the comment typed for this shift, else the reason on its latest breakdown
    const e = evsOf(mc).filter(e => e.reason && toMs(e.start) <= T && (evEnd(e) > a || !e.end)).sort((x, y) => toMs(y.start) - toMs(x.start))[0];
    if (n || e?.reason) return n || e.reason.trim();
    let [d2, s2] = [d, sh]; for (let i = 0; i < 4; i++) { [d2, s2] = prevShift(d2, s2); const [x2, y2] = shiftWin(d2, s2), c = (byId(`hr_${d2}_${mc}`)?.notes?.[s2] || "").trim() || (evsOf(mc).filter(e => e.reason && toMs(e.start) < y2 && evEnd(e) > x2).sort((p, q) => toMs(q.start) - toMs(p.start))[0]?.reason || "").trim(); if (c) return c; }   // nothing yet this shift: the last comment
    return ""; };
  let avail = 0, total = 0; const body = [];
  for (const [g, M] of fleet()) { body.push(`*${g}*`);
    for (const mc of M) { const st = stateAt(mc), w = why(mc);
      if (st === "OFF") { body.push(`${mc} – Not on site`); continue; } total++;
      const E = evsIn(mc, d, sh).filter(e => ["BD", "PM"].includes(e.type) && toMs(e.start) <= T), R2 = [];   // breakdown / maintenance times this shift, joined where one runs straight into the next
      for (const e of E) { const s0 = toMs(e.start), e0 = e.end ? toMs(e.end) : null, last = R2.at(-1); if (last && last.t === e.type && last.e !== null && s0 <= last.e + 6e4) last.e = e0 === null ? null : Math.max(last.e, e0); else R2.push({ t: e.type, s: s0, e: e0 }); }
      const tt = z => (ymd(new Date(z)) === ymd(new Date(a)) || z >= a ? "" : fmt(ymd(new Date(z))).slice(0, 5) + " ") + tOf(z);
      const span = x => { const s1 = knownSince(mc, x.s); return x.e === null || x.e > T ? (s1 ? `since ${tt(s1)}` : "") : s1 ? `${tt(s1)}–${tOf(x.e)}` : `until ${tOf(x.e)}`; };
      const times = t0 => R2.filter(x => x.t === t0).map(span).filter(Boolean).join(", ");
      if (st === "OP" || st === "?") { avail++; const bt = R2.filter(x => x.e !== null && x.e <= T).map(x => `${x.t === "BD" ? "breakdown" : "maintenance"} ${span(x)}`).join(", "); body.push(`${mc} – Operational – available${bt ? ` (${bt})` : ""}`); }   // nothing captured and no comment: operational   // only OP and SB count as available – the same as the dashboard
      else if (st === "SB") { avail++; body.push(`${mc} – Refuelling${w ? ": " + w : ""}`); }
      else body.push(`${mc} – ${st === "BD" ? "Breakdown" : st === "PM" ? "Planned maintenance" : "Not in use"}${times(st) ? " " + times(st) : ""}${w ? ": " + w : ""} – not available`); }
    body.push(""); }
  // management summary: bottom line, where it hurts, hours lost, what is down and the plan, decisions needed
  const groups = fleet().map(([g, M]) => { const on = M.filter(mc => !offShift(mc, d, sh)), up = on.filter(mc => ["OP", "?", "SB"].includes(stateAt(mc))).length, S = on.reduce((t, mc) => { const x = shiftSum(mc, d, sh); t.a += x.avail; t.d += x.down; return t; }, { a: 0, d: 0 });
    const mt = on.reduce((t, mc) => { for (let x = d.slice(0, 7) + "-01"; x <= d; x = addDays(x, 1)) { const y = daySum(mc, x); if (y) { t.a += y.avail; t.d += y.down; } } return t; }, { a: 0, d: 0 });
    return { g, n: on.length, up, lostS: S.d, lostM: mt.d, pcM: mt.a + mt.d ? Math.round(mt.a / (mt.a + mt.d) * 100) : null }; }).filter(x => x.n);
  const hurt = groups.filter(x => x.up < x.n).sort((p2, q2) => p2.up / p2.n - q2.up / q2.n);
  const down = fleet().flatMap(([, M]) => M).filter(mc => !offShift(mc, d, sh) && ["BD", "PM"].includes(stateAt(mc))).map(mc => {
    const e = downEvs(mc).filter(x => toMs(x.start) <= T && (!x.end || toMs(x.end) > T)).sort((p2, q2) => toMs(p2.start) - toMs(q2.start))[0];
    let since = e ? toMs(e.start) : null; const stx = stateAt(mc);
    for (let t = T, i = 0; i < 24 * 60; i++, t -= 36e5) { const dt = new Date(t), hh = dt.getHours(), d0 = ymd(dt), dd = hh < 6 ? addDays(d0, -1) : d0, h = hh < 6 ? hh + 24 : hh, v = cellsOf(dd, mc)[h];   // walk back through the hour boxes while it stayed down
      const ev = downEvs(mc).some(x => x.type === stx && toMs(x.start) <= t && evEnd(x) > t - 36e5); if (v === stx || ev) { const hs = hStart(dd, h); since = since == null ? hs : Math.min(since, hs); } else if (v && v !== "-") break; }   // empty boxes are skipped; another status ends it
    return { mc, st: stx, e, since, why: why(mc) }; }).sort((p2, q2) => (p2.since ?? T) - (q2.since ?? T));
  const dur = z => { const h = (T - z) / 36e5; return h >= 48 ? `${Math.floor(h / 24)} days` : `${hm(h)} h`; }, hl = h => h >= 100 ? `${Math.round(h).toLocaleString("en-ZA")} h` : `${hm(h)} h`;
  const pcAll = () => { const t = fleet().flatMap(([, M]) => M).filter(mc => !offShift(mc, d, sh)).reduce((t2, mc) => { const x = shiftSum(mc, d, sh); t2.a += x.avail; t2.d += x.down; return t2; }, { a: 0, d: 0 }); return t.a + t.d ? Math.round(t.a / (t.a + t.d) * 100) + "%" : ""; };
  const allMonth = groups.reduce((t, x) => t + x.lostM, 0), allShift = groups.reduce((t, x) => t + x.lostS, 0);
  const decide = down.filter(x => x.since && T - x.since > 48 * 36e5 && !x.e?.eta);
  const head = [`*Summary:* ${avail} of ${total} machines available${pcAll() ? ` · ${pcAll()} availability this shift` : ""}`,
    ...(hurt.length ? ["", "*Areas affected*", ...hurt.map(x => `${x.g}: ${x.up} of ${x.n} available${x.lostS ? ` · ${hl(x.lostS)} downtime this shift${x.n > 1 ? ` (${x.n} machines together)` : ""}` : ""}${x.lostM ? ` · ${hl(x.lostM)} downtime this month${x.pcM != null ? ` (${x.pcM}% availability)` : ""}` : ""}`)] : []),
    `Downtime, all machines added together: ${hl(allShift)} this shift · ${hl(allMonth)} this month (machine hours)`, ...(allShift > 0 ? [`That ${hl(allShift)} is made up of: ${groups.filter(x => x.lostS > 0).map(x => `${x.g} ${hl(x.lostS)}`).join(" + ")}. Each machine can lose up to 12 h a shift, so ${groups.reduce((t, x) => t + x.n, 0)} machines can add up to ${groups.reduce((t, x) => t + x.n, 0) * 12} h.`] : []),
    ...(down.length ? ["", "*Machines down – recovery plan*", ...down.map(x => `${x.mc} – ${x.st === "BD" ? "Breakdown" : "Maintenance"}${x.why ? ": " + x.why : ""}${x.since ? ` · out of service ${dur(x.since)}` : ""} · ${x.e?.action ? x.e.action : "action to be confirmed"}${x.e?.owner ? " (" + x.e.owner + ")" : ""} · ${x.e?.eta ? "expected back " + fmt(x.e.eta) : "ETA to be confirmed"}`)] : []),
    ...(decide.length ? ["", "*For management attention* (out of service over 48 h, ETA still to be confirmed)", ...decide.map(x => `${x.mc}${x.why ? " – " + x.why : ""} · out of service ${dur(x.since)}`)] : [])];
  const TL = cur ? targetLines() : [];
  if (cur && !TL.some(x => x === "*Action plan*") && down.some(x => !x.e?.eta)) TL.push("", "*Action plan*");
  if (cur) down.filter(x => !x.e?.eta).forEach(x => TL.push(`${TL.filter(y => /^\d+\. /.test(y)).length + 1}. ${x.mc}: confirm the repair plan and ETA`));
  head.push(...TL);
  if (short) {   // manager version: about ten lines – where we stand, what is worst, what needs a decision, the plan, the link
    const grpd = []; for (const x of down) { const k = `${groupOf(x.mc)}|${x.why}|${x.since ? dur(x.since) : ""}|${x.e?.eta || ""}`, g0 = grpd.find(y => y.k === k); if (g0) g0.ms.push(x.mc); else grpd.push({ k, ms: [x.mc], x }); }   // machines down for the same reason and time go on one line
    const top = grpd.slice(0, 3), noEta = [...new Set(down.filter(x => !x.e?.eta).map(x => x.mc))];
    const ap = [...TL.filter(y => /^\d+\. /.test(y) && !/confirm the repair plan and ETA/.test(y)).map(y => y.replace(/^\d+\. /, "")), ...(noEta.length ? [`Confirm the repair plan and ETA for ${noEta.join(", ")}`] : [])].slice(0, 4).map((y, i) => `${i + 1}. ${y}`), tm = TL.filter(y => /^Drilling metres:|^Needed:/.test(y));
    return [`*TKR New Control – ${sh} shift ${dow(d)} ${fmt(d)} · ${tOf(cur ? now : Math.min(b, now))}*`, "", head[0],
      ...(hurt.length ? hurt.slice(0, 3).map(x => `• ${x.g}: ${x.up} of ${x.n} available${x.pcM != null ? ` (${x.pcM}% this month)` : ""}`) : ["• All machines available"]),
      ...(top.length ? ["", "*Longest out of service*", ...top.map(({ ms, x }) => `• ${ms.join(", ")}${x.why ? " – " + x.why : ""} · ${x.since ? dur(x.since) : ""} · ${x.e?.eta ? "back " + fmt(x.e.eta) : "ETA to be confirmed"}`), ...(grpd.length > 3 ? [`and ${grpd.slice(3).reduce((t, y) => t + y.ms.length, 0)} more on the dashboard`] : [])] : []),
      ...(decide.length ? ["", `*For your attention:* ${decide.map(x => x.mc).join(", ")} – out of service over 48 h, ETA still to be confirmed`] : []),
      ...(tm.length ? ["", "*Target*", ...tm] : []),
      ...(ap.length ? ["", "*Action plan*", ...ap] : []),
      "", "Full detail: https://protea98.github.io/tkr-operations/control/"].join("\n").trim(); }
  const bdSum = fleet().flatMap(([, M]) => M).filter(mc => !offShift(mc, d, sh)).map(mc => ({ mc, s: shiftSum(mc, d, sh), w: why(mc) })).filter(x => x.s.down > 0);   // breakdown hours this shift and why
  const daily = ["", "*Breakdown hours this shift*", ...(bdSum.length ? bdSum.map(x => `${x.mc} – ${hm(x.s.down)} h${x.s.BD && x.s.PM ? ` (breakdown ${hm(x.s.BD)} h, maintenance ${hm(x.s.PM)} h)` : x.s.PM ? " maintenance" : " breakdown"}${x.w ? ": " + x.w : ""}`) : ["None"]),
    "", "*Hours to next maintenance*", ...fleet().map(([g, M]) => `${g}: ${M.map(mc => `${mc} ${pmText(mc, d)}`).join(" · ")}`)];
  return [`*TKR New Control – ${sh} shift ${dow(d)} ${fmt(d)}*`, `Controller: ${ctl}`, `Status at ${tOf(cur ? now : Math.min(b, now))}`, "", ...head, "", "*Status per machine*", ...body, ...daily, "", "Live dashboard (no sign-in needed):", "https://protea98.github.io/tkr-operations/control/"].join("\n").trim();
}
/* the status picture: the dashboard summed up in one JPEG for WhatsApp (status right now) */
/* separate pictures (Eddie, 26/11): Drilling, the Cementation bus, the Pit pecker – or everything */
const PIC_VIEWS = [["drill", "Drilling"], ["cem", "Cementation bus"], ["pit", "Pit pecker"], ["rest", "Rompad and support fleet"]];   // Eddie's categories, each its own picture
const cemBuses = () => { const v = byId("views")?.cem; return v && v.length ? v : ["TKR026"]; };   // TKR026 is the Cementation bus (Muneer, 26/11)
function viewFleet(v) { const F = fleet(), { d, sh } = shiftNow();
  if (v === "one") return [...F.filter(([g]) => /drill/i.test(g)).map(([, L]) => ["Drilling", L]), ...viewFleet("cem"), ...viewFleet("pit"), ...viewFleet("rest")].filter(([, L]) => L.length);   // one picture, in Eddie's categories
  if (v === "drill") return F.filter(([g]) => /drill/i.test(g));
  if (v === "pit") return [["Pit pecker", F.flatMap(([g, L]) => /rock/i.test(g) ? L : []).filter(mc => areaOf(d, mc, sh) === "Pit project")]];
  if (v === "cem") return [["Cementation bus", F.flatMap(([, L]) => L).filter(mc => cemBuses().includes(mc))]];
  if (v === "rest") return F.filter(([g]) => !/drill/i.test(g)).map(([g, L]) => [/rock/i.test(g) ? "Rompad peckers" : g, L.filter(mc => !cemBuses().includes(mc) && !(/rock/i.test(g) && areaOf(d, mc, sh) === "Pit project"))]).filter(([, L]) => L.length);
  return F; }
let picDay = "", picSh = "";
async function statusPicture(view = "one") {
  const F = viewFleet(view), ALL = F.flatMap(([, L]) => L).filter(m => !offNow(m)), { d: sd, sh: ssh } = shiftNow(), shT = fleetSum(ALL, m => shiftSum(m, sd, ssh));
  const st = m => { const x = stateNow(m); return x === "?" ? "OP" : x; }, cnt = k => ALL.filter(m => st(m) === k).length, now = Date.now();
  const COL = { OP: "#2f8a55", SB: "#c79a2e", BD: "#c0392b", PM: "#2f6fb5", NU: "#777", OFF: "#555" }, LBL = { OP: "Operational", SB: "Refuelling", BD: "Breakdown", PM: "Maintenance", NU: "Not in use", OFF: "Not on site" };
  const slotOf = t => { const z = new Date(t), hr = z.getHours(), dd = ymd(z); return hr >= 6 ? [dd, hr] : [addDays(dd, -1), hr + 24]; };   // a clock hour as (shift day, hour box)
  const pd = picDay || dashDay, pick = pd && pd < today() ? pd : "", cur0 = Math.floor(now / 36e5) * 36e5, SL = [];   // 24 hour boxes: the picked day 06:00–06:00, or the last 24 hours up to the hour running now
  const one = pick && picSh ? picSh : "";   // a past day's Day or Night shift button: that shift only
  if (one) for (const h of HRS(one)) SL.push([pick, h]); else for (let k = 0; k < 24; k++) SL.push(slotOf(pick ? hStart(pick, 6) + k * 36e5 : cur0 - (23 - k) * 36e5));
  const W = one ? 1200 : 1500, P = 28, NW = 132, SW = 330, HX = P + NW + SW, HRL = SL, HG = 3, HW = (W - P - HX - HG * (HRL.length - 1)) / HRL.length, RH = 40;
  const sumOf = m => one ? shiftSum(m, pick, one) : daySum(m, pick), dayT = pick ? fleetSum(ALL, sumOf) : null;
  const whyOf = m => { const r0 = reasonNow(m); if (r0) return r0; let [d2, s2] = [sd, ssh]; for (let i = 0; i < 28; i++) { const n = (byId(`hr_${d2}_${m}`)?.notes?.[s2] || "").trim(); if (n) return n; [d2, s2] = prevShift(d2, s2); }   // the comment typed for it, up to 14 days back
    const e = evsOf(m).filter(q => q.reason && toMs(q.start) <= now && toMs(q.start) > now - 14 * 864e5).sort((p2, q2) => toMs(q2.start) - toMs(p2.start))[0]; return e ? e.reason.trim() : ""; };
  const sinceOf = (m, t0) => downSince(m, t0);
  const groups = F.filter(([, L]) => L.length).map(([g, L]) => ({ g, L, T: fleetSum(L.filter(m => !offNow(m)), m => shiftSum(m, sd, ssh)) }));
  const downL = ALL.filter(m => ["BD", "PM"].includes(st(m))).map(m => { const e = statusNow(m); return { m, t: st(m), e, why: whyOf(m), since: sinceOf(m, st(m)) }; }).sort((a, b) => (a.since ?? now) - (b.since ?? now));
  let H = 96 + 92 + 20 + 28; for (const g of groups) H += 40 + g.L.length * 110 + 22; H += 26; H += 80;
  const c = document.createElement("canvas"); c.width = W; c.height = H; const x = c.getContext("2d");
  const font = (w, sz) => { x.font = `${w} ${sz}px "Inter","Segoe UI",Arial,sans-serif`; };
  const rr = (X, Y, w, h, r, f) => { x.beginPath(); x.roundRect(X, Y, w, h, r); x.fillStyle = f; x.fill(); };
  const fit = (t, w) => { if (x.measureText(t).width <= w) return t; while (t.length > 1 && x.measureText(t + "…").width > w) t = t.slice(0, -1); return t + "…"; };
  const T = { bg: "#101513", panel: "#191e1c", line: "#2d3431", fg: "#f0eee6", muted: "#a2a8a1", gold: "#efc75e", ok: "#8fd1a6", bad: "#ec8f7b", pm: "#8fb8e8", sb: "#e6c766" };   // the dashboard colours
  const box = (X, Y, w, h, r, f, s) => { x.beginPath(); x.roundRect(X + .5, Y + .5, w - 1, h - 1, r); if (f) { x.fillStyle = f; x.fill(); } if (s) { x.strokeStyle = s; x.lineWidth = 1; x.stroke(); } };
  x.fillStyle = T.bg; x.fillRect(0, 0, W, H);
  try { const img = new Image(); img.src = "../icons/logo-96.png"; await img.decode(); x.save(); x.beginPath(); x.arc(P + 26, 44, 26, 0, 7); x.clip(); x.drawImage(img, P, 18, 52, 52); x.restore(); } catch {}
  font(700, 26); x.fillStyle = T.fg; x.fillText(`New Control – ${(PIC_VIEWS.find(q => q[0] === view) || [, "machine status"])[1]}`, P + 66, 40);
  font(500, 15); x.fillStyle = T.muted; x.fillText(pick ? `TKR Operations · Tharisa · ${dow(pick)} ${fmt(pick)} · ${one ? one + " shift " + (one === "Day" ? "06:00 – 18:00" : "18:00 – 06:00") : "whole day 06:00 – 06:00"}` : `TKR Operations · Tharisa · last 24 hours to ${dow(today())} ${fmt(today())} ${tOf(now)} · ${ssh} shift`, P + 66, 64);
  x.fillStyle = T.line; x.fillRect(P, 86, W - P * 2, 1);
  const MA = ALL.map(m => mtdSum(m)).reduce((a2, q) => ({ avail: a2.avail + q.avail, down: a2.down + q.down }), { avail: 0, down: 0 }), tiles = [["AVAILABLE", pcOf(pick ? dayT : shT), pick ? (one ? one.toLowerCase() + " shift" : "whole day") : "this shift", T.ok], ["MONTH TO DATE", pcOf(MA), "since 01/" + today().slice(5, 7), T.ok], ...(pick ? (() => { const Q = ALL.map(m => sumOf(m) || { BD: 0, PM: 0 }), nb = Q.filter(q => q.BD > 0).length, np = Q.filter(q => q.PM > 0).length, lb = one ? "this shift" : "this day"; return [["NO BREAKDOWN", `${ALL.length - nb}/${ALL.length}`, lb, T.fg], ["BREAKDOWN", String(nb), lb, nb ? T.bad : T.fg], ["MAINTENANCE", String(np), lb, T.fg]]; })() : [["WORKING", `${cnt("OP") + cnt("SB")}/${ALL.length}`, cnt("SB") ? `${cnt("SB")} refuelling` : "machines", T.fg], ["BREAKDOWN", String(cnt("BD")), "now", cnt("BD") ? T.bad : T.fg], ["MAINTENANCE", String(cnt("PM")), "now", T.fg]])];
  const TW = (W - P * 2 - (tiles.length - 1) * 10) / tiles.length; tiles.forEach(([l, n, sub, col], i) => { const X = P + i * (TW + 10), Y = 102; box(X, Y, TW, 76, 12, T.panel, T.line);
    font(600, 12); x.fillStyle = T.muted; x.fillText(l.split("").join(String.fromCharCode(8202)), X + 14, Y + 24); font(700, 32); x.fillStyle = col; x.fillText(n, X + 14, Y + 62); font(400, 13); x.fillStyle = T.muted; const sw = x.measureText(sub).width; x.fillText(sub, X + TW - 14 - sw, Y + 62); });
  const HC = { OP: ["#1f4d33", "#2e7d4f"], SB: ["#4d4116", "#a8892c"], BD: ["#6b1f19", "#b3402f"], PM: ["#1d3a5f", "#3b6ea8"] };   // same as the hour board
  const block = (m, [sd, h], X, Y, w, hh) => {   // one hour box, split by the real times like the hour board
    const a0 = hStart(sd, h), y0 = a0 + 36e5; if (a0 > now) { x.setLineDash([3, 3]); box(X, Y, w, hh, 6, null, "#333a37"); x.setLineDash([]); return; }
    let v = offAt(m, a0) ? "OFF" : cellVal(sd, m, h); const lim = Math.min(y0, now);
    if ((!v || v === "-") && now < y0 && !offAt(m, a0)) { const c0 = HC[st(m)] || HC.OP;   // the hour running now, not filled in yet: the status it is on, up to this minute
      x.save(); x.beginPath(); x.roundRect(X, Y, w, hh, 6); x.clip(); x.fillStyle = "#262826"; x.fillRect(X, Y, w, hh); x.globalAlpha = .45; x.fillStyle = c0[0]; x.fillRect(X, Y, w, hh); x.globalAlpha = 1; x.fillRect(X, Y, Math.max(3, w * (now - a0) / 36e5), hh); x.restore();
      x.setLineDash([3, 3]); box(X, Y, w, hh, 6, null, c0[1]); x.setLineDash([]); return; }
    if (!v || v === "OFF") { box(X, Y, w, hh, 6, "#262826", "#333"); return; }
    const SG = evSegs(m, a0, lim).filter(g => !(g.a <= a0 && g.b >= lim - 1e3)), base = v === "SB" ? "SB" : "OP", main = SG.length ? base : (HC[v] ? v : "OP");
    x.save(); x.beginPath(); x.roundRect(X, Y, w, hh, 6); x.clip(); x.fillStyle = "#262826"; x.fillRect(X, Y, w, hh);
    if (!SG.length) { x.fillStyle = HC[main][0]; x.fillRect(X, Y, w * (lim - a0) / 36e5, hh); }
    else { const ended = SG.at(-1).b < now - 1e3; x.fillStyle = HC[base][0]; x.fillRect(X, Y, w * ((ended ? y0 : lim) - a0) / 36e5, hh);
      for (const g of SG) { x.fillStyle = (HC[g.t] || HC.BD)[0]; x.fillRect(X + w * (g.a - a0) / 36e5, Y, w * (g.b - g.a) / 36e5, hh); } }
    x.restore(); box(X, Y, w, hh, 6, null, HC[main][1]); };
  { let lx = P; font(500, 13); for (const [k, l] of [["OP", "Operating"], ["BD", "Breakdown"], ["PM", "Planned maintenance"], ["-", "Not filled in"], ["~", "Hour running"], ["", "Hour not reached"]]) {   // colour key
      if (HC[k]) box(lx, 196, 24, 15, 4, HC[k][0], HC[k][1]); else if (k === "-") box(lx, 196, 24, 15, 4, "#262826", "#333"); else if (k === "~") { box(lx, 196, 24, 15, 4, "#1f4d33cc"); x.setLineDash([3, 3]); box(lx, 196, 24, 15, 4, null, "#2e7d4f"); x.setLineDash([]); } else { x.setLineDash([3, 3]); box(lx, 196, 24, 15, 4, null, "#4a524e"); x.setLineDash([]); }
      x.fillStyle = T.muted; x.fillText(l, lx + 30, 208); lx += 30 + x.measureText(l).width + 20; } }
  let y = 228;
  const wrap = (t, w, max) => { const out = []; let ln = ""; for (const wd of String(t).split(/\s+/)) { const t2 = ln ? ln + " " + wd : wd; if (x.measureText(t2).width > w && ln) { out.push(ln); ln = wd; } else ln = t2; } if (ln) out.push(ln);
    if (out.length > max) { out.length = max; out[max - 1] = fit(out[max - 1] + " …", w); } return out; };
  const rowInfo = m => { if (pick) { const q = sumOf(m) || { avail: 0, BD: 0, PM: 0 }, E = (one ? evsIn(m, pick, one) : [...evsIn(m, pick, "Day"), ...evsIn(m, pick, "Night")]).filter(e => e.type === "BD" || e.type === "PM"), t = q.BD ? "BD" : q.PM ? "PM" : "OP";
      const head = `Available ${hm(q.avail)}${q.BD ? " · breakdown " + hm(q.BD) : ""}${q.PM ? " · maintenance " + hm(q.PM) : ""}`; font(400, 13);
      const WL = wrap([...new Set(E.map(e => `${hhmm(e.start)}–${e.end ? hhmm(e.end) : "…"} ${e.reason || ""}`.trim()))].join("; "), SW - 12, 3); return { t, head, WL, PL: [], h: Math.max(RH + 8, 66, 30 + WL.length * 17 + 6) }; }
    const t = offNow(m) ? "OFF" : st(m), dn = ["BD", "PM"].includes(t), why = t !== "OP" ? whyOf(m) : "", sc = dn ? sinceOf(m, t) : null, e = dn ? statusNow(m) : null;   // everything about the machine on its own row
    const h0 = sc ? (now - sc) / 36e5 : 0, out = sc ? (h0 >= 48 ? `out ${Math.floor(h0 / 24)} days` : `out ${hm(h0)} h`) : "";
    const head = `${LBL[t] || t}${sc ? " since " + (ymd(new Date(sc)) !== today() ? fmt(ymd(new Date(sc))).slice(0, 5) : tOf(sc)) : ""}${out ? " · " + out : ""}`;
    font(400, 13); const WL = why ? wrap(why, SW - 12, 3) : [], plan = dn ? [e?.action, e?.owner && "by " + e.owner, e?.eta ? "back " + fmt(e.eta) : "ETA to be confirmed"].filter(Boolean).join(" · ") : "";
    const PL = plan ? wrap(plan, SW - 12, 2) : []; return { t, head, WL, PL, h: Math.max(RH + 8, 66, 30 + (WL.length + PL.length) * 17 + 6) }; };
  for (const g of groups) { const on = g.L.filter(m => !offNow(m)), wk = on.filter(m => ["OP", "SB"].includes(st(m))).length, RI = g.L.map(rowInfo), gh = RI.reduce((a2, r) => a2 + r.h, 0);
    box(P - 14, y, W - (P - 14) * 2, 40 + gh + 2, 12, T.panel, T.line); y += 4;   // each group in its own box: heading and its machines together
    font(700, 13); x.fillStyle = T.gold; x.fillText(g.g.toUpperCase().split("").join(String.fromCharCode(8202)), P, y + 22); const gw = x.measureText(g.g.toUpperCase().split("").join(String.fromCharCode(8202))).width;
    font(500, 13); x.fillStyle = T.muted; const MG = g.L.map(m => mtdSum(m)).reduce((a2, q) => ({ avail: a2.avail + q.avail, down: a2.down + q.down }), { avail: 0, down: 0 }), tt = on.length ? `${wk}/${on.length} working · shift ${pcOf(g.T)} · month ${pcOf(MG)}` : `not on site · month to date ${pcOf(MG)}`; x.fillText(tt, P + Math.max(NW + 0, gw + 16), y + 22);
    if (g === groups[0]) { font(500, 12); x.fillStyle = T.muted; HRL.forEach(([, h], k) => { const l = pad(h % 24); x.fillText(l, HX + k * (HW + HG) + (HW - x.measureText(l).width) / 2, y + 22); }); }
    x.fillStyle = T.line; x.fillRect(P, y + 32, W - P * 2, 1); y += 36;
    g.L.forEach((m, i) => { const r = RI[i], Y = y, t = r.t; if (i) { x.fillStyle = "#222826"; x.fillRect(P, Y, W - P * 2, 1); }
      font(700, 17); x.fillStyle = T.fg; x.fillText(m, P, Y + 26); font(400, 11.5); x.fillStyle = T.muted; x.fillText(fit("Month to date " + pcOf(mtdSum(m)), NW - 8), P, Y + 42); if (svcFlag(m)) { font(700, 11.5); x.fillStyle = "#e0705f"; x.fillText(fit("Service due: " + pmText(m), NW - 8), P, Y + 57); font(400, 11.5); x.fillStyle = T.muted; } else x.fillText(fit("Next service: " + pmText(m), NW - 8), P, Y + 57);   // hours to next maintenance, a hyphen until it is set
      font(500, 14); x.fillStyle = t === "OP" ? T.ok : t === "BD" ? T.bad : t === "PM" ? T.pm : t === "SB" ? T.sb : T.muted; x.fillText(fit(r.head, SW - 12), P + NW, Y + 24);
      let ly = Y + 24; font(400, 13); x.fillStyle = "#d8d3c4"; for (const ln of r.WL) { ly += 17; x.fillText(ln, P + NW, ly); }
      x.fillStyle = T.muted; for (const ln of r.PL) { ly += 17; x.fillText(ln, P + NW, ly); }
      HRL.forEach((sl, k) => block(m, sl, HX + k * (HW + HG), Y + 6, HW, RH - 12)); y += r.h; });
    y += 14; }
  const H2 = Math.min(H, y + 70), c2 = document.createElement("canvas"); c2.width = W; c2.height = H2; const x2 = c2.getContext("2d"); x2.drawImage(c, 0, 0);   // trim to what was drawn
  x2.fillStyle = "#2d3431"; x2.fillRect(P, H2 - 54, W - P * 2, 1); x2.font = `400 14px "Inter","Segoe UI",Arial,sans-serif`; x2.fillStyle = "#a2a8a1"; x2.fillText("Live dashboard: protea98.github.io/tkr-operations/control", P, H2 - 20);
  const nm = `${me?.name || ""}`; if (nm) { const t2 = "Controller: " + nm; x2.fillText(t2, W - P - x2.measureText(t2).width, H2 - 20); }
  return c2; }
async function showPicture(text, view = "one") {
  document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "dialog");
  const tabsP = "";   // one picture, sections in Eddie's categories
  if (view === "cem" && !cemBuses().length && false) { const B = fleet().flatMap(([g, L]) => /bus/i.test(g) ? L : []);   // which bus works for Cementation: picked once, kept for everyone
    d.innerHTML = `<div style="max-width:620px;width:100%"><div class="big">Cementation bus</div>${tabsP}<p>Tick the bus (or buses) that work for Cementation. This is saved for every PC.</p><div class="row" style="gap:10px;flex-wrap:wrap">${B.map(m => `<label style="display:flex;gap:6px;align-items:center"><input type="checkbox" value="${esc(m)}"> ${esc(m)}</label>`).join("")}</div>
      <div class="row" style="margin-top:12px;gap:6px"><button class="primary" data-pcem="1" style="flex:1">Save and show the picture</button><button class="ghost" data-p="x" style="flex:1">Close</button></div></div>`;
    d.onclick = async e => { const b = e.target.closest("button"); if (!b) { if (e.target === d) d.remove(); return; } if (b.dataset.pv) { showPicture(text, b.dataset.pv); return; } if (b.dataset.p === "x") { d.remove(); return; }
      if (b.dataset.pcem) { const cem = [...d.querySelectorAll("input:checked")].map(i => i.value); if (!cem.length) { toast("Tick at least one bus."); return; }
        try { await put({ ...(byId("views") || { id: "views", kind: "views", ym: "setup" }), cem }, `Cementation bus set: ${cem.join(", ")}`); } catch { toast("Only the controller on duty or an admin can set this."); return; } showPicture(text, "cem"); } };
    document.body.appendChild(d); return; }
  const c = await statusPicture(view), url = c.toDataURL("image/jpeg", 0.9);
  const name = `TKR_${(PIC_VIEWS.find(q => q[0] === view) || [, "New Control"])[1].replace(/\s+/g, "_")}_${(picDay || dashDay) && (picDay || dashDay) < today() ? (picDay || dashDay) + (picDay && picSh ? "_" + picSh.toLowerCase() + "_shift" : "_whole_day") : today() + "_" + tOf(Date.now()).replace(":", "")}.jpg`;
  d.innerHTML = `<div style="max-width:620px;width:100%"><div class="big">Status picture</div>${tabsP}${view === "cem" ? `<p class="muted" style="margin:0 0 8px">Cementation bus: ${cemBuses().map(esc).join(", ")}</p>` : ""}<img src="${url}" alt="Machine status picture" style="width:100%;border-radius:10px;border:1px solid #333;max-height:60vh;object-fit:contain;background:#121413">
    <div class="row" style="margin-top:10px;gap:6px"><button class="primary" data-p="share" style="flex:1">Send to WhatsApp</button><button data-p="dl" style="flex:1">Download picture</button><button data-p="text" style="flex:1">Copy message text</button><button class="ghost" data-p="x" style="flex:1">Close</button></div></div>`;
  d.onclick = async e => { const b = e.target.closest("button"); if (!b) { if (e.target === d) d.remove(); return; } if (b.dataset.pv) { showPicture(text, b.dataset.pv); return; }
    if (b.dataset.pcemreset) { try { await put({ ...(byId("views") || { id: "views", kind: "views", ym: "setup" }), cem: [] }); } catch { toast("Only the controller on duty or an admin can change this."); return; } showPicture(text, "cem"); return; }
    const blob = await new Promise(r => c.toBlob(r, "image/jpeg", 0.9));
    if (b.dataset.p === "share") { const f = new File([blob], name, { type: "image/jpeg" }); if (navigator.canShare?.({ files: [f] })) { try { await navigator.share({ files: [f], text: "Live dashboard: https://protea98.github.io/tkr-operations/control/" }); } catch {} } else { const { deliver } = await import("../lib/deliver.js"); deliver(blob, name); toast("Picture downloaded. Attach it in WhatsApp."); } }
    if (b.dataset.p === "dl") { const { deliver } = await import("../lib/deliver.js"); deliver(blob, name); }
    if (b.dataset.p === "text") { try { await navigator.clipboard.writeText(text); toast("Message text copied."); } catch { toast("Couldn't copy."); } }
    if (b.dataset.p === "x") d.remove(); };
  document.body.appendChild(d); }
function showMessage(text) {
  document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "dialog");
  d.innerHTML = `<div style="max-width:620px"><div class="big">Shift message</div><textarea class="msg" style="width:100%;min-height:300px;font-size:14px">${esc(text)}</textarea>
    <div class="row" style="margin-top:8px"><button class="primary" data-m="copy" style="flex:1">Copy</button><button data-m="wa" style="flex:1">Open WhatsApp</button><button class="ghost" data-m="x" style="flex:1">Close</button></div></div>`;
  d.onclick = async e => { const b = e.target.closest("button"); if (!b) { if (e.target === d) d.remove(); return; } const t = d.querySelector("textarea").value;
    if (b.dataset.m === "copy") { try { await navigator.clipboard.writeText(t); toast("Copied. Paste it in WhatsApp."); } catch { d.querySelector("textarea").select(); document.execCommand("copy"); toast("Copied."); } }
    if (b.dataset.m === "wa") window.open("https://wa.me/?text=" + encodeURIComponent(t), "_blank", "noopener");
    if (b.dataset.m === "x") d.remove(); };
  document.body.appendChild(d);
}
function daySheet(d) {
  const day = byId("day_" + d) || {}, logs = R("log").filter(l => l.date === d).sort((x, y) => x.at - y.at), last = logs[logs.length - 1];
  const get = item => byId(chkKey(d, item)) || {}, opt = v => ["", "✓", "✗"].map(o => `<option ${o === (v || "") ? "selected" : ""}>${o}</option>`).join("");
  const hours = []; for (let h = 6; h < 30; h++) hours.push(h % 24);
  const hourLog = hours.map(h => { const st = toMs((h < 6 ? addDays(d, 1) : d) + `T${pad(h)}:00`), L = logs.filter(l => l.at >= st && l.at < st + 36e5); return [h, L]; });
  return `<form id="fDay" data-date="${d}" autocomplete="off"><div class="xlhead"><b>Control Room Capture – ${parse(d).getDate()} ${MONTHS[+d.slice(5, 7) - 1]} ${d.slice(0, 4)}</b><span>TKR OPERATIONS · THARISA MINE</span><small>Day shift 06:00 to 18:00 · Night shift 18:00 to 06:00</small></div>
    <div class="xlinfo"><label>Date <input value="${fmt(d)}" readonly></label><label>Day controller <input name="dayCtl" value="${esc(day.dayCtl || "")}" placeholder="${esc((me?.name || ""))}"></label><label>Night controller <input name="nightCtl" value="${esc(day.nightCtl || "")}" placeholder="${esc((me?.name || ""))}"></label>
      <label>Last update <input value="${last ? new Date(last.at).toTimeString().slice(0, 5) : ""}" readonly></label><label>Next update <input value="${last ? new Date(last.at + 36e5).toTimeString().slice(0, 5) : ""}" readonly></label>
      <label>Status <input value="${d !== today() ? "" : !last ? "Not started" : Date.now() - last.at > 36e5 ? "Update due" : "Up to date"}" readonly></label></div>
    ${shiftTable(d, "Day")}${shiftTable(d, "Night")}
    <div class="xlband">24-hour availability summary per machine</div>
    <div class="xlwrap"><table class="xl"><thead><tr><th>Group</th><th>Machine</th><th>Available hrs</th><th>Breakdown hrs</th><th>Planned maint. hrs</th><th>Down hrs</th><th>Total hrs</th><th>Availability %</th></tr></thead><tbody>
      ${fleet().map(([g, L]) => L.map((mc, i) => { const s = daySum(mc, d); return `<tr>${i ? "" : `<td rowspan="${L.length}" class="grpc">${esc(g)}</td>`}<td class="lt"><b>${esc(mc)}</b></td>${s ? `<td>${n2(s.avail)}</td><td class="${s.BD ? "hot" : ""}">${n2(s.BD)}</td><td>${n2(s.PM)}</td><td>${n2(s.down)}</td><td>${n2(s.avail + s.down)}</td><td><b>${s.pct == null ? "" : Math.round(s.pct * 100) + "%"}</b></td>` : '<td colspan="6"></td>'}</tr>`; }).join("")).join("")}</tbody></table></div>
    <div class="xlband">Hourly update log <small>(fills in by itself every time something is saved)</small></div>
    <div class="xlwrap"><table class="xl"><thead><tr><th>Hour</th><th>Updated</th><th>Time done</th><th>Controller</th><th>Notes</th></tr></thead><tbody>
      ${hourLog.map(([h, L]) => `<tr><td>${pad(h)}:00–${pad((h + 1) % 24)}:00</td><td class="${L.length ? "okc" : ""}">${L.length ? "✓" : ""}</td><td>${L[0] ? new Date(L[0].at).toTimeString().slice(0, 5) : ""}</td><td>${esc([...new Set(L.map(l => l.by))].join(", "))}</td><td class="nt">${esc(L.map(l => l.what).slice(0, 3).join(" · "))}${L.length > 3 ? ` · +${L.length - 3} more` : ""}</td></tr>`).join("")}
      <tr class="gt"><td>Hours updated</td><td colspan="4">${hourLog.filter(([, L]) => L.length).length} of 24</td></tr></tbody></table></div>
    <div class="xlband">Data and documents</div>
    <div class="xlwrap"><table class="xl"><thead><tr><th>Section</th><th>Item</th>${COLS.map(c => `<th>${c}</th>`).join("")}<th>Time updated</th><th>Updated by</th><th>Comments</th></tr></thead><tbody>
      ${CHECK.map(([sec, items]) => items.map((it, i) => { const c = get(it); return `<tr data-item="${esc(it)}">${i ? "" : `<td rowspan="${items.length}" class="grpc">${esc(sec)}</td>`}<td class="lt">${esc(it)}</td>${COLS.map(k => lockedV(c, k) ? `<td class="lk" data-lockf="${esc(c.id)}|${k}"><span class="lkv">${c[k]}</span></td>` : `<td><select data-c="${k}" class="tk">${opt(c[k])}</select></td>`).join("")}<td>${c.editedAt ? new Date(c.editedAt).toTimeString().slice(0, 5) : ""}</td><td>${esc(c.by || "")}</td><td>${lockedV(c, "comment") ? `<input class="lk" readonly data-lockf="${esc(c.id)}|comment" value="${esc(c.comment)}">` : `<input data-c="comment" value="${esc(c.comment || "")}">`}</td></tr>`; }).join("")).join("")}
      <tr class="gt"><td colspan="2">Captured</td>${COLS.map(k => `<td>${CHECK.flatMap(([, i]) => i).filter(it => get(it)[k] === "✓").length} of ${CHECK.flatMap(([, i]) => i).length}</td>`).join("")}<td colspan="3"></td></tr></tbody></table></div></form>`;
}
async function saveShift(sh, upload = true) {
  const f = $("fDay"); if (!f) return; const d = f.dataset.date; setTimeout(clearUndo, 0);
  const dayR = recs.find(r => r.id === "day_" + d) || { id: "day_" + d, kind: "day", ym: d.slice(0, 7), date: d };
  const ctl = { dayCtl: f.elements.dayCtl.value.trim() || (sh === "Day" ? me.name : dayR.dayCtl || ""), nightCtl: f.elements.nightCtl.value.trim() || (sh === "Night" ? me.name : dayR.nightCtl || "") };
  if (ctl.dayCtl !== (dayR.dayCtl || "") || ctl.nightCtl !== (dayR.nightCtl || "")) await put({ ...dayR, ...ctl }, `Controllers: day ${ctl.dayCtl || "–"}, night ${ctl.nightCtl || "–"}`);
  const n = R("log").filter(l => l.date === d).length;
  await put({ id: "log_" + uid(), kind: "log", ym: d.slice(0, 7), date: d, at: Date.now(), shiftSave: sh, what: upload ? `Saved and uploaded the ${sh.toLowerCase()} shift sheet` : `Saved the ${sh.toLowerCase()} shift sheet` });
  if (!upload) { render(); popupMsg("Saved", `${sh} shift, ${dow(d)} ${fmt(d)}: saved on this PC. Tap Save and upload at the end of the shift.`); return; }
  let up = false; if (navigator.onLine) { await syncNow(false); up = !waiting(); }
  render();
  popupMsg(up ? "Saved and uploaded" : "Saved on this PC", `${sh} shift, ${dow(d)} ${fmt(d)}: ${n} updates on this sheet.` + (up ? " Everyone in the TKR app can see it now." : " It uploads by itself as soon as this PC has signal."));
}
function popupMsg(title, text) {
  document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "alertdialog");
  d.innerHTML = `<div><div class="big"><i>✓</i>${esc(title)}</div><p>${esc(text)}</p><button class="primary">OK</button></div>`; d.onclick = e => { if (e.target.closest("button") || e.target === d) d.remove(); };
  document.body.appendChild(d); d.querySelector("button").focus();
}

/* ---------- log / change an event ---------- */
function evForm(e = {}, machine = "") {
  const M = fleet().flatMap(([, L]) => L), isNew = !e.id, open = machine ? statusNow(machine) : null;
  if (isNew && open) { e = open; }                                 // the machine is already down: open that event to close or change it
  const st = e.start || nowLocal(), en = e.end || "", lk = !!e.id && !me.admin && ["machine", "type", "start", "end", "reason"].some(f => lockedV(e, f));
  return `<form id="fEv" class="card" autocomplete="off" style="max-width:640px;margin:0 auto">
    ${lk ? `<div class="notice warn" style="margin-bottom:10px">Logged by <b>${esc(e.by)}</b> on an earlier shift, so it is locked.${e.end ? "" : " You can still log <b>Back up</b>."} Anything left empty you can fill in. A change to what was already filled in goes to the admin for approval.</div>` : ""}
    ${!isNew || open ? `<div class="info">${esc(e.machine)} is logged as <b>${TYPES[e.type]}</b> since ${fmt(st.slice(0, 10))} ${hhmm(st)}.${e.end ? "" : " Tap <b>Back up now</b> when it works again."}</div>` : ""}
    <input type="hidden" name="eid" value="${esc(e.id || "")}">
    <label>Machine <select name="machine" required>${M.map(m => `<option ${m === (e.machine || machine) ? "selected" : ""}>${esc(m)}</option>`).join("")}</select></label>
    <div style="margin-top:12px"><span class="muted" style="font-size:12px;letter-spacing:1px;text-transform:uppercase;font-weight:600">What happened</span><div class="seg" style="margin-top:6px">${Object.entries(TYPES).filter(([k]) => k !== "SB" || e.type === "SB").map(([k, t]) => `<label><input type="radio" name="type" value="${k}" ${k === (e.type || "BD") ? "checked" : ""}>${t}</label>`).join("")}</div></div>
    <div class="grid" style="margin-top:12px"><label>Started (exact time) <input type="datetime-local" name="start" value="${st}" required>
        <span class="row" style="gap:6px;margin-top:6px"><button type="button" class="sm" data-tnow="start">Now</button></span></label>
      <label>Ended (empty = still going) <input type="datetime-local" name="end" value="${en}">
        <span class="row" style="gap:6px;margin-top:6px"><button type="button" class="sm" data-tnow="end">Now</button><button type="button" class="sm ghost" data-tnow="clear">Still going (no end time)</button></span></label></div>
    <label style="display:block;margin-top:12px">Reason / what happened <input name="reason" value="${esc(e.reason || "")}" placeholder="e.g. hydraulic pipe burst"></label>
    <div class="grid" style="margin-top:12px"><label>Action being taken <input name="action" value="${esc(e.action || "")}" placeholder="e.g. waiting for part, at OEM, fitter on site"></label>
      <label>Who is responsible <input name="owner" value="${esc(e.owner || "")}" placeholder="e.g. fitter / supplier name"></label>
      <label>Expected back (ETA) <input type="date" name="eta" value="${esc(e.eta || "")}"></label></div>
    ${lk ? `<label style="display:block;margin-top:12px">Why must it change? (for the admin) <input name="why" placeholder="e.g. wrong time typed"></label>` : ""}
    <div class="formbar" style="display:flex;gap:8px;flex-wrap:wrap;margin-top:16px">${e.id && !e.end ? `<button type="button" class="primary" data-up="${e.id}" style="flex:1 1 200px;min-height:52px">Back up now (${new Date(Date.now()).toTimeString().slice(0, 5)})</button>` : ""}
      <button class="${e.id && !e.end ? "" : "primary"}" style="flex:1 1 200px;min-height:52px">Save</button>${e.id ? `<button type="button" class="danger" data-delev="${e.id}">${lk && evLocked(e) ? "Ask admin to delete" : "Delete"}</button>` : ""}</div></form>`;
}
function openEv(html, title) {
  document.getElementById("evPanel")?.remove();
  const ov = document.createElement("div"); ov.id = "evPanel"; ov.className = "sheet"; ov.setAttribute("role", "dialog");
  ov.innerHTML = `<div class="sheet-bar"><button type="button" class="back" data-x>‹ Back</button><b>${title}</b></div><div class="sheet-body">${html}</div>`;
  document.body.appendChild(ov); document.body.classList.add("noscroll");
  ov.addEventListener("click", clickH); ov.addEventListener("submit", e => track(submitH(e))); ov.addEventListener("change", e => track(changeH(e)));
}
const closeEv = () => { document.getElementById("evPanel")?.remove(); if (!document.querySelector(".sheet:not([hidden])")) document.body.classList.remove("noscroll"); };
async function backUp(id) {
  const e = recs.find(r => r.id === id); if (!e) return;
  await put({ ...e, end: nowLocal(), endBy: me.name }, `${e.machine} back up (${TYPES[e.type]} from ${hhmm(e.start)})`);
  closeEv(); render(); toast(`${e.machine} is back up at ${new Date(Date.now()).toTimeString().slice(0, 5)}. Saved.`);
}

/* ---------- sessions: log in, log out ---------- */
let admApp = null;
/* one controller signed in at a time: the "duty" record says who, on which PC, when they signed in and when they last did something. The same controller can sign in anywhere;
   another controller can only take over after 2 hours with nothing done, or 15 minutes after that PC went off. Admins sign in any time and never take the duty. */

let devId = ""; try { devId = localStorage.getItem("tkr-ctl-dev") || ""; if (!devId) { devId = "d_" + uid(); localStorage.setItem("tkr-ctl-dev", devId); } } catch { devId = "d_" + uid(); }
const dutyRec = () => byId("duty");
const dutyLive = () => { const x = dutyRec(); return x && x.sid && !x.admin && Date.now() - (x.at || 0) < 15 * 6e4 ? x : null; };   // an admin never holds the duty: controllers can always sign in
let lastAct = Date.now(); for (const t of ["pointerdown", "keydown"]) addEventListener(t, () => { lastAct = Date.now(); }, { passive: true, capture: true });
const idleOf = x => Date.now() - Math.max(x.act || x.since || 0, x.since || 0);   // how long the controller on duty has done nothing
async function setDuty(on) { if (me?.admin || MNT) return;   // signing in on the Maintenance page never takes the duty from New Control PC
  const old = dutyRec(); if (on) await put({ ...(old || {}), id: "duty", kind: "duty", ym: "setup", user: me.id, name: me.name, sid: me.sid, since: me.start, act: lastAct, dev: devId, admin: !!me.admin, at: Date.now(), deleted: false });
  else if (old && old.sid === me?.sid) await put({ ...old, sid: "", at: 0 }); syncSoon(); }
function dutyCheck() { const x = dutyLive(); if (!me || !x || x.sid === me.sid) return;
  if (me.admin) return;
  if ((x.since || 0) < me.start) { setDuty(true); return; }   // an older sign-in (a PC that was switched off): this PC is the newest, it keeps the duty   // admins sign in beside the controller on duty and are never signed out by them
  const who = x.name; keepDraft(me.name); me = null; metaSet("me", null).catch(() => {}); clearUndo().catch(() => {}); pinFor = null; tab = "now"; closeEv(); render();
  popupMsg("Signed out", `${esc(who)} is now on duty in New Control${x.admin ? " (admin)" : ""}. Only one person can be signed in at a time, so this PC was signed out.`); }
setInterval(() => { if (me && dutyRec()?.sid === me.sid) setDuty(true); }, 2 * 6e4);
async function startSession(u) {
  const x = dutyLive(); if (x && x.user !== u.id && !u.admin && idleOf(x) < 2 * 36e5) { const t = new Date(Math.max(x.act || 0, x.since || 0)); popupMsg("Another controller is signed in", `${esc(x.name)} is signed in to New Control on another PC and was last busy at ${t.toTimeString().slice(0, 5)}. Only one controller can be signed in at a time: ask ${esc(x.name)} to log out, or sign in after ${new Date(t.getTime() + 2 * 36e5).toTimeString().slice(0, 5)} (2 hours with nothing done) and this sign-in takes over.`); return false; }
  const sid = "s_" + uid(), start = Date.now(); me = { ...u, sid, start }; await metaSet("me", { id: u.id, admin: !!u.admin, sid, start, until: start + (u.admin ? 12 : 14) * 36e5 });
  await setDuty(true); setTimeout(restoreDraft, 400); return true; }
/* logging out, or being signed out, never loses work: the box being typed in is saved, every save still running is finished, an open form is saved,
   and a form that can't be saved yet (for example a time still missing) is kept on this PC and opened again at the next sign-in */
const DRAFT_KEY = "tkr-ctl-draft", pend = new Set();
const track = pr => { pend.add(pr); pr.finally(() => pend.delete(pr)).catch(() => {}); return pr; };
function formDirty(f) { return [...f.elements].some(e => e.type === "checkbox" || e.type === "radio" ? e.checked !== e.defaultChecked : e.tagName === "SELECT" ? [...e.options].some(o => o.selected !== o.defaultSelected) : e.type !== "file" && e.type !== "hidden" && "value" in e && e.value !== e.defaultValue); }
function keepDraft(who) { const p = $("evPanel"), f = p?.querySelector("form"); if (!f || !formDirty(f)) return false;
  for (const e of f.elements) { if (e.type === "checkbox" || e.type === "radio") e.toggleAttribute("checked", e.checked); else if (e.tagName === "SELECT") [...e.options].forEach(o => o.toggleAttribute("selected", o.selected)); else if (e.tagName === "TEXTAREA") e.textContent = e.value; else if (e.type !== "file") e.setAttribute("value", e.value); }
  try { localStorage.setItem(DRAFT_KEY, JSON.stringify({ who, at: Date.now(), title: p.querySelector(".sheet-bar b")?.textContent || "", html: p.querySelector(".sheet-body").innerHTML })); return true; } catch { return false; } }
async function flushWork() { const a = document.activeElement; if (a && a !== document.body && a.blur) a.blur();
  await new Promise(r => setTimeout(r, 150)); await Promise.allSettled([...pend]);
  const p = $("evPanel"), f = p?.querySelector("form"); if (!f || !formDirty(f)) return "";
  if (!f.checkValidity()) return keepDraft(me?.name || "") ? "kept" : "";   // a required box still empty: keep it for later rather than save half an entry
  try { await submitH({ target: f, preventDefault() {} }); } catch {} await Promise.allSettled([...pend]);
  if ($("evPanel")?.querySelector("form") !== f) return "saved";
  return keepDraft(me?.name || "") ? "kept" : ""; }
function restoreDraft() { let x = null; try { x = JSON.parse(localStorage.getItem(DRAFT_KEY) || "null"); localStorage.removeItem(DRAFT_KEY); } catch {} if (!x || !x.html || Date.now() - x.at > 3 * 864e5) return;
  openEv(x.html, x.title || "Not saved yet"); popupMsg("A form was not saved yet", `${x.who ? esc(x.who) + " was" : "Someone was"} filling this in when they were signed out (${new Date(x.at).toTimeString().slice(0, 5)}). Check it and tap Save, or tap Back to leave it.`); }
window.addEventListener("pagehide", () => { if (me) { const a = document.activeElement; if (a && a !== document.body && a.blur) a.blur(); keepDraft(me.name); } });
let loggingOut = false;
async function logout(swap) {
  if (!me || loggingOut) return; loggingOut = true; try { await logout1(swap); } finally { loggingOut = false; } }
async function logout1(swap) {
  if (!me.admin && !confirm(`${swap ? "Change controller: l" : "L"}og out ${me.name} and end your shift?\n\nYour entries are saved and turn grey (locked). Hour boxes you left empty stay open for the next controller. To change a locked entry later, ask the admin.`)) return;
  const fw = await flushWork();
  await put({ id: "log_" + uid(), kind: "log", ym: today().slice(0, 7), date: today(), at: Date.now(), what: `${me.name} logged out${me.admin ? "" : " – end of shift"}` });
  await setDuty(false); me = null; pinFor = null; adminStep = ""; addingMe = false; closeEv(); closeSheet(app); await metaSet("me", null); await clearUndo(); tab = "now"; sheetSel = ""; render(); scrollTo(0, 0);
  toast(fw === "kept" ? "Logged out. Your open form wasn't finished, so it is kept and opens again at the next sign-in." : swap ? "Logged out. Everything is saved. The next controller taps their name, or Add yourself." : "Logged out. Everything is saved on this PC."); syncNow(false);
}

/* ---------- change requests: locked entries change only once the admin approves ---------- */
const evTxt = e => `${e.machine} ${TYPES[e.type] || ""} ${e.start ? fmt(e.start.slice(0, 10)).slice(0, 5) + " " + hhmm(e.start) : ""}–${e.end ? hhmm(e.end) : "still going"}${e.reason ? " · " + e.reason : ""}`;
const FLAB = { done: "done", comment: "comment", collector: "collector", notes: "notes" };
function reqTarget(t) {
  if (t.type === "cell") return { what: `${t.mc} · ${hLabel(t.h)} · ${dow(t.d)} ${fmt(t.d)}`, now: cellsOf(t.d, t.mc)[t.h] || "", opts: ["", "OP", "SB", "BD", "PM"] };
  const r = recs.find(x => x.id === t.id) || {}, f = t.field;
  const what = r.kind === "chk" ? `${r.item} · ${FLAB[f] || f} · ${fmt(r.date)}` : r.kind === "inv" ? `${r.svc} – ${r.doc} · ${monthName(r.ym)}` : `${r.item} · ${FLAB[f] || f} · ${monthName(r.ym || today().slice(0, 7))}`;
  return { what, now: r[f] || "", opts: [...COLS, "done"].includes(f) ? ["", "✓", "✗"] : null };
}
function reqForm(t) {
  const x = reqTarget(t), r = t.type === "cell" ? recs.find(q => q.id === `hr_${t.d}_${t.mc}`) : recs.find(q => q.id === t.id);
  return `<form id="fReq" class="card" autocomplete="off" style="max-width:520px;margin:0 auto"><input type="hidden" name="t" value="${esc(JSON.stringify(t))}">
    <div class="notice warn" style="margin-bottom:12px">Filled in by <b>${esc(r?.by || "an earlier controller")}</b> on an earlier shift, so it is locked. The admin approves or declines the change.</div>
    <p style="margin-top:0"><b>${esc(x.what)}</b><br>Now: <b>${esc(x.now || "empty")}</b></p>
    <label>Change to ${x.opts ? `<select name="to">${x.opts.map(o => `<option value="${o}" ${o === x.now ? "selected" : ""}>${o || "(empty)"}</option>`).join("")}</select>` : `<input name="to" value="${esc(x.now)}">`}</label>
    <label style="display:block;margin-top:12px">Why must it change? <input name="why" required placeholder="e.g. picked the wrong hour"></label>
    <button class="primary" style="width:100%;min-height:52px;margin-top:14px">Send to the admin</button></form>`;
}
async function addReq(o) {
  await put({ id: "req_" + uid(), kind: "req", ym: today().slice(0, 7), date: today(), status: "pending", askedBy: me.name, askedAt: Date.now(), ...o }, `Asked the admin: ${o.what}: ${o.fromTxt} → ${o.toTxt}`);
  closeEv(); render(); popupMsg("Sent to the admin", "The admin sees the request under Change requests. Once it is approved the change shows here by itself (when the PC has signal).");
}
async function decide(id, ok) {
  const q = recs.find(r => r.id === id); if (!q || q.status !== "pending") return;
  if (ok) { const t = q.target;
    if (t.type === "cell") await setCell(t.d, t.mc, t.h, q.to);
    else if (t.type === "ev") { const e = recs.find(r => r.id === t.id); if (e) await put(q.del ? { ...e, deleted: true } : { ...e, ...q.to, group: groupOf(q.to.machine) }, `Admin approved: ${q.what} → ${q.toTxt}`); }
    else { const r = recs.find(x => x.id === t.id); if (r) await put({ ...r, [t.field]: q.to }, `Admin approved: ${q.what} → ${q.toTxt}`); } }
  await put({ ...q, status: ok ? "approved" : "declined", decidedBy: me.name, decidedAt: Date.now() });
  render(); toast(ok ? "Approved. The change is made." : "Declined.");
}
function reqView() {
  const PU = pendingUsers(), puCard = !PU.length ? "" : `<section class="card" style="border:2px solid var(--gold)"><h2>New controllers waiting (${PU.length})</h2><div class="res">${PU.map(u => `<div class="ri"><div class="rt"><b>${esc(u.name)}</b><small>asked ${fmt(ymd(new Date(u.addedAt)))} ${tOf(u.addedAt)}</small></div>${me.admin ? `<div class="row" style="gap:6px"><button class="sm primary" data-uok="${u.id}">Approve</button><button class="sm danger" data-uno="${u.id}">Decline</button></div>` : '<span class="muted">waiting for the admin</span>'}</div>`).join("")}</div></section>`;
  const admCard = !me.admin ? "" : `<section class="card"><h2>Admin PINs</h2><div class="res">${ADMINS.filter(a => a.id !== me.id).map(a => `<div class="ri"><div class="rt"><b>${a.name}</b><small>${admPin(a.id) ? "PIN set" : "no PIN yet – chooses one at first sign-in"}</small></div><button class="sm ghost" data-admreset="${a.id}">${admPin(a.id) ? "Reset PIN" : "Give a setup code"}</button></div>`).join("")}</div><p class="muted" style="margin:8px 0 0">Only Muneer and Amogelang can be admins. A new or forgotten admin PIN needs a one-time setup code from the other admin.</p></section>`;
  const Q = R("req").sort((a, b) => (a.status === "pending" ? 0 : 1) - (b.status === "pending" ? 0 : 1) || b.askedAt - a.askedAt), P = Q.filter(q => q.status === "pending");
  const when = t => `${fmt(ymd(new Date(t))).slice(0, 5)} ${new Date(t).toTimeString().slice(0, 5)}`;
  return pageHead("New Control", "Change requests", `${P.length} waiting`, "", me.admin ? "Changes asked for entries from an earlier shift. Approve makes the change; decline leaves it as it is." : "Grey boxes were filled in on an earlier shift and are locked. Tap a grey box to ask the admin to change it.")
    + puCard + admCard + `<div class="res">${Q.map(q => `<div class="ri" style="flex-wrap:wrap"><div class="rt"><b>${esc(q.what)}</b><small>${esc(q.fromTxt)} → <b>${esc(q.toTxt)}</b></small><small>Why: ${esc(q.why)}</small><small class="muted">asked by ${esc(q.askedBy)} ${when(q.askedAt)}${q.decidedBy ? ` · ${q.status} by ${esc(q.decidedBy)} ${when(q.decidedAt)}` : ""}</small></div>
      ${q.status === "pending" ? (me.admin ? `<div class="row" style="gap:6px"><button class="sm primary" data-appr="${q.id}">Approve</button><button class="sm danger" data-decl="${q.id}">Decline</button></div>` : '<span class="tag SB">WAITING</span>') : `<span class="tag ${q.status === "approved" ? "OP" : "BD"}">${q.status.toUpperCase()}</span>`}</div>`).join("") || '<p class="muted">No change requests.</p>'}</div>`;
}

/* ---------- add / remove a machine ---------- */
async function addMachine(gi, raw) {
  const v = normName(raw); if (!v) { toast("Type the machine number."); return false; }   // TRK021 or tkr 21 becomes TKR021
  const G = fleet().map(([g, L]) => [g, [...L]]); if (G.some(([, L]) => L.includes(v))) { toast(v + " is already on the list."); return false; }
  G[gi][1].push(v); await put({ id: "fleet", kind: "fleet", ym: "setup", groups: G }, `Added machine ${v} to ${G[gi][0]}`); toast(v + " added."); return true;
}
async function removeMachine(m) { const G = fleet().map(([g, L]) => [g, L.filter(x => x !== m)]); await put({ id: "fleet", kind: "fleet", ym: "setup", groups: G }, `Removed machine ${m}`); }
function siteForm(gi) {
  const [g, L] = fleet()[gi], c = curShift(), [d, sh] = c.key.split("|"), st = toMs(d + (sh === "Day" ? "T06:00" : "T18:00"));
  return `<form id="fSite" class="card" autocomplete="off" style="max-width:520px;margin:0 auto"><p class="muted" style="margin-top:0">A machine that is not on site is left out of the availability, the board, the shift message and the documents check, from the time you pick. Its hours stay as they were.</p>
    <div class="res">${L.map(m => { const off = offNow(m); return `<div class="ri"><div class="rt"><b>${esc(m)}</b><small>${off ? '<span style="color:var(--gold);font-weight:600">Not on site</span>' : "On site"}</small></div><button type="button" class="sm ${off ? "primary" : ""}" data-site="${esc(m)}|${off ? "on" : "off"}">${off ? "Back on site" : "Not on site"}</button></div>`; }).join("")}</div>
    <label style="margin-top:12px">From <input type="datetime-local" name="from" value="${isoOf(st)}" max="${nowLocal()}"></label>
    <p class="muted" style="margin:6px 0 0">Starts at the beginning of this shift. Pick an earlier date if the machine left site before today.</p></form>`;
}
async function setSite(m, off, fromMs) {
  const r = structuredClone(siteRec()), P = r.off[m] = r.off[m] || [];
  if (off) { if (offAt(m, fromMs)) return; P.push({ from: fromMs, to: null }); }
  else { const o = P.find(p => !p.to); if (o) o.to = Math.max(o.from, fromMs); }
  await put(r, `${m}: ${off ? "not on site" : "back on site"} from ${fmt(ymd(new Date(fromMs)))} ${tOf(fromMs)}`); }
function machForm(gi, mode) {
  const [g, L] = fleet()[gi];
  return `<form id="fMach" data-gi="${gi}" data-mode="${mode}" class="card" autocomplete="off" style="max-width:440px;margin:0 auto">${mode === "add"
    ? `<label>New machine in ${esc(g)} <input name="m" required autocapitalize="characters" placeholder="e.g. ${esc(L[0] || "TDR020")}"></label><button class="primary" style="width:100%;min-height:52px;margin-top:14px">Add machine</button>`
    : `<label>Machine to take off ${esc(g)} <select name="m">${L.map(m => `<option>${esc(m)}</option>`).join("")}</select></label><p class="muted">Its logged times are kept.</p><button class="danger" style="width:100%;min-height:52px">Remove machine</button>`}</form>`;
}

/* ---------- breakdown email: optional, the controller chooses who gets it ---------- */
let askMail = false;
const cleanMails = v => [...new Set(String(v || "").split(/[\s,;]+/).map(x => x.trim().toLowerCase()).filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)))].join(", ");
const mailList = () => [...new Set([...(me?.mailTo || "").split(", "), ...R("user").flatMap(u => (u.mailTo || "").split(", "))].filter(Boolean))];
function mailToView() {
  return pageHead("New Control", `Welcome, ${esc(me.name.split(" ")[0])}`, "", "", "Optional: who must get an email when you log a breakdown? Leave it empty if nobody.")
    + `<form id="fMailTo" class="card" style="max-width:560px" autocomplete="off"><label>Email addresses (separate with a comma) <textarea name="to" rows="2" placeholder="e.g. workshop@tkroperations.com, godfrey@tkroperations.com">${esc(me.mailTo || "")}</textarea></label>
      ${mailList().length ? `<p class="muted">Used on this PC before: ${esc(mailList().join(", "))}</p>` : ""}
      <div class="row" style="margin-top:12px"><button class="primary" style="flex:1;min-height:50px">Save and start the shift</button><button type="button" class="ghost" id="skipMail">Skip</button></div></form>`;
}
function mailForm(e) {
  const mine = (me?.mailTo || "").split(", ").filter(Boolean), L = mailList();
  const subj = `Breakdown: ${e.machine} (${groupOf(e.machine)}) down at ${hhmm(e.start)} on ${fmt(e.start.slice(0, 10))}`;
  const body = `Machine: ${e.machine} (${groupOf(e.machine)})\nWhat: ${TYPES[e.type]}\nDown at: ${fmt(e.start.slice(0, 10))} ${hhmm(e.start)}\nBack up: ${e.end ? fmt(e.end.slice(0, 10)) + " " + hhmm(e.end) : "still down"}\nReason: ${e.reason || ""}\n\nLogged by ${me?.name || e.by || ""}, TKR New Control`;
  return `<form id="fMail" class="card" autocomplete="off" style="max-width:600px;margin:0 auto"><p class="muted" style="margin-top:0">Optional. Tick who must get it, then tap Open email. Your email program opens with it written; it sends when the PC has signal.</p>
    <div class="res">${L.map(a => `<label class="ri" style="cursor:pointer"><input type="checkbox" name="to" value="${esc(a)}" ${mine.includes(a) ? "checked" : ""} style="width:22px;height:22px"> <span>${esc(a)}</span></label>`).join("") || '<p class="muted">No addresses yet.</p>'}</div>
    <label style="display:block;margin-top:10px">Other address (optional) <input name="extra" type="email" placeholder="name@company.com"></label>
    <label style="display:block;margin-top:10px">Subject <input name="subj" value="${esc(subj)}"></label>
    <label style="display:block;margin-top:10px">Message <textarea name="body" rows="7">${esc(body)}</textarea></label>
    <div class="row" style="margin-top:12px"><button class="primary" style="flex:1;min-height:50px">Open email</button><button type="button" class="ghost" data-x>Not now</button></div></form>`;
}

/* ---------- documents per machine per shift (job cards, checklists…), kept on this PC and sent when there is signal ---------- */
const DOC_TYPES = ["Fleet report", "Job card", "Quotation", "Requisition", "Checklist", "Tally sheet", "Trip summary", "Breakdown report", "Other"];
const NEEDS = { "Drill rigs": ["Checklist", "Tally sheet"], "Rockbreakers": ["Checklist"], "Buses": ["Checklist", "Trip summary"], "Lowbed": ["Checklist", "Trip summary"], "Water bowser": ["Checklist", "Trip summary"], "Bakkies": ["Checklist"] };
const docsOf = (m, d, sh) => R("doc").concat(R("mdoc")).filter(x => x.machine === m && (!d || (x.date === d && x.shift === sh)));   // mdoc: drill rig documents from the Metres section
function shiftsSoFar(m0) { const L = [], c = curShift(), end = m0 === today().slice(0, 7) ? today() : monthEnd(m0);
  for (let d = m0 + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > Date.now()) continue; L.push([d, sh]); } return L; }
function needFor() { return ["Checklist"]; }        // the minimum per machine per shift; any other document can be added
function docMissing(m, m0 = month) { return shiftsSoFar(m0).flatMap(([d, sh]) => needFor(m, d, sh).filter(t => !docsOf(m, d, sh).some(x => x.type === t)).map(t => ({ d, sh, t }))); }
function docsPanel(m, sel = "") {
  const end = monthEnd(month), cells = [], now = Date.now();
  for (let d = month + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { const fut = shiftWin(d, sh)[0] > now, have = docsOf(m, d, sh);
    cells.push({ d, sh, fut, have, st: fut ? "fut" : have.some(x => x.type === "Checklist") ? "ok" : have.length ? "part" : "miss" }); }
  const past = cells.filter(c => !c.fut), withCl = past.filter(c => c.st === "ok").length, other = docsOf(m).filter(x => x.date.startsWith(month) && x.type !== "Checklist").length;
  const pick = sel ? cells.find(c => `${c.d}|${c.sh}` === sel) : past.at(-1), all = docsOf(m).filter(x => x.kind === "doc" && x.date.startsWith(month)).length;
  const tileH = (l, n, sub, cls) => `<div class="tile ${cls}"><div class="l">${l}</div><div class="n">${n}</div><div class="s">${sub}</div></div>`;
  return `<div style="max-width:1100px;margin:0 auto"><div class="row" style="justify-content:space-between;align-items:flex-end;margin-bottom:10px"><div><span class="muted" style="font-size:12px;letter-spacing:1px;text-transform:uppercase">${esc(groupOf(m))} · documents${/^TDR/.test(m) ? " · linked with the Metres section" : ""}</span><h2 style="margin:2px 0 0">${esc(m)} · ${monthName(month)}</h2></div>
      <div class="row" style="gap:6px"><button class="primary" data-upload="${esc(m)}">Upload documents</button><button data-dzip="${esc(m)}">Download all (${all})</button></div></div>
    <div class="tiles">${tileH("Shifts with a checklist", `${withCl} of ${past.length}`, `so far · ${cells.length} in the month`, withCl < past.length ? "alert" : "good")}${tileH("No checklist", String(past.length - withCl), "up to now", past.length - withCl ? "alert" : "good")}${tileH("Other documents", String(other), "job cards, trip summaries and others", "")}</div>
    <div class="legend2"><span><i style="background:var(--ok)"></i>Checklist uploaded</span><span><i style="background:var(--gold)"></i>Other documents, no checklist</span><span><i style="background:var(--bad)"></i>No checklist</span></div>
    <div class="mgrid">${cells.map(c => `<button class="mcell ${c.st}" data-dshift="${esc(m)}|${c.d}|${c.sh}" ${c.fut ? "disabled" : ""} style="${pick && pick.d === c.d && pick.sh === c.sh ? "outline:3px solid var(--gold);outline-offset:1px" : ""}"><b>${c.d.slice(8)}</b>${c.sh}</button>`).join("")}</div>
    ${pick ? `<section class="card"><div class="row" style="justify-content:space-between;align-items:center"><h3 style="margin:0">${dow(pick.d)} ${fmt(pick.d)} · ${pick.sh} shift</h3>
        <div class="row" style="gap:6px">${pick.have.some(x => x.type === "Checklist") ? "" : `<button class="sm primary" data-upload="${esc(m)}|${pick.d}|${pick.sh}|Checklist">+ Checklist</button>`}<button class="sm" data-upload="${esc(m)}|${pick.d}|${pick.sh}|Job card">+ Other document</button></div></div>
      <div class="res" style="margin-top:10px">${pick.have.map(x => x.kind === "mdoc" ? `<div class="ri"><div class="rt"><b>${esc(x.type)}</b><small>${esc(x.name)} · in the Metres section (open it there)</small></div><span class="tag OP">METRES</span></div>`
        : `<div class="ri"><div class="rt"><b>${esc(x.type)}</b><small>${esc(x.name)} · by ${esc(x.by || "")}</small></div><div class="row" style="gap:6px"><button class="sm" data-dview="${x.id}">Open</button><button class="sm" data-ddl="${x.id}">Download</button><button class="sm ghost" data-ddel="${x.id}" aria-label="Delete">×</button></div></div>`).join("")
        || `<p style="color:var(--bad);font-weight:600;margin:0">No documents for this shift yet. A checklist is the minimum.</p>`}</div></section>` : ""}</div>`;
}
function docForm(m = "", d = "", sh = "", t = "") {
  const c = curShift(), M = fleet().flatMap(([, L]) => L); d = d || c.key.split("|")[0]; sh = sh || c.key.split("|")[1];
  return `<form id="fDoc" class="card" autocomplete="off" style="max-width:600px;margin:0 auto"><p class="muted" style="margin-top:0">One place for every paper. Pick <b>Checklist</b> with a rockbreaker and the pre-use checklist screen opens, so its findings are worked out. Any file: photos, PDF, Excel, Word, PowerPoint and others, up to 15 MB each. They are saved on this PC straight away and go to the TKR app by themselves when there is signal.</p>
    <div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px">
    <label>Machine <select name="m"><option value="">General (no one machine)</option>${M.map(x => `<option ${x === m ? "selected" : ""}>${esc(x)}</option>`).join("")}</select></label>
    <label>Document <select name="t">${DOC_TYPES.map(x => `<option ${x === (t || "Checklist") ? "selected" : ""}>${x}</option>`).join("")}</select></label>
    <label>Date <input type="date" name="d" value="${d}" max="${today()}"></label>
    <label>Shift <select name="sh"><option ${sh === "Day" ? "selected" : ""}>Day</option><option ${sh === "Night" ? "selected" : ""}>Night</option></select></label></div>
    <fieldset style="margin-top:12px;border:1px solid var(--line,#333);border-radius:8px;padding:8px 10px"><legend style="font-size:13px">Job card, quotation or requisition: the times on the job card</legend>
      <div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px"><label>Start time <input type="time" name="js"></label><label>End time <input type="time" name="je"></label>
      <label>It was <select name="jt"><option value="PM">Planned maintenance / service</option><option value="BD">Breakdown</option></select></label><label>Work done <input name="jn" placeholder="e.g. Daily service"></label></div>
      <p class="muted" style="margin:6px 0 0">The job card is linked to the breakdown or maintenance logged for that machine at that time. If none was logged, it is logged from the job card.</p></fieldset>
    <label class="pick req" style="margin-top:12px;display:flex;flex-direction:column;gap:6px">Choose files <input type="file" name="f" multiple required></label>
    <button class="primary" style="width:100%;min-height:52px;margin-top:14px">Save documents</button></form>`;
}
const dataUrlOf = b => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(b); });
async function shrinkImg(file) {
  const url = URL.createObjectURL(file); try { const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
    let q = 0.75, max = 1600, out = ""; for (let k = 0; k < 6; k++) { const sc = Math.min(1, max / Math.max(img.width, img.height)), cv = document.createElement("canvas"); cv.width = Math.round(img.width * sc); cv.height = Math.round(img.height * sc);
      const g = cv.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0, 0, cv.width, cv.height); g.drawImage(img, 0, 0, cv.width, cv.height); out = cv.toDataURL("image/jpeg", q); if (out.length <= 900000) break; q -= 0.1; max = Math.round(max * 0.85); }
    return out; } finally { URL.revokeObjectURL(url); }
}
/* same document for the same machine, day, shift and type uploaded again: show what is different and let them choose */
/* identical files: every upload gets a fingerprint of its bytes. Files from before the fingerprint match on the same name and size */
const fpOf = async file => { try { const h = await crypto.subtle.digest("SHA-256", await file.arrayBuffer()); return [...new Uint8Array(h)].map(b => b.toString(16).padStart(2, "0")).join(""); } catch { return ""; } };
const sameDoc = (fp, name, size) => R("doc").find(x => fp && x.fp === fp);
/* only files uploaded with a fingerprint (from 04/12/2026) are compared, and two records pointing at the one stored file are not copies */
function dupGroups() { const G = new Map(); for (const x of R("doc")) if (x.fp) G.set(x.fp, [...(G.get(x.fp) || []), x]);
  return [...G.values()].filter(A => new Set(A.map(x => x.fid)).size > 1).map(A => A.sort((a, b) => (a.editedAt || 0) - (b.editedAt || 0))); }
function ask(title, text) {
  return new Promise(res => { document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "alertdialog");
    d.innerHTML = `<div style="max-width:460px;text-align:left"><div class="big" style="font-size:20px">${esc(title)}</div><p style="margin:6px 0 14px">${esc(text)}</p>
      <div style="display:grid;gap:8px"><button class="primary" data-a="y">Yes, undo it</button><button class="ghost" data-a="n">No, keep it</button></div></div>`;
    d.onclick = e => { const b = e.target.closest("button[data-a]"); if (!b) return; d.remove(); res(b.dataset.a === "y"); };
    document.body.appendChild(d); d.querySelector("button")?.focus(); }); }
function askSame(old, file) {
  return new Promise(res => { document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "alertdialog");
    d.innerHTML = `<div style="max-width:460px;text-align:left"><div class="big" style="font-size:20px;color:var(--bad)">This exact file is already uploaded</div>
      <p style="margin:6px 0 14px"><b>${esc(file.name)}</b> is identical to <b>${esc(old.machine || "General")} · ${esc(old.type)}</b> for ${dow(old.date)} ${fmt(old.date)} ${esc(old.shift || "")} shift, uploaded by ${esc(old.by || "")}.</p>
      <div style="display:grid;gap:8px"><button class="primary" data-a="skip">Don't upload it again</button><button class="ghost" data-a="both">Upload it anyway</button></div></div>`;
    d.onclick = e => { const b = e.target.closest("button[data-a]"); if (!b) return; d.remove(); res(b.dataset.a); };
    document.body.appendChild(d); d.querySelector("button")?.focus(); }); }
function askDup(old, file, sizeNew) {
  return new Promise(res => { document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "alertdialog");
    const diff = [old.name !== file.name ? `File name: <b>${esc(old.name)}</b> → <b>${esc(file.name)}</b>` : `Same file name: <b>${esc(file.name)}</b>`,
      `Size: ${sizeTxt(old.size)} → ${sizeTxt(sizeNew)}${Math.abs((old.size || 0) - sizeNew) < 1024 ? " (about the same – it may be the same document)" : ""}`,
      `First one uploaded by ${esc(old.by || "")} on ${fmt(ymd(new Date(old.editedAt || Date.now())))} ${tOf(old.editedAt || Date.now())}`];
    d.innerHTML = `<div style="max-width:460px;text-align:left"><div class="big" style="font-size:20px">Already uploaded</div><p style="margin:6px 0 10px"><b>${esc(old.machine || "General")} · ${esc(old.type)}</b> for ${fmt(old.date)} ${esc(old.shift)} shift is already there. What changed:</p>
      <ul style="margin:0 0 14px;padding-left:18px;line-height:1.6">${diff.map(x => `<li>${x}</li>`).join("")}</ul>
      <div style="display:grid;gap:8px"><button class="primary" data-a="replace">Replace the old one with the new one</button><button data-a="both">Keep both</button><button class="ghost" data-a="skip">Don't upload this file</button></div></div>`;
    d.onclick = e => { const b = e.target.closest("button[data-a]"); if (!b) return; d.remove(); res(b.dataset.a); };
    document.body.appendChild(d); }); }
async function saveDocs(f) {
  const files = [...f.elements.f.files], m = f.elements.m.value, t = f.elements.t.value, d = f.elements.d.value, sh = f.elements.sh.value; if (!files.length) return;
  const evLink = MDOCS.includes(t) && m && f.elements.js?.value ? await jcLink(m, d, f.elements.js.value, f.elements.je.value, f.elements.jt.value, f.elements.jn.value.trim()) : "";
  const btn = f.querySelector("button.primary"); btn.disabled = true; btn.textContent = "Saving…"; let n = 0;
  for (const file of files) { try { const photo = /^image\/(jpeg|png|webp|bmp)$/.test(file.type);
      if (!photo && file.size > 15 * 1024 * 1024) { toast(file.name + " is bigger than 15 MB."); continue; }
      let data = photo ? await shrinkImg(file).catch(() => "") : ""; const mime = data ? "image/jpeg" : (file.type || mimeOf(file.name));
      if (!data) data = await dataUrlOf(new Blob([file], { type: mime }));
      const sizeNew = Math.round(data.length * 0.75), fp = await fpOf(file), same = sameDoc(fp, file.name, sizeNew);
      if (same && await askSame(same, file) === "skip") continue;
      const old = same ? null : R("doc").filter(x => x.machine === m && x.date === d && x.shift === sh && x.type === t).sort((a, b) => (b.editedAt || 0) - (a.editedAt || 0))[0];
      let replace = null;
      if (old) { const a = await askDup(old, file, sizeNew); if (a === "skip") continue; if (a === "replace") replace = old; }
      const fid = uid(), parts = Math.max(1, Math.ceil(data.length / 700000));
      for (let i = 0; i < parts; i++) await fileSet(`${fid}_${i}`, data.slice(i * 700000, (i + 1) * 700000));
      await put({ id: "doc_" + fid, kind: "doc", at: Date.now(), ym: d.slice(0, 7), date: d, shift: sh, machine: m, group: m ? groupOf(m) : "", type: t, name: data.startsWith("data:image/jpeg") && photo && !/\.jpe?g$/i.test(file.name) ? file.name.replace(/\.[^.]+$/, "") + ".jpg" : file.name, mime, fid, parts, size: sizeNew, ...(fp ? { fp } : {}), ...(evLink ? { ev: evLink } : {}), ...(replace ? { replaces: replace.name } : {}) }, `${replace ? "Replaced document" : "Document"}: ${t} for ${m || "general"} (${fmt(d).slice(0, 5)} ${sh})`); n++; if (replace) await put({ ...replace, deleted: true }); }
    catch (e) { console.warn(e); toast(file.name + " couldn't be read."); } }
  if (m && tab !== "files") openEv(docsPanel(m, d + "|" + sh), `${m} · documents`); else closeEv(); render(); toast(`${n} document${n === 1 ? "" : "s"} saved${navigator.onLine ? "" : " on this PC. They send when there is signal"}.`);
}
async function docData(r) { const parts = [];
  for (let i = 0; i < (r.parts || 1); i++) { let p = await fileGet(`${r.fid}_${i}`);
    if (!p && navigator.onLine) { try { await fire(); const x = await fb.getDoc(fb.doc(fb.db, "ctrl", `file_${r.fid}_${i}`)); p = x.exists() ? x.data().data : ""; if (p) await fileSet(`${r.fid}_${i}`, p); } catch (e) { console.warn(e); } }
    if (!p) return null; parts.push(p); } return parts.join(""); }
const docName = r => `${r.machine || "General"}_${r.date}_${r.shift}_${r.type.replace(/\s+/g, "_")}_${r.name}`.replace(/[\\/:*?"<>|]+/g, "-");
const MIMES = { pdf: "application/pdf", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xls: "application/vnd.ms-excel", xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12", csv: "text/csv",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", doc: "application/msword", pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", ppt: "application/vnd.ms-powerpoint",
  txt: "text/plain", jpg: "image/jpeg", jpeg: "image/jpeg", png: "image/png", heic: "image/heic", zip: "application/zip", mp4: "video/mp4" };
const mimeOf = n => MIMES[(n.split(".").pop() || "").toLowerCase()] || "application/octet-stream";
const canOpen = r => /^image\/(jpeg|png|webp|gif)$|pdf/.test(r.mime || "") || /\.(pdf|jpe?g|png)$/i.test(r.name || "");
const sizeTxt = b => !b ? "" : b < 1048576 ? Math.max(1, Math.round(b / 1024)) + " KB" : (b / 1048576).toFixed(1).replace(".", ",") + " MB";
/* the Documents tab: every uploaded file, per machine, to look up and download */
let fMach = "", fType = "", fFind = "", fDay = "";
/* Download as one PDF: one or more machines (none ticked = all machines); the dates and kind are kept while machines are ticked */
let rpSel = null, rpOpen = false, rpKeep = null;
function fileList(noType) { const q = fFind.toLowerCase();
  return R("doc").filter(x => x.date?.startsWith(month) && (!fDay || x.date === fDay) && (noType || !fType || x.type === fType) && (!fMach || (fMach === "-" ? !x.machine : x.machine === fMach)) && (!q || `${x.name} ${x.machine} ${x.type} ${x.by}`.toLowerCase().includes(q)))
    .sort((a, b) => b.date.localeCompare(a.date) || (b.shift || "").localeCompare(a.shift || "") || (b.editedAt || 0) - (a.editedAt || 0)); }
let fSub = "files", fPick = "";
const NEED_ALL = ["Checklist", "Job card", "Fleet report", "Tally sheet", "Trip summary"];
const needList = () => { const r = R("dneed").sort((a, b) => b.editedAt - a.editedAt)[0]; return r?.list || ["Checklist", "Job card", "Fleet report"]; };
const hasDoc = (L, t, m) => L.some(x => x.type === t || (t === "Fleet report" && /^TDR/.test(m) && x.type === "Tally sheet"));   // drill rigs: the tally sheet is the fleet report
function docGaps(m0, onlyM = "") {   // every finished shift of the month, every machine that worked in it: which needed documents are not uploaded
  const need = needList(), now = Date.now(), end = m0 === today().slice(0, 7) ? today() : monthEnd(m0), M = fleet().flatMap(([, L]) => L).filter(m => !onlyM || m === onlyM), out = [];
  for (let d = m0 + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { const fin = shiftWin(d, sh)[1] <= now;
    const rows = !fin ? [] : M.filter(m => !offShift(m, d, sh)).map(m => { const L = docsOf(m, d, sh); return { m, have: L, miss: need.filter(t => !hasDoc(L, t, m)) }; });
    out.push({ d, sh, fut: !fin, rows, st: !fin ? "fut" : !rows.length ? "none" : rows.every(r => !r.miss.length) ? "ok" : rows.some(r => r.have.length) ? "part" : "miss" }); }
  return out; }
function missingDocsView() {
  const need = needList(), G = docGaps(month, fMach && fMach !== "-" ? fMach : ""), R2 = G.flatMap(g => g.rows.map(r => ({ ...r, d: g.d, sh: g.sh }))), gaps = R2.filter(r => r.miss.length);
  const tile = (l, n, sub, cls = "") => `<div class="tile ${cls}"><div class="l">${l}</div><div class="n">${n}</div><div class="s">${sub}</div></div>`;
  const cntT = t => gaps.filter(r => r.miss.includes(t)).length, pick = G.find(g => `${g.d}|${g.sh}` === fPick) || null;
  const byM = new Map(); for (const r of gaps) byM.set(r.m, (byM.get(r.m) || 0) + r.miss.length);
  const M = fleet();
  return `<section class="card fbar"><div class="grid" style="grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;align-items:end">
      <label>Machine <select id="fMach"><option value="">All machines</option>${M.map(([g, ms]) => `<optgroup label="${esc(g)}">${ms.map(m => `<option value="${esc(m)}" ${fMach === m ? "selected" : ""}>${esc(m)}</option>`).join("")}</optgroup>`).join("")}</select></label>
      <div><span class="muted" style="font-size:12px;letter-spacing:1px;text-transform:uppercase">Needed for every machine, every shift${me ? " · tap to change" : ""}</span><div class="row" style="gap:6px;margin-top:6px">${NEED_ALL.map(t => `<button class="sm${need.includes(t) ? " primary" : ""}" data-need="${t}" ${me ? "" : "disabled"}>${need.includes(t) ? "✓ " : ""}${t}</button>`).join("")}</div></div></div></section>`
    + `<div class="tiles">${tile("Machine shifts complete", `${R2.length - gaps.length} of ${R2.length}`, "every machine, every finished shift", gaps.length ? "alert" : "good")}${need.map(t => tile("No " + t.toLowerCase(), String(cntT(t)), "machine shifts", cntT(t) ? "alert" : "good")).join("")}</div>`
    + `<div class="legend2"><span><i style="background:var(--ok)"></i>Everything uploaded</span><span><i style="background:var(--gold)"></i>Some documents, not all</span><span><i style="background:var(--bad)"></i>Nothing uploaded</span></div>`
    + `<div class="mgrid">${G.map(g => `<button class="mcell ${g.st === "none" ? "" : g.st}" data-fpick="${g.d}|${g.sh}" ${g.fut ? "disabled" : ""} style="${pick === g ? "outline:3px solid var(--gold);outline-offset:1px" : ""}"><b>${g.d.slice(8)}</b>${g.sh}${g.rows.length && g.st !== "ok" ? `<small style="display:block;color:var(--bad)">${g.rows.filter(r => r.miss.length).length} short</small>` : ""}</button>`).join("")}</div>`
    + (pick ? `<section class="card"><div class="row" style="justify-content:space-between;align-items:center"><h3 style="margin:0">${dow(pick.d)} ${fmt(pick.d)} · ${pick.sh} shift</h3><button class="sm ghost" data-fpick="">Close</button></div>
        <div class="res" style="margin-top:10px">${pick.rows.map(r => `<div class="ri"><div class="rt"><b>${esc(r.m)}</b><small>${r.miss.length ? `<span style="color:var(--bad);font-weight:600">missing: ${r.miss.join(", ").toLowerCase()}</span>` : '<span style="color:var(--ok);font-weight:600">complete</span>'}${r.have.length ? ` · uploaded: ${[...new Set(r.have.map(x => x.type))].join(", ").toLowerCase()}` : ""}</small></div>
          ${me && r.miss.length ? `<button class="sm primary" data-upload="${esc(r.m)}|${pick.d}|${pick.sh}|${r.miss[0]}">+ ${esc(r.miss[0])}</button>` : ""}</div>`).join("") || '<p class="muted">No machines on the list.</p>'}</div></section>` : "")
    + `<div class="grid2c"><section class="card"><h2>Missing per machine</h2><div class="res">${[...byM].sort((a, b) => b[1] - a[1]).map(([m, n]) => `<div class="ri"><div class="rt"><b>${esc(m)}</b><small>${n} document${n === 1 ? "" : "s"} missing</small></div><button class="sm" data-fm="${esc(m)}">Show</button></div>`).join("") || '<p class="muted">Nothing missing this month.</p>'}</div></section>
      <section class="card"><details ${fMach ? "open" : ""}><summary style="cursor:pointer"><h2 style="display:inline">Every missing shift (${gaps.length})</h2> <span class="muted">tap to open</span></summary><div class="res miss-list" style="margin-top:10px">${gaps.slice().reverse().slice(0, 120).map(r => `<div class="ri"><div class="rt"><b>${dow(r.d)} ${fmt(r.d)} · ${r.sh} · ${esc(r.m)}</b><small>missing: ${r.miss.join(", ").toLowerCase()}</small></div>${me ? `<button class="sm" data-upload="${esc(r.m)}|${r.d}|${r.sh}|${r.miss[0]}">Upload</button>` : ""}</div>`).join("") || '<p class="muted">Every machine has its documents for every shift it worked.</p>'}${gaps.length > 120 ? `<p class="muted">Showing the latest 120. Pick a machine to see all of its gaps.</p>` : ""}</div></details></section></div>`;
}
let docDay = "";
/* how many of each document were received: the month, the day or the machine open */
function docTiles(A, at) { const pre = at === null ? [] : R("pre").filter(p => !p.doc && p.date?.startsWith(month) && (!at[0] || p.date === at[0]) && (!at[1] || p.machine === at[1]));
  const n = t => A.filter(x => libT(x) === t).length + (t === "Checklist" ? pre.length : 0), T = LIB_T.filter(t => n(t) || ["Checklist", "Fleet report", "Job card"].includes(t));
  return `<div class="tiles ctiles" style="margin-bottom:12px"><div class="tile good"><div class="l">Received</div><div class="n">${A.length + pre.length}</div><div class="s">documents</div></div>${T.map(t => `<div class="tile"><div class="l">${t}s</div><div class="n">${n(t)}</div><div class="s">${t === "Checklist" ? "pre-use checklists" : "received"}</div></div>`).join("")}</div>`; }
const docTabs = () => `<div class="row" style="gap:6px;margin:0 0 12px"><button class="${fSub !== "miss" ? "primary" : ""}" data-fsub="files">Days of the month</button><button class="${fSub === "miss" ? "primary" : ""}" data-fsub="miss">What's missing${(() => { const n = docGaps(month).flatMap(g => g.rows).filter(r => r.miss.length).length; return n ? ` (${n})` : ""; })()}</button></div>`;
function filesView() { if (fSub !== "miss") return filesView0();
  return pageHead("New Control", "Documents", "What's missing", "", "") + `<div class="mhead"><div class="mbar"><button data-mnav="-1">‹</button><b>${monthName(month)}</b><button data-mnav="1" ${month >= today().slice(0, 7) ? "disabled" : ""}>›</button></div></div>` + docTabs() + missingDocsView()
    + `<div class="openers" style="margin-top:12px">${sheet("checks", "Data and documents checklist", checklist(today()), { icon: icon("docs"), sub: `${chkDone(today())} of ${CHECK.flatMap(([, i]) => i).length * COLS.length} ticked today` })}</div>`; }
function dupBanner() { const G = dupGroups(); if (!G.length) return "";
  return `<section class="card" style="border:2px solid var(--bad)"><h2 style="margin:0 0 4px;color:var(--bad)">${G.length} identical file${G.length === 1 ? " was" : "s were"} uploaded more than once</h2><p class="muted" style="margin:0 0 10px">The same file is saved twice. Open them to check, then delete the one that is wrong.</p>
    <div class="res">${G.map(A => A.map((x, i) => `<div class="ri"><div class="rt"><b>${esc(x.machine || "General")} · ${esc(x.type)}${i ? ' <span style="color:var(--bad)">· copy</span>' : ""}</b><small>${esc(x.name)} · ${dow(x.date)} ${fmt(x.date)} ${esc(x.shift || "")} shift</small><small>Uploaded ${tAt(x.at || x.editedAt)} by <b>${esc(x.by || "-")}</b></small></div>
      <div class="row" style="gap:6px;flex:none">${canOpen(x) ? `<button class="sm" data-dview="${x.id}">Open</button>` : ""}${me ? `<button class="sm danger" data-ddel="${x.id}">Delete this one</button>` : `<button class="sm ghost" data-unview="1" title="Deleting needs a sign-in">Sign in to delete</button>`}</div></div>`).join("")).join('<hr style="border:0;border-top:1px solid var(--line,#333);margin:4px 0">')}</div></section>`; }
const LIB_T = ["Checklist", "Fleet report", "Tally sheet", "Job card", "Quotation", "Requisition", "Trip summary", "Breakdown report", "Other"];
const libT = x => /checklist/i.test(x.type || "") ? "Checklist" : LIB_T.includes(x.type) ? x.type : "Other";
const libSum = A => LIB_T.map(t => [t, A.filter(x => libT(x) === t).length]).filter(([, n]) => n).map(([t, n]) => `${n} ${n === 1 ? t.toLowerCase() : t.toLowerCase() + "s"}`).join(" · ");
/* one PDF of any documents between two dates: choose the kind (or all) and the machine (or all). Checklists carry what was captured from them */
async function rangePdf(from, to, kind, mc) {
  if (!from || !to || to < from) { toast("Choose the From and To dates."); return; }
  const sel = (Array.isArray(mc) ? mc : mc ? [mc] : []).filter(Boolean), mTxt = sel.map(m => m === "-" ? "General" : m);
  const inM = x => !sel.length || sel.some(m => m === "-" ? !x.machine : x.machine === m), ord = x => x.date + (x.shift === "Night" ? "2" : "1") + (x.machine || "") + (x.at || x.editedAt || 0);
  const L = R("doc").filter(x => x.date >= from && x.date <= to && inM(x) && (!kind || libT(x) === kind)).sort((a, b) => ord(a).localeCompare(ord(b)));
  const preOfDoc = new Map(R("pre").filter(p => p.doc).map(p => [p.doc, p]));
  const lone = kind && kind !== "Checklist" ? [] : R("pre").filter(p => !p.doc && p.date >= from && p.date <= to && inM(p));   // checklists captured without a photo
  const what = kind ? kind.toLowerCase() + "s" : "documents", per = `${fmt(from)}${to !== from ? " to " + fmt(to) : ""}`;
  if (!L.length && !lone.length) { toast(`No ${what}${sel.length ? " for " + mTxt.join(", ") : ""} from ${per}.`); return; }
  toast("Making the PDF…");
  await new Promise((res, rej) => { if (window.PDFLib) return res(); const sc = document.createElement("script"); sc.src = "../lib/pdf-lib.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const { PDFDocument, StandardFonts, rgb } = window.PDFLib, pdf = await PDFDocument.create(), hv = await pdf.embedFont(StandardFonts.Helvetica), hb = await pdf.embedFont(StandardFonts.HelveticaBold);
  const ttl = `${kind ? kind + "s" : "Documents"}${sel.length ? " · " + mTxt.join(", ") : ""} – ${per}`; pdf.setTitle("TKR " + ttl); pdf.setAuthor("TKR Operations");
  let logo = null; try { logo = await pdf.embedPng(await (await fetch("../icons/logo-96.png")).arrayBuffer()); } catch {}
  const A4 = [595.28, 841.89], GOLD = rgb(0.83, 0.63, 0.16), INK = rgb(0.07, 0.07, 0.07), GREY = rgb(0.4, 0.4, 0.4), RED = rgb(0.6, 0.15, 0.13);
  const ascii = t => String(t || "").replace(/[–—]/g, "-").replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/·/g, "-").replace(/[^\x20-\x7E]/g, "");
  const cut = (t, f, sz, w) => { t = ascii(t); while (t && f.widthOfTextAtSize(t, sz) > w) t = t.slice(0, -2); return t; };
  const head = (p, t2) => { const [W, H] = [p.getWidth(), p.getHeight()]; p.drawRectangle({ x: 0, y: H - 72, width: W, height: 72, color: INK }); p.drawRectangle({ x: 0, y: H - 76, width: W, height: 4, color: GOLD }); if (logo) p.drawImage(logo, { x: 28, y: H - 62, width: 50, height: 50 });
    p.drawText("TKR OPERATIONS - THARISA MINE", { x: 90, y: H - 27, size: 9, font: hb, color: GOLD }); p.drawText(cut(t2, hb, 15, W - 120), { x: 90, y: H - 47, size: 15, font: hb, color: rgb(1, 1, 1) }); };
  let pg = pdf.addPage(A4), y = 0; head(pg, ttl); y = A4[1] - 100;
  const line = (t, f = hv, sz = 9, c = INK, x0 = 36) => { if (y < 50) { pg = pdf.addPage(A4); head(pg, ttl + " (continued)"); y = A4[1] - 100; } pg.drawText(cut(t, f, sz, A4[0] - x0 - 30), { x: x0, y, size: sz, font: f, color: c }); y -= sz + 5; };
  const finds = p => preFinds(p).map(f => `${f.v === "NG" ? "NO GO" : "GO BUT"}: ${f.it[1]}`);
  const data = [], skipped = [], notPdf = []; for (const x of L) { const v = await docData(x); if (!v) skipped.push(x); else if (/^data:image\/(jpeg|png)/.test(v) || /^data:application\/pdf/.test(v)) data.push([x, v]); else notPdf.push(x); }
  line(`${L.length + lone.length} ${what} - downloaded ${fmt(today())} ${tOf(Date.now())}${me ? " by " + me.name : ""}`, hv, 9, GREY); y -= 6;
  line("In this PDF", hb, 11); let n = 1; const idx = new Map();
  for (const [x] of data) { const p = preOfDoc.get(x.id); idx.set(x.id, n); line(`${n++}. ${fmt(x.date).slice(0, 5)} ${x.shift || ""} - ${x.machine || "General"} - ${x.type}${p ? ` - ${preFinds(p).length ? preFinds(p).length + " deviation" + (preFinds(p).length === 1 ? "" : "s") : "all GO"}` : ""} - by ${x.by || "-"}`); }
  for (const p of lone) line(`${n++}. ${fmt(p.date).slice(0, 5)} ${p.shift} - ${p.machine} - Pre-use checklist (no photo) - ${preFinds(p).length ? preFinds(p).length + " deviations" : "all GO"} - by ${p.by || "-"}`);
  if (notPdf.length) { y -= 6; line("Not inside this PDF (Word or Excel - download from Documents)", hb, 10); for (const x of notPdf) line(`${fmt(x.date).slice(0, 5)} ${x.machine || "General"} - ${x.type} - ${x.name}`); }
  if (skipped.length) { y -= 6; line("On another PC, not downloaded yet (open the app there with signal)", hb, 10, RED); for (const x of skipped) line(`${fmt(x.date).slice(0, 5)} ${x.machine || "General"} - ${x.type} - ${x.name}`); }
  const info = (p, x0, yTop, W) => { const rows = [["Machine", p.machine], ["Date and shift", `${fmt(p.date)} ${p.shift}`], ["Checklist no.", p.no || "-"], ["Operator", p.operator || "-"], ["SMR", p.smr === "" || p.smr == null ? "-" : String(p.smr)], ["Captured by", `${p.by || "-"} ${tAt(p.at || p.editedAt)}`]];
    let yy = yTop; for (const [k, v] of rows) { pg.drawText(k, { x: x0, y: yy, size: 9, font: hb, color: GREY }); pg.drawText(cut(v, hv, 9, W - 110), { x: x0 + 100, y: yy, size: 9, font: hv, color: INK }); yy -= 13; }
    const F = finds(p); pg.drawText("Deviations", { x: x0, y: yy - 4, size: 10, font: hb, color: INK }); yy -= 18;
    for (const f of (F.length ? F : ["None - all items GO"])) { pg.drawText(cut(f, hv, 9, W), { x: x0 + 8, y: yy, size: 9, font: hv, color: F.length ? RED : INK }); yy -= 12; }
    pg.drawText("Comments", { x: x0, y: yy - 4, size: 10, font: hb, color: INK }); yy -= 18;
    for (const c of [p.other && "Other: " + p.other, p.artisan && "Artisan: " + p.artisan].filter(Boolean).concat(p.other || p.artisan ? [] : ["None"])) { pg.drawText(cut(c, hv, 9, W), { x: x0 + 8, y: yy, size: 9, font: hv, color: INK }); yy -= 12; }
    return yy; };
  for (const [x, v] of data) { const p = preOfDoc.get(x.id), cap = `${idx.get(x.id)}. ${fmt(x.date)} ${x.shift || ""} - ${x.machine || "General"} - ${x.type} - uploaded ${tAt(x.at || x.editedAt)} by ${x.by || "-"}`;
    const bytes = Uint8Array.from(atob(v.split(",")[1]), ch => ch.charCodeAt(0));
    if (/^data:application\/pdf/.test(v)) { try { const src = await PDFDocument.load(bytes, { ignoreEncryption: true }); for (const q of await pdf.copyPages(src, src.getPageIndices())) pdf.addPage(q); } catch (er) { console.warn(er); } continue; }
    const img = /^data:image\/png/.test(v) ? await pdf.embedPng(bytes) : await pdf.embedJpg(bytes), land = img.width > img.height, sz = land ? [A4[1], A4[0]] : A4; pg = pdf.addPage(sz);
    pg.drawText(cut(cap, hb, 10, sz[0] - 60), { x: 30, y: sz[1] - 26, size: 10, font: hb, color: INK }); pg.drawRectangle({ x: 30, y: sz[1] - 34, width: sz[0] - 60, height: 1.5, color: GOLD });
    let top = sz[1] - 50, left = 30, W = sz[0] - 60;
    if (p) { if (land) { info(p, 30, top, 200); left = 250; W = sz[0] - 280; } else { top = info(p, 30, top, sz[0] - 60) - 8; } }
    const H = top - 30, k = Math.min(W / img.width, H / img.height); pg.drawImage(img, { x: left + (W - img.width * k) / 2, y: 30 + (H - img.height * k) / 2, width: img.width * k, height: img.height * k }); }
  for (const p of lone) { pg = pdf.addPage(A4); pg.drawText(cut(`${idx.size + lone.indexOf(p) + 1}. ${fmt(p.date)} ${p.shift} - ${p.machine} - Pre-use checklist (no photo)`, hb, 10, A4[0] - 60), { x: 30, y: A4[1] - 26, size: 10, font: hb, color: INK }); pg.drawRectangle({ x: 30, y: A4[1] - 34, width: A4[0] - 60, height: 1.5, color: GOLD }); info(p, 30, A4[1] - 50, A4[0] - 60); }
  const blob = new Blob([await pdf.save()], { type: "application/pdf" }), { deliver } = await import("../lib/deliver.js");
  deliver(blob, `TKR_${(kind || "Documents").replace(/\s+/g, "_")}${kind ? "s" : ""}${sel.length ? "_" + (sel.length <= 3 ? mTxt.join("_") : sel.length + "_machines") : ""}_${from}${to !== from ? "_to_" + to : ""}.pdf`); toast(`PDF ready: ${data.length + lone.length} ${what}.`); }
const pdfBar = (mc = "", kind = "") => { const S = rpSel || (mc ? [mc] : []), K = rpKeep || {}, f0 = K.from || fDay || month + "-01", t0 = K.to || fDay || (month === today().slice(0, 7) ? today() : monthEnd(month)); kind = K.kind != null ? K.kind : kind;
  return `<section class="card lib-pdf"><div class="fstep">Download as one PDF</div><div class="row" style="gap:8px;flex-wrap:wrap;align-items:end">
    <label>From <input type="date" id="rpFrom" value="${f0}" max="${today()}"></label><label>To <input type="date" id="rpTo" value="${t0}" max="${today()}"></label>
    <label>Document <select id="rpKind"><option value="">All documents</option>${LIB_T.map(t => `<option ${t === kind ? "selected" : ""}>${t}</option>`).join("")}</select></label>
    <div class="mpick"><label for="rpMbtn" style="margin:0">Machines</label><button type="button" id="rpMbtn" class="mpbtn" data-rpmt="1" aria-expanded="${rpOpen}">${esc(rpLabel(S))} <span aria-hidden="true">▾</span></button>
      ${rpOpen ? `<div class="mppanel" role="group" aria-label="Machines in the PDF"><div class="row" style="gap:6px;justify-content:space-between;margin-bottom:8px"><button type="button" class="sm ${S.length ? "ghost" : "primary"}" data-rpmall="1">All machines</button><button type="button" class="sm primary" data-rpmt="1">Done</button></div>
        ${fleet().map(([g, L]) => `<div class="mpg"><small>${esc(g)}</small><div class="mpc">${L.map(m => `<button type="button" class="mpo${S.includes(m) ? " on" : ""}" data-rpm="${esc(m)}" aria-pressed="${S.includes(m)}">${S.includes(m) ? "✓ " : ""}${esc(m)}</button>`).join("")}</div></div>`).join("")}
        <div class="mpg"><div class="mpc"><button type="button" class="mpo${S.includes("-") ? " on" : ""}" data-rpm="-" aria-pressed="${S.includes("-")}">${S.includes("-") ? "✓ " : ""}General</button></div></div></div>` : ""}</div>
    <button class="primary" data-rpdf="1">Download PDF</button></div></section>`; };
const rpLabel = S => !S.length ? "All machines" : S.length <= 3 ? S.map(m => m === "-" ? "General" : m).join(", ") : `${S.length} machines`;
function filesView0() {
  /* a library: month → day folders → machine folders → the documents, grouped by kind */
  const mon = R("doc").filter(x => x.date?.startsWith(month)); if (fDay && !fDay.startsWith(month)) { fDay = ""; fMach = ""; } fType = "";
  const mb = `<div class="mbar"><button data-mnav="-1">‹</button><b>${monthName(month)}</b><button data-mnav="1" ${month >= today().slice(0, 7) ? "disabled" : ""}>›</button></div>`;
  const q = fFind.trim().toLowerCase(), mName = m => m === "-" ? "General" : m, inM = (x, m) => m === "-" ? !x.machine : x.machine === m;
  const row = x => `<div class="ri lib-file"><div class="lib-ic">${/^image\//.test(x.mime || "") ? "🖼" : "📄"}</div><div class="rt"><b>${esc(x.name)}</b><small>${esc(libT(x) === "Checklist" ? x.type : libT(x))}${q || !fMach ? " · " + esc(x.machine || "General") : ""}${q || !fDay ? ` · ${dow(x.date)} ${fmt(x.date)}` : ""} · ${esc(x.shift || "")} shift · uploaded ${tAt(x.at || x.editedAt)} by ${esc(x.by || "-")}${x.size ? " · " + sizeTxt(x.size) : ""}</small></div>
      <div class="row" style="gap:6px;flex:none">${canOpen(x) ? `<button class="sm" data-dview="${x.id}">Open</button>` : ""}<button class="sm primary" data-ddl="${x.id}">Download</button>${me ? `<button class="sm ghost" data-ddel="${x.id}" aria-label="Delete">×</button>` : ""}</div></div>`;
  const crumbs = !fDay && !fFind ? "" : `<nav class="lib-crumbs"><button class="lib-back" data-lib="up">‹ Back</button><button data-lib="month">${monthName(month)}</button>${fDay ? `<span>›</span><button data-lib="day">${dow(fDay)} ${fmt(fDay)}</button>` : ""}${fDay && fMach ? `<span>›</span><b>${esc(mName(fMach))}</b>` : ""}</nav>`;
  let scope = mon, title, body, dayPre = "";
  if (q) { scope = mon.filter(x => `${x.name} ${x.machine} ${x.type} ${x.by}`.toLowerCase().includes(q)); title = `Search: “${esc(fFind)}”`;
    body = scope.length ? `<section class="card"><div class="res">${scope.sort((a, b) => b.date.localeCompare(a.date)).map(row).join("")}</div></section>` : `<p class="muted lib-empty">Nothing found in ${monthName(month)}.</p>`; }
  else if (!fDay) { title = monthName(month);
    const end = month === today().slice(0, 7) ? today() : monthEnd(month), days = []; for (let d = end; d >= month + "-01"; d = addDays(d, -1)) days.push(d);
    body = `<div class="lib-grid">${days.map(d => { const A = mon.filter(x => x.date === d), ms = new Set(A.map(x => x.machine || "General"));
      return `<button class="lib-folder${A.length ? "" : " empty"}" data-fday="${d}"><span class="lib-fi">📁</span><b>${dow(d)} ${fmt(d)}</b><small>${A.length ? `${A.length} file${A.length === 1 ? "" : "s"} · ${ms.size} machine${ms.size === 1 ? "" : "s"}` : "No files"}</small>${A.length ? `<small class="lib-k">${libSum(A)}</small>` : ""}</button>`; }).join("")}</div>`; }
  else if (!fMach) { scope = mon.filter(x => x.date === fDay); title = `${dow(fDay)} ${fmt(fDay)}`; preDay = fDay; const psh = preSh || "Day";
    dayPre = `<section class="card"><div class="row" style="gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:10px"><h2 style="margin:0">Pre-use checklists</h2>${["Day", "Night"].map(x => `<button class="sm${x === psh ? " primary" : ""}" data-docsh="${x}">${x} shift</button>`).join("")}</div>${preView(true).replace(/<!--pe-->[\s\S]*<!--\/pe-->/, "")}</section>`;
    const ms = [...fleet(fDay).flatMap(([, L]) => L), "-"].map(m => [m, scope.filter(x => inM(x, m))]).filter(([m, A]) => A.length || m !== "-");
    ms.sort((a, b) => (b[1].length > 0) - (a[1].length > 0));
    body = `<div class="lib-grid">${ms.map(([m, A]) => `<button class="lib-folder${A.length ? "" : " empty"}" data-fm="${esc(m)}"><span class="lib-fi">📁</span><b>${esc(mName(m))}</b><small>${A.length ? `${A.length} file${A.length === 1 ? "" : "s"}` : "No files"}</small>${A.length ? `<small class="lib-k">${libSum(A)}</small>` : ""}</button>`).join("")}</div>`; }
  else { scope = mon.filter(x => x.date === fDay && inM(x, fMach)); title = `${esc(mName(fMach))} · ${dow(fDay)} ${fmt(fDay)}`;
    body = LIB_T.map(t => { const A = scope.filter(x => libT(x) === t).sort((a, b) => (a.shift || "").localeCompare(b.shift || "")); return A.length ? `<section class="card lib-sec"><h3>${t}s <span class="muted">(${A.length})</span></h3><div class="res">${A.map(row).join("")}</div></section>` : ""; }).join("")
      || `<p class="muted lib-empty">No files for ${esc(mName(fMach))} on this day.${me ? " Tap Upload files to add one." : ""}</p>`; }
  const people = [...new Set(scope.map(x => x.by || "-"))];
  const who = scope.length && !q ? `<details class="card lib-who"><summary>Uploaded by: ${people.map(pn => `${esc(pn)} (${scope.filter(x => (x.by || "-") === pn).length})`).join(", ")}</summary><div style="overflow-x:auto;margin-top:8px"><table class="mini"><thead><tr><th>Person</th><th>What</th><th>Machines</th><th>First upload</th><th>Last upload</th></tr></thead><tbody>${people.map(pn => { const A = scope.filter(x => (x.by || "-") === pn), T = A.map(x => x.at || x.editedAt || 0).filter(Boolean).sort((a, b) => a - b);
      return `<tr><td><b>${esc(pn)}</b></td><td>${libSum(A)}</td><td>${esc([...new Set(A.map(x => x.machine || "General"))].join(", "))}</td><td>${tAt(T[0])}</td><td>${tAt(T[T.length - 1])}</td></tr>`; }).join("")}</tbody></table></div></details>` : "";
  const head = `<div class="lib-head">${crumbs}<div class="lib-title"><h2>${title}</h2><span class="muted">${scope.length} file${scope.length === 1 ? "" : "s"}${scope.length ? " · " + libSum(scope) : ""}</span></div>
    <div class="lib-tools"><input id="fFind" type="search" value="${esc(fFind)}" placeholder="Search file name or who uploaded"><button data-fzip="1" ${scope.length ? "" : "disabled"}>Download ${fDay ? (fMach ? "this machine's files" : "this day") : "this month"} (${scope.length})</button></div></div>`;
  return pageHead("New Control", "Documents", "Every file, kept by date and machine", me ? `<button class="primary" data-precap="${esc(fMach && isRB(fMach) ? fMach : "")}">⬆ Upload a checklist (GO / NO GO ticks)</button> <button class="primary" data-upload="${esc(fMach && fMach !== "-" ? fMach : "")}|${fDay}|${fDay ? preSh || "Day" : ""}">⬆ Upload other documents</button>` : "",
      "Tap a day, then a machine. The day shows its pre-use checklists with the ticks and deviations.")
    + `<div class="mhead">${mb}</div>` + docTabs()
    + lastPreBar() + dupBanner() + head + docTiles(scope, q ? null : fDay ? (fMach ? [fDay, fMach] : [fDay]) : []) + dayPre + body + who + pdfBar(fMach && fMach !== "-" ? fMach : "");
}
async function downloadList(L, root) {
  if (L.length === 1) return downloadDoc(L[0].id);
  await new Promise((res, rej) => { if (window.JSZip) return res(); const s = document.createElement("script"); s.src = "../lib/jszip.min.js"; s.onload = res; s.onerror = rej; document.head.appendChild(s); });
  const zip = new window.JSZip(); let n = 0, skip = 0;
  for (const r of L) { const d = await docData(r); if (!d) { skip++; continue; } dlLog(r, "Downloaded"); zip.file(`${root}/${r.machine || "General"}/${docName(r)}`, d.split(",")[1], { base64: true }); n++; }
  if (!n) { toast("These files aren't on this device yet. Try again with signal."); return; }
  const { deliver } = await import("../lib/deliver.js"); deliver(await zip.generateAsync({ type: "blob" }), `${root.replace(/\s+/g, "_")}.zip`);
  toast(`${n} file${n === 1 ? "" : "s"} downloaded${skip ? ` · ${skip} not on this device yet` : ""}.`); }
const dlLog = (r, how) => { if (!me && !viewer) return; put({ id: "log_" + uid(), kind: "log", ym: today().slice(0, 7), date: today(), at: Date.now(), doc: r.id, what: `${how} ${r.type || "document"} ${r.machine || ""} ${fmt(r.date).slice(0, 5)} ${r.shift || ""}`.replace(/\s+/g, " ").trim() }).catch(() => {}); };
async function downloadDoc(id) { const r = recs.find(x => x.id === id); if (!r) return; dlLog(r, "Downloaded"); const d = await docData(r); if (!d) { toast(navigator.onLine ? "This document hasn't reached the TKR app yet." : "This document is on another PC. Try again with signal."); return; }
  const { deliver } = await import("../lib/deliver.js"); deliver(await (await fetch(d)).blob(), docName(r)); }
async function downloadAll(m) {
  const L = docsOf(m).filter(x => x.kind === "doc" && x.date.startsWith(month)); if (!L.length) { toast("No documents for " + m + " this month yet."); return; }
  await new Promise((res, rej) => { if (window.JSZip) return res(); const s = document.createElement("script"); s.src = "../lib/jszip.min.js"; s.onload = res; s.onerror = rej; document.head.appendChild(s); });
  const zip = new window.JSZip(), root = `${m} documents ${monthName(month)}`; let n = 0, skip = 0;
  for (const r of L) { const d = await docData(r); if (!d) { skip++; continue; } dlLog(r, "Downloaded"); zip.file(`${root}/${r.date} ${r.shift}/${docName(r)}`, d.split(",")[1], { base64: true }); n++; }
  if (!n) { toast("These documents are on another PC. Try again with signal."); return; }
  const { deliver } = await import("../lib/deliver.js"); deliver(await zip.generateAsync({ type: "blob" }), `${root.replace(/\s+/g, "_")}.zip`);
  toast(`${n} document${n === 1 ? "" : "s"} downloaded${skip ? ` · ${skip} not on this PC yet` : ""}.`); }
async function viewDoc(id) {
  const r = recs.find(x => x.id === id); if (!r) return; dlLog(r, "Opened"); if (!canOpen(r)) return downloadDoc(id); let parts = [];
  const ttl = esc(r.type || "Document") + " · " + esc(r.machine || ""), tok = Symbol(); viewDoc.tok = tok;
  openEv(`<p class="muted" style="padding:20px 0">Opening ${esc(docName(r))}…</p>`, ttl); const panel = $("evPanel");
  for (let i = 0; i < (r.parts || 1); i++) { let p = await fileGet(`${r.fid}_${i}`);
    if (!p) { if (!navigator.onLine) { if (viewDoc.tok === tok) closeEv(); toast("This document is on another PC. Open it when there is signal."); return; }
      try { await fire(); const x = await fb.getDoc(fb.doc(fb.db, "ctrl", `file_${r.fid}_${i}`)); p = x.exists() ? x.data().data : ""; if (p) await fileSet(`${r.fid}_${i}`, p); } catch (e) { console.warn(e); } }
    if (!p) { if (viewDoc.tok === tok) closeEv(); toast("This document hasn't reached the TKR app yet."); return; } parts.push(p); }
  if (viewDoc.tok !== tok || !panel?.isConnected) return;   // Back was pressed while it was opening
  const blob = await (await fetch(parts.join(""))).blob(), url = URL.createObjectURL(blob), img = /^image\//.test(blob.type), name = docName(r);
  /* shown inside the app with one Download button that saves it under its own name (TKRH020_2026-11-26_Day_Job_card_….pdf) in Downloads.
     Before, it opened in a browser tab, where saving gave it a random name like 3f2a…pdf, so it couldn't be found */
  openEv(`<div class="row" style="gap:8px;flex-wrap:wrap;margin-bottom:10px"><button class="primary" data-docsave="${esc(r.id)}">⬇ Download</button><span class="muted" style="align-self:center;word-break:break-all">Saves to your Downloads as <b>${esc(name)}</b></span></div>
    ${img ? `<img src="${url}" alt="" style="max-width:100%;height:auto;border-radius:6px">` : `<iframe src="${url}#toolbar=0" title="${esc(name)}" style="width:100%;height:75vh;border:0;border-radius:6px;background:#fff"></iframe>`}`, esc(r.type || "Document") + " · " + esc(r.machine || ""));
}

/* ---------- events ---------- */
function cellMenu(btn) {
  document.getElementById("hpop")?.remove(); const v = btn.classList.contains("auto") || btn.classList.contains("carry") ? "" : btn.dataset.v, r = btn.getBoundingClientRect(), pop = document.createElement("div"); pop.id = "hpop"; pop.className = "hpop";
  const LB = { OP: "OP · operating", SB: "RF · refuelling", BD: "BD · breakdown", PM: "PM · maintenance" };
  const [mc0, h0] = btn.dataset.hcell.split("|"), d0 = $("fDay")?.dataset.date || today(), a0 = hStart(d0, +h0), pv = prevHour(d0, +h0), pc = cellVal(pv[0], mc0, pv[1]);
  const dn = downEvs(mc0).filter(e => toMs(e.start) < a0 && evEnd(e) >= a0 - 6e4).sort((x, y) => toMs(y.start) - toMs(x.start))[0];
  const def = dn ? dn.type : ["OP", "SB", "BD", "PM"].includes(pc) ? pc : "OP";   // what the machine was doing before this hour, as the app has it
  pop.innerHTML = `<label style="display:block;font-size:12px;margin:0 2px 8px">Previous status<select id="hPrev" style="display:block;width:100%;margin-top:4px">${[["OP", "Operating"], ["BD", "Breakdown"], ["PM", "Planned maintenance"]].map(([k, t]) => `<option value="${k}" ${k === def ? "selected" : ""}>${t}</option>`).join("")}</select></label>`
    + ["OP", "BD", "PM"].map(o => `<button type="button" class="ty ${o}${o === v ? " cur" : ""}" data-hpick="${o}">${LB[o]}${o === v ? " ✓" : ""}</button>`).join("") + `<button type="button" class="clr" data-hpick="">Clear</button>`
    + (v ? `<small>Tap ${v} again to clear it</small>` : "");
  pop.dataset.cell = btn.dataset.hcell; pop.dataset.cur = v; document.body.appendChild(pop);
  const w = pop.offsetWidth, h = pop.offsetHeight; pop.style.left = scrollX + Math.max(6, Math.min(innerWidth - w - 6, r.left + r.width / 2 - w / 2)) + "px"; pop.style.top = scrollY + (r.bottom + h + 8 > innerHeight ? r.top - h - 4 : r.bottom + 4) + "px";
}
document.addEventListener("click", async ev => {
  const pk = ev.target.closest("[data-hpick]"), pop = document.getElementById("hpop");
  const hp = ev.target.closest("[data-hpart]");
  if (hp && pop) { const [mc, h0] = pop.dataset.cell.split("|"), h = +h0, d = $("fDay").dataset.date, a = hStart(d, h), cur = pop.dataset.cur; pop.remove();
    if (a > Date.now()) { toast("That hour hasn't started yet."); return; }
    const iso = t => new Date(t - new Date(t).getTimezoneOffset() * 6e4).toISOString().slice(0, 16);
    openEv(evForm({ machine: mc, type: ["BD", "PM", "SB"].includes(cur) ? cur : "PM", start: iso(a), end: iso(Math.min(a + 36e5, Date.now())) }, "").replace('<input type="hidden" name="eid" value="">', `<input type="hidden" name="eid" value=""><input type="hidden" name="hourcell" value="${d}|${mc}|${h}">`), `${mc} · ${hLabel(h)} – part of the hour`);
    toast("Change Started and Ended to the real times. The rest of the hour stays working (green)."); return; }
  if (pk && pop) { const [mc, h] = pop.dataset.cell.split("|"), cur = pop.dataset.cur || "", val = pk.dataset.hpick === cur ? "" : pk.dataset.hpick, prev = $("hPrev")?.value || ""; pop.remove();
    if (val === cur && pk.dataset.hpick !== "") return; const d = $("fDay").dataset.date, a = hStart(d, +h); await setCell(d, mc, +h, val, { prev });
    if (val && prev) { const pv = prevHour(d, +h), pr = recs.find(r => r.id === `hr_${pv[0]}_${mc}` && !r.deleted);   // the hour before shows the previous status when it was left empty
      if (hStart(pv[0], pv[1]) >= shiftWin(d, +h < 18 ? "Day" : "Night")[0] && !(pr?.cells?.[pv[1]]) && cellVal(pv[0], mc, pv[1]) !== prev) await setCell(pv[0], mc, pv[1], prev, { prev }); }
    await joinRuns(); if (!val) toast(`${mc} ${hLabel(+h)} cleared.`); render();

    if ((val === "BD" || val === "PM") && a <= Date.now()) {   // breakdown or maintenance picked: ask the real times straight away (this hour too)
      const e = downEvs(mc).find(x => x.type === val && !x.deleted && toMs(x.start) < a + 36e5 && evEnd(x) > a), iso = t => new Date(t - new Date(t).getTimezoneOffset() * 6e4).toISOString().slice(0, 16);
      openEv(e ? evForm(e) : evForm({ machine: mc, type: val, start: iso(a) }, ""), `${mc} · ${TYPES[val].toLowerCase()} – type the times`);
      toast(a + 36e5 <= Date.now() ? "Type when it stopped and when it was back. The rest of the hour stays green." : "Type when it stopped. Leave Ended empty while it is still down."); }
    return; }
  if (pop && !ev.target.closest("#hpop") && !ev.target.closest("[data-hcell]")) pop.remove();
}, true);
async function clickH(ev) {
  if (ev.target.closest("[data-x]")) { closeEv(); return; }   // Back always closes, signed in or only viewing
  const vb = ev.target.closest("[data-view],[data-unview]");
  if (ev.target.closest("[data-wbopen]")) { wbOpen = true; render(); return; }
  if (vb) { viewer = !!vb.dataset.view; if (!viewer) { pinFor = null; adminStep = ""; } render(); if (viewer) syncNow(false).then(() => { if (viewer && !me) render(); }); return; }
  if (!me) { if (viewer) { if (sheetClick(ev, app)) return; const b = ev.target.closest("[data-sh],[data-wbm],[data-tab],[data-ddl],[data-dview],[data-dzip],[data-fzip],[data-mnav],[data-fsub],[data-docsh],[data-fpick],[data-fm],[data-fday],[data-ft],[data-lib],[data-rpdf],[data-dd],[data-ddm],[data-picdd],[data-mntpdf],[data-dmerge],[data-docsave],[data-nowpart],[data-rateym],[data-rpm],[data-rpmt],[data-rpmall]"); if (!b) return; } }   // viewing only: nothing can be changed
  const rpm = ev.target.closest("[data-rpm],[data-rpmt],[data-rpmall]");
  if (rpm) { rpKeep = { from: $("rpFrom")?.value, to: $("rpTo")?.value, kind: $("rpKind")?.value ?? null }; const cur = rpSel || (fMach && fMach !== "-" ? [fMach] : []);
    if (rpm.dataset.rpmt) rpOpen = !rpOpen; else if (rpm.dataset.rpmall) rpSel = []; else { const m = rpm.dataset.rpm; rpSel = cur.includes(m) ? cur.filter(x => x !== m) : [...cur, m]; }
    lastHtml = ""; render(); return; }
  const hb = ev.target.closest("[data-hcell]"); if (hb) { if (!me) return; cellMenu(hb); return; }
  if (sheetClick(ev, app)) return;
  const ne = ev.target.closest("[data-newev]"); if (ne) { openEv(evForm({}, ne.dataset.newev), "Log breakdown"); return; }
  const lc = ev.target.closest("[data-lockcell]"); if (lc) { const [mc, h] = lc.dataset.lockcell.split("|"); openEv(reqForm({ type: "cell", d: $("fDay").dataset.date, mc, h: +h }), "Ask the admin to change it"); return; }
  const lf = ev.target.closest("[data-lockf]"); if (lf) { const [id, field] = lf.dataset.lockf.split("|"); openEv(reqForm({ type: "field", id, field }), "Ask the admin to change it"); return; }
  const cell = ev.target.closest("[data-edit]:not(button)"); if (cell) { const e = recs.find(r => r.id === cell.dataset.edit); if (e) openEv(evForm(e), `${e.machine} · correct the times`); return; }
  const b = ev.target.closest("button"); if (!b) return;
  if (b.hasAttribute("data-x")) { closeEv(); return; }
  if (b.id === "admForgot") { const e = document.querySelector("#fAdm [name=e]")?.value.trim() || CTRL_ADMIN[0];
    try { const m = await import("../lib/firebase.js"); admApp = admApp || m.initializeApp(FB_CFG, "ctrlAdmin"); await m.sendPasswordResetEmail(m.getAuth(admApp), e); popupMsg("Reset link sent", `Check ${e} for an email from the TKR app (look in junk too). Choose a new password, then sign in here.`); }
    catch (x) { console.warn(x); toast("The reset link couldn't be sent. Check the email and signal."); } return; }
  if (b.dataset.tgtclear) { if (!me?.admin || !confirm("Remove the targets?")) return; await put({ ...tgtRec(), deleted: true }, "Targets removed"); render(); return; }
  if (b.dataset.tnow) { const f = b.closest("form"), k = b.dataset.tnow; if (!f) return; const n = nowLocal();
    if (k === "clear") f.elements.end.value = ""; else { f.elements[k].max = n; f.elements[k].value = n; } toast(k === "clear" ? "No end time – it stays open until you log Back up." : `${k === "start" ? "Started" : "Ended"} set to now (${n.slice(11, 16)}).`); return; }
  if (b.dataset.rpin) { if (!me?.admin) return; const u = recs.find(r => r.id === b.dataset.rpin); if (!u || !confirm(`Reset ${u.name}'s PIN? Next time they tap their name they choose a new PIN.`)) return;
    await put({ ...u, pin: "", status: "approved" }, `Admin reset ${u.name}'s PIN`); syncSoon(); render(); toast(`${u.name} chooses a new PIN at the next sign-in. It reaches their PC when it has signal.`); return; }
  if (b.dataset.uok || b.dataset.uno) { if (!me?.admin) return; const u = recs.find(r => r.id === (b.dataset.uok || b.dataset.uno)); if (!u) return; const ok = !!b.dataset.uok;
    if (!ok && !confirm(`Decline ${u.name}? They won't be able to sign in.`)) return;
    await put({ ...u, status: ok ? "approved" : "declined", decidedBy: me.name, decidedAt: Date.now() }, `Admin ${ok ? "approved" : "declined"} ${u.name} as a controller`); render(); toast(ok ? `${u.name} can sign in now.` : "Declined."); return; }
  if (b.dataset.addctl) { if (!me?.admin) return; const name = ($("newCtl")?.value || "").trim().replace(/\s+/g, " "); if (name.split(" ").length < 2) { toast("Type the name and surname."); return; }
    const ex = R("user").find(u => u.name.toLowerCase() === name.toLowerCase());
    if (ex && ex.status === "approved") { toast(`${ex.name} is already a controller.`); return; }
    if (ex) await put({ ...ex, status: "approved", decidedBy: me.name, decidedAt: Date.now() }, `Admin approved ${ex.name} as a controller`);
    else await put({ id: "user_" + uid(), kind: "user", ym: "setup", name, pin: "", addedAt: Date.now(), status: "approved", decidedBy: me.name, decidedAt: Date.now() }, `Admin added ${name} as a controller`);
    syncSoon(); render(); toast(`${name} is a controller. They tap their name and choose a PIN (reaches their PC when it has signal).`); return; }
  if (b.id === "addMe") { addingMe = true; render(); return; }
  if (b.id === "cancelAdd") { addingMe = false; render(); return; }
  if (b.id === "cancelPin") { pinFor = null; render(); return; }
  if (b.dataset.who) { pinFor = b.dataset.who; render(); setTimeout(() => app.querySelector("input[name=pin]")?.focus(), 50); return; }
  if (b.hasAttribute("data-logout")) { logout(b.dataset.logout === "swap"); return; }
  if (b.id === "adminIn") { adminStep = "pick"; render(); return; }
  if (b.dataset.adm) { adminStep = "a:" + b.dataset.adm; render(); return; }
  if (b.dataset.admreset) { if (!me?.admin) return; const id = b.dataset.admreset, nm = ADMINS.find(a => a.id === id)?.name, code = String(100000 + (crypto.getRandomValues(new Uint32Array(1))[0] % 900000)), r = byId(id + "_pin");
    await put({ ...(r || {}), id: id + "_pin", kind: "admin2", ym: "setup", name: nm, pin: "", setup: await pinHash("setup|" + id, code) }, `Admin setup code given for ${nm}`); render();
    popupMsg("Setup code for " + nm + ": " + code, `Give ${nm} this code: ${code}. ${nm} taps Admin, then ${nm}, types the code and chooses a PIN. The code works once.`); return; }
  if (b.id === "cancelAdm") { adminStep = ""; render(); return; }
  if (b.id === "admReset") { adminStep = "email"; render(); return; }
  if (b.dataset.appr || b.dataset.decl) { b.disabled = true; await decide(b.dataset.appr || b.dataset.decl, !!b.dataset.appr); return; }
  if (b.id === "skipMail") { askMail = false; render(); return; }
  if (b.dataset.mail) { const e = recs.find(r => r.id === b.dataset.mail); if (e) openEv(mailForm(e), "Email this breakdown"); return; }
  if (b.dataset.mdocs) { openEv(docsPanel(b.dataset.mdocs), `${b.dataset.mdocs} · documents`); return; }
  if (b.dataset.upload !== undefined) { const [m, d, sh, t] = b.dataset.upload.split("|"); if (m && isRB(m) && (t || "Checklist") === "Checklist") { openEv(preForm(m, null, d, sh), "Pre-use checklist"); return; } openEv(docForm(m, d, sh, t), "Upload documents"); return; }
  if (b.dataset.dshift) { const [m, d, sh] = b.dataset.dshift.split("|"); openEv(docsPanel(m, d + "|" + sh), `${m} · documents`); return; }
  if (b.dataset.dview) { await viewDoc(b.dataset.dview); return; }
  if (b.dataset.ddl) { await downloadDoc(b.dataset.ddl); return; }
  if (b.dataset.docsave) { await downloadDoc(b.dataset.docsave); return; }
  if (b.dataset.dmerge) { b.disabled = true; toast("Making one PDF…"); try { await docsPdf(b.dataset.dmerge.split(","), b.dataset.dname || "TKR documents"); } catch (e) { console.warn(e); toast("The PDF couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.fsub) { fSub = b.dataset.fsub; fPick = ""; render(); return; }
  if (b.dataset.docsh) { preSh = b.dataset.docsh; render(); return; }
  if (b.dataset.fpick !== undefined) { fPick = fPick === b.dataset.fpick ? "" : b.dataset.fpick; render(); return; }
  if (b.dataset.need) { if (!me) return; const L = needList(), t = b.dataset.need, nx = L.includes(t) ? L.filter(x => x !== t) : [...L, t]; if (!nx.length) { toast("Keep at least one document."); return; }
    await put({ id: "dneed", kind: "dneed", ym: "setup", list: NEED_ALL.filter(x => nx.includes(x)) }, `Documents needed per shift: ${nx.join(", ")}`); render(); return; }
  if (b.dataset.fm !== undefined) { fMach = b.dataset.fm; if (tab === "files" && fSub === "files") window.scrollTo(0, 0); render(); return; }
  if (b.dataset.preundo) { if (!(await ask("Undo the last checklist save?", lastPre?.prev ? "The checklist goes back to how it was before you saved." : "The checklist you just saved is taken off. You can capture it again."))) return; await undoPre(); return; }
  if (b.dataset.preedit) { const p = R("pre").find(x => x.id === b.dataset.preedit); if (p) openEv(preForm(p.machine, p.id, p.date, p.shift), "Pre-use checklist"); return; }
  if (b.dataset.picdd) { const [pd, ps] = b.dataset.picdd.split("|"); picDay = pd; picSh = ps; await showPicture(shiftMessage(pd, ps || "Day")); return; }
  if (b.dataset.dd) { if (sheetDirty && !confirm("This sheet has changes that are not saved. Leave without saving?")) return; sheetDirty = false; dashDay = b.dataset.dd === "live" ? "" : b.dataset.dd; dashM = ""; tab = "now"; sheetSel = date = dashDay || today(); render(); window.scrollTo(0, 0); return; }
  if (b.dataset.ddm) { const m = shiftMonth(dashM || (dashDay || today()).slice(0, 7), +b.dataset.ddm); if (m <= today().slice(0, 7)) { dashM = m; render(); } return; }
  if (b.dataset.fday !== undefined) { rpKeep = null; fDay = b.dataset.fday; fMach = ""; fFind = ""; render(); window.scrollTo(0, 0); return; }
  if (b.dataset.lib) { rpKeep = null; if (b.dataset.lib === "up") { if (fFind) fFind = ""; else if (fMach) fMach = ""; else fDay = ""; } else { if (b.dataset.lib === "month") fDay = ""; fMach = ""; fFind = ""; } render(); scrollTo(0, 0); return; }
  if (b.dataset.ft !== undefined) { fType = b.dataset.ft && fType !== b.dataset.ft ? b.dataset.ft : ""; render(); return; }
  if (b.dataset.fzip) { b.disabled = true; try { await downloadList(fileList(), `New Control documents ${monthName(month)}${fMach ? " " + (fMach === "-" ? "General" : fMach) : ""}${fDay ? " " + fmt(fDay).replace(/\//g, "-") : ""}${fType ? " " + fType : ""}`); } catch (e) { console.warn(e); toast("The download couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.dzip) { b.disabled = true; try { await downloadAll(b.dataset.dzip); } catch (e) { console.warn(e); toast("The download couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.rpdf) { b.disabled = true; try { await rangePdf($("rpFrom").value, $("rpTo").value, $("rpKind").value, rpSel || (fMach && fMach !== "-" ? [fMach] : [])); } catch (e) { console.warn(e); toast("The PDF couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.chkdel) { if (!me?.admin) return; const L = b.dataset.chkdel === "all" ? chkEmpty().map(c => c.k + "|" + c.id) : [b.dataset.chkdel];
    if (!confirm(`Delete ${L.length} checklist${L.length === 1 ? "" : "s"} with no deviations and no comments? Their photos go too.`)) return; await chkDelete(L); return; }
  if (b.dataset.ddel) { const r = recs.find(x => x.id === b.dataset.ddel); if (!r) return; const pr = R("pre").find(p => p.doc === r.id);
    const a = await new Promise(res => { document.querySelector(".ccdone")?.remove(); const d = document.createElement("div"); d.className = "ccdone"; d.setAttribute("role", "alertdialog");
      d.innerHTML = `<div style="max-width:480px;text-align:left"><div class="big" style="font-size:20px">Delete ${esc(r.machine || "General")} · ${esc(r.type)}?</div><p style="margin:6px 0 14px">${esc(r.name)} · ${dow(r.date)} ${fmt(r.date)} ${esc(r.shift || "")} shift</p>
        <div style="display:grid;gap:8px">${pr ? `<button class="danger" data-a="both">Delete the file and its ${esc(pr.machine)} checklist ticks</button><button class="primary" data-a="file">Delete the file only (keep the ticks)</button>` : `<button class="danger" data-a="file">Delete it</button>`}<button class="ghost" data-a="no">Keep it</button></div></div>`;
      d.onclick = e => { const x = e.target.closest("button[data-a]"); if (!x) return; d.remove(); res(x.dataset.a); }; document.body.appendChild(d); });
    if (a === "both" && pr) await put({ ...pr, deleted: true }, `Deleted the ${pr.machine} pre-use checklist ${fmt(pr.date).slice(0, 5)} ${pr.shift}`);
    if (a === "file" && pr) await put({ ...pr, doc: "" });
    if (a === "file" || a === "both") { await put({ ...r, deleted: true }, `Deleted document ${r.type} ${r.machine}`); if (r.machine && document.getElementById("evPanel") && tab !== "files") openEv(docsPanel(r.machine, r.date + "|" + r.shift), `${r.machine} · documents`); else closeEv(); render(); toast("Deleted."); } return; }
  if (b.dataset.addmg) { openEv(machForm(+b.dataset.addmg, "add"), "Add a machine"); return; }
  if (b.dataset.sitemg) { openEv(siteForm(+b.dataset.sitemg), "On site / not on site"); return; }
  if (b.dataset.site) { const [m, k] = b.dataset.site.split("|"), f = document.querySelector("#fSite [name=from]"), ms = toMs(f?.value) || Date.now();
    if (ms > Date.now()) { toast("Pick a time that has passed."); return; } await setSite(m, k === "off", ms); const gi = fleet().findIndex(([, L]) => L.includes(m)); openEv(siteForm(gi), "On site / not on site"); render(); toast(`${m} ${k === "off" ? "marked not on site" : "back on site"}.`); return; }
  if (b.dataset.rmmg) { openEv(machForm(+b.dataset.rmmg, "rm"), "Remove a machine"); return; }
  if (b.dataset.mtdxl !== undefined) { toast("Making the report…"); try { await exportBdReport(today().slice(0, 8) + "01", today()); } catch (e) { console.warn(e); toast("The report couldn't be made."); } return; }
  if (b.dataset.mntup) { document.getElementById("mntBar")?.remove(); const [id, t, d, sh] = b.dataset.mntup.split("|"); openEv(mntForm(id, t, d, sh), "Job card, quotation and requisition"); return; }
  if (b.dataset.mntclose !== undefined) { document.getElementById("mntBar")?.remove(); return; }
  if (b.dataset.mntpdf !== undefined) { const dd = b.dataset.mntd, f = dd || $("mntFrom")?.value || today(), t = dd || $("mntTo")?.value || f; if (t < f) { toast("The To date must be on or after the From date."); return; } if (!dd) { mntFrom = f; mntTo = t; } b.disabled = true; toast("Making the PDF…"); try { await mntPdf(f, t, b.dataset.mntpdf, b.dataset.mnts || ""); } catch (e) { console.warn(e); toast("The PDF couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.mntzip !== undefined) { b.disabled = true; try { await mntZip(mntDay || today(), b.dataset.mntzip); } catch (e) { console.warn(e); toast("The download couldn't be made."); } b.disabled = false; return; }
  if (b.dataset.mntday) { mntDay = addDays(mntDay || today(), +b.dataset.mntday); if (mntDay > today()) mntDay = today(); render(); return; }
  if (b.dataset.pitok) { const { d, sh } = shiftNow(), RB = fleet().flatMap(([g, L]) => /rock/i.test(g) ? L : []).filter(mc => !offNow(mc)), pit = RB.filter(mc => areaOf(d, mc, sh) === "Pit project");
    try { for (const mc of RB) { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }; if (!rec.area?.[sh]) await put({ ...rec, deleted: false, area: { ...(rec.area || {}), [sh]: areaOf(d, mc, sh) } }); }
      await put({ id: `areaok_${d}_${sh}`, kind: "areaok", ym: d.slice(0, 7), date: d, shift: sh, at: Date.now() }, `${sh} shift: in the Pit – ${pit.join(", ") || "none"}; the rest at Rompad`); } catch { toast("Only the controller on duty can confirm."); return; }
    render(); toast("Confirmed."); return; }
  if (b.dataset.svclog) { openEv(svcForm(b.dataset.svclog), `${b.dataset.svclog} · last service`); return; }
  if (b.dataset.precap !== undefined) { openEv(preForm(b.dataset.precap, b.dataset.preid), "Pre-use checklist"); return; }
  if (b.dataset.preday) { const { d: d0, sh: s0 } = shiftNow(); let d = preDay || d0, sh = preSh || s0; if (+b.dataset.preday < 0) { if (sh === "Night") sh = "Day"; else { sh = "Night"; d = addDays(d, -1); } } else { if (sh === "Day") sh = "Night"; else { sh = "Day"; d = addDays(d, 1); } } preDay = d; preSh = sh; render(); return; }
  if (b.dataset.prexl !== undefined) { try { await preExcel(); } catch (e) { console.warn(e); toast("The Excel file couldn't be made."); } return; }
  if (b.dataset.mntwa) { const t = mntWhatsApp(); if (b.dataset.mntwa === "wa") { window.open("https://wa.me/?text=" + encodeURIComponent(t), "_blank", "noopener"); return; }
    try { await navigator.clipboard.writeText(t); toast("List copied. Paste it in WhatsApp."); } catch { openEv(`<textarea style="width:100%;min-height:300px">${esc(t)}</textarea>`, "Job cards needed"); } return; }
  if (b.dataset.prewa !== undefined) { const t = preWhatsApp(); try { await navigator.clipboard.writeText(t); toast("Summary copied. Paste it in WhatsApp."); } catch { openEv(`<textarea style="width:100%;min-height:300px">${esc(t)}</textarea>`, "WhatsApp summary"); } return; }
  if (b.dataset.prefix) { await preFixed(b.dataset.prefix); return; }
  if (b.dataset.rateym) { rateYm = b.dataset.rateym; render(); return; }
  if (b.dataset.nowpart) { nowPart = b.dataset.nowpart; try { localStorage.setItem("cc-now-part", nowPart); } catch {} render(); scrollTo(0, 0); return; }
  if (b.dataset.tab) { if (b.dataset.tab === "files") { fDay = ""; fMach = ""; fFind = ""; } if (b.dataset.tab === "now" && tab === "now") dashDay = ""; tab = b.dataset.tab; closeSheet(app); render(); scrollTo(0, 0); return; }
  if (b.dataset.dnav) { date = addDays(date, +b.dataset.dnav); render(); return; }
  if (b.hasAttribute("data-today")) { date = today(); render(); return; }
  if (b.dataset.mnav) { rpKeep = null; month = shiftMonth(month, +b.dataset.mnav); render(); return; }
  if (b.dataset.sh) { if (sheetDirty && !confirm("This sheet has changes that are not saved. Leave without saving?")) return; sheetDirty = false; sheetSel = b.dataset.sh; if (sheetSel !== "month") { date = sheetSel; if (tab === "now") dashDay = sheetSel === today() ? "" : sheetSel; } render(); document.querySelector(".xltabs")?.scrollIntoView({ block: "start" }); return; }
  if (b.dataset.wbm) { if (sheetDirty && !confirm("This sheet has changes that are not saved. Leave without saving?")) return; sheetDirty = false; const m = shiftMonth((sheetSel === "month" ? date : sheetSel).slice(0, 7), +b.dataset.wbm), last = monthEnd(m) < today() ? monthEnd(m) : today(); date = last; sheetSel = sheetSel === "month" ? "month" : last; render(); return; }
  if (b.dataset.mgr) { showMessage(shiftMessage($("fDay").dataset.date, b.dataset.mgr, true)); return; }
  if (b.dataset.msg) { picDay = $("fDay")?.dataset.date || ""; picSh = b.dataset.msg === "Night" ? "Night" : b.dataset.msg === "Day" ? "Day" : ""; await showPicture(shiftMessage($("fDay").dataset.date, b.dataset.msg)); return; }
  if (b.dataset.saveonly) { b.disabled = true; try { await saveShift(b.dataset.saveonly, false); } catch (x) { console.warn(x); toast("It didn't save. Try again."); } finally { b.disabled = false; } return; }
  if (b.dataset.saveshift) { b.disabled = true; b.textContent = "Saving…"; try { await saveShift(b.dataset.saveshift); } catch (x) { console.warn(x); toast("It didn't save. Try again."); } finally { b.disabled = false; } return; }
  if (b.dataset.mach !== undefined) { const m = b.dataset.mach, open = statusNow(m); openEv(evForm({}, m), open ? `${m} · ${TYPES[open.type]}` : `${m} · log what happened`); return; }
  if (b.dataset.log !== undefined) { openEv(evForm(), "Log breakdown"); return; }
  if (b.dataset.edit) { const e = recs.find(r => r.id === b.dataset.edit); openEv(evForm(e), `${e.machine} · change`); return; }
  if (b.dataset.up) { backUp(b.dataset.up); return; }
  if (b.dataset.delev && !me.admin && evLocked(recs.find(r => r.id === b.dataset.delev))) { const e = recs.find(r => r.id === b.dataset.delev), why = document.querySelector("#fEv [name=why]")?.value.trim();
    if (!why) { toast("Type why it must be deleted, then tap again."); document.querySelector("#fEv [name=why]")?.focus(); return; }
    await addReq({ target: { type: "ev", id: e.id }, del: true, what: evTxt(e), fromTxt: evTxt(e), toTxt: "Delete it", to: null, why }); return; }
  if (b.dataset.delev) { const e = recs.find(r => r.id === b.dataset.delev); if (!confirm(`Delete this ${TYPES[e.type].toLowerCase()} of ${e.machine}?`)) return; await put({ ...e, deleted: true }, `Deleted ${e.machine} ${TYPES[e.type]} from ${hhmm(e.start)}`); closeEv(); render(); toast("Deleted"); return; }
  if (b.dataset.chk) { const [d, it, k] = b.dataset.chk.split("|"), id = chkKey(d, it), c = recs.find(r => r.id === id) || { id, kind: "chk", ym: d.slice(0, 7), date: d, item: it };
    const v = c[k] === "✓" ? "✗" : c[k] === "✗" ? "" : "✓"; await put({ ...c, [k]: v }, `${it} (${k}): ${v || "cleared"}`); const keep = app.querySelector(".sheet:not([hidden]) .sheet-body")?.scrollTop; render(); if (keep != null) { const sb = app.querySelector(".sheet:not([hidden]) .sheet-body"); if (sb) sb.scrollTop = keep; } return; }
  if (b.dataset.inv) { const [svc, dc] = b.dataset.inv.split("|"), id = invKey(month, svc, dc), c = recs.find(r => r.id === id) || { id, kind: "inv", ym: month, svc, doc: dc };
    const v = c.done === "✓" ? "✗" : c.done === "✗" ? "" : "✓"; await put({ ...c, done: v }, `${svc} – ${dc}: ${v || "cleared"}`); render(); return; }
  if (b.dataset.add) { const it = b.dataset.add, id = addKey(month, it), c = recs.find(r => r.id === id) || { id, kind: "add", ym: month, item: it };
    const v = c.done === "✓" ? "✗" : c.done === "✗" ? "" : "✓"; await put({ ...c, done: v }, `${it}: ${v || "cleared"}`); render(); return; }
  if (b.dataset.addm) { const gi = +b.dataset.addm, inp = app.querySelector(`[data-newm="${gi}"]`); if (await addMachine(gi, inp.value)) render(); return; }
  if (b.dataset.rmm) { const [, m] = b.dataset.rmm.split("|"); if (!confirm(`Take ${m} off the list? Its logged times stay.`)) return; await removeMachine(m); render(); return; }
  if (b.dataset.rmu) { if (!confirm("Remove yourself from this PC?")) return; const u = recs.find(r => r.id === b.dataset.rmu); await put({ ...u, deleted: true }); me = null; await metaSet("me", null); render(); return; }
  if (b.dataset.discard) { const n = undo.length; if (!n) return; if (!confirm("Discard everything changed since the last Save? The hour boxes, times, reasons and ticks go back to how they were.")) return;
    b.disabled = true; await discardChanges(); sheetDirty = false; render(); toast("Changes discarded. Everything is back to the last Save."); return; }
  if (b.id === "brMonth") { $("brFrom").value = today().slice(0, 8) + "01"; $("brTo").value = today().slice(8) === "01" ? today() : addDays(today(), -1); return; }
  if (b.id === "brGo") { const f = $("brFrom").value, t = $("brTo").value; if (!f || !t || t < f) { toast("Choose a From date before the To date."); return; } b.disabled = true; b.textContent = "Making the Excel file…";
    try { await exportBdReport(f, t); } catch (e) { console.warn(e); toast("The report couldn't be made: " + (e.message || e)); } b.disabled = false; b.textContent = "Download the report"; return; }
  if (b.id === "xl") { const f = $("cxFrom")?.value || month + "-01", t = $("cxTo")?.value || monthEnd(month); if (t < f) { toast("The To date must be after the From date."); return; }
    b.disabled = true; try { await exportXlsx(f, t); } catch (x) { console.warn(x); toast("The Excel file couldn't be made."); } b.disabled = false; return; }
  if (b.id === "bk") { const blob = new Blob([JSON.stringify({ kind: "tkr-control-backup", at: Date.now(), recs })], { type: "application/json" }); const { deliver } = await import("../lib/deliver.js"); deliver(blob, `TKR_Control_Room_backup_${today()}.json`); return; }
  if (b.id === "syncNow") { syncNow(true); return; }
  if (b.id === "syncOut") { await fire(); await fb.signOut(fb.auth); render(); return; }
}
async function submitH(ev) {
  const f = ev.target; ev.preventDefault();
  if (f.id === "fPre") { await savePre(f); return; }
  if (f.id === "fMnt") { await saveMnt(f); return; }
  if (f.id === "fSvc") { const mc = f.dataset.mc, r = String(f.elements.r.value).trim().replace(/\s/g, "").replace(",", "."), d = f.elements.d.value, n = f.elements.n.value.trim(); if (!/^\d+(\.\d+)?$/.test(r)) { toast("Type the hour meter reading as a number."); return; }
    await put({ id: "svc_" + uid(), kind: "svc", ym: d.slice(0, 7), date: d, machine: mc, reading: +r, note: n }, `${mc} service logged at ${mtxt(+r)} h (${fmt(d).slice(0, 5)})${n ? " · " + n : ""}`); closeEv(); render(); toast(`Service saved. Next service: ${pmText(mc)} left.`); return; }
  if (f.id === "fAdd") { const name = f.elements.name.value.trim().replace(/\s+/g, " "), p = f.elements.pin.value, p2 = f.elements.pin2.value;
    if (name.length < 3) { toast("Type your name and surname."); return; } if (!/^\d{4}$/.test(p)) { toast("The PIN must be 4 numbers."); return; } if (p !== p2) { toast("The two PINs are not the same."); return; }
    if (R("user").some(u => u.name.toLowerCase() === name.toLowerCase())) { toast("That name is already on this PC. Tap it to sign in."); addingMe = false; render(); return; }
    await put({ id: "user_" + uid(), kind: "user", ym: "setup", name, pin: await pinHash(name, p), addedAt: Date.now(), status: "pending" }, `${name} asked to be a controller`);
    addingMe = false; render(); syncSoon(); popupMsg("Sent to the admin", `${name}, the admin must approve you first. Once approved, tap your name and type your PIN.${navigator.onLine ? "" : " The request sends when this PC has signal."}`); return; }
  if (f.id === "fNewPin") { const u = recs.find(r => r.id === pinFor), p = f.elements.pin.value.trim(), p2 = f.elements.pin2.value.trim();
    if (!/^\d{4}$/.test(p)) { $("pinErr").textContent = "The PIN must be 4 numbers."; return; } if (p !== p2) { $("pinErr").textContent = "The two PINs are not the same."; return; }
    if (!u || u.pin) return; if (!await startSession(u)) return; await put({ ...u, pin: await pinHash(u.name, p) }, `${u.name} chose a new PIN`); pinFor = null; askMail = true; render(); toast("New PIN saved."); return; }
  if (f.id === "fPin") { const u = recs.find(r => r.id === pinFor); if (u && !okUser(u)) { $("pinErr").textContent = "The admin hasn't approved you yet."; return; }
    const pv = f.elements.pin.value.replace(/\D/g, "").slice(-4), same = x => R("user").filter(y => y.name.trim().toLowerCase() === x.name.trim().toLowerCase() && okUser(y));
    let hit = null; if (u) for (const y of same(u)) if (y.pin && y.pin === await pinHash(y.name, pv)) { hit = y; break; }   // the same name added on two PCs: either PIN works
    if (u && !hit && navigator.onLine) { $("pinErr").textContent = "Checking with the TKR app…"; try { await syncNow(false); } catch {} for (const y of same(u)) if (y.pin && y.pin === await pinHash(y.name, pv)) { hit = y; break; } }   // this PC may have an old copy
    if (hit) { if (!await startSession(hit)) return; pinFor = null; askMail = true; render(); }
    else { $("pinErr").textContent = "Wrong PIN. Try again."; f.elements.pin.value = ""; f.elements.pin.focus(); } return; }
  if (f.id === "fAdm") { if (!navigator.onLine) { toast("The first admin sign-in needs signal."); return; } const p = f.elements.pin.value; if (!/^\d{4}$/.test(p)) { toast("The PIN must be 4 numbers."); return; }
    try { const m = await import("../lib/firebase.js"); admApp = admApp || m.initializeApp(FB_CFG, "ctrlAdmin"); const auth = m.getAuth(admApp);
      const c = await m.signInWithEmailAndPassword(auth, toLogin(f.elements.e.value), f.elements.p.value), em = String(c?.user?.email || "").toLowerCase(); await m.signOut(auth).catch(() => {});
      const aid = ADM_EMAIL[em]; if (aid) { const A = ADMINS.find(x => x.id === aid), old = byId(aid + "_pin");   // restore the admin: new PIN, any setup code cleared
        await put({ ...(old || {}), id: aid + "_pin", kind: "admin2", ym: "setup", name: A.name, pin: await pinHash("admin2|" + aid, p), setup: "", deleted: false }, `${A.name} signed in with the TKR email and set a new admin PIN`);
        await startSession({ id: aid, name: A.name + " (admin)", admin: true }); adminStep = ""; tab = "req"; render(); toast("You're back in as admin. Your new PIN works from now on."); return; }
      if (!CTRL_ADMIN.includes(em)) { toast("Only New Control admins can sign in here."); return; }
      const a = await put({ id: "admin_" + em.replace(/\W+/g, ""), kind: "admin", ym: "setup", email: em, name: "Muneer (admin)", pin: await pinHash("admin|" + em, p) });
      await startSession({ id: a.id, name: a.name, admin: true }); adminStep = ""; tab = "req"; render(); toast("Signed in as admin. Next time your PIN is enough."); }
    catch (x) { console.warn(x); const c = String(x?.code || ""), msg = c.includes("too-many-requests") ? "Too many tries – Firebase has paused sign-in for a few minutes. Wait, or tap Forgot password." : c.includes("network") ? "No signal reached the TKR app. Try again with signal." : c.includes("invalid-email") ? "That email isn't right. Use muneer@tkroperations.com." : "The email or password is wrong. Use muneer@tkroperations.com and your TKR app password, or tap Forgot password.";
      if ($("admErr")) $("admErr").textContent = msg; toast(msg); } return; }
  if (f.id === "fAdm2") { const id = f.dataset.id, a = ADMINS.find(x => x.id === id), p = f.elements.pin.value; if (!/^\d{4}$/.test(p)) { $("pinErr").textContent = "The PIN must be 4 numbers."; return; }
    const h = await pinHash("admin2|" + id, p), cur = admPin(id);
    if (!cur) { const sc = admSetup(id), first = !ADMINS.some(x => admPin(x.id)); if (!first && (!sc || sc !== await pinHash("setup|" + id, f.elements.code.value.trim()))) { $("pinErr").textContent = sc ? "That setup code is wrong." : "Ask the other admin for a setup code first (Requests → Admin PINs)."; return; }
      if (p !== f.elements.pin2.value) { $("pinErr").textContent = "The two PINs are not the same."; return; } await put({ id: id + "_pin", kind: "admin2", ym: "setup", name: a.name, pin: h, setup: "" }, `${a.name} set an admin PIN`); }
    else if (cur !== h) { $("pinErr").textContent = "Wrong PIN. Try again."; f.elements.pin.value = ""; f.elements.pin.focus(); return; }
    await startSession({ id, name: a.name + " (admin)", admin: true }); adminStep = ""; tab = "req"; render(); return; }
  if (f.id === "fAdmPin") { const a = adminRec(); if (a && a.pin === await pinHash("admin|" + a.email, f.elements.pin.value)) { await startSession({ id: a.id, name: a.name, admin: true }); adminStep = ""; tab = "req"; render(); }
    else { $("pinErr").textContent = "Wrong PIN. Try again."; f.elements.pin.value = ""; f.elements.pin.focus(); } return; }
  if (f.id === "fMailTo") { const v = cleanMails(f.elements.to.value); const u = recs.find(r => r.id === me.id); if (u) await put({ ...u, mailTo: v }); me.mailTo = v; askMail = false; render(); toast(v ? "Saved. Breakdowns can be emailed to " + v + "." : "Saved."); return; }
  if (f.id === "fMail") { const to = [...f.querySelectorAll("input[name=to]:checked")].map(x => x.value).concat(cleanMails(f.elements.extra.value).split(", ").filter(Boolean));
    if (!to.length) { toast("Tick or type at least one email address."); return; }
    location.href = `mailto:${encodeURIComponent([...new Set(to)].join(","))}?subject=${encodeURIComponent(f.elements.subj.value)}&body=${encodeURIComponent(f.elements.body.value)}`; closeEv(); return; }
  if (f.id === "fDoc") { await saveDocs(f); return; }
  if (f.id === "fReq") { const t = JSON.parse(f.elements.t.value), x = reqTarget(t), to = f.elements.to.value.trim(), why = f.elements.why.value.trim();
    if (to === (x.now || "")) { toast("That is the same as now."); return; } if (!why) { toast("Say why it must change."); return; }
    await addReq({ target: t, what: x.what, fromTxt: x.now || "empty", toTxt: to || "empty", to, why }); return; }
  if (f.id === "fMach") { const gi = +f.dataset.gi, v = f.elements.m.value;
    if (f.dataset.mode === "add") { if (await addMachine(gi, v)) { closeEv(); render(); } } else { if (!confirm(`Take ${v} off the list? Its logged times are kept.`)) return; await removeMachine(v); closeEv(); render(); toast(v + " removed."); } return; }
  if (f.id === "fPM") { if (!me?.admin) return; const at = {}, every = {}; for (const mc of fleet().flatMap(([, L]) => L)) { const v = f.elements["p_" + mc]?.value.trim().replace(",", "."), e = f.elements["e_" + mc]?.value.trim().replace(",", "."); if (v) { if (isNaN(+v)) { toast(`${mc}: type a number`); return; } at[mc] = +v; } if (e) { if (isNaN(+e) || +e <= 0) { toast(`${mc}: type the interval in hours`); return; } every[mc] = +e; } }
    await put({ ...(pmRec() || {}), id: "pmnext", kind: "pmnext", ym: "setup", at, every }, "Service intervals and due readings saved"); toast("Saved."); render(); return; }
  if (f.id === "fTgt") { if (!me?.admin) return; const g = k => f.elements[k].value.trim(), from = g("from"), to = g("to"); if (to < from) { toast("The To month must be after the From month."); return; }
    const hrs = {}; for (const el of f.querySelectorAll("input[name^=h_]")) { const v = parseFloat(el.value.replace(",", ".")); if (v > 0) hrs[el.name.slice(2)] = v; }
    const old = tgtRec(), metres = parseFloat(g("metres").replace(/\s/g, "").replace(",", ".")) || 0;
    await put({ ...(old || {}), id: "targets", kind: "targets", ym: "setup", from, to, metres, hrs, ach: old?.ach || {}, deleted: false }, `Targets set: ${fmtM(from)} to ${fmtM(to)}${metres ? ` · ${metres} m` : ""}${Object.keys(hrs).length ? ` · hours for ${Object.keys(hrs).length} machines` : ""}`);
    await keepAchieved(); render(); toast("Targets saved."); return; }
  if (f.id === "fEv") { const v = k => f.elements[k].value, s = v("start"), e = v("end");
    if (e && toMs(e) <= toMs(s)) { toast("The end time must be after the start time."); return; }
    if (toMs(s) > Date.now() + 6e4 || (e && toMs(e) > Date.now() + 6e4)) { toast("That time hasn't come yet. Check the time typed."); return; }   // checked when saving, not when the form opened
    const old = v("eid") ? recs.find(r => r.id === v("eid")) : null;
    if (old && !me.admin) { const prop = { machine: v("machine"), type: f.querySelector("input[name=type]:checked").value, start: s, end: e, reason: v("reason").trim() };
      if (Object.keys(prop).some(k => (old[k] || "") !== (prop[k] || "") && lockedV(old, k))) { const why = f.elements.why?.value.trim();
        if (!why) { toast("Say why it must change, for the admin."); f.elements.why?.focus(); return; }
        await addReq({ target: { type: "ev", id: old.id }, what: evTxt(old), fromTxt: evTxt(old), toTxt: evTxt(prop), to: prop, why }); return; } }
    const rec = { ...(old || {}), grid: 0, id: old?.id || "ev_" + uid(), kind: "ev", ym: s.slice(0, 7), machine: v("machine"), group: groupOf(v("machine")), type: f.querySelector("input[name=type]:checked").value, start: s, end: e, reason: v("reason").trim(), action: (f.elements.action?.value || "").trim(), owner: (f.elements.owner?.value || "").trim(), eta: f.elements.eta?.value || "", endBy: e && !old?.end ? me.name : old?.endBy || "" };
    await put(rec, `${old ? "Changed" : "Logged"} ${rec.machine}: ${TYPES[rec.type]} ${hhmm(s)}${e ? "–" + hhmm(e) : " (still going)"}${rec.reason ? " · " + rec.reason : ""}${rec.action ? " · action: " + rec.action : ""}${rec.owner ? " · " + rec.owner : ""}${rec.eta ? " · ETA " + fmt(rec.eta) : ""}`);
    if (old && old.type !== rec.type) await retypeBoxes(rec.machine, toMs(rec.start), rec.end ? toMs(rec.end) : 0, old.type, rec.type);   // the hour boxes follow the new kind
    const hc = f.elements.hourcell?.value; if (hc) { const [hd, hm2, hh] = hc.split("|"); await clearRest(hd, hm2, +hh); }   // the whole-hour entry in that hour is replaced by the typed times
    closeEv(); render(); toast(`Saved: ${rec.machine} ${TYPES[rec.type].toLowerCase()} from ${hhmm(s)}${e ? " to " + hhmm(e) : ""}.`); 
    if (!old && rec.type === "BD" && mailList().length) openEv(mailForm(recs.find(x => x.id === rec.id) || rec), "Email this breakdown"); return; }
  if (f.id === "fSync") { if (!navigator.onLine) { toast("Signing in needs signal."); return; } try { await fire(); await fb.signInWithEmailAndPassword(fb.auth, toLogin(f.elements.e.value), f.elements.p.value); toast("Signed in. The control room now sends to the TKR app by itself."); } catch { toast("Email or password is wrong."); } return; }
}
async function changeH(ev) {
  if (ev.target.dataset?.dddate) { const v = ev.target.value; if (!v || v > today()) return; if (sheetDirty && !confirm("This sheet has changes that are not saved. Leave without saving?")) return; sheetDirty = false; dashDay = v === today() ? "" : v; dashM = ""; sheetSel = date = v; render(); window.scrollTo(0, 0); return; }
  if (ev.target.closest?.("#fDoc") && ["t", "m"].includes(ev.target.name)) { const f = ev.target.form; if (f.elements.t.value === "Checklist" && isRB(f.elements.m.value)) { openEv(preForm(f.elements.m.value, null, f.elements.d.value, f.elements.sh.value), "Pre-use checklist"); return; } }
  if (ev.target.id === "docDate") { const v = ev.target.value; if (!v || v > today()) return; docDay = v === today() ? "" : v; preDay = v; month = v.slice(0, 7); fDay = v; fMach = ""; fFind = ""; render(); return; }
  if (ev.target.id === "mntPick") { mntDay = ev.target.value || today(); mntFrom = mntTo = null; render(); return; }
  if (ev.target.id === "mntFrom" || ev.target.id === "mntTo") { mntFrom = $("mntFrom").value; mntTo = $("mntTo").value; return; }
  if (ev.target.id === "fMach") { fMach = ev.target.value; render(); return; }
  if (ev.target.id === "fType") { fType = ev.target.value; render(); return; }
  if (ev.target.dataset?.preswitch) { const f = ev.target.form, t = ev.target.value; if (t !== "Checklist") openEv(docForm(f.elements.eq?.value || f.elements.m?.value || "", f.elements.d.value, f.elements.sh.value, t), "Upload documents"); return; }
  if (ev.target.dataset?.mntimp) { const fl = ev.target.files?.[0]; ev.target.value = ""; if (fl && me) { toast("Importing the pack…"); try { await importPack(fl); } catch (e) { console.warn(e); toast("The pack couldn't be imported."); } } return; }
  if (ev.target.dataset?.shdate) { const v = ev.target.value; if (!v || v > today()) return; if (sheetDirty && !confirm("This sheet has changes that are not saved. Leave without saving?")) return; sheetDirty = false; sheetSel = v; date = v; if (tab === "now") dashDay = v === today() ? "" : v; render(); return; }
  if (!me) return;
  const t = ev.target;
  if (t.dataset.cell !== undefined) { const [mc, h] = t.dataset.cell.split("|"); await setCell($("fDay").dataset.date, mc, +h, t.value); render(); app.querySelector(`select[data-cell="${CSS.escape(t.dataset.cell)}"]`)?.focus({ preventScroll: true }); return; }
  if (t.dataset.pitd) { const [mc, d, sh] = t.dataset.pitd.split("|"), id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, v = t.checked ? "Pit project" : "Rompad";
    try { await put({ ...rec, deleted: false, area: { ...(rec.area || {}), [sh]: v } }, `${mc} ${sh.toLowerCase()} shift ${fmt(d).slice(0, 5)}: ${t.checked ? "in the Pit" : "at Rompad"}`); } catch { toast("Only the controller on duty can change this."); } render(); return; }
  if (t.dataset.pit) { const { d, sh } = shiftNow(), mc = t.dataset.pit, id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }, v = t.checked ? "Pit project" : "Rompad";
    try { await put({ ...rec, deleted: false, area: { ...(rec.area || {}), [sh]: v } }, `${mc} ${sh.toLowerCase()} shift: ${t.checked ? "in the Pit" : "at Rompad"}`); toast(`${mc}: ${t.checked ? "Pit" : "Rompad"}`); } catch { toast("Only the controller on duty can change this."); } render(); return; }
  if (t.dataset.area) { const f = $("fDay"), tr = t.closest("table.av"), mc = t.dataset.area, d = f.dataset.date, sh = tr.dataset.shift, id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
    await put({ ...rec, deleted: false, area: { ...(rec.area || {}), [sh]: t.value } }, `${mc} ${sh.toLowerCase()} shift work area: ${t.value}`); toast("Saved"); render(); return; }
  if (t.dataset.meter) { const f = $("fDay"), tr = t.closest("table.av"), [mc, k] = t.dataset.meter.split("|"); if (await setMeter(mc, f.dataset.date, tr.dataset.shift, k, t.value)) { toast("Saved"); render(); } else render(); return; }
  if (t.dataset.reason !== undefined) { const f = $("fDay"), tr = t.closest("table.av"); await setReason(t.dataset.reason, f.dataset.date, tr.dataset.shift, t.value.trim()); toast("Saved"); return; }
  if (t.closest && t.closest("#fDay") && t.closest("tr[data-item]")) { const f = $("fDay"), d = f.dataset.date, tr = t.closest("tr[data-item]"), it = tr.dataset.item, id = chkKey(d, it);
    const c = recs.find(r => r.id === id) || { id, kind: "chk", ym: d.slice(0, 7), date: d, item: it }; await put({ ...c, [t.dataset.c]: t.value.trim() }, `${it} (${t.dataset.c}): ${t.value.trim() || "cleared"}`);
    if (t.tagName === "SELECT") { const keep = scrollY, ws = app.querySelector(".xlsheet")?.scrollTop; render(); scrollTo(0, keep); const w = app.querySelector(".xlsheet"); if (w && ws != null) w.scrollTop = ws; } else toast("Saved"); return; }
  if (t.closest && t.closest("#fDay")) return;
  if (t.id === "dPick") { date = t.value || today(); render(); return; }
  if (t.dataset.chkc) { const [d, it] = t.dataset.chkc.split("|"), id = chkKey(d, it), c = recs.find(r => r.id === id) || { id, kind: "chk", ym: d.slice(0, 7), date: d, item: it }; await put({ ...c, comment: t.value.trim() }, `${it}: comment`); toast("Saved"); return; }
  if (t.dataset.addc) { const [it, k] = t.dataset.addc.split("|"), id = addKey(month, it), c = recs.find(r => r.id === id) || { id, kind: "add", ym: month, item: it }; await put({ ...c, [k]: t.value.trim() }, `${it}: ${k}`); toast("Saved"); return; }
  if (t.id === "rs" && t.files[0]) { try { const d = JSON.parse(await t.files[0].text()); let n = 0; for (const r of d.recs || []) { const have = recs.find(x => x.id === r.id); if (!have || (r.editedAt || 0) > (have.editedAt || 0)) { await tx("readwrite", tt => tt.objectStore("rec").put({ ...r, synced: 0 })); n++; } } recs = await all(); bump(); render(); toast(`Backup loaded: ${n} changes added.`); } catch { toast("That file is not a New Control backup."); } }
}
app.addEventListener("click", clickH); app.addEventListener("submit", e => track(submitH(e))); app.addEventListener("change", e => { lastHtml = ""; track(changeH(e)); }); app.addEventListener("input", () => { lastHtml = ""; }, true);
app.addEventListener("input", ev => { if (ev.target.id !== "fFind") return; fFind = ev.target.value; clearTimeout(fFind.t); const pos = ev.target.selectionStart; render(); const x = $("fFind"); if (x) { x.focus(); x.setSelectionRange(pos, pos); } }); $("who").addEventListener("click", clickH);

/* ---------- sync with the TKR app when there is signal ---------- */
const FB_CFG = { apiKey: "AIzaSyALzOBLObrONGVD1bS0Tz02aNKhQ40TRoI", authDomain: "tkr-operations-app.firebaseapp.com", projectId: "tkr-operations-app",
  storageBucket: "tkr-operations-app.firebasestorage.app", messagingSenderId: "158080247079", appId: "1:158080247079:web:7cb7786d2b7f9ee172b502" };
const toLogin = v => { v = String(v || "").trim(); return v.includes("@") ? v : v.toLowerCase().replace(/[^a-z0-9]/g, "") + "@mgr.tkroperations.app"; };
let fb = null, fbUser = null; const sync = { busy: false, last: 0, msg: "" };
const waiting = () => recs.filter(r => !r.synced || r.synced < r.editedAt).length;
async function fire() {
  if (fb) return fb; const m = await import("../lib/firebase.js"), a = m.initializeApp(FB_CFG), auth = m.getAuth(a);
  fb = { ...m, auth, db: m.initializeFirestore(a, {}) };
  m.onAuthStateChanged(auth, u => { fbUser = u; if (u) syncNow(false); else if (navigator.onLine) m.signInAnonymously(auth).catch(() => {}); if (tab === "export") render(); });
  return fb;
}
/* availability per shift for the Document control calendar (Finance): every machine's available, breakdown and maintenance hours from the
   hour boxes and logged times, the same figures as the day sheets. Sent to the TKR app when it changes (at most once a minute). */
let availSent = { at: 0, h: {} };
async function availPublish() {
  if (!fbUser || Date.now() - availSent.at < 60000) return; availSent.at = Date.now();
  const yms = [today().slice(0, 7)]; if (+today().slice(8) <= 3) yms.unshift(addDays(today().slice(0, 7) + "-01", -1).slice(0, 7));
  const r2 = v => Math.round(v * 100) / 100;
  for (const ym of yms) { const out = {}, end = ym === today().slice(0, 7) ? today() : monthEnd(ym);
    for (let d = ym + "-01"; d <= end; d = addDays(d, 1)) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > Date.now()) continue;
      const M = {}, E = {}; let a = 0, b = 0, p = 0;   // E: on site but no hour boxes filled that shift (hour meter hours, if a closing was typed)
      for (const [g, L] of fleet(d)) for (const mc of L) { if (offShift(mc, d, sh)) continue; const x = shiftSum(mc, d, sh); if (!x.filled && !x.down) { const h = shiftMachHrs(d, mc, sh); E[mc] = h ? r2(h) : 0; continue; }
        M[mc] = [r2(x.avail), r2(x.BD), r2(x.PM), g]; a += x.avail; b += x.BD; p += x.PM; }
      if (Object.keys(M).length || Object.keys(E).length) out[`${+d.slice(8)}|${sh[0]}`] = { a: r2(a), b: r2(b), p: r2(p), m: M, e: E }; }
    const h = JSON.stringify(out); if (availSent.h[ym] === h) continue;
    await fb.setDoc(fb.doc(fb.db, "ctrl", "avsum_" + ym), { kind: "avsum", ym: "avsum", month: ym, sh: out, at: Date.now(), v: 206 }); availSent.h[ym] = h; }
}
let syncT = 0; const syncSoon = () => { clearTimeout(syncT); syncT = setTimeout(() => syncNow(false), 4000); };
async function syncNow(manual) {
  if (sync.busy || !navigator.onLine) { if (manual && !navigator.onLine) toast("No signal now. It sends by itself when there is signal."); return; }
  try { await fire(); } catch { return; }
  if (!fbUser) { try { fbUser = (await fb.signInAnonymously(fb.auth)).user; } catch (e) { console.warn(e); if (manual) toast("Couldn't reach the TKR app. It tries again by itself."); return; } }
  sync.busy = true;
  try { const { db, collection, doc, setDoc, getDocs, query, where } = fb;
    for (const r of recs.filter(r => r.kind === "doc" && !r.up && !r.deleted)) { let ok = true;
      for (let i = 0; i < (r.parts || 1); i++) { const data = await fileGet(`${r.fid}_${i}`); if (!data) { ok = false; break; } await setDoc(doc(db, "ctrl", `file_${r.fid}_${i}`), { kind: "file", ym: "files", data, v: 206 }); }
      if (ok) { r.up = 1; r.editedAt = Date.now(); r.synced = 0; await tx("readwrite", t => t.objectStore("rec").put(r)); } }
    const clean = o => JSON.parse(JSON.stringify(o));   // Firestore refuses empty (undefined) values: one such record used to stop all sending
    let bad = 0, sentN = 0;
    for (const r of recs.filter(r => !r.synced || r.synced < r.editedAt)) { sentN++; try { const { synced, pin, ...out } = r;
      let mergedHr = null;
      try { const cur = await fb.getDoc(doc(db, "ctrl", r.id)); if (cur.exists()) { const sv = cur.data();
        if (r.kind === "hr" && !r.deleted && !sv.deleted) { const cells = {}, ct = {}, A = r.cells || {}, B = sv.cells || {}, ta = r.ct || {}, tb = sv.ct || {};   // box by box: the newest change wins, an emptied box stays empty
          for (const k of new Set([...Object.keys(A), ...Object.keys(B), ...Object.keys(ta), ...Object.keys(tb)])) { const useA = (ta[k] || 0) >= (tb[k] || 0); const v = useA ? A[k] : B[k]; if (v) cells[k] = v; ct[k] = Math.max(ta[k] || 0, tb[k] || 0); }
          mergedHr = { ...sv, ...r, cells, ct, meter: { ...(sv.meter || {}), ...(r.meter || {}) }, notes: { ...(sv.notes || {}), ...(r.notes || {}) }, editedAt: Math.max(r.editedAt || 0, sv.editedAt || 0) }; }
        else if ((sv.editedAt || 0) > (r.editedAt || 0)) continue; } } catch {}   // a newer copy is already in the TKR app: don't write an older one over it
      if (mergedHr) { const { synced: _s, pin: _p, ...mo } = mergedHr; await setDoc(doc(db, "ctrl", r.id), clean({ ...mo, v: 206 })); Object.assign(r, mergedHr); r.synced = r.editedAt; await tx("readwrite", t => t.objectStore("rec").put(r)); continue; }
      await setDoc(doc(db, "ctrl", r.id), clean({ ...(r.kind === "user" ? { ...out, pin } : out), v: 206 })); r.synced = r.editedAt; await tx("readwrite", t => t.objectStore("rec").put(r)); }
      catch (e) { bad++; console.warn("not sent", r.id, e); if (e?.code === "unavailable") throw e; } }   // one record that can't be sent no longer holds back the rest
    const yms = ["setup", shiftMonth(today().slice(0, 7), -1), today().slice(0, 7)]; if (!yms.includes(month)) yms.push(month);
    const full = !liveOff || liveKey !== yms.join(",") || Date.now() - (sync.fullAt || 0) > 30 * 6e4;   // the live feed brings other PCs' changes the moment they are sent; a full read only every 30 minutes as a check
    const snap = full ? await getDocs(query(collection(db, "ctrl"), where("ym", "in", yms))) : { docs: [] }; if (full) sync.fullAt = Date.now();
    const ix = new Map(recs.map(x => [x.id, x])), NW = []; for (const d of snap.docs) { const r = d.data(), have = ix.get(r.id);   // one lookup table and one write for the whole read (it used to search every record for every record)
      if (r.id && (!have || (r.editedAt || 0) > (have.editedAt || 0))) NW.push({ ...r, synced: r.editedAt }); }
    if (NW.length) await tx("readwrite", t => { const st = t.objectStore("rec"); for (const x of NW) st.put(x); }); let n = NW.length;
    const changed = n || sentN || manual; if (changed) { recs = await all(); bump(); } sync.changed = changed; dutyCheck(); await approvePhumi().catch(() => {}); if (me) { const W = e => console.warn(e); await backfillRigs().catch(W); await busUpdate().catch(W); await seedFleetReports().catch(W); await clearAhead().catch(W); await purgeFuture().catch(W); await undoDay21().catch(W); await restoreDay21().catch(W); await busesDown21().catch(W); await joinRuns().catch(W); await cof22().catch(W); await seedChats2().catch(e => console.warn(e)); await fixDown26().catch(e => console.warn(e)); await drillsZero().catch(e => console.warn(e)); await seedReports3().catch(e => console.warn(e)); await seedAreas().catch(e => console.warn(e)); await meterFix26().catch(e => console.warn(e)); await meterFix10n().catch(e => console.warn(e)); await night05().catch(e => console.warn(e)); await supportNight05().catch(e => console.warn(e)); await fixStarts05().catch(e => console.warn(e)); await fillEmpty05().catch(e => console.warn(e)); await seedShiftFrom(SH_06D).catch(e => console.warn(e)); await seedShiftFrom(SH_06N).catch(e => console.warn(e)); await since04().catch(e => console.warn(e)); await busDown06().catch(e => console.warn(e)); await ldvCarry06().catch(e => console.warn(e)); for (const S of [SH_07D, SH_07N, SH_08D, SH_08N]) await seedShiftFrom(S).catch(e => console.warn(e)); await bus09().catch(e => console.warn(e)); await busFix09().catch(e => console.warn(e)); await today09().catch(e => console.warn(e)); await reopen09().catch(e => console.warn(e)); await fix0809().catch(e => console.warn(e)); await add22().catch(e => console.warn(e)); await chats14().catch(e => console.warn(e)); await fixNight27().catch(e => console.warn(e)); await jcStops30().catch(e => console.warn(e)); await retire30().catch(e => console.warn(e)); await retire14().catch(e => console.warn(e)); autoPack30().catch(e => console.warn(e)).then(() => fix21()).catch(e => console.warn(e)); await seedSvc().catch(e => console.warn(e)); await healCells(); await fixNames().catch(e => console.warn(e)); await keepAchieved(); } else { await seedShiftFrom(SH_06D).catch(e => console.warn(e)); await seedShiftFrom(SH_06N).catch(e => console.warn(e)); await since04().catch(e => console.warn(e)); await busDown06().catch(e => console.warn(e)); await ldvCarry06().catch(e => console.warn(e)); for (const S of [SH_07D, SH_07N, SH_08D, SH_08N]) await seedShiftFrom(S).catch(e => console.warn(e)); await bus09().catch(e => console.warn(e)); await busFix09().catch(e => console.warn(e)); await today09().catch(e => console.warn(e)); await reopen09().catch(e => console.warn(e)); await fix0809().catch(e => console.warn(e)); await add22().catch(e => console.warn(e)); await chats14().catch(e => console.warn(e)); } sync.bad = bad; if (!bad) { sync.last = Date.now(); await metaSet("syncLast", sync.last); } liveWatch(yms); sync.msg = `Sent and checked ${new Date(Date.now()).toTimeString().slice(0, 5)}${n ? ` · ${n} changes from other devices` : ""}.`;
    availPublish().catch(e => console.warn(e));
    if (manual) toast("The TKR app is up to date.");
  } catch (e) { console.warn(e); sync.msg = e?.code === "permission-denied" ? "The TKR app's Firebase rules don't allow New Control yet (Muneer publishes them once)." : "Couldn't reach the TKR app. It tries again by itself."; if (manual) toast(sync.msg); }
  sync.busy = false; if (sync.changed === 0 || sync.changed === false) { sync.changed = null; return; } sync.changed = null; if (canRedraw()) render(); else { clearTimeout(liveT); liveT = setTimeout(function again() { if (canRedraw()) render(); else liveT = setTimeout(again, 3000); }, 3000); }
}
/* once: the hours from 01/11/2026 to 25/11/2026 filled in from the Rompad, breakdown report and support fleet WhatsApp groups (asked 26/11/2026).
   A status carries on until the chats report a change. Only empty boxes are filled; anything a controller captured stays. */
const CHAT_TL = {"TKRH011":[["2026-11-01T06:00","2026-11-01T17:47","OP",""],["2026-11-01T17:47","2026-11-01T20:42","SB",""],["2026-11-01T20:42","2026-11-02T17:52","OP",""],["2026-11-02T17:52","2026-11-02T17:58","SB",""],["2026-11-02T17:58","2026-11-03T17:24","OP",""],["2026-11-03T17:24","2026-11-03T17:35","SB",""],["2026-11-03T17:35","2026-11-04T05:35","OP",""],["2026-11-04T05:35","2026-11-04T05:38","SB",""],["2026-11-04T05:38","2026-11-05T05:47","OP",""],["2026-11-05T05:47","2026-11-05T08:07","SB",""],["2026-11-05T08:07","2026-11-07T07:10","OP",""],["2026-11-07T07:10","2026-11-07T15:03","BD","Leaking underneath Mechs are attending the machine"],["2026-11-07T15:03","2026-11-08T07:57","OP",""],["2026-11-08T07:57","2026-11-08T11:44","PM","Waiting for oil to be topped up"],["2026-11-08T11:44","2026-11-08T14:40","OP",""],["2026-11-08T14:40","2026-11-09T07:25","PM","Preventative maintenance"],["2026-11-09T07:25","2026-11-09T17:21","OP",""],["2026-11-09T17:21","2026-11-09T17:23","PM",""],["2026-11-09T17:23","2026-11-11T15:32","OP",""],["2026-11-11T15:32","2026-11-11T17:28","BD","IS OVER HEATING"],["2026-11-11T17:28","2026-11-11T23:41","OP",""],["2026-11-11T23:41","2026-11-12T05:29","BD",""],["2026-11-12T05:29","2026-11-12T05:40","SB",""],["2026-11-12T05:40","2026-11-12T09:17","BD",""],["2026-11-12T09:17","2026-11-12T17:55","OP",""],["2026-11-12T17:55","2026-11-12T17:56","SB",""],["2026-11-12T17:56","2026-11-13T05:34","OP",""],["2026-11-13T05:34","2026-11-13T17:56","SB",""],["2026-11-13T17:56","2026-11-13T19:40","OP",""],["2026-11-13T19:40","2026-11-13T21:28","PM","BOOKED FOR DAILY SERVICE AT 18H59"],["2026-11-13T21:28","2026-11-14T08:46","OP",""],["2026-11-14T08:46","2026-11-14T10:25","PM","booked for daily inspection at workshop. TKRH020 standing in"],["2026-11-14T10:25","2026-11-14T21:48","OP",""],["2026-11-14T21:48","2026-11-15T00:28","PM","booked for daily service at 21H22"],["2026-11-15T00:28","2026-11-16T08:18","OP",""],["2026-11-16T08:18","2026-11-16T09:06","PM","Booked for daily inspection"],["2026-11-16T09:06","2026-11-16T16:53","OP",""],["2026-11-16T16:53","2026-11-16T17:17","BD","Bracket pin is coming out Mechs are attending"],["2026-11-16T17:17","2026-11-17T08:52","OP",""],["2026-11-17T08:52","2026-11-17T10:57","BD","Hydraulic leak inside hummer. Mech busy inspecting the machine"],["2026-11-17T10:57","2026-11-17T23:10","OP",""],["2026-11-17T23:10","2026-11-18T00:02","BD","Voyager stockpile Bracket pin came out"],["2026-11-18T00:02","2026-11-19T09:51","OP",""],["2026-11-19T09:51","2026-11-19T13:44","PM","booked for daily service"],["2026-11-19T13:44","2026-11-21T10:07","OP",""],["2026-11-21T10:07","2026-11-21T14:14","BD","They are replacing moil"],["2026-11-21T14:14","2026-11-23T09:00","OP",""],["2026-11-23T09:00","2026-11-23T09:21","BD","Hammer pin came out"],["2026-11-23T09:21","2026-11-23T12:47","OP",""],["2026-11-23T12:47","2026-11-23T12:47","BD","Hammer pin is coming out Mechs are attending"],["2026-11-23T12:47","2026-11-25T17:38","OP",""],["2026-11-25T17:38","2026-11-25T17:39","SB",""],["2026-11-25T17:39","2026-11-26T06:00","OP",""]],"TKRH015":[["2026-11-01T06:00","2026-11-07T22:22","BD","Moil bush broken"],["2026-11-07T22:22","2026-11-10T19:32","OP",""],["2026-11-10T19:32","2026-11-11T12:52","BD","Moil lock protector came out"],["2026-11-11T12:52","2026-11-14T07:23","OP",""],["2026-11-14T07:23","2026-11-14T17:33","SB",""],["2026-11-14T17:33","2026-11-14T19:36","OP",""],["2026-11-14T19:36","2026-11-15T05:48","SB",""],["2026-11-15T05:48","2026-11-15T05:51","OP",""],["2026-11-15T05:51","2026-11-15T07:32","SB",""],["2026-11-15T07:32","2026-11-15T12:12","OP",""],["2026-11-15T12:12","2026-11-15T14:50","PM","Booked for 1000hr service"],["2026-11-15T14:50","2026-11-16T12:20","OP",""],["2026-11-16T12:20","2026-11-16T14:51","BD","Windscreen is currently under repair"],["2026-11-16T14:51","2026-11-17T08:52","OP",""],["2026-11-17T08:52","2026-11-17T11:16","PM",""],["2026-11-17T11:16","2026-11-21T05:44","OP",""],["2026-11-21T05:44","2026-11-21T23:23","BD","Hummer adapter broken"],["2026-11-21T23:23","2026-11-23T01:52","OP",""],["2026-11-23T01:52","2026-11-23T09:00","BD","electrical fault"],["2026-11-23T09:00","2026-11-23T20:42","OP",""],["2026-11-23T20:42","2026-11-23T22:53","BD","pin is coming out, Mechs attended to it"],["2026-11-23T22:53","2026-11-24T12:51","OP",""],["2026-11-24T12:51","2026-11-24T16:35","BD","hummer pin dislodged"],["2026-11-24T16:35","2026-11-25T08:41","OP",""],["2026-11-25T08:41","2026-11-25T09:24","BD","TRAVELING alarm not working."],["2026-11-25T09:24","2026-11-25T10:01","OP",""],["2026-11-25T10:01","2026-11-25T12:31","BD","hummer pin dislodged Machine tramming to workshop."],["2026-11-25T12:31","2026-11-26T06:00","OP",""]],"TKRH017":[["2026-11-01T06:00","2026-11-01T16:13","OP",""],["2026-11-01T16:13","2026-11-02T14:10","BD","moil bush disloged"],["2026-11-02T14:10","2026-11-08T07:57","OP",""],["2026-11-08T07:57","2026-11-08T11:44","PM","Pit"],["2026-11-08T11:44","2026-11-08T22:38","OP",""],["2026-11-08T22:38","2026-11-09T05:27","BD","Fault finding:"],["2026-11-09T05:27","2026-11-09T07:25","OP",""],["2026-11-09T07:25","2026-11-09T12:08","BD","Hummer bolts missing"],["2026-11-09T12:08","2026-11-11T23:29","OP",""],["2026-11-11T23:29","2026-11-12T09:17","BD","two track pins disloged"],["2026-11-12T09:17","2026-11-12T17:55","OP",""],["2026-11-12T17:55","2026-11-12T17:56","BD",""],["2026-11-12T17:56","2026-11-17T14:51","OP",""],["2026-11-17T14:51","2026-11-18T16:48","BD","Aircon not working, mechanic to go to the mechanic for further instruction."],["2026-11-18T16:48","2026-11-24T11:06","OP",""],["2026-11-24T11:06","2026-11-24T12:30","BD","leaking oil can supervisor please send a mechanic"],["2026-11-24T12:30","2026-11-26T06:00","OP",""]],"TKRH019":[["2026-11-01T06:00","2026-11-08T11:44","BD","Hammer internal leakage An update will follow"],["2026-11-08T11:44","2026-11-09T02:07","OP",""],["2026-11-09T02:07","2026-11-09T05:27","BD",""],["2026-11-09T05:27","2026-11-10T19:32","OP",""],["2026-11-10T19:32","2026-11-11T12:52","BD",""],["2026-11-11T12:52","2026-11-11T15:32","OP",""],["2026-11-11T15:32","2026-11-11T17:28","BD","hummer instalation in progress"],["2026-11-11T17:28","2026-11-12T07:50","OP",""],["2026-11-12T07:50","2026-11-12T14:05","PM","BOOKED FOR DAILY SERVICE AT 07H30"],["2026-11-12T14:05","2026-11-13T10:13","OP",""],["2026-11-13T10:13","2026-11-13T10:59","BD","in the pit is currently defective due to a broken battery terminal. Mechanics are currentl"],["2026-11-13T10:59","2026-11-18T14:44","OP",""],["2026-11-18T14:44","2026-11-18T16:35","BD","Leaking hydraulic oil inside the hummer"],["2026-11-18T16:35","2026-11-18T17:44","OP",""],["2026-11-18T17:44","2026-11-18T22:45","SB",""],["2026-11-18T22:45","2026-11-18T23:24","OP",""],["2026-11-18T23:24","2026-11-23T14:08","BD","Leaking on the hammer"],["2026-11-23T14:08","2026-11-23T19:38","OP",""],["2026-11-23T19:38","2026-11-24T07:25","SB",""],["2026-11-24T07:25","2026-11-24T19:22","OP",""],["2026-11-24T19:22","2026-11-25T05:18","SB",""],["2026-11-25T05:18","2026-11-25T05:19","OP",""],["2026-11-25T05:19","2026-11-25T09:38","SB",""],["2026-11-25T09:38","2026-11-26T06:00","OP",""]],"TKRH020":[["2026-11-01T06:00","2026-11-02T03:55","OP",""],["2026-11-02T03:55","2026-11-02T04:07","BD","Hammer bolt came loose (Center bolt)"],["2026-11-02T04:07","2026-11-03T07:44","OP",""],["2026-11-03T07:44","2026-11-03T10:43","PM","booked for daily inspection"],["2026-11-03T10:43","2026-11-04T08:04","OP",""],["2026-11-04T08:04","2026-11-04T09:52","PM","booked for daily service"],["2026-11-04T09:52","2026-11-08T07:57","OP",""],["2026-11-08T07:57","2026-11-08T11:03","PM","Will tram to genesis grizzly"],["2026-11-08T11:03","2026-11-09T11:21","OP",""],["2026-11-09T11:21","2026-11-09T12:08","BD","mechanic done to replace bolts"],["2026-11-09T12:08","2026-11-10T20:33","OP",""],["2026-11-10T20:33","2026-11-10T22:10","PM","Booked for daily inspection"],["2026-11-10T22:10","2026-11-11T04:22","OP",""],["2026-11-11T04:22","2026-11-11T09:48","BD","Has a leakage Mechs to conduct inspection"],["2026-11-11T09:48","2026-11-13T21:28","OP",""],["2026-11-13T21:28","2026-11-14T00:27","PM","BOOKED FOR DAILY SERVICE AT 21h00"],["2026-11-14T00:27","2026-11-15T07:32","OP",""],["2026-11-15T07:32","2026-11-15T10:05","SB",""],["2026-11-15T10:05","2026-11-15T14:50","PM","Booked for 250hr service"],["2026-11-15T14:50","2026-11-16T23:04","OP",""],["2026-11-16T23:04","2026-11-17T14:51","BD","Hydraulic oil pipe leaking"],["2026-11-17T14:51","2026-11-18T17:43","OP",""],["2026-11-18T17:43","2026-11-18T17:44","BD",""],["2026-11-18T17:44","2026-11-19T08:08","OP",""],["2026-11-19T08:08","2026-11-19T09:51","PM","BOOKED FOR DAILY SERVICE AT 07H13"],["2026-11-19T09:51","2026-11-20T05:40","OP",""],["2026-11-20T05:40","2026-11-20T07:46","BD","Hummer bracket M16  bolt and nut missing"],["2026-11-20T07:46","2026-11-21T11:53","OP",""],["2026-11-21T11:53","2026-11-21T14:14","BD","Hydraulic oil leakage,"],["2026-11-21T14:14","2026-11-21T19:45","OP",""],["2026-11-21T19:45","2026-11-21T21:48","PM","Booked for daily maintenance"],["2026-11-21T21:48","2026-11-23T12:47","OP",""],["2026-11-23T12:47","2026-11-23T12:48","BD","Toggling pin came out Mechs are attending"],["2026-11-23T12:48","2026-11-23T16:38","OP",""],["2026-11-23T16:38","2026-11-23T18:13","BD","Hammer bolts loose Mechs are attending"],["2026-11-23T18:13","2026-11-25T08:41","OP",""],["2026-11-25T08:41","2026-11-25T08:41","BD","Traveling alarm not working. Mechanic attended to both machines to conduct fault finding"],["2026-11-25T08:41","2026-11-25T09:38","OP",""],["2026-11-25T09:38","2026-11-25T17:38","BD","Traveling alarm not working. Mechanic attended to both machines to conduct fault finding"],["2026-11-25T17:38","2026-11-25T22:36","OP",""],["2026-11-25T22:36","2026-11-26T06:00","SB",""]],"TKRH021":[["2026-11-01T06:00","2026-11-02T07:43","OP",""],["2026-11-02T07:43","2026-11-02T14:10","BD","Hummer bolts broken and worn out,boilermaker is busy cutting out worn out bolts to be repl"],["2026-11-02T14:10","2026-11-03T09:28","OP",""],["2026-11-03T09:28","2026-11-03T16:28","BD","moil is broken"],["2026-11-03T16:28","2026-11-06T20:53","OP",""],["2026-11-06T20:53","2026-11-07T03:19","PM","booked for daily service"],["2026-11-07T03:19","2026-11-07T05:51","OP",""],["2026-11-07T05:51","2026-11-07T05:58","BD","hummer bolt loose morning shift will give update"],["2026-11-07T05:58","2026-11-08T03:34","OP",""],["2026-11-08T03:34","2026-11-08T05:34","BD","are loose the mechanics are attending to it."],["2026-11-08T05:34","2026-11-09T19:47","OP",""],["2026-11-09T19:47","2026-11-09T21:01","PM","Booked for daily inspection"],["2026-11-09T21:01","2026-11-13T14:27","OP",""],["2026-11-13T14:27","2026-11-13T15:11","BD","is leaking hydraulic oil on the pipes connected to the hummer"],["2026-11-13T15:11","2026-11-14T19:36","OP",""],["2026-11-14T19:36","2026-11-14T21:48","PM","booked for daily service at 17h30"],["2026-11-14T21:48","2026-11-23T07:38","OP",""],["2026-11-23T07:38","2026-11-23T08:48","SB",""],["2026-11-23T08:48","2026-11-23T11:06","BD","3 hammer bolt missing and need to be replaced."],["2026-11-23T11:06","2026-11-24T07:39","SB",""],["2026-11-24T07:39","2026-11-24T09:22","OP",""],["2026-11-24T09:22","2026-11-25T12:13","SB",""],["2026-11-25T12:13","2026-11-25T22:36","OP",""],["2026-11-25T22:36","2026-11-26T06:00","SB",""]],"TKR020":[["2026-11-12T06:00","2026-11-20T11:42","OP",""],["2026-11-20T11:42","2026-11-23T08:22","BD","Brake lining"],["2026-11-23T08:22","2026-11-26T06:00","BD","Wheel cylinder stuck"]],"TKR021":[["2026-11-12T06:00","2026-11-20T11:42","BD","L/R main leaf spring broken; no VDS pairing button"],["2026-11-20T11:42","2026-11-26T06:00","OP",""]],"TKR023":[["2026-11-12T06:00","2026-11-26T06:00","BD","Engine overhaul"]],"TKR024":[["2026-11-12T06:00","2026-11-26T06:00","BD","Drag link needs to be repaired; batteries"]],"TKR025":[["2026-11-12T06:00","2026-11-26T06:00","OP",""]],"TKR026":[["2026-11-12T06:00","2026-11-26T06:00","OP",""]],"TKR06":[["2026-11-12T06:00","2026-11-26T06:00","OP",""]],"TKR09":[["2026-11-12T06:00","2026-11-17T12:40","OP",""],["2026-11-17T12:40","2026-11-18T13:57","BD","Water pump bust"],["2026-11-18T13:57","2026-11-20T06:38","OP",""],["2026-11-20T06:38","2026-11-25T06:52","BD","Hydraulic pump leaking hydraulic oil"],["2026-11-25T06:52","2026-11-26T06:00","OP",""]]};
/* once (v2): the whole of 01/11 to 25/11/2026 from the WhatsApp reports, done by Admin in the log. Before 18/11 (Control Room not yet in use) the reports decide every box;
   from 18/11 only empty boxes are filled. Controller names left empty become Admin, and every hour with nothing in the update log gets an Admin line. */
async function seedChats2() {
  const KEY = "seed_chats_2026-11-26_v2"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), have = new Set(fleet().flatMap(([, L]) => L)), now = Date.now(), AD = "Admin", WHAT = "Captured by Admin on 26/11/2026 from the WhatsApp reports"; let n = 0;
  for (const [mc, T] of Object.entries(CHAT_TL)) { if (!have.has(mc)) continue; const P = T.map(([a, b, s, w]) => [toMs(a), toMs(b), s, w]);
    for (let d = "2026-11-01"; d <= "2026-11-25"; d = addDays(d, 1)) {
      const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }, notes = { ...(old?.notes || {}) }, all = d < "2026-11-18"; let ch = false;
      for (let h = 6; h <= 29; h++) { const a0 = hStart(d, h), b0 = a0 + 36e5; if (b0 > now) break; if (!all && cells[h] && cells[h] !== "-") continue;
        const tot = {}; for (const [a, b, s] of P) { const o = Math.min(b, b0) - Math.max(a, a0); if (o > 0) tot[s] = (tot[s] || 0) + o; }
        const v = Object.keys(tot).sort((x, y) => tot[y] - tot[x])[0]; if (!v || cells[h] === v) continue; cells[h] = v; ch = true; }
      for (const sh of ["Day", "Night"]) { const [a0, b0] = shiftWin(d, sh), W = [...new Set(P.filter(([a, b, s, w]) => (s === "BD" || s === "PM") && w && a < b0 && b > a0).map(q => q[3]))];
        if (W.length && (all || !(notes[sh] || "").trim()) && notes[sh] !== W.join("; ")) { notes[sh] = W.join("; "); ch = true; } }
      if (!ch) continue; n++;
      await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc }), deleted: false, cells, notes, seed: 1 }, null, AD); } }
  for (let d = "2026-11-01"; d <= "2026-11-25"; d = addDays(d, 1)) {
    const day = recs.find(r => r.id === "day_" + d && !r.deleted) || { id: "day_" + d, kind: "day", ym: d.slice(0, 7), date: d };
    if (!day.dayCtl || !day.nightCtl) await put({ ...day, dayCtl: day.dayCtl || AD, nightCtl: day.nightCtl || AD }, null, AD);
    const logs = R("log").filter(l => l.date === d);
    for (let h = 6; h < 30; h++) { const st = toMs((h >= 24 ? addDays(d, 1) : d) + `T${pad(h % 24)}:00`); if (st + 36e5 > now) break;
      if (logs.some(l => l.at >= st && l.at < st + 36e5)) continue;
      await put({ id: "log_" + uid(), kind: "log", ym: d.slice(0, 7), date: d, at: st + 5 * 6e4, what: WHAT, seed: 1 }, null, AD); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now }, `01/11/2026 to 25/11/2026 captured by Admin from the Rompad, breakdown report and support fleet WhatsApp groups (${n} machine days)`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once: TDR013 08:00 on 26/11/2026 was marked operating by mistake (Muneer, 09:26). The drill rigs are not on site, and TKR023 and TKR024 have not been
   repaired, so any of their hours not marked breakdown is put right (drill rigs from 01/11, TKR023 and TKR024 from 12/11, the first support fleet report). */
async function fixDown26() {
  const KEY = "seed_fix_down_2026-11-26_1157"; if (recs.some(r => r.id === KEY)) return;   // run again (11:57): TDR013 08:00 was still showing operating on 26/11
  const keep = undo.slice(), now = Date.now(), AD = "Admin"; let n = 0;
  for (const [mc, from, why] of [["TDR013", "2026-11-01", "To be decommissioned"], ["TDR014", "2026-11-01", "To be decommissioned"], ["TDR015", "2026-11-01", "To be decommissioned"], ["TKR023", "2026-11-12", "Engine overhaul"], ["TKR024", "2026-11-12", "Drag link needs to be repaired; batteries"]]) {
    for (let d = from; d <= today(); d = addDays(d, 1)) { const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }; let ch = false;
      for (let h = 6; h <= 29; h++) { if (hStart(d, h) > now) break; if (cells[h] !== "BD") { cells[h] = "BD"; ch = true; } }
      if (!ch) continue; n++; const notes = { ...(old?.notes || {}) }; for (const sh of ["Day", "Night"]) if (!(notes[sh] || "").trim()) notes[sh] = why;
      await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc }), deleted: false, cells, notes }, null, AD); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now, date: today() }, "TDR013 08:00–09:00 on 26/11 changed from operating to breakdown (tapped green by mistake). Drill rigs on breakdown every hour from 01/11, TKR023 and TKR024 from 12/11", AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* once: the drill rigs are not on site, so their hour meter is 0 opening and 0 closing every shift of November 2026 (Muneer, 26/11 10:44) */
async function drillsZero() {
  const KEY = "seed_drills_zero_2026-11"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice();
  for (const mc of ["TDR013", "TDR014", "TDR015"]) for (let d = "2026-11-01"; d <= "2026-11-30"; d = addDays(d, 1)) {
    const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), M = old?.meter || {};
    if (["Day", "Night"].every(sh => M[sh]?.open === 0 && M[sh]?.close === 0)) continue;
    await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }), deleted: false, meter: { ...M, Day: { open: 0, close: 0 }, Night: { open: 0, close: 0 } } }, null, "Admin"); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Drill rigs TDR013, TDR014 and TDR015: opening and closing hours set to 0 for every shift of November 2026 (not on site)", "Admin");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* once (26/11 11:03): the signed rockbreaker fleet reports 01/11 to 25/11/2026 decide the rockbreaker hours shift by shift (machine hours operating, service and
   breakdown hours as written, the rest standby); the WhatsApp reports give the times and reasons, and the three shifts with no report. Hour meters from the reports.
   Breakdowns a controller typed with exact times are kept. Done by Admin in the log. */
const RB_TL = {"TKRH011":[["2026-11-01T06:00","2026-11-01T16:00","OP",""],["2026-11-01T16:00","2026-11-01T18:00","SB",""],["2026-11-01T18:00","2026-11-02T01:00","OP",""],["2026-11-02T01:00","2026-11-02T06:00","SB",""],["2026-11-02T06:00","2026-11-02T15:00","OP",""],["2026-11-02T15:00","2026-11-02T18:00","SB",""],["2026-11-02T18:00","2026-11-03T03:00","OP",""],["2026-11-03T03:00","2026-11-03T06:00","SB",""],["2026-11-03T06:00","2026-11-03T16:00","OP",""],["2026-11-03T16:00","2026-11-03T18:00","SB",""],["2026-11-03T18:00","2026-11-04T04:00","OP",""],["2026-11-04T04:00","2026-11-04T06:00","SB",""],["2026-11-04T06:00","2026-11-04T14:00","OP",""],["2026-11-04T14:00","2026-11-04T18:00","SB",""],["2026-11-04T18:00","2026-11-05T04:00","OP",""],["2026-11-05T04:00","2026-11-05T06:00","SB",""],["2026-11-05T06:00","2026-11-05T13:00","OP",""],["2026-11-05T13:00","2026-11-05T18:00","SB",""],["2026-11-05T18:00","2026-11-06T05:00","OP",""],["2026-11-06T05:00","2026-11-06T06:00","SB",""],["2026-11-06T06:00","2026-11-06T14:00","OP",""],["2026-11-06T14:00","2026-11-06T18:00","SB",""],["2026-11-06T18:00","2026-11-06T23:00","OP",""],["2026-11-06T23:00","2026-11-07T06:00","SB",""],["2026-11-07T06:00","2026-11-07T18:00","PM","Service"],["2026-11-07T18:00","2026-11-08T06:00","SB",""],["2026-11-08T06:00","2026-11-08T18:00","PM","Waiting for oil to be topped up"],["2026-11-08T18:00","2026-11-09T18:00","PM","Preventative maintenance"],["2026-11-09T18:00","2026-11-10T06:00","PM","Service"],["2026-11-10T06:00","2026-11-10T18:00","SB",""],["2026-11-10T18:00","2026-11-11T04:00","OP",""],["2026-11-11T04:00","2026-11-11T06:00","SB",""],["2026-11-11T06:00","2026-11-11T15:00","OP",""],["2026-11-11T15:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T07:00","OP",""],["2026-11-13T07:00","2026-11-13T18:00","SB",""],["2026-11-13T18:00","2026-11-14T03:00","OP",""],["2026-11-14T03:00","2026-11-14T06:00","SB",""],["2026-11-14T06:00","2026-11-14T13:00","OP",""],["2026-11-14T13:00","2026-11-14T18:00","SB",""],["2026-11-14T18:00","2026-11-15T03:00","OP",""],["2026-11-15T03:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T16:00","OP",""],["2026-11-15T16:00","2026-11-15T18:00","SB",""],["2026-11-15T18:00","2026-11-16T00:00","OP",""],["2026-11-16T00:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T15:00","OP",""],["2026-11-16T15:00","2026-11-16T18:00","SB",""],["2026-11-16T18:00","2026-11-17T00:00","OP",""],["2026-11-17T00:00","2026-11-17T06:00","SB",""],["2026-11-17T06:00","2026-11-17T13:00","OP",""],["2026-11-17T13:00","2026-11-17T18:00","SB",""],["2026-11-17T18:00","2026-11-18T02:00","OP",""],["2026-11-18T02:00","2026-11-18T06:00","SB",""],["2026-11-18T06:00","2026-11-18T13:00","OP",""],["2026-11-18T13:00","2026-11-18T18:00","SB",""],["2026-11-18T18:00","2026-11-18T23:00","OP",""],["2026-11-18T23:00","2026-11-19T06:00","SB",""],["2026-11-19T06:00","2026-11-19T13:00","OP",""],["2026-11-19T13:00","2026-11-19T16:00","PM","booked for daily service"],["2026-11-19T16:00","2026-11-19T18:00","SB",""],["2026-11-19T18:00","2026-11-20T04:00","OP",""],["2026-11-20T04:00","2026-11-20T06:00","SB",""],["2026-11-20T06:00","2026-11-20T13:00","OP",""],["2026-11-20T13:00","2026-11-20T16:00","PM","Service"],["2026-11-20T16:00","2026-11-20T18:00","SB",""],["2026-11-20T18:00","2026-11-21T04:00","OP",""],["2026-11-21T04:00","2026-11-21T06:00","SB",""],["2026-11-21T06:00","2026-11-21T15:00","OP",""],["2026-11-21T15:00","2026-11-21T16:00","PM","Service"],["2026-11-21T16:00","2026-11-21T18:00","SB",""],["2026-11-21T18:00","2026-11-22T04:00","OP",""],["2026-11-22T04:00","2026-11-22T06:00","SB",""],["2026-11-22T06:00","2026-11-22T16:00","OP",""],["2026-11-22T16:00","2026-11-22T18:00","SB",""],["2026-11-22T18:00","2026-11-23T04:00","OP",""],["2026-11-23T04:00","2026-11-23T06:00","SB",""],["2026-11-23T06:00","2026-11-23T09:00","OP",""],["2026-11-23T09:00","2026-11-23T10:00","BD","Hammer pin came out"],["2026-11-23T10:00","2026-11-23T13:00","OP",""],["2026-11-23T13:00","2026-11-23T14:00","PM","Service"],["2026-11-23T14:00","2026-11-23T18:00","SB",""],["2026-11-23T18:00","2026-11-24T04:00","OP",""],["2026-11-24T04:00","2026-11-24T06:00","SB",""],["2026-11-24T06:00","2026-11-24T14:00","OP",""],["2026-11-24T14:00","2026-11-24T16:00","PM","Service"],["2026-11-24T16:00","2026-11-24T18:00","SB",""],["2026-11-24T18:00","2026-11-25T04:00","OP",""],["2026-11-25T04:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T13:00","OP",""],["2026-11-25T13:00","2026-11-25T18:00","SB",""],["2026-11-25T18:00","2026-11-25T23:00","OP",""],["2026-11-25T23:00","2026-11-26T00:00","PM","Service"],["2026-11-26T00:00","2026-11-26T06:00","SB",""]],"TKRH015":[["2026-11-01T06:00","2026-11-07T18:00","BD","Moil bush broken"],["2026-11-07T18:00","2026-11-08T01:00","OP",""],["2026-11-08T01:00","2026-11-08T06:00","SB",""],["2026-11-08T06:00","2026-11-08T17:00","OP",""],["2026-11-08T17:00","2026-11-08T18:00","SB",""],["2026-11-08T18:00","2026-11-09T01:00","OP",""],["2026-11-09T01:00","2026-11-09T06:00","SB",""],["2026-11-09T06:00","2026-11-09T13:00","OP",""],["2026-11-09T13:00","2026-11-09T18:00","SB",""],["2026-11-09T18:00","2026-11-10T03:00","OP",""],["2026-11-10T03:00","2026-11-10T06:00","SB",""],["2026-11-10T06:00","2026-11-10T13:00","OP",""],["2026-11-10T13:00","2026-11-10T18:00","SB",""],["2026-11-10T18:00","2026-11-10T19:00","OP",""],["2026-11-10T19:00","2026-11-11T06:00","BD","Moil lock protector came out"],["2026-11-11T06:00","2026-11-11T09:00","OP",""],["2026-11-11T09:00","2026-11-11T18:00","SB",""],["2026-11-11T18:00","2026-11-12T04:00","OP",""],["2026-11-12T04:00","2026-11-12T06:00","SB",""],["2026-11-12T06:00","2026-11-12T16:00","OP",""],["2026-11-12T16:00","2026-11-12T18:00","SB",""],["2026-11-12T18:00","2026-11-13T04:00","OP",""],["2026-11-13T04:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T13:00","OP",""],["2026-11-13T13:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T07:00","OP",""],["2026-11-15T07:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T12:20","OP",""],["2026-11-16T12:20","2026-11-16T14:51","BD","Windscreen is currently under repair"],["2026-11-16T14:51","2026-11-17T01:00","OP",""],["2026-11-17T01:00","2026-11-17T06:00","SB",""],["2026-11-17T06:00","2026-11-17T13:00","OP",""],["2026-11-17T13:00","2026-11-17T18:00","SB",""],["2026-11-17T18:00","2026-11-18T04:00","OP",""],["2026-11-18T04:00","2026-11-18T06:00","SB",""],["2026-11-18T06:00","2026-11-18T15:00","OP",""],["2026-11-18T15:00","2026-11-18T18:00","SB",""],["2026-11-18T18:00","2026-11-19T04:00","OP",""],["2026-11-19T04:00","2026-11-19T18:00","SB",""],["2026-11-19T18:00","2026-11-20T04:00","OP",""],["2026-11-20T04:00","2026-11-20T06:00","SB",""],["2026-11-20T06:00","2026-11-20T14:00","OP",""],["2026-11-20T14:00","2026-11-20T16:00","PM","Service"],["2026-11-20T16:00","2026-11-20T18:00","SB",""],["2026-11-20T18:00","2026-11-21T03:00","OP",""],["2026-11-21T03:00","2026-11-21T18:00","BD","Hummer adapter broken"],["2026-11-21T18:00","2026-11-22T00:00","OP",""],["2026-11-22T00:00","2026-11-22T04:00","PM","Service"],["2026-11-22T04:00","2026-11-22T06:00","SB",""],["2026-11-22T06:00","2026-11-22T15:00","OP",""],["2026-11-22T15:00","2026-11-22T16:00","PM","Service"],["2026-11-22T16:00","2026-11-22T18:00","SB",""],["2026-11-22T18:00","2026-11-23T01:00","OP",""],["2026-11-23T01:00","2026-11-23T06:00","BD","electrical fault"],["2026-11-23T06:00","2026-11-23T13:00","OP",""],["2026-11-23T13:00","2026-11-23T18:00","SB",""],["2026-11-23T18:00","2026-11-24T04:00","OP",""],["2026-11-24T04:00","2026-11-24T06:00","SB",""],["2026-11-24T06:00","2026-11-24T11:00","OP",""],["2026-11-24T11:00","2026-11-24T12:51","SB",""],["2026-11-24T12:51","2026-11-24T17:51","BD","hummer pin dislodged"],["2026-11-24T17:51","2026-11-24T18:00","SB",""],["2026-11-24T18:00","2026-11-25T04:00","OP",""],["2026-11-25T04:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T08:41","OP",""],["2026-11-25T08:41","2026-11-25T11:41","BD","TRAVELING alarm not working."],["2026-11-25T11:41","2026-11-25T23:00","OP",""],["2026-11-25T23:00","2026-11-25T23:30","PM","Service"],["2026-11-25T23:30","2026-11-26T06:00","SB",""]],"TKRH017":[["2026-11-01T06:00","2026-11-01T13:00","OP",""],["2026-11-01T13:00","2026-11-02T06:00","BD","moil bush disloged"],["2026-11-02T06:00","2026-11-02T08:00","OP",""],["2026-11-02T08:00","2026-11-02T18:00","SB",""],["2026-11-02T18:00","2026-11-02T23:00","OP",""],["2026-11-02T23:00","2026-11-03T06:00","SB",""],["2026-11-03T06:00","2026-11-03T11:00","OP",""],["2026-11-03T11:00","2026-11-03T18:00","SB",""],["2026-11-03T18:00","2026-11-04T01:00","OP",""],["2026-11-04T01:00","2026-11-04T06:00","SB",""],["2026-11-04T06:00","2026-11-04T13:00","OP",""],["2026-11-04T13:00","2026-11-04T18:00","SB",""],["2026-11-04T18:00","2026-11-05T02:00","OP",""],["2026-11-05T02:00","2026-11-05T06:00","SB",""],["2026-11-05T06:00","2026-11-05T12:00","OP",""],["2026-11-05T12:00","2026-11-05T18:00","SB",""],["2026-11-05T18:00","2026-11-06T00:00","OP",""],["2026-11-06T00:00","2026-11-06T06:00","SB",""],["2026-11-06T06:00","2026-11-06T11:00","OP",""],["2026-11-06T11:00","2026-11-06T18:00","SB",""],["2026-11-06T18:00","2026-11-06T23:00","OP",""],["2026-11-06T23:00","2026-11-07T06:00","SB",""],["2026-11-07T06:00","2026-11-07T11:00","OP",""],["2026-11-07T11:00","2026-11-07T18:00","SB",""],["2026-11-07T18:00","2026-11-07T23:00","OP",""],["2026-11-07T23:00","2026-11-08T06:00","SB",""],["2026-11-08T06:00","2026-11-08T12:00","OP",""],["2026-11-08T12:00","2026-11-08T18:00","SB",""],["2026-11-08T18:00","2026-11-09T06:00","BD","Fault finding:"],["2026-11-09T06:00","2026-11-09T10:00","OP",""],["2026-11-09T10:00","2026-11-09T18:00","SB",""],["2026-11-09T18:00","2026-11-09T23:00","OP",""],["2026-11-09T23:00","2026-11-10T06:00","SB",""],["2026-11-10T06:00","2026-11-10T11:00","OP",""],["2026-11-10T11:00","2026-11-10T18:00","SB",""],["2026-11-10T18:00","2026-11-11T02:00","OP",""],["2026-11-11T02:00","2026-11-11T06:00","SB",""],["2026-11-11T06:00","2026-11-11T11:00","OP",""],["2026-11-11T11:00","2026-11-11T18:00","SB",""],["2026-11-11T18:00","2026-11-11T19:00","OP",""],["2026-11-11T19:00","2026-11-12T14:00","BD","two track pins disloged"],["2026-11-12T14:00","2026-11-13T01:00","OP",""],["2026-11-13T01:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T08:00","OP",""],["2026-11-13T08:00","2026-11-13T18:00","SB",""],["2026-11-13T18:00","2026-11-14T00:00","OP",""],["2026-11-14T00:00","2026-11-14T06:00","SB",""],["2026-11-14T06:00","2026-11-14T14:00","OP",""],["2026-11-14T14:00","2026-11-14T18:00","SB",""],["2026-11-14T18:00","2026-11-14T23:00","OP",""],["2026-11-14T23:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T14:00","OP",""],["2026-11-15T14:00","2026-11-15T18:00","SB",""],["2026-11-15T18:00","2026-11-15T22:00","OP",""],["2026-11-15T22:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T13:00","OP",""],["2026-11-16T13:00","2026-11-16T18:00","SB",""],["2026-11-16T18:00","2026-11-16T22:00","OP",""],["2026-11-16T22:00","2026-11-17T06:00","SB",""],["2026-11-17T06:00","2026-11-17T09:00","OP",""],["2026-11-17T09:00","2026-11-18T06:00","BD","Aircon not working, mechanic to go to the mechanic for further instruction."],["2026-11-18T06:00","2026-11-18T10:00","OP",""],["2026-11-18T10:00","2026-11-18T18:00","SB",""],["2026-11-18T18:00","2026-11-19T00:00","OP",""],["2026-11-19T00:00","2026-11-19T06:00","SB",""],["2026-11-19T06:00","2026-11-19T12:00","OP",""],["2026-11-19T12:00","2026-11-19T16:00","PM","Service"],["2026-11-19T16:00","2026-11-19T18:00","SB",""],["2026-11-19T18:00","2026-11-20T01:00","OP",""],["2026-11-20T01:00","2026-11-20T06:00","SB",""],["2026-11-20T06:00","2026-11-20T12:00","OP",""],["2026-11-20T12:00","2026-11-20T16:00","PM","Service"],["2026-11-20T16:00","2026-11-20T18:00","SB",""],["2026-11-20T18:00","2026-11-20T20:00","OP",""],["2026-11-20T20:00","2026-11-21T06:00","SB",""],["2026-11-21T06:00","2026-11-21T12:00","OP",""],["2026-11-21T12:00","2026-11-21T16:00","PM","Service"],["2026-11-21T16:00","2026-11-21T18:00","SB",""],["2026-11-21T18:00","2026-11-22T02:00","OP",""],["2026-11-22T02:00","2026-11-22T04:00","PM","Service"],["2026-11-22T04:00","2026-11-22T06:00","SB",""],["2026-11-22T06:00","2026-11-22T12:00","OP",""],["2026-11-22T12:00","2026-11-22T18:00","SB",""],["2026-11-22T18:00","2026-11-22T23:00","OP",""],["2026-11-22T23:00","2026-11-23T06:00","SB",""],["2026-11-23T06:00","2026-11-23T11:00","OP",""],["2026-11-23T11:00","2026-11-23T14:00","PM","Service"],["2026-11-23T14:00","2026-11-23T18:00","SB",""],["2026-11-23T18:00","2026-11-23T21:00","OP",""],["2026-11-23T21:00","2026-11-24T06:00","SB",""],["2026-11-24T06:00","2026-11-24T10:00","OP",""],["2026-11-24T10:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T11:00","OP",""],["2026-11-25T11:00","2026-11-25T18:00","SB",""],["2026-11-25T18:00","2026-11-25T19:00","OP",""],["2026-11-25T19:00","2026-11-26T01:00","PM","Service"],["2026-11-26T01:00","2026-11-26T06:00","SB",""]],"TKRH019":[["2026-11-01T06:00","2026-11-08T18:00","BD","Hammer internal leakage An update will follow"],["2026-11-08T18:00","2026-11-09T06:00","BD","Breakdown – no reason written on the fleet report"],["2026-11-09T06:00","2026-11-11T06:00","PM","Service"],["2026-11-11T06:00","2026-11-11T18:00","SB",""],["2026-11-11T18:00","2026-11-12T02:00","OP",""],["2026-11-12T02:00","2026-11-12T06:00","SB",""],["2026-11-12T06:00","2026-11-12T12:00","OP",""],["2026-11-12T12:00","2026-11-12T18:00","SB",""],["2026-11-12T18:00","2026-11-13T03:00","OP",""],["2026-11-13T03:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T08:00","OP",""],["2026-11-13T08:00","2026-11-13T18:00","SB",""],["2026-11-13T18:00","2026-11-14T03:00","OP",""],["2026-11-14T03:00","2026-11-14T06:00","SB",""],["2026-11-14T06:00","2026-11-14T12:00","OP",""],["2026-11-14T12:00","2026-11-14T18:00","SB",""],["2026-11-14T18:00","2026-11-14T21:00","OP",""],["2026-11-14T21:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T12:00","OP",""],["2026-11-15T12:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T08:00","OP",""],["2026-11-16T08:00","2026-11-17T18:00","SB",""],["2026-11-17T18:00","2026-11-17T19:00","OP",""],["2026-11-17T19:00","2026-11-18T06:00","BD","Breakdown – no reason written on the fleet report"],["2026-11-18T06:00","2026-11-18T18:00","SB",""],["2026-11-18T18:00","2026-11-18T19:00","OP",""],["2026-11-18T19:00","2026-11-23T06:00","BD","Leaking on the hammer"],["2026-11-23T06:00","2026-11-23T09:00","OP",""],["2026-11-23T09:00","2026-11-23T14:00","PM","Service"],["2026-11-23T14:00","2026-11-24T06:00","SB",""],["2026-11-24T06:00","2026-11-24T15:00","OP",""],["2026-11-24T15:00","2026-11-24T16:00","PM","Service"],["2026-11-24T16:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T15:00","OP",""],["2026-11-25T15:00","2026-11-25T18:00","SB",""],["2026-11-25T18:00","2026-11-26T03:00","OP",""],["2026-11-26T03:00","2026-11-26T06:00","SB",""]],"TKRH020":[["2026-11-01T06:00","2026-11-01T16:00","OP",""],["2026-11-01T16:00","2026-11-01T18:00","SB",""],["2026-11-01T18:00","2026-11-02T04:00","OP",""],["2026-11-02T04:00","2026-11-02T06:00","SB",""],["2026-11-02T06:00","2026-11-02T11:00","OP",""],["2026-11-02T11:00","2026-11-02T18:00","SB",""],["2026-11-02T18:00","2026-11-03T04:00","OP",""],["2026-11-03T04:00","2026-11-03T06:00","SB",""],["2026-11-03T06:00","2026-11-03T16:00","OP",""],["2026-11-03T16:00","2026-11-03T18:00","SB",""],["2026-11-03T18:00","2026-11-04T04:00","OP",""],["2026-11-04T04:00","2026-11-04T06:00","SB",""],["2026-11-04T06:00","2026-11-04T12:00","OP",""],["2026-11-04T12:00","2026-11-04T18:00","SB",""],["2026-11-04T18:00","2026-11-05T05:00","OP",""],["2026-11-05T05:00","2026-11-05T06:00","SB",""],["2026-11-05T06:00","2026-11-05T10:00","OP",""],["2026-11-05T10:00","2026-11-05T18:00","SB",""],["2026-11-05T18:00","2026-11-06T03:00","OP",""],["2026-11-06T03:00","2026-11-06T06:00","SB",""],["2026-11-06T06:00","2026-11-06T14:00","OP",""],["2026-11-06T14:00","2026-11-06T18:00","SB",""],["2026-11-06T18:00","2026-11-07T05:00","OP",""],["2026-11-07T05:00","2026-11-07T06:00","SB",""],["2026-11-07T06:00","2026-11-07T15:00","OP",""],["2026-11-07T15:00","2026-11-07T18:00","SB",""],["2026-11-07T18:00","2026-11-08T00:00","OP",""],["2026-11-08T00:00","2026-11-08T06:00","SB",""],["2026-11-08T06:00","2026-11-08T12:00","OP",""],["2026-11-08T12:00","2026-11-08T18:00","SB",""],["2026-11-08T18:00","2026-11-09T00:00","OP",""],["2026-11-09T00:00","2026-11-09T06:00","SB",""],["2026-11-09T06:00","2026-11-09T17:00","OP",""],["2026-11-09T17:00","2026-11-09T18:00","SB",""],["2026-11-09T18:00","2026-11-10T03:00","OP",""],["2026-11-10T03:00","2026-11-10T06:00","SB",""],["2026-11-10T06:00","2026-11-10T16:00","OP",""],["2026-11-10T16:00","2026-11-10T18:00","SB",""],["2026-11-10T18:00","2026-11-11T02:00","OP",""],["2026-11-11T02:00","2026-11-11T04:22","SB",""],["2026-11-11T04:22","2026-11-11T05:59","BD","Has a leakage Mechs to conduct inspection"],["2026-11-11T05:59","2026-11-11T06:00","SB",""],["2026-11-11T06:00","2026-11-11T12:00","OP",""],["2026-11-11T12:00","2026-11-11T18:00","SB",""],["2026-11-11T18:00","2026-11-12T04:00","OP",""],["2026-11-12T04:00","2026-11-12T06:00","SB",""],["2026-11-12T06:00","2026-11-12T15:00","OP",""],["2026-11-12T15:00","2026-11-12T18:00","SB",""],["2026-11-12T18:00","2026-11-13T04:00","OP",""],["2026-11-13T04:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T14:00","OP",""],["2026-11-13T14:00","2026-11-13T18:00","SB",""],["2026-11-13T18:00","2026-11-14T04:00","OP",""],["2026-11-14T04:00","2026-11-14T06:00","SB",""],["2026-11-14T06:00","2026-11-14T13:00","OP",""],["2026-11-14T13:00","2026-11-14T18:00","SB",""],["2026-11-14T18:00","2026-11-15T05:00","OP",""],["2026-11-15T05:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T10:00","OP",""],["2026-11-15T10:00","2026-11-15T18:00","SB",""],["2026-11-15T18:00","2026-11-16T00:00","OP",""],["2026-11-16T00:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T16:00","OP",""],["2026-11-16T16:00","2026-11-16T18:00","SB",""],["2026-11-16T18:00","2026-11-17T06:00","BD","Hydraulic oil pipe leaking"],["2026-11-17T06:00","2026-11-17T09:00","OP",""],["2026-11-17T09:00","2026-11-18T06:00","SB",""],["2026-11-18T06:00","2026-11-18T08:00","OP",""],["2026-11-18T08:00","2026-11-18T18:00","BD","Breakdown – no reason written on the fleet report"],["2026-11-18T18:00","2026-11-19T06:00","SB",""],["2026-11-19T06:00","2026-11-19T16:00","OP",""],["2026-11-19T16:00","2026-11-19T17:00","PM","BOOKED FOR DAILY SERVICE AT 07H13"],["2026-11-19T17:00","2026-11-19T18:00","SB",""],["2026-11-19T18:00","2026-11-20T04:00","OP",""],["2026-11-20T04:00","2026-11-20T06:00","BD","Hummer bracket M16  bolt and nut missing"],["2026-11-20T06:00","2026-11-20T16:00","OP",""],["2026-11-20T16:00","2026-11-20T18:00","SB",""],["2026-11-20T18:00","2026-11-21T04:00","OP",""],["2026-11-21T04:00","2026-11-21T06:00","SB",""],["2026-11-21T06:00","2026-11-21T14:00","OP",""],["2026-11-21T14:00","2026-11-21T16:00","PM","Service"],["2026-11-21T16:00","2026-11-21T18:00","SB",""],["2026-11-21T18:00","2026-11-22T02:00","OP",""],["2026-11-22T02:00","2026-11-22T04:00","PM","Booked for daily maintenance"],["2026-11-22T04:00","2026-11-22T06:00","SB",""],["2026-11-22T06:00","2026-11-22T15:00","OP",""],["2026-11-22T15:00","2026-11-22T16:00","PM","Service"],["2026-11-22T16:00","2026-11-22T18:00","SB",""],["2026-11-22T18:00","2026-11-23T04:00","OP",""],["2026-11-23T04:00","2026-11-23T06:00","SB",""],["2026-11-23T06:00","2026-11-23T16:00","OP",""],["2026-11-23T16:00","2026-11-23T18:00","SB",""],["2026-11-23T18:00","2026-11-24T01:00","OP",""],["2026-11-24T01:00","2026-11-24T06:00","SB",""],["2026-11-24T06:00","2026-11-24T15:00","OP",""],["2026-11-24T15:00","2026-11-24T16:00","PM","Service"],["2026-11-24T16:00","2026-11-24T18:00","SB",""],["2026-11-24T18:00","2026-11-25T04:00","OP",""],["2026-11-25T04:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T09:00","OP",""],["2026-11-25T09:00","2026-11-25T09:38","SB",""],["2026-11-25T09:38","2026-11-25T17:38","BD","Traveling alarm not working. Mechanic attended to both machines to conduct fault finding"],["2026-11-25T17:38","2026-11-26T06:00","SB",""]],"TKRH021":[["2026-11-01T06:00","2026-11-01T16:00","OP",""],["2026-11-01T16:00","2026-11-01T18:00","SB",""],["2026-11-01T18:00","2026-11-01T19:00","OP",""],["2026-11-01T19:00","2026-11-02T06:00","SB",""],["2026-11-02T06:00","2026-11-02T10:00","OP",""],["2026-11-02T10:00","2026-11-02T18:00","SB",""],["2026-11-02T18:00","2026-11-03T03:00","OP",""],["2026-11-03T03:00","2026-11-03T06:00","SB",""],["2026-11-03T06:00","2026-11-03T11:00","OP",""],["2026-11-03T11:00","2026-11-03T18:00","SB",""],["2026-11-03T18:00","2026-11-04T04:00","OP",""],["2026-11-04T04:00","2026-11-04T06:00","SB",""],["2026-11-04T06:00","2026-11-04T13:00","OP",""],["2026-11-04T13:00","2026-11-04T18:00","SB",""],["2026-11-04T18:00","2026-11-05T04:00","OP",""],["2026-11-05T04:00","2026-11-05T06:00","SB",""],["2026-11-05T06:00","2026-11-05T15:00","OP",""],["2026-11-05T15:00","2026-11-05T18:00","SB",""],["2026-11-05T18:00","2026-11-06T04:00","OP",""],["2026-11-06T04:00","2026-11-06T06:00","SB",""],["2026-11-06T06:00","2026-11-06T09:00","OP",""],["2026-11-06T09:00","2026-11-06T18:00","SB",""],["2026-11-06T18:00","2026-11-06T21:00","OP",""],["2026-11-06T21:00","2026-11-07T06:00","SB",""],["2026-11-07T06:00","2026-11-07T15:00","OP",""],["2026-11-07T15:00","2026-11-07T18:00","SB",""],["2026-11-07T18:00","2026-11-08T04:00","OP",""],["2026-11-08T04:00","2026-11-08T06:00","SB",""],["2026-11-08T06:00","2026-11-08T12:00","OP",""],["2026-11-08T12:00","2026-11-08T18:00","SB",""],["2026-11-08T18:00","2026-11-09T04:00","OP",""],["2026-11-09T04:00","2026-11-09T06:00","SB",""],["2026-11-09T06:00","2026-11-09T15:00","OP",""],["2026-11-09T15:00","2026-11-09T18:00","SB",""],["2026-11-09T18:00","2026-11-10T03:00","OP",""],["2026-11-10T03:00","2026-11-10T06:00","SB",""],["2026-11-10T06:00","2026-11-10T16:00","OP",""],["2026-11-10T16:00","2026-11-10T18:00","SB",""],["2026-11-10T18:00","2026-11-11T00:00","OP",""],["2026-11-11T00:00","2026-11-11T00:49","PM","Service"],["2026-11-11T00:49","2026-11-11T06:00","SB",""],["2026-11-11T06:00","2026-11-11T14:00","OP",""],["2026-11-11T14:00","2026-11-11T18:00","SB",""],["2026-11-11T18:00","2026-11-12T04:00","OP",""],["2026-11-12T04:00","2026-11-12T06:00","SB",""],["2026-11-12T06:00","2026-11-12T13:00","OP",""],["2026-11-12T13:00","2026-11-12T18:00","SB",""],["2026-11-12T18:00","2026-11-13T04:00","OP",""],["2026-11-13T04:00","2026-11-13T06:00","SB",""],["2026-11-13T06:00","2026-11-13T14:00","OP",""],["2026-11-13T14:00","2026-11-13T18:00","SB",""],["2026-11-13T18:00","2026-11-14T04:00","OP",""],["2026-11-14T04:00","2026-11-14T06:00","SB",""],["2026-11-14T06:00","2026-11-14T15:00","OP",""],["2026-11-14T15:00","2026-11-14T18:00","SB",""],["2026-11-14T18:00","2026-11-15T04:00","OP",""],["2026-11-15T04:00","2026-11-15T06:00","SB",""],["2026-11-15T06:00","2026-11-15T15:00","OP",""],["2026-11-15T15:00","2026-11-15T18:00","SB",""],["2026-11-15T18:00","2026-11-16T04:00","OP",""],["2026-11-16T04:00","2026-11-16T06:00","SB",""],["2026-11-16T06:00","2026-11-16T10:00","OP",""],["2026-11-16T10:00","2026-11-16T18:00","SB",""],["2026-11-16T18:00","2026-11-17T03:00","OP",""],["2026-11-17T03:00","2026-11-17T06:00","SB",""],["2026-11-17T06:00","2026-11-17T13:00","OP",""],["2026-11-17T13:00","2026-11-17T18:00","SB",""],["2026-11-17T18:00","2026-11-18T04:00","OP",""],["2026-11-18T04:00","2026-11-18T06:00","SB",""],["2026-11-18T06:00","2026-11-18T16:00","OP",""],["2026-11-18T16:00","2026-11-18T18:00","SB",""],["2026-11-18T18:00","2026-11-18T23:00","OP",""],["2026-11-18T23:00","2026-11-19T06:00","SB",""],["2026-11-19T06:00","2026-11-19T15:00","OP",""],["2026-11-19T15:00","2026-11-19T18:00","SB",""],["2026-11-19T18:00","2026-11-20T04:00","OP",""],["2026-11-20T04:00","2026-11-20T06:00","SB",""],["2026-11-20T06:00","2026-11-20T14:00","OP",""],["2026-11-20T14:00","2026-11-20T16:00","PM","Service"],["2026-11-20T16:00","2026-11-20T18:00","SB",""],["2026-11-20T18:00","2026-11-21T04:00","OP",""],["2026-11-21T04:00","2026-11-21T06:00","SB",""],["2026-11-21T06:00","2026-11-21T14:00","OP",""],["2026-11-21T14:00","2026-11-21T16:00","PM","Service"],["2026-11-21T16:00","2026-11-21T18:00","SB",""],["2026-11-21T18:00","2026-11-22T03:00","OP",""],["2026-11-22T03:00","2026-11-22T04:00","PM","Service"],["2026-11-22T04:00","2026-11-22T06:00","SB",""],["2026-11-22T06:00","2026-11-22T16:00","OP",""],["2026-11-22T16:00","2026-11-22T18:00","SB",""],["2026-11-22T18:00","2026-11-23T04:00","OP",""],["2026-11-23T04:00","2026-11-25T06:00","SB",""],["2026-11-25T06:00","2026-11-25T08:00","OP",""],["2026-11-25T08:00","2026-11-26T06:00","SB",""]]};
const RB_REP = [["2026-11-10","Night","TKRH011",8117,8125],["2026-11-10","Night","TKRH015",7116,7116],["2026-11-10","Night","TKRH017",13165,13173],["2026-11-10","Night","TKRH019",4444,4444],["2026-11-10","Night","TKRH020",10694,10703],["2026-11-10","Night","TKRH021",880,884],["2026-11-21","Day","TKRH011",8256,8265],["2026-11-21","Day","TKRH015",null,null],["2026-11-21","Day","TKRH017",13275,13281],["2026-11-21","Day","TKRH019",null,null],["2026-11-21","Day","TKRH020",10847,10855],["2026-11-21","Day","TKRH021",1065,1073],["2026-11-21","Night","TKRH011",8266,8276],["2026-11-21","Night","TKRH015",7235,7241],["2026-11-21","Night","TKRH017",13281,13289],["2026-11-21","Night","TKRH019",4496,4496],["2026-11-21","Night","TKRH020",10857,10865],["2026-11-21","Night","TKRH021",1074,1083],["2026-11-22","Day","TKRH011",8276,8286],["2026-11-22","Day","TKRH015",7241,7250],["2026-11-22","Day","TKRH017",13289,13295],["2026-11-22","Day","TKRH019",null,null],["2026-11-22","Day","TKRH020",10865,10874],["2026-11-22","Day","TKRH021",1082,1093],["2026-11-22","Night","TKRH011",8286,8296],["2026-11-22","Night","TKRH015",7250,7257],["2026-11-22","Night","TKRH017",13295,13300],["2026-11-22","Night","TKRH019",4496,4496],["2026-11-22","Night","TKRH020",10875,10885],["2026-11-22","Night","TKRH021",1094,1104],["2026-11-23","Day","TKRH011",8296,8304],["2026-11-23","Day","TKRH015",7257,7264],["2026-11-23","Day","TKRH017",13300,13305],["2026-11-23","Day","TKRH019",4497,4500],["2026-11-23","Day","TKRH020",10885,10895],["2026-11-23","Day","TKRH021",1104,1104],["2026-11-23","Night","TKRH011",8305,8315],["2026-11-23","Night","TKRH015",7264,7274],["2026-11-23","Night","TKRH017",13305,13308],["2026-11-23","Night","TKRH019",4500,4500],["2026-11-23","Night","TKRH020",10894,10901],["2026-11-23","Night","TKRH021",null,null],["2026-11-24","Day","TKRH011",8316,8324],["2026-11-24","Day","TKRH015",7275,7280],["2026-11-24","Day","TKRH017",13309,13313],["2026-11-24","Day","TKRH019",4501,4509],["2026-11-24","Day","TKRH020",10902,10911],["2026-11-24","Day","TKRH021",1104,1104],["2026-11-24","Night","TKRH011",8324,8334],["2026-11-24","Night","TKRH015",7281,7291],["2026-11-24","Night","TKRH017",null,null],["2026-11-24","Night","TKRH019",null,null],["2026-11-24","Night","TKRH020",10911,10921],["2026-11-24","Night","TKRH021",null,null],["2026-11-25","Day","TKRH011",8334,8341],["2026-11-25","Day","TKRH015",7291,7291],["2026-11-25","Day","TKRH017",13313,13318],["2026-11-25","Day","TKRH019",4509,4518],["2026-11-25","Day","TKRH020",10921,10924],["2026-11-25","Day","TKRH021",1104,1106],["2026-11-25","Night","TKRH011",8341,8348],["2026-11-25","Night","TKRH015",7291,7296],["2026-11-25","Night","TKRH017",13319,13320],["2026-11-25","Night","TKRH019",4518,4526],["2026-11-25","Night","TKRH020",null,null],["2026-11-25","Night","TKRH021",null,null]];
/* hour meter readings re-checked against the signed fleet reports (26/11): 07/11 night TKRH015, TKRH017, TKRH020; 08/11 night TKRH020; 12/11 night TKRH019; 16/11 night TKRH021 */
/* 27/11 night: machines still down from before were tapped OP at 18:00 and logged down again at 18:37-18:42, so the breakdown started over at 18:3x.
   Join them back: the earlier breakdown carries on, the new one goes. */
async function fixNight27() { const KEY = "seed_fix_night_2026-11-27"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", a = toMs("2026-11-27T18:00"), done = [];
  for (const nw of evs().filter(e => toMs(e.start) >= a && toMs(e.start) < a + 2 * 36e5 && (e.type === "BD" || e.type === "PM"))) {
    const old = evs().filter(e => e.id !== nw.id && e.machine === nw.machine && e.type === nw.type && e.end && toMs(e.start) < a && toMs(e.end) >= a - 6e4 && toMs(e.end) <= toMs(nw.start)).sort((x, y) => toMs(y.end) - toMs(x.end))[0];
    if (!old) continue;
    await put({ ...old, end: nw.end || "", endBy: nw.endBy || "", reason: old.reason || nw.reason || "", eta: old.eta || nw.eta || "" }, null, AD); await put({ ...nw, deleted: true }, null, AD);
    const id = "hr_2026-11-27_" + nw.machine, hr = recs.find(r => r.id === id && !r.deleted); if (hr) { const sp = { ...(hr.sp || {}) }; delete sp[18]; await put({ ...hr, cells: { ...hr.cells, 18: nw.type }, sp }, null, AD); }
    done.push(`${nw.machine} (since ${fmt(ymd(new Date(toMs(old.start)))).slice(0, 5)} ${hhmm(old.start)})`); }
  if (!done.length) { if (Date.now() < toMs("2026-11-28T12:00")) return; }   // nothing on this device yet: try again at the next sync
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `27/11 night shift by Admin: breakdowns restarted at 18:3x joined back to when they started: ${done.join(", ") || "none"}`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* TDR013 and TDR015 decommissioned 30/11/2026 (Tharisa decommission forms): their open breakdowns close at the end of 30/11 */
/* TDR014 off the fleet from 01/12: its open breakdown closes at the end of November, so it no longer shows as down */
async function retire14() { const KEY = "seed_retire_tdr014_2026-12-01"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", end = "2026-12-01T06:00";
  for (const e of downEvs("TDR014").filter(e => !e.end || toMs(e.end) > toMs(end))) if (toMs(e.start) < toMs(end)) await put({ ...e, end, endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD);
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "TDR014 taken off the fleet from 01/12/2026 by Admin", AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function retire30() { const KEY = "seed_retire_tdr013_tdr015_2026-11-30"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", end = "2026-12-01T06:00";
  for (const m of Object.keys(RETIRED)) for (const e of downEvs(m).filter(e => !e.end || toMs(e.end) > toMs(end))) if (toMs(e.start) < toMs(end)) await put({ ...e, end, endBy: AD }, null, AD); else await put({ ...e, deleted: true }, null, AD);
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "TDR013 and TDR015 decommissioned on 30/11/2026 – taken off the system from 01/12 by Admin (November stays in the reports)", AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function meterFix10n() { const KEY = "seed_meter_fix_2026-11-10_night"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", FIX = [["2026-11-10","Night","TKRH011",8117,8125],["2026-11-10","Night","TKRH015",7116,7116],["2026-11-10","Night","TKRH020",10694,10703],["2026-11-10","Night","TKRH021",880,884]]; let n = 0;
  for (const [d, sh, mc, a, b] of FIX) { const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted); if (!old) continue; const meter = { ...(old.meter || {}) }, o = meter[sh] || {};
    if (+o.open === a && +o.close === b) continue; meter[sh] = { ...o, open: a, close: b }; n++; await put({ ...old, meter }, null, AD); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `10/11 night hour meters set from the signed fleet report by Admin: TKRH011 8117-8125, TKRH015 7116-7116, TKRH020 10694-10703, TKRH021 880-884 (${n} changed)`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function meterFix26() { const KEY = "seed_meter_fix_2026-11-26"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AD = "Admin", FIX = [["2026-11-07","Night","TKRH015",7066,7072],["2026-11-07","Night","TKRH017",13138,13145],["2026-11-07","Night","TKRH020",10644,10650],["2026-11-08","Night","TKRH020",10656,10662],["2026-11-12","Night","TKRH019",4458,4467],["2026-11-16","Night","TKRH021",985,994]]; let n = 0;
  for (const [d, sh, mc, a, b] of FIX) { const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted); if (!old) continue; const meter = { ...(old.meter || {}) }, o = meter[sh] || {};
    if (+o.open === a && +o.close === b) continue; meter[sh] = { ...o, open: a, close: b }; n++; await put({ ...old, meter }, null, AD); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Hour meters re-checked against the signed fleet reports by Admin: 07/11 night TKRH015 7066-7072, TKRH017 13138-13145, TKRH020 10644-10650; 08/11 night TKRH020 10656-10662; 12/11 night TKRH019 4458-4467; 16/11 night TKRH021 985-994 (${n} changed)`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function seedReports3() {
  const KEY = "seed_rb_reports_2026-11-26_v5"; if (recs.some(r => r.id === KEY)) return;   // v5: 10/11 night stops from the breakdown report group;   // v4: the four shifts with no signed sheet (06/11 day, 10/11 night, 15/11 night, 25/11 day) from the WhatsApp openings and closings and the hour meters
  const keep = undo.slice(), have = new Set(fleet().flatMap(([, L]) => L)), now = Date.now(), AD = "Admin", MT = {}; let n = 0;
  for (const [d, sh, mc, a, b] of [...FLEET_RB, ...RB_REP]) if (a != null || b != null) MT[`${d}|${sh}|${mc}`] = [a, b];
  for (const [mc, T] of Object.entries(RB_TL)) { if (!have.has(mc)) continue; const P = T.map(([a, b, s, w]) => [toMs(a), toMs(b), s, w]);
    const typed = downEvs(mc).filter(e => !e.grid && !e.deleted).map(e => [toMs(e.start), evEnd(e)]);
    for (let d = "2026-11-01"; d <= "2026-11-25"; d = addDays(d, 1)) {
      const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }, notes = { ...(old?.notes || {}) }, meter = { ...(old?.meter || {}) }; let ch = false;
      for (let h = 6; h <= 29; h++) { const a0 = hStart(d, h), b0 = a0 + 36e5; if (b0 > now) break; if (typed.some(([x, y]) => x < b0 && y > a0)) continue;
        const tot = {}; for (const [a, b, s] of P) { const o = Math.min(b, b0) - Math.max(a, a0); if (o > 0) tot[s] = (tot[s] || 0) + o; }
        const v = Object.keys(tot).sort((x, y) => tot[y] - tot[x])[0]; if (v && cells[h] !== v) { cells[h] = v; ch = true; } }
      for (const sh of ["Day", "Night"]) { const [a0, b0] = shiftWin(d, sh), W = [...new Set(P.filter(([a, b, s, w]) => (s === "BD" || s === "PM") && w && a < b0 && b > a0).map(q => q[3]))].join("; ");
        if (W && notes[sh] !== W) { notes[sh] = W; ch = true; }
        const m = MT[`${d}|${sh}|${mc}`]; if (m) { const o = { ...(meter[sh] || {}) }; if (m[0] != null && o.open !== m[0]) { o.open = m[0]; ch = true; } if (m[1] != null && o.close !== m[1]) { o.close = m[1]; ch = true; } meter[sh] = o; } }
      if (!ch) continue; n++;
      await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc }), deleted: false, cells, notes, meter, seed: 1 }, null, AD); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now, date: today() }, `Rockbreakers 01/11/2026 to 25/11/2026 captured by Admin from the signed fleet reports; 06/11 day, 10/11 night, 15/11 night and 25/11 day from the WhatsApp openings and closings and hour meters (${n} machine days)`, AD);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* once: where each rockbreaker worked each shift 01/11 to 25/11/2026 (Rompad or Pit project), from the fleet reports and the WhatsApp reports. Done by Admin. */
const RB_AREA = {"TKRH011":[["2026-11-01|Day","Rompad"]],"TKRH015":[["2026-11-01|Day","Rompad"]],"TKRH017":[["2026-11-01|Day","Pit project"]],"TKRH019":[["2026-11-01|Day","Rompad"],["2026-11-02|Day","Pit project"],["2026-11-11|Night","Rompad"],["2026-11-12|Night","Pit project"],["2026-11-18|Night","Rompad"]],"TKRH020":[["2026-11-01|Day","Rompad"]],"TKRH021":[["2026-11-01|Day","Rompad"]]};
async function seedAreas() {
  const KEY = "seed_rb_area_2026-11-26_v2"; if (recs.some(r => r.id === KEY)) return;   // v2: TKRH017 the Pit every shift (fleet reports), TKRH019 in the Pit 02/11 to 18/11; TKRH011 and TKRH020 never
  const keep = undo.slice(), have = new Set(fleet().flatMap(([, L]) => L)); let n = 0;
  for (const [mc, CH] of Object.entries(RB_AREA)) { if (!have.has(mc)) continue; let cur = CH[0][1];
    for (let d = "2026-11-01"; d <= "2026-11-25"; d = addDays(d, 1)) { const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), area = { ...(old?.area || {}) }; let ch = false;
      for (const sh of ["Day", "Night"]) { const c = CH.find(([k]) => k === `${d}|${sh}`); if (c) cur = c[1]; if (area[sh] !== cur) { area[sh] = cur; ch = true; } }
      if (!ch) continue; n++; await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} }), deleted: false, area }, null, "Admin"); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, `Rockbreaker work areas (Rompad or Pit project) 01/11/2026 to 25/11/2026 captured by Admin from the fleet reports and WhatsApp reports (${n} machine days)`, "Admin");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
/* once (26/11 12:12): last services of the rockbreakers from Muneer's service sheet; every 250 hours (next service = last service + 250 on that sheet) */
async function seedSvc() { const KEY = "seed_svc_2026-11-26"; if (recs.some(r => r.id === KEY)) return; const keep = undo.slice();
  for (const [mc, r, d] of [["TKRH011", 8135, "2026-11-13"], ["TKRH012", 7702, "2026-09-18"], ["TKRH015", 7159, "2026-11-15"], ["TKRH017", 13267, "2026-11-20"], ["TKRH019", 4257, "2026-10-17"], ["TKRH020", 10779, "2026-11-15"], ["TKRH021", 607, "2026-10-23"]])
    if (!R("svc").some(x => x.machine === mc && +x.reading === r)) await put({ id: `svc_${mc}_${r}`, kind: "svc", ym: d.slice(0, 7), date: d, machine: mc, reading: r, note: "From the service sheet" }, null, "Admin");
  const P = pmRec() || { id: "pmnext", kind: "pmnext", ym: "setup", at: {} }, every = { ...(P.every || {}) }; for (const mc of ["TKRH011", "TKRH012", "TKRH015", "TKRH017", "TKRH019", "TKRH020", "TKRH021"]) if (!every[mc]) every[mc] = 250;
  await put({ ...P, every }, null, "Admin");
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now(), date: today() }, "Rockbreaker last services logged from the service sheet (every 250 hours)", "Admin");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); render(); }
async function seedChats() {
  const KEY = "seed_chats_2026-11-26"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), have = new Set(fleet().flatMap(([, L]) => L)), now = Date.now(); let n = 0;
  for (const [mc, T] of Object.entries(CHAT_TL)) { if (!have.has(mc)) continue; const P = T.map(([a, b, s, w]) => [toMs(a), toMs(b), s, w]);
    for (let d = "2026-11-01"; d <= "2026-11-25"; d = addDays(d, 1)) {
      const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }, notes = { ...(old?.notes || {}) }; let ch = false;
      for (let h = 6; h <= 29; h++) { const a0 = hStart(d, h), b0 = a0 + 36e5; if (b0 > now) break; if (cells[h] && cells[h] !== "-") continue;
        const tot = {}; for (const [a, b, s] of P) { const o = Math.min(b, b0) - Math.max(a, a0); if (o > 0) tot[s] = (tot[s] || 0) + o; }
        const v = Object.keys(tot).sort((x, y) => tot[y] - tot[x])[0]; if (!v) continue; cells[h] = v; ch = true; }
      for (const sh of ["Day", "Night"]) { if ((notes[sh] || "").trim()) continue; const [a0, b0] = shiftWin(d, sh);
        const W = [...new Set(P.filter(([a, b, s, w]) => (s === "BD" || s === "PM") && w && a < b0 && b > a0).map(q => q[3]))]; if (W.length) { notes[sh] = W.join("; "); ch = true; } }
      if (!ch) continue; n++;
      await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc }), deleted: false, cells, notes, seed: 1 }); } }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now }, `Empty hour boxes 01/11/2026 to 25/11/2026 filled in from the WhatsApp reports (${n} machine days)`);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once: the drill rigs (not on site) are on breakdown for every hour from 1 November 2026, as Muneer asked on 20/11/2026 */
async function backfillRigs() {
  const KEY = "seed_rigsbd_2026-11"; if (recs.some(r => r.id === KEY)) return;
  const RIGS = ["TDR013", "TDR014", "TDR015"], now = Date.now(), keep = undo.slice(); let n = 0;
  for (let d = "2026-11-01"; d <= today(); d = addDays(d, 1)) for (const mc of RIGS) {
    const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }; let ch = false;
    if (d > "2026-11-20") break;   // only up to 20/11, when this was asked for
    for (let h = 6; h <= 29; h++) { if (hStart(d, h) > now) break; if (cells[h] !== "BD" && cells[h] !== "PM") { cells[h] = "BD"; ch = true; } }
    if (!ch) continue; n++;
    await put(old ? { ...old, cells } : { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells, seed: 1 }); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now }, `Drill rigs TDR013, TDR014 and TDR015 marked as breakdown for every hour from 01/11/2026 (not on site)`);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }   // not part of "Discard changes"
/* once: the rockbreaker fleet reports from 01/11/2026 (date, shift, machine, start hr, stop hr, machine hrs, O operational / B breakdown / P service / S standby).
   Each shift: the machine hours as OP, the rest of the 12 hours as SB (operational), BD (breakdown) or PM (service). Boxes and hour meters already filled are kept. */
const FLEET_RB = [["2026-11-01","Day","TKRH011",8008,8018,10,"O"],["2026-11-01","Day","TKRH012",7820,7820,0,"P"],["2026-11-01","Day","TKRH015",7064,7064,0,"B"],["2026-11-01","Day","TKRH017",13069,13076,7,"B"],["2026-11-01","Day","TKRH019",4444,4444,0,"B"],["2026-11-01","Day","TKRH020",10530,10540,10,"O"],["2026-11-01","Day","TKRH021",728,738,10,"O"],["2026-11-01","Night","TKRH011",8018,8025,7,"O"],["2026-11-01","Night","TKRH012",7820,7820,0,"P"],["2026-11-01","Night","TKRH015",7064,7064,0,"B"],["2026-11-01","Night","TKRH017",13076,13076,0,"B"],["2026-11-01","Night","TKRH019",4444,4444,0,"B"],["2026-11-01","Night","TKRH020",10540,10550,10,"O"],["2026-11-01","Night","TKRH021",738,739,1,"O"],["2026-11-02","Day","TKRH011",8026,8035,9,"O"],["2026-11-02","Day","TKRH012",7820,7820,0,"P"],["2026-11-02","Day","TKRH015",7064,7064,0,"B"],["2026-11-02","Day","TKRH017",13076,13078,2,"O"],["2026-11-02","Day","TKRH019",4444,4444,0,"B"],["2026-11-02","Day","TKRH020",10540,10555,5,"O"],["2026-11-02","Day","TKRH021",738,742,4,"O"],["2026-11-02","Night","TKRH011",8035,8044,9,"O"],["2026-11-02","Night","TKRH012",null,null,0,"P"],["2026-11-02","Night","TKRH015",null,null,0,"B"],["2026-11-02","Night","TKRH017",13078,13083,5,"O"],["2026-11-02","Night","TKRH019",null,null,0,"B"],["2026-11-02","Night","TKRH020",10556,10566,10,"O"],["2026-11-02","Night","TKRH021",742,751,9,"O"],["2026-11-03","Day","TKRH011",8044,8054,10,"O"],["2026-11-03","Day","TKRH012",7820,7820,0,"P"],["2026-11-03","Day","TKRH015",7064,7064,0,"B"],["2026-11-03","Day","TKRH017",13083,13088,5,"O"],["2026-11-03","Day","TKRH019",4444,4444,0,"B"],["2026-11-03","Day","TKRH020",10564,10574,10,"O"],["2026-11-03","Day","TKRH021",751,756,5,"O"],["2026-11-03","Night","TKRH011",8054,8064,10,"O"],["2026-11-03","Night","TKRH012",7820,7820,0,"P"],["2026-11-03","Night","TKRH015",7064,7064,0,"B"],["2026-11-03","Night","TKRH017",13088,13095,7,"O"],["2026-11-03","Night","TKRH019",4444,4444,0,"B"],["2026-11-03","Night","TKRH020",10574,10584,10,"O"],["2026-11-03","Night","TKRH021",756,767,10,"O"],["2026-11-04","Day","TKRH011",8064,8072,8,"O"],["2026-11-04","Day","TKRH012",7820,7820,0,"P"],["2026-11-04","Day","TKRH015",7064,7064,0,"B"],["2026-11-04","Day","TKRH017",13095,13102,7,"O"],["2026-11-04","Day","TKRH019",4444,4444,0,"B"],["2026-11-04","Day","TKRH020",10584,10590,6,"O"],["2026-11-04","Day","TKRH021",767,774,7,"O"],["2026-11-04","Night","TKRH011",8072,8082,10,"O"],["2026-11-04","Night","TKRH012",7820,7820,0,"P"],["2026-11-04","Night","TKRH015",7064,7064,0,"B"],["2026-11-04","Night","TKRH017",13102,13110,8,"O"],["2026-11-04","Night","TKRH019",4444,4444,0,"B"],["2026-11-04","Night","TKRH020",10590,10601,11,"O"],["2026-11-04","Night","TKRH021",774,784,10,"O"],["2026-11-05","Day","TKRH011",8083,8090,7,"O"],["2026-11-05","Day","TKRH012",7820,7820,0,"P"],["2026-11-05","Day","TKRH015",7064,7064,0,"B"],["2026-11-05","Day","TKRH017",13110,13116,6,"O"],["2026-11-05","Day","TKRH019",4444,4444,0,"B"],["2026-11-05","Day","TKRH020",10600,10604,4,"O"],["2026-11-05","Day","TKRH021",785,794,9,"O"],["2026-11-05","Night","TKRH011",8091,8102,11,"O"],["2026-11-05","Night","TKRH012",7820,7820,0,"P"],["2026-11-05","Night","TKRH015",7064,7064,0,"B"],["2026-11-05","Night","TKRH017",13116,13122,6,"O"],["2026-11-05","Night","TKRH019",4444,4444,0,"B"],["2026-11-05","Night","TKRH020",10605,10614,9,"O"],["2026-11-05","Night","TKRH021",795,805,10,"O"],["2026-11-06","Day","TKRH011",8102,8110,8,"O"],["2026-11-06","Day","TKRH012",7820,7820,0,"P"],["2026-11-06","Day","TKRH015",7064,7064,0,"B"],["2026-11-06","Day","TKRH017",13122,13127,5,"O"],["2026-11-06","Day","TKRH019",4444,4444,0,"B"],["2026-11-06","Day","TKRH020",10614,10622,8,"O"],["2026-11-06","Day","TKRH021",806,809,3,"O"],["2026-11-06","Night","TKRH011",8111,8116,5,"O"],["2026-11-06","Night","TKRH012",7820,7820,0,"P"],["2026-11-06","Night","TKRH015",7064,7064,0,"B"],["2026-11-06","Night","TKRH017",13129,13134,5,"O"],["2026-11-06","Night","TKRH019",4444,4444,0,"B"],["2026-11-06","Night","TKRH020",10624,10635,11,"O"],["2026-11-06","Night","TKRH021",810,813,3,"O"],["2026-11-07","Day","TKRH011",null,null,0,"P"],["2026-11-07","Day","TKRH012",null,null,0,"P"],["2026-11-07","Day","TKRH015",null,null,0,"B"],["2026-11-07","Day","TKRH017",13134,13139,5,"O"],["2026-11-07","Day","TKRH019",null,null,0,"B"],["2026-11-07","Day","TKRH020",10635,10644,9,"O"],["2026-11-07","Day","TKRH021",814,823,9,"O"],["2026-11-07","Night","TKRH011",8116,8116,0,"O"],["2026-11-07","Night","TKRH012",7820,7820,0,"P"],["2026-11-07","Night","TKRH015",7066,7072,6,"O"],["2026-11-07","Night","TKRH017",13138,13145,7,"O"],["2026-11-07","Night","TKRH019",4444,4444,0,"B"],["2026-11-07","Night","TKRH020",10644,10650,6,"O"],["2026-11-07","Night","TKRH021",823,833,10,"O"],["2026-11-08","Day","TKRH011",null,null,0,"P"],["2026-11-08","Day","TKRH012",null,null,0,"P"],["2026-11-08","Day","TKRH015",7073,7084,11,"O"],["2026-11-08","Day","TKRH017",13145,13151,6,"O"],["2026-11-08","Day","TKRH019",null,null,0,"B"],["2026-11-08","Day","TKRH020",10650,10656,6,"O"],["2026-11-08","Day","TKRH021",833,839,6,"O"],["2026-11-08","Night","TKRH011",8116,8116,0,"P"],["2026-11-08","Night","TKRH012",7820,7820,0,"P"],["2026-11-08","Night","TKRH015",7085,7092,7,"O"],["2026-11-08","Night","TKRH017",13151,13151,0,"B"],["2026-11-08","Night","TKRH019",4444,4444,0,"B"],["2026-11-08","Night","TKRH020",10656,10662,6,"O"],["2026-11-08","Night","TKRH021",839,849,10,"O"],["2026-11-09","Day","TKRH011",8116,8116,0,"P"],["2026-11-09","Day","TKRH012",7820,7820,0,"P"],["2026-11-09","Day","TKRH015",7092,7099,7,"O"],["2026-11-09","Day","TKRH017",13151,13155,4,"O"],["2026-11-09","Day","TKRH019",4444,4444,0,"P"],["2026-11-09","Day","TKRH020",10662,10673,11,"O"],["2026-11-09","Day","TKRH021",849,859,9,"O"],["2026-11-09","Night","TKRH011",null,null,0,"P"],["2026-11-09","Night","TKRH012",null,null,0,"P"],["2026-11-09","Night","TKRH015",7099,7108,9,"O"],["2026-11-09","Night","TKRH017",13155,13160,5,"O"],["2026-11-09","Night","TKRH019",null,null,0,"P"],["2026-11-09","Night","TKRH020",10674,10683,9,"O"],["2026-11-09","Night","TKRH021",860,869,9,"O"],["2026-11-10","Day","TKRH011",8116,8116,0,"O"],["2026-11-10","Day","TKRH012",7820,7820,0,"P"],["2026-11-10","Day","TKRH015",7109,7116,7,"O"],["2026-11-10","Day","TKRH017",13160,13165,5,"O"],["2026-11-10","Day","TKRH019",4444,4444,0,"P"],["2026-11-10","Day","TKRH020",10683,10694,10,"O"],["2026-11-10","Day","TKRH021",869,879,10,"O"],["2026-11-11","Day","TKRH011",8126,8135,9,"O"],["2026-11-11","Day","TKRH012",7820,7820,0,"P"],["2026-11-11","Day","TKRH015",7117,7120,3,"O"],["2026-11-11","Day","TKRH017",13173,13178,5,"O"],["2026-11-11","Day","TKRH019",4444,4444,0,"O"],["2026-11-11","Day","TKRH020",10702,10708,6,"O"],["2026-11-11","Day","TKRH021",885,893,8,"O"],["2026-11-11","Night","TKRH011",8135,8135,0,"O"],["2026-11-11","Night","TKRH012",7820,7820,0,"P"],["2026-11-11","Night","TKRH015",7120,7130,10,"O"],["2026-11-11","Night","TKRH017",13178,13179,1,"B"],["2026-11-11","Night","TKRH019",4444,4452,8,"O"],["2026-11-11","Night","TKRH020",10708,10718,10,"O"],["2026-11-11","Night","TKRH021",893,903,10,"O"],["2026-11-12","Day","TKRH011",8135,8135,0,"O"],["2026-11-12","Day","TKRH012",7820,7820,0,"P"],["2026-11-12","Day","TKRH015",7130,7140,10,"O"],["2026-11-12","Day","TKRH017",13179,13183,4,"B"],["2026-11-12","Day","TKRH019",4452,4458,6,"O"],["2026-11-12","Day","TKRH020",10720,10729,9,"O"],["2026-11-12","Day","TKRH021",904,911,7,"O"],["2026-11-12","Night","TKRH011",8135,8135,0,"O"],["2026-11-12","Night","TKRH012",7820,7820,0,"P"],["2026-11-12","Night","TKRH015",7140,7151,10,"O"],["2026-11-12","Night","TKRH017",13183,13190,7,"O"],["2026-11-12","Night","TKRH019",4458,4467,9,"O"],["2026-11-12","Night","TKRH020",10730,10740,10,"O"],["2026-11-12","Night","TKRH021",911,921,10,"O"],["2026-11-13","Day","TKRH011",8135,8136,1,"O"],["2026-11-13","Day","TKRH012",7820,7820,0,"P"],["2026-11-13","Day","TKRH015",7151,7158,7,"O"],["2026-11-13","Day","TKRH017",13190,13192,2,"O"],["2026-11-13","Day","TKRH019",4464,4466,2,"O"],["2026-11-13","Day","TKRH020",10740,10748,8,"O"],["2026-11-13","Day","TKRH021",922,930,8,"O"],["2026-11-13","Night","TKRH011",8137,8146,9,"O"],["2026-11-13","Night","TKRH012",7820,7820,0,"P"],["2026-11-13","Night","TKRH015",7158,7158,0,"O"],["2026-11-13","Night","TKRH017",13193,13199,6,"O"],["2026-11-13","Night","TKRH019",4466,4475,9,"O"],["2026-11-13","Night","TKRH020",10749,10759,10,"O"],["2026-11-13","Night","TKRH021",931,941,10,"O"],["2026-11-14","Day","TKRH011",8146,8153,7,"O"],["2026-11-14","Day","TKRH012",7820,7820,0,"P"],["2026-11-14","Day","TKRH015",7158,7158,0,"O"],["2026-11-14","Day","TKRH017",13199,13207,8,"O"],["2026-11-14","Day","TKRH019",4475,4481,6,"O"],["2026-11-14","Day","TKRH020",10760,10767,7,"O"],["2026-11-14","Day","TKRH021",941,950,9,"O"],["2026-11-14","Night","TKRH011",8153,8162,9,"O"],["2026-11-14","Night","TKRH012",7820,7820,0,"P"],["2026-11-14","Night","TKRH015",7158,7158,0,"O"],["2026-11-14","Night","TKRH017",13207,13212,5,"O"],["2026-11-14","Night","TKRH019",4482,4485,3,"O"],["2026-11-14","Night","TKRH020",10768,10779,11,"O"],["2026-11-14","Night","TKRH021",951,961,10,"O"],["2026-11-15","Day","TKRH011",8162,8172,10,"O"],["2026-11-15","Day","TKRH015",7158,7159,1,"S"],["2026-11-15","Day","TKRH017",13212,13220,8,"O"],["2026-11-15","Day","TKRH019",4485,4491,6,"O"],["2026-11-15","Day","TKRH020",10779,10783,4,"O"],["2026-11-15","Day","TKRH021",961,970,9,"O"],["2026-11-15","Night","TKRH011",8172,8178,6,"O"],["2026-11-15","Night","TKRH015",7158,7158,0,"O"],["2026-11-15","Night","TKRH017",13220,13224,4,"O"],["2026-11-15","Night","TKRH019",4491,4491,0,"O"],["2026-11-15","Night","TKRH020",10783,10789,6,"O"],["2026-11-15","Night","TKRH021",970,980,10,"O"],["2026-11-16","Day","TKRH011",8178,8187,9,"O"],["2026-11-16","Day","TKRH017",13225,13232,7,"O"],["2026-11-16","Day","TKRH019",4491,4493,2,"O"],["2026-11-16","Day","TKRH020",10790,10800,10,"O"],["2026-11-16","Day","TKRH021",981,985,4,"O"],["2026-11-16","Night","TKRH011",8189,8195,6,"O"],["2026-11-16","Night","TKRH012",null,null,0,"P"],["2026-11-16","Night","TKRH015",7159,7166,7,"O"],["2026-11-16","Night","TKRH017",13232,13240,8,"O"],["2026-11-16","Night","TKRH019",4493,4493,0,"O"],["2026-11-16","Night","TKRH020",10800,10800,0,"B"],["2026-11-16","Night","TKRH021",985,994,9,"O"],["2026-11-17","Day","TKRH011",8195,8202,7,"O"],["2026-11-17","Day","TKRH012",7820,7820,0,"P"],["2026-11-17","Day","TKRH015",7166,7173,7,"O"],["2026-11-17","Day","TKRH017",13240,13243,3,"B"],["2026-11-17","Day","TKRH019",4493,4493,0,"S"],["2026-11-17","Day","TKRH020",10800,10803,3,"O"],["2026-11-17","Day","TKRH021",994,1001,7,"O"],["2026-11-17","Night","TKRH011",8203,8211,8,"O"],["2026-11-17","Night","TKRH015",7174,7184,10,"O"],["2026-11-17","Night","TKRH017",13244,13244,0,"B"],["2026-11-17","Night","TKRH019",4493,4494,1,"B"],["2026-11-17","Night","TKRH020",null,null,0,"S"],["2026-11-17","Night","TKRH021",1001,1011,10,"O"],["2026-11-18","Day","TKRH011",8211,8218,7,"O"],["2026-11-18","Day","TKRH012",7820,7820,0,"P"],["2026-11-18","Day","TKRH015",7184,7193,9,"O"],["2026-11-18","Day","TKRH017",13244,13248,4,"O"],["2026-11-18","Day","TKRH019",4494,4494,0,"O"],["2026-11-18","Day","TKRH020",10803,10805,2,"B"],["2026-11-18","Day","TKRH021",1012,1021,10,"O"],["2026-11-18","Night","TKRH011",8218,8223,5,"O"],["2026-11-18","Night","TKRH015",7193,7203,10,"O"],["2026-11-18","Night","TKRH017",13248,13254,6,"O"],["2026-11-18","Night","TKRH019",4495,4496,1,"B"],["2026-11-18","Night","TKRH020",null,null,0,"S"],["2026-11-18","Night","TKRH021",1021,null,5,"O"],["2026-11-19","Day","TKRH011",8221,8228,7,"O"],["2026-11-19","Day","TKRH015",7203,7203,0,"O"],["2026-11-19","Day","TKRH017",13254,13260,6,"O"],["2026-11-19","Day","TKRH019",4496,4496,0,"B"],["2026-11-19","Day","TKRH020",10806,10816,10,"O"],["2026-11-19","Day","TKRH021",1027,1036,9,"O"],["2026-11-19","Night","TKRH011",8228,8238,10,"O"],["2026-11-19","Night","TKRH015",7205,7215,10,"O"],["2026-11-19","Night","TKRH017",13260,13267,7,"O"],["2026-11-19","Night","TKRH019",4496,4496,0,"B"],["2026-11-19","Night","TKRH020",10816,10826,10,"B"],["2026-11-19","Night","TKRH021",1036,1048,10,"O"],["2026-11-20","Day","TKRH011",8239,8246,7,"O"],["2026-11-20","Day","TKRH015",7216,7224,8,"O"],["2026-11-20","Day","TKRH017",13267,13273,6,"O"],["2026-11-20","Day","TKRH019",4496,4496,0,"B"],["2026-11-20","Day","TKRH020",10826,10836,10,"O"],["2026-11-20","Day","TKRH021",1047,1055,8,"O"],["2026-11-20","Night","TKRH011",8246,8256,10,"O"],["2026-11-20","Night","TKRH015",7224,7233,9,"B"],["2026-11-20","Night","TKRH017",13273,13275,2,"O"],["2026-11-20","Night","TKRH019",4496,4496,0,"B"],["2026-11-20","Night","TKRH020",10836,10846,10,"O"],["2026-11-20","Night","TKRH021",1055,1056,10,"O"]];
async function seedFleetReports() {
  const KEY = "seed_fleet_rb_2026-11_v2"; if (recs.some(r => r.id === KEY)) return;   // v2: the Rompad supervisor openings and closings (typed) first, the fleet report photos where the chat has none
  const keep = undo.slice(), have = new Set(fleet().flatMap(([, L]) => L)), now = Date.now(); let n = 0;
  for (const [d, sh, mc, a, b, w, st] of FLEET_RB) { if (!have.has(mc)) continue;
    const id = `hr_${d}_${mc}`, old = recs.find(r => r.id === id && !r.deleted), cells = { ...(old?.cells || {}) }, H = HRS(sh), rest = st === "B" ? "BD" : st === "P" ? "PM" : "SB";
    const over = d < "2026-11-18";   // before New Control was in use: the reports decide; from 18/11 only empty boxes are filled
    let ch = false; H.forEach((h, k) => { if (hStart(d, h) > now) return; if (!over && cells[h] && cells[h] !== "-") return; const v = k < Math.min(w, 12) ? "OP" : rest; if (cells[h] !== v) { cells[h] = v; ch = true; } });
    const m0 = old?.meter?.[sh] || {}, m = { ...m0 }; if ((over || m.open === undefined || m.open === "") && a != null && m.open !== a) { m.open = a; ch = true; } if ((over || m.close === undefined || m.close === "") && b != null && (a == null || b >= a) && m.close !== b) { m.close = b; ch = true; }
    if (!ch) continue; n++;
    await put({ ...(old || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc }), deleted: false, cells, meter: { ...(old?.meter || {}), [sh]: m } }); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: now }, `Rockbreaker openings and closings 01/11/2026 to 20/11/2026 captured from the Rompad supervisor reports (${n} machine shifts)`);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once: boxes that were filled before their hour had started (20 and 21/11/2026) are emptied */
async function clearAhead() { return;   // done on 21/11; never again (a PC that missed the marker was emptying boxes)
  const KEY = "seed_clear_ahead_2026-11-21"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), logs = R("log"); let n = 0;
  for (const r of R("hr").filter(r => r.date >= "2026-11-20" && r.date <= "2026-11-21")) {
    const cells = { ...(r.cells || {}) }; let ch = false;
    for (const k of Object.keys(cells)) { const h = +k, a = hStart(r.date, h), tag = `${r.machine} ${hLabel(h)}:`;
      const L = logs.filter(l => l.date === r.date && (l.what || "").startsWith(tag)).sort((x, y) => y.at - x.at)[0];
      if (L ? L.at < a - 5 * 6e4 : (r.date === "2026-11-21" && !r.seed)) { delete cells[k]; ch = true; n++; } }
    if (ch) await put({ ...r, cells }); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, n ? `${n} hour boxes that were filled before their hour started were emptied` : "");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* every sync: a box saved for an hour that hasn't started yet is removed (nothing may be filled ahead of time) */
async function purgeFuture() { if (new Date().getTimezoneOffset() !== -120) return; const now = Date.now(), keep = undo.slice(); let n = 0;
  for (const r of R("hr").filter(r => r.date >= today() || r.date === addDays(today(), -1))) { const cells = { ...(r.cells || {}) }; let ch = false;
    for (const k of Object.keys(cells)) if (hStart(r.date, +k) > now) { delete cells[k]; ch = true; n++; }
    if (ch) await put({ ...r, cells }); }
  if (n) { undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } }
/* once: put back the first hour (06-07) of 21/11/2026 that the undo below took out in v204 – the boxes from the update log, the breakdown times it had removed */
async function restoreDay21() { return;   // done on 21/11; never again (a PC that missed the marker was emptying boxes)
  const KEY = "seed_restore_day_2026-11-21"; if (recs.some(r => r.id === KEY) || !recs.some(r => r.id === "seed_undo_day_2026-11-21" || r.id === "seed_undo_day_2026-11-21b")) return;
  const d = "2026-11-21", keep = undo.slice(), a = toMs(d + "T06:00"), b = toMs(d + "T07:00"), logs = R("log").filter(l => l.date === d); let n = 0;
  for (const mc of fleet().flatMap(([, L]) => L)) { const tag = `${mc} ${hLabel(6)}:`, L = logs.filter(l => (l.what || "").startsWith(tag) && l.at >= a).sort((x, y) => y.at - x.at)[0]; if (!L) continue;
    const v = (L.what.split(":").pop() || "").trim(); if (!["OP", "SB", "BD", "PM"].includes(v)) continue;
    const id = `hr_${d}_${mc}`, r = recs.find(x => x.id === id) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
    if (r.cells?.[6] === v) continue; await put({ ...r, deleted: false, cells: { ...(r.cells || {}), 6: v } }); n++; }
  for (const e of recs.filter(e => e.kind === "ev" && e.deleted && toMs(e.start) >= a && toMs(e.start) < b)) { await put({ ...e, deleted: false }); n++; }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, n ? `Day shift 21/11/2026: the first hour (06–07) put back – ${n} entries` : "");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once, as Muneer asked at 09:21 on 21/11/2026: the day shift boxes and breakdown times put in on 21/11 up to 09:21 are taken out */
async function undoDay21() { return;   // done on 21/11; never again (a PC that missed the marker was emptying boxes)
  const KEY = "seed_undo_day_2026-11-21b"; if (recs.some(r => r.id === KEY)) return;
  const d = "2026-11-21", cut = toMs("2026-11-21T09:35"), keep = undo.slice(); let n = 0;
  for (const r of R("hr").filter(r => r.date === d)) { const cells = { ...(r.cells || {}) }; let ch = false;
    for (const k of Object.keys(cells)) if (+k >= 7 && +k <= 9) { delete cells[k]; ch = true; n++; }   // the first hour (06-07) is kept
    if (ch) await put({ ...r, cells }); }
  for (const e of evs().filter(e => toMs(e.start) >= toMs(d + "T07:00") && toMs(e.start) < cut)) { await put({ ...e, deleted: true }); n++; }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, `Day shift 21/11/2026: ${n} boxes and breakdown times from 07:00 to 09:35 taken out, as the admin asked`);
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once: Muneer at 09:57 on 21/11/2026 – only 3 buses are working; TKR020, TKR023 and TKR024 are still on breakdown (reasons from 20/11) */
/* a breakdown picked in the running hour right after the same breakdown ended with the last hour box: one breakdown, from the earlier start */
async function joinRuns() {
  const keep = undo.slice(); let n = 0;
  for (const e of evs().filter(e => (e.type === "BD" || e.type === "PM") && toMs(e.start) > Date.now() - 2 * 864e5)) { const s0 = toMs(e.start), hs = Math.floor((s0 - new Date(s0).getMinutes() * 6e4 - new Date(s0).getSeconds() * 1e3) / 1e3) * 1e3;
    if (s0 - hs < 6e4) continue;   // started on the hour already
    const f = evs().find(q => q.id !== e.id && q.machine === e.machine && q.type === e.type && q.end && Math.abs(toMs(q.end) - hs) <= 3e4);
    if (evs().some(q => q.machine === e.machine && q.id !== f?.id && q.id !== e.id && toMs(q.start) >= hs && toMs(q.start) < s0)) continue;
    if (!f) { const dt = new Date(hs), hh = dt.getHours(), d0 = hh < 6 ? addDays(ymd(dt), -1) : ymd(dt), h0 = hh < 6 ? hh + 24 : hh, [pd, ph] = prevHour(d0, h0);   // the hour before was marked the same in the boxes: it started at the top of this hour at the latest
      if (cellsOf(pd, e.machine)[ph] === e.type && ![ "OP", "SB"].includes(cellsOf(d0, e.machine)[h0])) { await put({ ...e, start: isoOf(hs) }); n++; } continue; }
    await put({ ...f, end: e.end || "", endBy: e.endBy || "", reason: f.reason || e.reason, action: f.action || e.action, owner: f.owner || e.owner, eta: f.eta || e.eta }); await put({ ...e, deleted: true }); n++; }
  if (n) { undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } }
/* once: TKRH022 not running – no COF (Muneer, 21/11 14:01) */
async function cof22() {
  const KEY = "seed_tkrh022_cof_2026-11-21"; if (recs.some(r => r.id === KEY)) return; const mc = "TKRH022";
  if (!fleet().some(([, L]) => L.includes(mc))) return;
  const keep = undo.slice(); if (!evsOf(mc).some(e => !e.end && ["BD", "PM", "NU"].includes(e.type)))
    await put({ id: "ev_" + uid(), kind: "ev", ym: "2026-11", machine: mc, group: groupOf(mc), type: "NU", start: "2026-11-21T06:00", end: "", reason: "COF" });
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, "TKRH022 not in use: COF");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* every sync: an hour box that disappeared without anyone clearing it is put back from the update log (today and yesterday) */
async function healCells() {
  const keep = undo.slice(), now = Date.now(); let n = 0;
  for (const d of [today(), addDays(today(), -1)]) { const logs = R("log").filter(l => l.date === d && l.what).sort((x, y) => x.at - y.at);
    for (const mc of fleet().flatMap(([, L]) => L)) { const last = {};
      for (const l of logs) for (let h = 6; h < 30; h++) { const tag = `${mc} ${hLabel(h)}: `; if (l.what.startsWith(tag)) last[h] = l; }
      const id = `hr_${d}_${mc}`, r = recs.find(x => x.id === id && !x.deleted), cells = { ...(r?.cells || {}) }; let ch = false;
      for (const [h0, l] of Object.entries(last)) { const h = +h0, v = l.what.split(": ").pop().trim(); if (!["OP", "SB", "BD", "PM"].includes(v)) continue;
        if (hStart(d, h) > now || l.at < hStart(d, h) - 5 * 6e4) continue;   // never put back a box for an hour that hasn't started, or one filled ahead of time
        if (cells[h] == null) { cells[h] = v; ch = true; n++; } }   // missing (not cleared: a cleared box is "-")
      if (ch) await put(r ? { ...r, cells } : { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells }); } }
  if (n) { undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } }
/* Muneer (admin) asked on 22/11/2026 06:43: approve Phumi as a controller */
async function approvePhumi() {
  for (const u of R("user").filter(u => /phum/i.test(u.name || "") && u.status === "pending" && (u.addedAt || 0) < toMs("2026-11-22T06:44")))
    await put({ ...u, status: "approved", decidedBy: "Muneer (admin)", decidedAt: Date.now() }, `Admin approved ${u.name} as a controller`); }
/* machine names typed wrong on one PC (23/11/2026): their boxes, times and comments go to the right machine */
const NAME_FIX = { TRK021: "TKR021", TRK09: "TKR09", TRKH020: "TKRH020" };
/* the right spelling of a machine number: capitals, no spaces or dashes, TKR / TKRH / TDR / LDV the right way round, the usual number of digits */
function normName(m) { let v = String(m || "").toUpperCase().replace(/[\s\-_.]+/g, ""); if (NAME_FIX[v]) return NAME_FIX[v];
  v = v.replace(/^(TRKH|TKHR|THKR|TKRH)(?=\d)/, "TKRH").replace(/^(TRK|TKR|KTR)(?=\d)/, "TKR").replace(/^(TRD|TDR|DTR)(?=\d)/, "TDR").replace(/^(LVD|LDV|DLV)(?=\d)/, "LDV");
  const mm = v.match(/^(TKRH|TDR|LDV)(\d+)$/); if (mm) v = mm[1] + mm[2].padStart(3, "0");
  const mk = v.match(/^TKR(\d+)$/); if (mk) v = "TKR" + mk[1].padStart(mk[1].length >= 3 ? 3 : 2, "0");
  return v; }
const wrongName = m => normName(m) !== m;
async function fixNames() {
  const keep = undo.slice(); let n = 0;
  const G = fleet(), bad = [...new Set(G.flatMap(([, L]) => L).filter(wrongName))];
  if (bad.length || G.some(([, L]) => new Set(L).size !== L.length)) { await put({ id: "fleet", kind: "fleet", ym: "setup", groups: G.map(([g, L]) => [g, L.reduce((o, m) => { const t = normName(m); if (!o.includes(t)) o.push(t); return o; }, [])]) }, "Machine names corrected: " + bad.map(a => a + " → " + normName(a)).join(", ")); n++; }
  for (const r of recs.filter(r => r.kind === "hr" && !r.deleted && r.machine && wrongName(r.machine))) { const to = normName(r.machine), id = `hr_${r.date}_${to}`, t = recs.find(x => x.id === id && !x.deleted);
    const cells = { ...(t?.cells || {}) }, ct = { ...(t?.ct || {}) };
    for (const [h, v] of Object.entries(r.cells || {})) if (cells[h] == null || (r.ct?.[h] || 0) > (ct[h] || 0)) { cells[h] = v; if (r.ct?.[h]) ct[h] = r.ct[h]; }
    const meter = { ...(r.meter || {}), ...(t?.meter || {}) }, notes = {}; for (const sh of ["Day", "Night"]) { const a = (t?.notes?.[sh] || "").trim(), b = (r.notes?.[sh] || "").trim(); notes[sh] = a && b && a !== b ? a + "; " + b : a || b; }
    await put({ ...(t || {}), id, kind: "hr", ym: r.date.slice(0, 7), date: r.date, machine: to, cells, ct, meter, notes }); await put({ ...r, deleted: true }); n++; }
  for (const e of evs().filter(e => e.machine && wrongName(e.machine))) { await put({ ...e, machine: normName(e.machine), group: groupOf(normName(e.machine)) }); n++; }
  if (n) { undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); } }
async function busesDown21() {
  const KEY = "seed_buses_down_2026-11-21"; if (recs.some(r => r.id === KEY)) return;
  const keep = undo.slice(), AT = "2026-11-21T06:00";
  for (const [mc, why] of [["TKR020", "Brake lining"], ["TKR023", "Isuzu engine overhaul"], ["TKR024", "Drag link needs to be repaired"]]) {
    if (downEvs(mc).some(e => e.type === "BD" && !e.end)) continue;
    await put({ id: "ev_" + uid(), kind: "ev", ym: "2026-11", machine: mc, group: groupOf(mc), type: "BD", start: AT, end: "", reason: why }); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, "TKR020, TKR023 and TKR024 on breakdown (still not repaired), as the admin said at 09:57");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* once: the bus status Muneer gave at 11:42 on 20/11/2026 */
async function busUpdate() {
  const KEY = "seed_bus_2026-11-20_1142"; if (recs.some(r => r.id === KEY)) return;
  const AT = "2026-11-20T11:42", atMs = toMs(AT), keep = undo.slice(), d = "2026-11-20", sh = "Day";
  if (Date.now() < atMs) return;
  const S = [["TKR020", "BD", "Brake lining"], ["TKR021", "OP"], ["TKR023", "BD", "Isuzu engine overhaul"], ["TKR024", "BD", "Drag link needs to be repaired"], ["TKR025", "OP"], ["TKR026", "OP"]];
  for (const [mc, st, why] of S) {
    const open = downEvs(mc).filter(e => !e.end && toMs(e.start) <= atMs);
    if (st === "OP") { for (const e of open) await put({ ...e, end: AT, endBy: me.name });
      const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted) || { id, kind: "hr", ym: d.slice(0, 7), date: d, machine: mc, cells: {} };
      await put({ ...rec, deleted: false, cells: { ...rec.cells, 11: "OP" } }); continue; }
    const bd = open.find(e => e.type === "BD");
    if (bd) await put({ ...bd, reason: why });
    else if (cellVal(d, mc, 11) === "BD") { const id = `hr_${d}_${mc}`, rec = recs.find(r => r.id === id && !r.deleted); if (rec) await put({ ...rec, notes: { ...(rec.notes || {}), [sh]: why } }); }
    else await put({ id: "ev_" + uid(), kind: "ev", ym: d.slice(0, 7), machine: mc, group: groupOf(mc), type: "BD", start: AT, end: "", reason: why }); }
  await put({ id: KEY, kind: "seed", ym: "setup", at: Date.now() }, "Bus status at 11:42: TKR020 breakdown (brake lining), TKR021 working, TKR023 breakdown (Isuzu engine overhaul), TKR024 breakdown (drag link needs to be repaired), TKR025 and TKR026 working");
  undo = keep; await metaSet("undo", undo).catch(() => {}); bump(); }
/* live: changes made on any other PC or phone show here within seconds, dashboards included */
let liveKey = "", liveOff = null, liveT = 0;
let lastScroll = 0, touching = false;   // the screen is not redrawn in the background while someone is scrolling or touching it (it made the page jump)
addEventListener("scroll", () => { lastScroll = Date.now(); }, { passive: true, capture: true }); addEventListener("wheel", () => { lastScroll = Date.now(); }, { passive: true });
addEventListener("touchstart", () => { touching = true; lastScroll = Date.now(); }, { passive: true }); addEventListener("touchend", () => { touching = false; lastScroll = Date.now(); }, { passive: true });
addEventListener("pointerdown", () => { lastScroll = Date.now(); }, { passive: true });
const canRedraw = () => !touching && Date.now() - lastScroll > 2500 && me && !sheetDirty && !document.activeElement?.closest?.("#fDay") && !document.getElementById("evPanel") && !document.getElementById("hpop") && !document.querySelector(".sheet:not([hidden])");
function liveWatch(yms) {
  const k = yms.join(","); if (k === liveKey && liveOff) return; liveOff?.(); liveKey = k;
  const { db, collection, query, where, onSnapshot } = fb;
  liveOff = onSnapshot(query(collection(db, "ctrl"), where("ym", "in", yms)), async snap => {
    const docs = snap.docChanges ? snap.docChanges().filter(c => c.type !== "removed").map(c => c.doc) : snap.docs, ix = new Map(recs.map((x, i) => [x.id, i])), NW = [];
    for (const d of docs) { const r = d.data(), i = ix.get(r.id), have = i === undefined ? null : recs[i];
      if (r.id && (!have || (r.editedAt || 0) > (have.editedAt || 0))) NW.push({ ...r, synced: r.editedAt }); }
    if (!NW.length) return; await tx("readwrite", t => { const st = t.objectStore("rec"); for (const x of NW) st.put(x); });
    recs = recs.slice(); for (const x of NW) { const i = ix.get(x.id); if (i === undefined) { ix.set(x.id, recs.length); recs.push(x); } else recs[i] = x; } bump(); dutyCheck();
    const go = () => { if (canRedraw()) render(); else { clearTimeout(liveT); liveT = setTimeout(go, 3000); } }; go();
  }, e => { console.warn("live updates stopped", e); liveOff = null; liveKey = ""; });
}
function syncCard() {
  return `<section class="card"><h2>Send to the TKR app</h2><p style="margin-top:0">Everything is sent by itself whenever this PC has signal, and changes from the other PCs come in the same way. No sign-in needed. ${waiting() ? `<b>${waiting()}</b> changes waiting on this PC.` : "Nothing waiting."}${sync.last ? ` Last sent ${fmt(ymd(new Date(sync.last)))} ${new Date(sync.last).toTimeString().slice(0, 5)}.` : ""} ${esc(sync.msg)}</p><div class="row"><button class="primary" id="syncNow">Send and check now</button></div></section>`;
}
function syncCardOld() {
  if (!fbUser) return `<section class="card"><h2>Send to the TKR app</h2><p class="muted" style="margin-top:0">Sign in once on this PC with the control room app account (needs signal once). After that, everything goes to the TKR app by itself whenever there is signal, so managers see it live. Without signal it waits on this PC.</p>
    <form id="fSync" class="grid" style="grid-template-columns:repeat(auto-fit,minmax(200px,1fr))"><label>Email or username <input name="e" autocapitalize="none" required></label><label>Password <input name="p" type="password" required></label><div style="display:flex;align-items:flex-end"><button class="primary" style="width:100%">Sign in</button></div></form></section>`;
  return `<section class="card"><h2>Send to the TKR app</h2><p style="margin-top:0">Signed in as <b>${esc(fbUser.email)}</b> · ${waiting() ? `<b>${waiting()}</b> changes waiting` : "nothing waiting"}. ${esc(sync.msg)}</p><div class="row"><button class="primary" id="syncNow">Send and check now</button><button class="ghost" id="syncOut">Sign out</button></div></section>`;
}
addEventListener("online", () => syncNow(false));
setInterval(() => { closeCarried().then(n => { if (n && me) render(); }); if (navigator.onLine && !sync.busy) syncNow(false).then(() => { if (me && (tab === "export" || tab === "req")) render(); }); }, 20000);   // keep every PC up to date
setInterval(() => { if ((tab === "now" && !dashDay || tab === "day") && canRedraw()) render(); }, 60000);   // live times on the board

/* ---------- Excel for one month: the same sheets as the control room workbook ---------- */
/* ---------- Availability and breakdown report: every machine, the reasons and their share, every breakdown shift by shift ---------- */
const REASON_GROUPS = [["decommission", "Not on site – to be decommissioned"], ["leaf spring", "Leaf spring (suspension)"], ["brake", "Brakes"], ["wheel cylinder", "Brakes"], ["engine", "Engine"], ["drag link", "Drag link and batteries"], ["batter", "Drag link and batteries"], ["water pump", "Water pump"], ["hydraulic pump", "Hydraulic pump leak"],
  ["moil", "Moil and moil bush"], ["bush", "Moil and moil bush"], ["pin", "Hammer pins, bolts and brackets"], ["bolt", "Hammer pins, bolts and brackets"], ["bracket", "Hammer pins, bolts and brackets"], ["adapt", "Hammer pins, bolts and brackets"], ["toggl", "Hammer pins, bolts and brackets"],
  ["leak", "Hydraulic oil leaks"], ["hydraulic", "Hydraulic oil leaks"], ["spillage", "Hydraulic oil leaks"], ["oil", "Hydraulic oil leaks"], ["electric", "Electrical faults and alarms"], ["alarm", "Electrical faults and alarms"], ["aircon", "Aircon"], ["heat", "Overheating"], ["track", "Tracks"], ["windscreen", "Windscreen"], ["tyre", "Tyres"], ["fault", "Electrical faults and alarms"]];
const reasonGroup = w => { const x = String(w || "").toLowerCase(); return (REASON_GROUPS.find(([k]) => x.includes(k)) || [, x && x !== "no reason written" ? "Other" : "No reason written"])[1]; };
async function exportBdReport(from, to) {
  await new Promise((res, rej) => { if (window.ExcelJS) return res(); const sc = document.createElement("script"); sc.src = "../lib/exceljs.min.js"; sc.onload = res; sc.onerror = rej; document.head.appendChild(sc); });
  const wb = new window.ExcelJS.Workbook(); wb.creator = "TKR Operations";
  let logo = null; try { logo = wb.addImage({ buffer: await (await fetch("../icons/icon-512.png")).arrayBuffer(), extension: "png" }); } catch {}
  const fill = c => ({ type: "pattern", pattern: "solid", fgColor: { argb: c } }), thin = { style: "thin", color: { argb: "FFD9D3C5" } }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const F = (o = {}) => Object.assign({ name: "Arial", size: 10 }, o), now = Date.now();
  const period = from === to ? `${dow(from)} ${fmt(from)}` : `${fmt(from)} to ${fmt(to)}`;
  const top = (ws, n, t1, t3) => { for (let r = 1; r <= 4; r++) { ws.getRow(r).height = [8, 22, 20, 18][r - 1]; for (let c = 1; c <= n; c++) ws.getCell(r, c).fill = fill("FF111111"); }
    for (let c = 1; c <= n; c++) ws.getCell(5, c).fill = fill("FFD4A12A"); ws.getRow(5).height = 4; if (logo !== null) ws.addImage(logo, { tl: { col: 0.08, row: 1.1 }, ext: { width: 54, height: 54 } });
    ws.getCell(2, 2).value = t1; ws.getCell(2, 2).font = F({ size: 15, bold: true, color: { argb: "FFFFFFFF" } }); ws.getCell(3, 2).value = "TKR OPERATIONS  ·  THARISA MINE"; ws.getCell(3, 2).font = F({ size: 9, bold: true, color: { argb: "FFD4A12A" } });
    ws.getCell(4, 2).value = t3; ws.getCell(4, 2).font = F({ size: 9, color: { argb: "FFCFC8B8" } }); };
  const band = (ws, r, n, t) => { for (let c = 1; c <= n; c++) ws.getCell(r, c).fill = fill("FFD4A12A"); ws.getCell(r, 1).value = t; ws.getCell(r, 1).font = F({ bold: true, size: 11 }); ws.getRow(r).height = 20; return r + 1; };
  const head = (ws, r, L) => { L.forEach((t, i) => { const c = ws.getCell(r, i + 1); c.value = t; c.font = F({ bold: true, color: { argb: "FFFFFFFF" } }); c.fill = fill("FF262626"); c.border = box; c.alignment = { wrapText: true, vertical: "middle", horizontal: i < 2 ? "left" : "center" }; }); ws.getRow(r).height = 30; return r + 1; };
  const row = (ws, r, L, o = {}) => { L.forEach((v, i) => { const c = ws.getCell(r, i + 1); c.value = v === "" || v == null ? null : v; c.border = box; c.font = F({ bold: !!o.bold });
      c.alignment = { vertical: "middle", wrapText: true, horizontal: i < 2 || (o.left || []).includes(i) ? "left" : "center" };
      if (typeof v === "number") { if ((o.pct || []).includes(i)) c.numFmt = "0.0%"; else if ((o.int || []).includes(i)) c.numFmt = "0"; else { c.value = v / 24; c.numFmt = "[h]:mm"; } }   // hours as h:mm
      if (o.fill) c.fill = fill(o.fill); else if (o.k % 2) c.fill = fill("FFFFF8E6");
      if ((o.red || []).includes(i) && typeof v === "number" && v > 0) c.font = F({ bold: true, color: { argb: "FF9C0006" } }); }); ws.getRow(r).height = o.h || 18; return r + 1; };
  const chart = (title, labels, vals, color, unit) => { const W = 1000, bh = 26, H = 60 + labels.length * (bh + 8), cv = document.createElement("canvas"); cv.width = W; cv.height = H; const g = cv.getContext("2d");
    g.fillStyle = "#fff"; g.fillRect(0, 0, W, H); g.fillStyle = "#111"; g.font = "bold 18px Arial"; g.fillText(title, 16, 30); const mx = Math.max(...vals, 0.0001), L0 = 260, W0 = W - L0 - 120;
    labels.forEach((l, k) => { const y = 50 + k * (bh + 8); g.fillStyle = "#333"; g.font = "14px Arial"; let t = String(l); while (g.measureText(t).width > L0 - 20 && t.length > 3) t = t.slice(0, -2); if (t !== String(l)) t += "…"; g.fillText(t, 16, y + 18);
      const w = vals[k] / mx * W0; g.fillStyle = color; g.fillRect(L0, y, Math.max(w, vals[k] > 0 ? 2 : 0), bh); g.fillStyle = "#111"; g.font = "bold 14px Arial"; g.fillText(unit(vals[k]), L0 + w + 8, y + 18); });
    return { png: cv.toDataURL("image/png").split(",")[1], w: W, h: H }; };
  const pie = (title, D) => { const cv = document.createElement("canvas"); cv.width = 1040; cv.height = 680; const g = cv.getContext("2d"), tot = D.reduce((a, q) => a + q[1], 0) || 1;
    const COL = ["#d4a12a", "#9b2c22", "#2f6fb5", "#2e7d4f", "#6b4fa0", "#c0662a", "#3a8f9e", "#8a8a8a", "#b8860b", "#a0522d", "#556b2f", "#4b0082", "#708090", "#cd5c5c"];
    g.fillStyle = "#fff"; g.fillRect(0, 0, 1040, 680); g.fillStyle = "#111"; g.font = "bold 30px Arial"; g.fillText(title, 24, 46); let a = -Math.PI / 2;
    D.forEach(([l, v], k) => { const e = a + v / tot * Math.PI * 2; g.beginPath(); g.moveTo(330, 370); g.arc(330, 370, 270, a, e); g.closePath(); g.fillStyle = COL[k % COL.length]; g.fill(); g.strokeStyle = "#fff"; g.lineWidth = 2; g.stroke();
      if (v / tot >= .04) { const m = (a + e) / 2; g.fillStyle = "#fff"; g.font = "bold 22px Arial"; const t = Math.round(v / tot * 100) + "%"; g.fillText(t, 330 + Math.cos(m) * 180 - g.measureText(t).width / 2, 378 + Math.sin(m) * 180); } a = e; });
    D.slice(0, 14).forEach(([l, v], k) => { const y = 100 + k * 40; g.fillStyle = COL[k % COL.length]; g.fillRect(640, y, 24, 24); g.fillStyle = "#222"; g.font = "20px Arial"; let t = `${l} – ${hmT(v)} (${Math.round(v / tot * 100)}%)`; while (g.measureText(t).width > 380 && t.length > 4) t = t.slice(0, -2); g.fillText(t, 674, y + 20); });
    return cv.toDataURL("image/png").split(",")[1]; };
  const days = []; for (let x = from; x <= to && x <= today(); x = addDays(x, 1)) days.push(x);
  const M = fleet(from).flatMap(([g, L]) => L.map(mc => ({ g, mc }))), per = {}, lines = [], reasons = new Map();
  const hmT = h => { const t = Math.round(h * 60); return `${Math.floor(t / 60)}:${String(t % 60).padStart(2, "0")}`; };
  for (const { mc } of M) per[mc] = { avail: 0, BD: 0, PM: 0, down: 0 };
  for (const d of days) for (const sh of ["Day", "Night"]) { const [a0, b0] = shiftWin(d, sh); if (a0 > now) continue;
    for (const { g, mc } of M) { if (offShift(mc, d, sh)) continue; const s = shiftSum(mc, d, sh); const P = per[mc]; P.avail += s.avail; P.BD += s.BD; P.PM += s.PM; P.down += s.down; if (s.down <= 0) continue;
      const E = downEvs(mc).filter(e => toMs(e.start) < b0 && evEnd(e) > a0), note = (byId(`hr_${d}_${mc}`)?.notes?.[sh] || "").trim();
      const why = [...new Set([...E.map(e => (e.reason || "").trim()), note].filter(Boolean))].join("; ") || "No reason written";
      const when = downTimes(mc, d, sh).map(q => `${tOf(q.a)}–${q.b >= Math.min(b0, now) - 6e4 && b0 > now ? "now" : tOf(q.b)}`).join(", ");   // the same hours the totals count
      const e0 = E.find(e => e.action || e.owner || e.eta) || {};
      lines.push({ d, sh, g, mc, type: s.BD && s.PM ? "Breakdown and maintenance" : s.BD ? "Breakdown" : "Planned maintenance", when, BD: s.BD, PM: s.PM, down: s.down, why, action: e0.action || "", owner: e0.owner || "", eta: e0.eta ? fmt(e0.eta) : "" });
      const key = why.toLowerCase(); const R0 = reasons.get(key) || { why, mcs: new Set(), n: 0, BD: 0, PM: 0, down: 0, t: [] }; R0.mcs.add(mc); R0.n++; R0.t.push(`${mc} ${days.length > 1 ? fmt(d).slice(0, 5) + " " : ""}${when}`); R0.BD += s.BD; R0.PM += s.PM; R0.down += s.down; reasons.set(key, R0); } }
  const allDown = M.reduce((a, { mc }) => a + per[mc].down, 0), allBD = M.reduce((a, { mc }) => a + per[mc].BD, 0);
  // sheet 1: availability per machine and the reasons
  let ws = wb.addWorksheet("Availability", { views: [{ showGridLines: false }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  ws.columns = [16, 14, 14, 14, 16, 14, 14, 16, 18, 44].map(w => ({ width: w }));
  const timesOf = mc => lines.filter(l => l.mc === mc).map(l => `${days.length > 1 ? fmt(l.d).slice(0, 5) + " " : ""}${l.when}`).join(", ");   // from what time to what time it was down
  top(ws, 10, `AVAILABILITY AND BREAKDOWN REPORT – ${period}`, `Day shift 06:00–18:00 and night shift 18:00–06:00 · downloaded ${fmt(today())} ${tOf(now)}`); let r = 7;
  r = band(ws, r, 10, "Availability per machine");
  r = head(ws, r, ["Group", "Machine", "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Availability", "Share of all down time", "Hours to next maintenance", "Down from – to"]); let k = 0;
  for (const [g, L] of fleet(from)) { if (!L.length) continue; const T = { avail: 0, BD: 0, PM: 0, down: 0 };
    L.forEach((mc, i) => { const P = per[mc]; for (const x in T) T[x] += P[x]; const tot = P.avail + P.down;
      r = row(ws, r, tot ? [i ? "" : g, mc, P.avail, P.BD, P.PM, P.down, P.avail / tot, allDown ? P.down / allDown : "–", pmText(mc, to), timesOf(mc)] : [i ? "" : g, mc, "–", "–", "–", "–", "–", "–", pmText(mc, to), ""], { k: k++, pct: [6, 7], red: [3], left: [9], h: Math.max(18, Math.ceil(timesOf(mc).length / 42) * 13 + 6) }); });   // a machine with no boxes filled shows hyphens, not 0:00
    const tot = T.avail + T.down; r = row(ws, r, [g + " total", "", T.avail, T.BD, T.PM, T.down, tot ? T.avail / tot : "–", allDown ? T.down / allDown : "–", "", ""], { bold: true, fill: "FFFFF2CC", pct: [6, 7] }); }
  { const T = M.reduce((a, { mc }) => { for (const x in a) a[x] += per[mc][x]; return a; }, { avail: 0, BD: 0, PM: 0, down: 0 }), tot = T.avail + T.down;
    r = row(ws, r, ["All machines", "", T.avail, T.BD, T.PM, T.down, tot ? T.avail / tot : "–", allDown ? 1 : "–", "", ""], { bold: true, fill: "FFD4A12A", pct: [6, 7] }); }
  r = row(ws, r, ["Availability = available hours ÷ (available + down hours). Hours are machine hours added together; a machine marked not on site is left out.", ...Array(9).fill("")], { left: [0], h: 28 }); ws.mergeCells(r - 1, 1, r - 1, 10); r++;
  r = band(ws, r, 10, "Reasons for the breakdowns and maintenance");
  r = head(ws, r, ["Reason (as written)", "", "Machines", "Times", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Share of all down time", "Share of breakdown time", "Down from – to"]); k = 0;
  const RS = [...reasons.values()].sort((a, b) => b.down - a.down);
  for (const R0 of RS) { r = row(ws, r, [R0.why, "", [...R0.mcs].join(", "), R0.n, R0.BD, R0.PM, R0.down, allDown ? R0.down / allDown : "–", allBD ? R0.BD / allBD : "–", R0.t.join(", ")], { k: k++, pct: [7, 8], int: [3], left: [0, 2, 9], h: Math.max(18, Math.ceil(R0.why.length / 34) * 13 + 6, Math.ceil(R0.t.join(", ").length / 42) * 13 + 6) }); ws.mergeCells(r - 1, 1, r - 1, 2); }
  if (!RS.length) { r = row(ws, r, ["No breakdowns or maintenance captured for these dates.", ...Array(9).fill("")], { left: [0] }); ws.mergeCells(r - 1, 1, r - 1, 10); }
  r++;
  const withDown = M.filter(({ mc }) => per[mc].down > 0).sort((a, b) => per[b.mc].down - per[a.mc].down);
  for (const c of [withDown.length && chart("Down time per machine (h:mm)", withDown.map(x => x.mc), withDown.map(x => per[x.mc].down), "#9b2c22", hmT), RS.length && chart("Share of all down time per reason", RS.map(x => x.why), RS.map(x => allDown ? x.down / allDown * 100 : 0), "#d4a12a", v => (Math.round(v * 10) / 10) + "%")].filter(Boolean)) {
    ws.addImage(wb.addImage({ base64: c.png, extension: "png" }), { tl: { col: 0, row: r }, ext: { width: 900, height: Math.round(900 * c.h / c.w) } }); r += Math.ceil(900 * c.h / c.w / 20) + 2; }
  { const G = new Map(); for (const l of lines) if (l.BD > 0) { const c = reasonGroup(l.why); G.set(c, (G.get(c) || 0) + l.BD); }
    const BM = M.filter(({ mc }) => per[mc].BD > 0).map(({ mc }) => [mc, per[mc].BD]);
    if (G.size) { r = band(ws, r, 10, "Breakdown reasons grouped"); r = head(ws, r, ["Reason", "", "Breakdown (h:mm)", "Share of breakdown time"]); k = 0;
      for (const [c, v] of [...G].sort((a, b) => b[1] - a[1])) { r = row(ws, r, [c, "", v, allBD ? v / allBD : "–"], { k: k++, pct: [3], left: [0] }); ws.mergeCells(r - 1, 1, r - 1, 2); } r++; }
    const pies = [G.size && pie("Breakdown hours by reason", [...G].sort((a, b) => b[1] - a[1])), BM.length && pie("Breakdown hours by machine", BM.sort((a, b) => b[1] - a[1]))].filter(Boolean);
    pies.forEach((c, i) => ws.addImage(wb.addImage({ base64: c, extension: "png" }), { tl: { col: i ? 5 : 0, row: r }, ext: { width: 520, height: 340 } })); if (pies.length) r += 19; }
  // sheet 2: every breakdown shift by shift
  ws = wb.addWorksheet("Every breakdown", { views: [{ showGridLines: false }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } });
  ws.columns = [12, 8, 12, 20, 22, 12, 12, 12, 40, 26, 16, 12].map(w => ({ width: w }));
  top(ws, 12, `EVERY BREAKDOWN – ${period}`, "Shift by shift, with the times, the reason and the recovery plan"); r = 7;
  r = head(ws, r, ["Date", "Shift", "Machine", "Type", "From – to", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Reason", "Action", "Who", "ETA"]); k = 0;
  for (const l of lines.sort((a, b) => a.d.localeCompare(b.d) || (a.sh === "Day" ? -1 : 1) - (b.sh === "Day" ? -1 : 1) || M.findIndex(x => x.mc === a.mc) - M.findIndex(x => x.mc === b.mc)))
    r = row(ws, r, [fmt(l.d), l.sh, l.mc, l.type, l.when, l.BD, l.PM, l.down, l.why, l.action, l.owner, l.eta], { k: k++, left: [0, 2, 3, 4, 8, 9, 10], h: Math.max(18, Math.ceil(Math.max(l.why.length / 40, l.action.length / 26, l.when.length / 22)) * 13 + 6) });
  if (!lines.length) r = row(ws, r, ["No breakdowns or maintenance captured for these dates.", ...Array(11).fill("")], { left: [0] });
  const wsOpt = { views: [{ showGridLines: false }], pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 } }, dd = d => days.length > 1 ? fmt(d).slice(0, 5) + " " : "";
  // sheet 3: breakdown of the breakdowns – every reason group, with each breakdown under it
  { const BL = lines.filter(l => l.BD > 0), G = new Map(); for (const l of BL) { const c = reasonGroup(l.why), x = G.get(c) || { BD: 0, L: [], mc: new Map() }; x.BD += l.BD; x.L.push(l); x.mc.set(l.mc, (x.mc.get(l.mc) || 0) + l.BD); G.set(c, x); }
    const GS = [...G].sort((a, b) => b[1].BD - a[1].BD);
    ws = wb.addWorksheet("Breakdown analysis", wsOpt); ws.columns = [20, 8, 22, 26, 14, 50].map(w => ({ width: w }));
    top(ws, 6, `BREAKDOWN ANALYSIS – ${period}`, "Every breakdown under its reason group, largest first"); r = 7;
    if (!GS.length) r = row(ws, r, ["No breakdowns captured for these dates.", "", "", "", "", ""], { left: [0] });
    else { r = band(ws, r, 6, "Summary"); r = head(ws, r, ["Reason group", "", "Breakdowns", "Machines", "Breakdown (h:mm)", "Share of breakdown time"]); k = 0;
      for (const [c, x] of GS) { r = row(ws, r, [c, "", x.L.length, [...x.mc.keys()].join(", "), x.BD, allBD ? x.BD / allBD : "–"], { k: k++, int: [2], pct: [5], left: [0, 3] }); ws.mergeCells(r - 1, 1, r - 1, 2); }
      r++; ws.addImage(wb.addImage({ base64: pie("Breakdown hours by reason", GS.map(([c, x]) => [c, x.BD])), extension: "png" }), { tl: { col: 0, row: r }, ext: { width: 620, height: 405 } }); r += 22;
      for (const [c, x] of GS) { r = band(ws, r, 6, `${c} – ${hmT(x.BD)} h, ${allBD ? Math.round(x.BD / allBD * 100) : 0}% of breakdown time, ${x.L.length} breakdown${x.L.length === 1 ? "" : "s"}`);
        r = head(ws, r, ["Date", "Shift", "Machine", "From – to", "Breakdown (h:mm)", "Reason (as written)"]); k = 0;
        for (const l of x.L.sort((p, q) => p.d.localeCompare(q.d) || (p.sh === "Day" ? -1 : 1))) r = row(ws, r, [fmt(l.d), l.sh, l.mc, l.when, l.BD, l.why], { k: k++, left: [0, 2, 3, 5], h: Math.max(18, Math.ceil(l.why.length / 50) * 13 + 6) });
        if (x.mc.size > 1) { r = row(ws, r, ["By machine: " + [...x.mc].sort((p, q) => q[1] - p[1]).map(([m, v]) => `${m} ${hmT(v)} h`).join(" · "), "", "", "", "", ""], { left: [0], fill: "FFFFF2CC" }); ws.mergeCells(r - 1, 1, r - 1, 6); }
        r++; } } }
  // sheet 4: Rompad and Pit project (rockbreakers, work area per shift)
  { const RB = fleet(from).flatMap(([g, L]) => /rock/i.test(g) ? L : []); if (RB.length) { const A = Object.fromEntries(AREAS.map(a => [a, {}]));
      for (const d of days) for (const sh of ["Day", "Night"]) { if (shiftWin(d, sh)[0] > now) continue; for (const mc of RB) { if (offShift(mc, d, sh)) continue; const x = shiftSum(mc, d, sh), hh = shiftMachHrs(d, mc, sh); if (!x.filled && !x.down && !hh) continue;
          const P = A[areaOf(d, mc, sh)] || A.Rompad, q = P[mc] = P[mc] || { n: 0, hrs: 0, avail: 0, BD: 0, PM: 0, down: 0 }; q.n++; q.hrs += hh; q.avail += x.avail; q.BD += x.BD; q.PM += x.PM; q.down += x.down; } }
      ws = wb.addWorksheet("Rompad and Pit project", wsOpt); ws.columns = [16, 10, 16, 16, 16, 16, 14].map(w => ({ width: w }));
      top(ws, 7, `ROMPAD AND PIT PROJECT – ${period}`, "Rockbreakers by work area, shift by shift"); r = 7;
      for (const a of AREAS) { const E = Object.entries(A[a]).sort((p, q) => q[1].hrs - p[1].hrs); r = band(ws, r, 7, a); r = head(ws, r, ["Machine", "Shifts", "Machine hours (h:mm)", "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Availability"]); k = 0;
        const T = { n: 0, hrs: 0, avail: 0, BD: 0, PM: 0, down: 0 }; for (const [mc, q] of E) { for (const z in T) T[z] += q[z]; r = row(ws, r, [mc, q.n, q.hrs, q.avail, q.BD, q.PM, q.avail + q.down ? q.avail / (q.avail + q.down) : "–"], { k: k++, int: [1], pct: [6] }); }
        r = row(ws, r, [a + " total", T.n, T.hrs, T.avail, T.BD, T.PM, T.avail + T.down ? T.avail / (T.avail + T.down) : "–"], { bold: true, fill: "FFFFF2CC", int: [1], pct: [6] }); r++; } } }
  // sheet 5: daily availability per machine
  if (days.length > 1) { ws = wb.addWorksheet("Daily availability", wsOpt); ws.columns = [14, 12, ...days.map(() => 7)].map(w => ({ width: w })); top(ws, days.length + 2, `DAILY AVAILABILITY – ${period}`, "Each day 06:00 to 06:00"); r = 7;
    r = head(ws, r, ["Group", "Machine", ...days.map(d => fmt(d).slice(0, 5))]); k = 0;
    for (const [g, L] of fleet(from)) L.forEach((mc, i) => { const V = days.map(d => { const x = daySum(mc, d); return x && x.total ? x.avail / x.total : ""; }); r = row(ws, r, [i ? "" : g, mc, ...V], { k: k++, pct: days.map((_, j) => j + 2) });
      V.forEach((v, j) => { if (v !== "") ws.getCell(r - 1, j + 3).fill = fill(v >= .9 ? "FFC6EFCE" : v >= .7 ? "FFFFEB9C" : "FFFFC7CE"); }); }); }
  // one sheet per machine: hours pie, breakdown reasons, day by day, every stop
  for (const { g, mc } of M) { const P = per[mc], tot = P.avail + P.down; if (!tot) continue; const nm = mc.slice(0, 30);
    ws = wb.addWorksheet(nm, wsOpt); ws.columns = [12, 8, 14, 14, 14, 14, 44].map(w => ({ width: w })); top(ws, 7, `${mc} – ${g} · ${period}`, "Availability, breakdowns and every stop"); r = 7;
    r = head(ws, r, ["Available (h:mm)", "", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Availability", "Next service"]); r = row(ws, r, [P.avail, "", P.BD, P.PM, P.down, P.avail / tot, pmText(mc, to)], { bold: true, pct: [5] }); r++;
    const G2 = new Map(); for (const l of lines.filter(l => l.mc === mc && l.BD > 0)) { const c = reasonGroup(l.why); G2.set(c, (G2.get(c) || 0) + l.BD); }
    ws.addImage(wb.addImage({ base64: pie(`${mc} – where the hours went`, [["Available", P.avail], ["Breakdown", P.BD], ["Planned maintenance", P.PM]].filter(q => q[1] > 0)), extension: "png" }), { tl: { col: 0, row: r }, ext: { width: 440, height: 288 } });
    if (G2.size) ws.addImage(wb.addImage({ base64: pie(`${mc} – breakdown reasons`, [...G2].sort((a, b) => b[1] - a[1])), extension: "png" }), { tl: { col: 4, row: r }, ext: { width: 440, height: 288 } }); r += 16;
    if (days.length > 1) { r = band(ws, r, 7, "Day by day"); r = head(ws, r, ["Date", "", "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Availability", "Reasons that day"]); k = 0;
      for (const d of days) { const x = daySum(mc, d); if (!x || !x.total) continue; const W = [...new Set(lines.filter(l => l.mc === mc && l.d === d).map(l => l.why))].join("; ");
        r = row(ws, r, [fmt(d), "", x.avail, x.BD, x.PM, x.avail / x.total, W], { k: k++, pct: [5], left: [0, 6], red: [3], h: Math.max(18, Math.ceil(W.length / 44) * 13 + 6) }); } r++; }
    const ML = lines.filter(l => l.mc === mc); if (ML.length) { r = band(ws, r, 7, "Every stop"); r = head(ws, r, ["Date", "Shift", "Type", "From – to", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Reason"]); k = 0;
      for (const l of ML) r = row(ws, r, [fmt(l.d), l.sh, l.type, l.when, l.BD, l.PM, l.why], { k: k++, left: [0, 2, 3, 6], h: Math.max(18, Math.ceil(l.why.length / 44) * 13 + 6) }); } }
  const buf = await wb.xlsx.writeBuffer(), name = `TKR Availability and breakdown report ${from === to ? from : from + " to " + to}.xlsx`;
  const a = document.createElement("a"); a.href = URL.createObjectURL(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })); a.download = name; document.body.appendChild(a); a.click(); a.remove(); toast("Downloaded " + name);
}
async function exportXlsx(from, to) {
  const m = from.slice(0, 7), period = from === m + "-01" && to === monthEnd(m) ? monthName(m) : `${fmt(from)} to ${fmt(to)}`;
  toast("Making the Excel file…");
  await new Promise((res, rej) => { if (window.ExcelJS) return res(); const s = document.createElement("script"); s.src = "../lib/exceljs.min.js"; s.onload = res; s.onerror = rej; document.head.appendChild(s); });
  const wb = new window.ExcelJS.Workbook(); wb.creator = "TKR Operations";
  let logo = null; try { logo = wb.addImage({ buffer: await (await fetch("../icons/icon-512.png")).arrayBuffer(), extension: "png" }); } catch {}
  const fill = c => ({ type: "pattern", pattern: "solid", fgColor: { argb: c } }), thin = { style: "thin", color: { argb: "FFD9D3C5" } }, box = { top: thin, left: thin, bottom: thin, right: thin };
  const F = (o = {}) => Object.assign({ name: "Arial", size: 10 }, o);
  const COLR = { OP: ["FFE2F0D9", "FF375623"], BD: ["FFFDE2DF", "FF9C0006"], SB: ["FFFFF2CC", "FF7F6000"], RF: ["FFFFF2CC", "FF7F6000"], PM: ["FFDDEBF7", "FF1F4E78"], NU: ["FFEDEDED", "FF595959"], "✓": ["FFE2F0D9", "FF375623"], "✗": ["FFFDE2DF", "FF9C0006"] };
  const top = (ws, n, t1, t2, t3) => { for (let r = 1; r <= 4; r++) { ws.getRow(r).height = [8, 22, 20, 18][r - 1]; for (let c = 1; c <= n; c++) ws.getCell(r, c).fill = fill("FF111111"); }
    for (let c = 1; c <= n; c++) ws.getCell(5, c).fill = fill("FFD4A12A"); ws.getRow(5).height = 4; if (logo !== null) ws.addImage(logo, { tl: { col: 0.08, row: 1.1 }, ext: { width: 54, height: 54 } });
    ws.getCell(2, 2).value = t1; ws.getCell(2, 2).font = F({ size: 15, bold: true, color: { argb: "FFFFFFFF" } }); ws.getCell(3, 2).value = t2; ws.getCell(3, 2).font = F({ size: 9, bold: true, color: { argb: "FFD4A12A" } });
    ws.getCell(4, 2).value = t3; ws.getCell(4, 2).font = F({ size: 9, color: { argb: "FFCFC8B8" } }); };
  const band = (ws, r, n, t) => { for (let c = 1; c <= n; c++) ws.getCell(r, c).fill = fill("FFD4A12A"); ws.getCell(r, 1).value = t; ws.getCell(r, 1).font = F({ bold: true }); ws.getRow(r).height = 20; };
  const head = (ws, r, L) => { L.forEach((t, i) => { const c = ws.getCell(r, i + 1); c.value = t; c.font = F({ bold: true, color: { argb: "FFFFFFFF" } }); c.fill = fill("FF262626"); c.border = box; c.alignment = { wrapText: true, vertical: "middle", horizontal: i < 2 ? "left" : "center" }; }); ws.getRow(r).height = 28; };
  const row = (ws, r, L, o = {}) => { L.forEach((v, i) => { const c = ws.getCell(r, i + 1); c.value = v === "" ? null : v; c.border = box; c.font = F({ bold: !!o.bold || (o.boldCol || []).includes(i) });
    c.alignment = { vertical: "middle", wrapText: !!o.wrap, horizontal: i < 2 || (o.left || []).includes(i) ? "left" : "center" };
    if (typeof v === "number") { if ((o.pct || []).includes(i)) c.numFmt = "0.0%"; else if ((o.fmt || {})[i]) c.numFmt = o.fmt[i]; else { c.value = v / 24; c.numFmt = "[h]:mm"; } }   // hours as hours:minutes
    if (o.fill) c.fill = fill(o.fill);
    const cc = COLR[v]; if (cc && !o.fill) { c.fill = fill(cc[0]); c.font = F({ bold: true, color: { argb: cc[1] } }); } }); };
  const days = []; for (let x = from; x <= to && (x <= today() || x === from); x = addDays(x, 1)) days.push(x);   // days still to come are left out
  const rec = id => recs.find(x => x.id === id && !x.deleted) || {};
  // 1. supporting documents per service
  let ws = wb.addWorksheet(monthName(m), { views: [{ showGridLines: false }] }); ws.columns = [20, 30, 9, 22, 16].map(w => ({ width: w }));
  top(ws, 5, `Invoicing Process – ${monthName(m)}`, "TKR OPERATIONS  ·  THARISA MINE", "Supporting documents per machine and the person we get them from");
  head(ws, 6, ["Service / machine", "Supporting documents", "Done", "Person responsible", "Ready to invoice"]); let r = 7;
  for (const [svc, docs, person] of SUPPORT) { const ready = docs.every(dc => rec(invKey(m, svc, dc)).done === "✓"); docs.forEach((dc, i) => row(ws, r++, [i ? "" : svc, dc, rec(invKey(m, svc, dc)).done || "", i ? "" : person, i ? "" : ready ? "Ready" : ""], { boldCol: [0] })); }
  // 2. additional documents
  ws = wb.addWorksheet("Additional documents", { views: [{ showGridLines: false }] }); ws.columns = [44, 8, 26, 24, 44].map(w => ({ width: w }));
  top(ws, 5, `Additional Documents for Invoicing – ${monthName(m)}`, "TKR OPERATIONS  ·  THARISA MINE", "Needed every month, together with the supporting documents per machine");
  head(ws, 6, ["Additional documents", "Done", "Person responsible", "New Control Collector", "Notes"]); r = 7;
  for (const [it, person, note] of ADDITIONAL) { const c = rec(addKey(m, it)); row(ws, r++, [it, c.done || "", c.person || person, c.collector || "", c.notes || note || ""], { wrap: true, left: [4] }); }
  const nDone = ADDITIONAL.filter(([it]) => rec(addKey(m, it)).done === "✓").length; row(ws, r, ["All additional documents received", nDone === ADDITIONAL.length ? "Ready" : `${nDone} of ${ADDITIONAL.length}`, "", "", ""], { bold: true, fill: "FFFFF2CC" });
  // 3. monthly availability
  ws = wb.addWorksheet("Monthly Availability", { views: [{ state: "frozen", xSplit: 2, ySplit: 7, showGridLines: false }] }); ws.columns = [14, 11, ...days.map(() => 6.4), 11, 11, 11, 11, 11].map(w => ({ width: w }));
  const nc = 2 + days.length + 5; top(ws, nc, `Monthly Availability – ${period}`, "TKR OPERATIONS  ·  THARISA MINE", "Available hours per machine per day (06:00 to 06:00), with month totals");
  head(ws, 7, ["Group", "Machine", ...days.map(x => days.some(y => y.slice(0, 7) !== m) ? x.slice(8) + "/" + x.slice(5, 7) : +x.slice(8)), "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Availability %"]); r = 8;
  const pct = (a, d) => a + d ? a / (a + d) : "";
  const fleetT = { per: days.map(() => 0), avail: 0, BD: 0, PM: 0, SB: 0, down: 0 };
  for (const [g, L] of fleet(from)) { const gt = { per: days.map(() => 0), avail: 0, BD: 0, PM: 0, SB: 0, down: 0 };
    for (const mc of L) { const S = days.map(x => daySum(mc, x)), t = { avail: 0, BD: 0, PM: 0, SB: 0, down: 0 }; S.forEach((s, i) => { if (s) { gt.per[i] += s.avail; for (const k in t) { t[k] += s[k]; gt[k] += s[k]; } } });
      row(ws, r, [g, mc, ...S.map(s => s ? Math.round(s.avail * 100) / 100 : ""), t.avail, t.BD, t.PM, t.down, pct(t.avail, t.down)], { boldCol: [1] , pct: [nc - 1] }); ws.getCell(r, nc).numFmt = "0%"; r++; }
    row(ws, r, [`${g} total`, "", ...gt.per.map(v => Math.round(v * 100) / 100), gt.avail, gt.BD, gt.PM, gt.down, pct(gt.avail, gt.down)], { bold: true, fill: "FFFFF2CC" , pct: [nc - 1] }); ws.getCell(r, nc).numFmt = "0%"; r++;
    gt.per.forEach((v, i) => fleetT.per[i] += v); for (const k of ["avail", "BD", "PM", "SB", "down"]) fleetT[k] += gt[k]; }
  row(ws, r, ["Fleet total", "", ...fleetT.per.map(v => Math.round(v * 100) / 100), fleetT.avail, fleetT.BD, fleetT.PM, fleetT.down, pct(fleetT.avail, fleetT.down)], { bold: true, fill: "FFD9D9D9" , pct: [nc - 1] }); ws.getCell(r, nc).numFmt = "0%";
  // hour meters: opening and closing hours per machine per shift, and the machine hours they give
  { ws = wb.addWorksheet("Machine hours", { views: [{ state: "frozen", xSplit: 2, ySplit: 7, showGridLines: false }] }); ws.columns = [14, 11, ...days.map(() => 6.4), 13, 13].map(w => ({ width: w }));
    const nm = 2 + days.length + 2, mh = (mc, x) => ["Day", "Night"].reduce((t, sh) => { const v = meterHrs(meterOf(x, mc, sh)); return v == null ? t : (t ?? 0) + v; }, null);
    top(ws, nm, `Machine hours – ${period}`, "TKR OPERATIONS  ·  THARISA MINE", "From the opening and closing hours (hour meter) per shift, day and night together");
    head(ws, 7, ["Group", "Machine", ...days.map(x => days.some(y => y.slice(0, 7) !== m) ? x.slice(8) + "/" + x.slice(5, 7) : +x.slice(8)), "Machine (h:mm)", "Available (h:mm)"]); r = 8;
    const ft = days.map(() => 0); let fT = 0, fA = 0;
    for (const [g, L] of fleet(from)) { const gt = days.map(() => 0); let gT = 0, gA = 0;
      for (const mc of L) { const V = days.map(x => mh(mc, x)), T = V.reduce((t, v) => t + (v || 0), 0), A = days.reduce((t, x) => t + (daySum(mc, x)?.avail || 0), 0);
        V.forEach((v, i) => { gt[i] += v || 0; }); gT += T; gA += A;
        row(ws, r++, [g, mc, ...V.map(v => v == null ? "" : v), T || "", A || ""], { boldCol: [1] }); }
      row(ws, r++, [`${g} total`, "", ...gt.map(v => v || ""), gT || "", gA || ""], { bold: true, fill: "FFFFF2CC" }); gt.forEach((v, i) => ft[i] += v); fT += gT; fA += gA; }
    row(ws, r++, ["Fleet total", "", ...ft.map(v => v || ""), fT || "", fA || ""], { bold: true, fill: "FFD9D9D9" });
    r++; band(ws, r++, nm, "Hour meter readings per shift");
    head(ws, r++, ["Date", "Shift", "Group", "Machine", "Opening hrs", "Closing hrs", "Machine (h:mm)", "Opening diesel", "Closing diesel", "Captured by"]);
    for (const x of days) for (const sh of ["Day", "Night"]) for (const [g, L] of fleet(from)) for (const mc of L) { const M = meterOf(x, mc, sh), em = v => v === undefined || v === ""; if (em(M.open) && em(M.close) && em(M.dopen) && em(M.dclose)) continue;
      row(ws, r++, [fmt(x), sh, g, mc, M.open === "" || M.open === undefined ? "" : +M.open, M.close === "" || M.close === undefined ? "" : +M.close, meterHrs(M) ?? "", em(M.dopen) ? "" : +M.dopen, em(M.dclose) ? "" : +M.dclose, recs.find(q => q.id === `hr_${x}_${mc}` && !q.deleted)?.by || ""], { boldCol: [3], fmt: { 4: "0.0", 5: "0.0" } }); } }
  // 4. delay summary per machine (Control Room), and the drill rigs as in the Metres Delay summary
  { const D = dsData(from, to), B = D.B; ws = wb.addWorksheet("Delay summary", { views: [{ showGridLines: false }] }); const nw = Math.max(9, 2 + B.rigs.length * 2);
    ws.columns = [34, 14, 13, 13, 13, 13, 13, 13, 13, 13, 13].slice(0, Math.max(nw, 9)).map(w => ({ width: w }));
    top(ws, nw, `Delay summary – ${period}`, "TKR OPERATIONS  ·  THARISA MINE", `Dates: ${fmt(D.from)} to ${fmt(D.to)}  ·  times are hours:minutes`); r = 7;
    band(ws, r++, nw, "Availability per machine (New Control)"); head(ws, r++, ["Machine", "Group", "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Availability %", "Times broken down", "Times in maintenance"]);
    for (const x of D.per) { row(ws, r, [x.mc, x.g, x.avail, x.BD, x.PM, x.down, pct(x.avail, x.down), x.nBD, x.nPM], { boldCol: [0], fmt: { 7: "0", 8: "0" } , pct: [7 - 1] }); ws.getCell(r, 7).numFmt = "0.0%"; r++; }
    row(ws, r, ["Total", "", D.T.avail, D.T.BD, D.T.PM, D.T.down, pct(D.T.avail, D.T.down), D.T.nBD, D.T.nPM], { bold: true, fill: "FFFFF2CC", fmt: { 7: "0", 8: "0" } , pct: [7 - 1] }); ws.getCell(r, 7).numFmt = "0.0%"; r += 2;
    band(ws, r++, nw, "Breakdowns and maintenance per cause (New Control)"); head(ws, r++, ["Cause", "Time (h:mm)", "Times recorded", "Machines"]);
    for (const c of D.causes) row(ws, r++, [c.cause, c.h, c.n, [...c.M].sort((x, y) => y[1] - x[1]).map(([k, v]) => `${k} ${hm(v)}`).join(" · ")], { left: [3], fmt: { 2: "0" } });
    if (!D.causes.length) row(ws, r++, ["No breakdowns or maintenance logged", "", "", ""]);
    if (B.all.length) { r++; band(ws, r++, nw, "Drill rigs – metres and delays from the shift reports (Metres section)"); head(ws, r++, ["Machine", "Shifts working", "Shifts not working", "Metres", "Delay time (h:mm)", "Available (h:mm) (New Control)", "Availability %"]);
      for (const x of B.mach) { const av = D.avOf(x.rig); row(ws, r, [x.rig, x.working, x.down, x.metres, x.hours, av ? av.avail : "", av ? pct(av.avail, av.down) : ""], { boldCol: [0], fmt: { 1: "0", 2: "0", 3: "#,##0.0", 4: "0.0" } , pct: [7 - 1] }); ws.getCell(r, 7).numFmt = "0.0%"; r++; }
      r++; head(ws, r++, ["Delay", ...B.rigs.map(x => x + " (h:mm)"), "Total (h:mm)", ...B.rigs.map(x => "Times recorded " + x)]);
      for (const c of B.cats) row(ws, r++, [c.cat, ...c.per, c.total, ...c.times], { fmt: Object.fromEntries(B.rigs.map((_, i) => [B.rigs.length + 2 + i, "0"])) });
      row(ws, r++, ["Total", ...B.rigs.map((_, i) => B.cats.reduce((n, c) => n + c.per[i], 0)), B.total, ...B.rigs.map((_, i) => B.cats.reduce((n, c) => n + c.times[i], 0))], { bold: true, fill: "FFFFF2CC", fmt: Object.fromEntries(B.rigs.map((_, i) => [B.rigs.length + 2 + i, "0"])) });
      r++; band(ws, r++, nw, "Every delay, shift by shift"); head(ws, r++, ["Delay (as written on the shift report)", "Date", "Shift", "Machine", "Category", "Time (h:mm)"]);
      for (const l of B.lines) row(ws, r++, [l.text, fmt(l.date), l.shift, l.rig, l.cat || "", l.hours == null ? "" : l.hours], { left: [4] }); }
    r++; band(ws, r++, nw, "Every breakdown and maintenance (New Control)"); head(ws, r++, ["Reason / comments", "Date", "Machine", "Type", "From", "To", "Time (h:mm)", "Cause"]);
    for (const l of D.lines) row(ws, r++, [l.e.reason || "", fmt(l.e.start.slice(0, 10)), l.e.machine, TYPES[l.e.type], hhmm(l.e.start), l.e.end ? hhmm(l.e.end) : "still going", l.h, l.cause], { left: [7] });
    const G = dsCharts(D); if (G.length) { const gs = wb.addWorksheet("Delay graphs", { views: [{ showGridLines: false }] }); gs.columns = Array(10).fill({ width: 12 });
      top(gs, 10, `Delay graphs – ${period}`, "TKR OPERATIONS  ·  THARISA MINE", "Availability, breakdowns and delays per machine"); let gr = 6;
      for (const c of G) { const w = 860, h = Math.round(w * c.h / c.w); gs.addImage(wb.addImage({ base64: c.png, extension: "png" }), { tl: { col: 0, row: gr }, ext: { width: w, height: h } }); gr += Math.ceil(h / 20) + 2; } } }
  // 5. one sheet per day, like the control room capture sheets
  for (const d of days) {
    ws = wb.addWorksheet(`${d.slice(8)} ${MONTHS[+d.slice(5, 7) - 1].slice(0, 3)}`, { views: [{ showGridLines: false }] });
    ws.columns = [16, 12, 11, 11, 11, 11, 12, ...Array(12).fill(7.5), 12, 12, 30, 9, 9, 9, 9].map(w => ({ width: w }));
    top(ws, 21, `Control Room Capture – ${parse(d).getDate()} ${MONTHS[+d.slice(5, 7) - 1]} ${d.slice(0, 4)}`, "TKR OPERATIONS  ·  THARISA MINE", "Day shift 06:00 to 18:00  ·  Night shift 18:00 to 06:00");
    const day = rec("day_" + d), logs = R("log").filter(l => l.date === d).sort((a, b) => a.at - b.at), last = logs[logs.length - 1];
    row(ws, 7, ["Date", fmt(d), "Day controller", "", "", day.dayCtl || "", "", "", "Night controller", "", "", day.nightCtl || ""], { boldCol: [0, 2, 8] });
    row(ws, 8, ["Last update", last ? new Date(last.at).toTimeString().slice(0, 5) : "", "Next update", "", "", last ? new Date(last.at + 36e5).toTimeString().slice(0, 5) : "", "", "", "Updates", "", "", `${new Set(logs.map(l => new Date(l.at).getHours())).size} of 24 hours`], { boldCol: [0, 2, 8] });
    r = 10; band(ws, r++, 21, "Data and documents"); head(ws, r++, ["Section", "Item", ...COLS, "Time updated", "Updated by", "Comments"]);
    for (const [sec, items] of CHECK) items.forEach((it, i) => { const c = rec(chkKey(d, it)); row(ws, r++, [i ? "" : sec, it, ...COLS.map(k => c[k] || ""), c.editedAt ? new Date(c.editedAt).toTimeString().slice(0, 5) : "", c.by || "", c.comment || ""], { boldCol: [0], left: [7] }); });
    for (const sh of ["Day", "Night"]) {
      r++; band(ws, r++, 26, `Machine availability – ${sh} shift (${sh === "Day" ? "06:00 to 18:00" : "18:00 to 06:00"})   OP = Operating (working, refuelling, standby)  ·  BD = Breakdown  ·  PM = Planned maintenance`);
      head(ws, r++, ["Group", "Machine", "Opening hrs", "Closing hrs", "Opening diesel", "Closing diesel", "Machine hrs (h:mm)", ...HRS(sh).map(hLabel), "Down at", "Back up", "Reason / comments", "Avail (h:mm)", "BD (h:mm)", "PM (h:mm)", "Down (h:mm)"]);
      const [a, b] = shiftWin(d, sh);
      for (const [g, L] of fleet(from)) L.forEach((mc, i) => { const E = downEvs(mc).filter(e => toMs(e.start) < b && evEnd(e) > a).sort((x, y) => toMs(x.start) - toMs(y.start)), s = shiftSum(mc, d, sh), C = cellsOf(d, mc);
        const M3 = meterOf(d, mc, sh);
        row(ws, r++, [i ? "" : g, mc, M3.open === undefined || M3.open === "" ? "" : +M3.open, M3.close === undefined || M3.close === "" ? "" : +M3.close, M3.dopen === undefined || M3.dopen === "" ? "" : +M3.dopen, M3.dclose === undefined || M3.dclose === "" ? "" : +M3.dclose, meterHrs(M3) ?? "", ...HRS(sh).map(h => { const v = cellVal(d, mc, h, C); return v === "SB" ? "RF" : v; }), E.map(e => toMs(e.start) < a ? tOf(a) : hhmm(e.start)).join(", "), E.map(e => e.end && toMs(e.end) <= b ? hhmm(e.end) : "").filter(Boolean).join(", "),
          [...new Set([...E.map(e => e.reason), recs.find(x => x.id === `hr_${d}_${mc}` && !x.deleted)?.notes?.[sh]].filter(Boolean))].join("; "),
          s.filled ? s.avail : "", s.filled || s.BD ? s.BD : "", s.filled || s.PM ? s.PM : "", s.filled || s.down ? s.down : ""], { boldCol: [0, 1], left: [21], fmt: { 2: "0.0", 3: "0.0" } }); });
    }
    r++; band(ws, r++, 21, "Breakdown summary for the day (06:00 to 06:00)"); head(ws, r++, ["Group", "Machine", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Reasons", "", "", "", "", "", "", "Hours to next maintenance"]);
    { const [a0] = shiftWin(d, "Day"), [, b0] = shiftWin(d, "Night"); let tB = 0, tP = 0, tD = 0;
      for (const [g, L] of fleet(from)) L.forEach((mc, i) => { const s = daySum(mc, d) || { BD: 0, PM: 0, down: 0 }, hrR = recs.find(x => x.id === `hr_${d}_${mc}` && !x.deleted);
        const why = [...new Set([...downEvs(mc).filter(e => toMs(e.start) < b0 && evEnd(e) > a0).map(e => (e.reason || "").trim()), (hrR?.notes?.Day || "").trim(), (hrR?.notes?.Night || "").trim()].filter(Boolean))].join("; ");
        tB += s.BD; tP += s.PM; tD += s.down;
        row(ws, r, [i ? "" : g, mc, s.BD || "", s.PM || "", s.down || "", why, "", "", "", "", "", "", pmText(mc, d)], { boldCol: [0, 1], left: [5], wrap: true }); ws.mergeCells(r, 6, r, 12); r++; });
      row(ws, r, ["Total", "", tB || "", tP || "", tD || "", "Machine hours added together", "", "", "", "", "", "", ""], { bold: true, fill: "FFFFF2CC", left: [5] }); ws.mergeCells(r, 6, r, 12); r++; }
    r++; band(ws, r++, 21, "24-hour availability summary per machine"); head(ws, r++, ["Group", "Machine", "Available (h:mm)", "Breakdown (h:mm)", "Planned maint. (h:mm)", "Down (h:mm)", "Total (h:mm)", "Availability %"]);
    for (const [g, L] of fleet(from)) L.forEach((mc, i) => { const s = daySum(mc, d); row(ws, r, [i ? "" : g, mc, ...(s ? [s.avail, s.BD, s.PM, s.down, s.avail + s.down, s.pct ?? ""] : ["", "", "", "", "", ""])], { boldCol: [0, 1] , pct: [8 - 1] }); ws.getCell(r, 8).numFmt = "0%"; r++; });
    r++; band(ws, r++, 21, "Hourly update log"); head(ws, r++, ["Hour", "Updated", "Time done", "Controller", "Notes"]);
    for (let h = 6; h < 30; h++) { const hh = h % 24, st = toMs((h >= 24 ? addDays(d, 1) : d) + `T${pad(hh)}:00`), L = logs.filter(l => l.at >= st && l.at < st + 36e5);
      row(ws, r++, [`${pad(hh)}:00–${pad((hh + 1) % 24)}:00`, L.length ? "✓" : "", L[0] ? new Date(L[0].at).toTimeString().slice(0, 5) : "", [...new Set(L.map(l => l.by))].join(", "), L.map(l => l.what).slice(0, 4).join(" · ")], { left: [4] }); }
  }
  const blob = new Blob([await wb.xlsx.writeBuffer()], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const { deliver } = await import("../lib/deliver.js"); deliver(blob, `TKR_Control_Room_${period === monthName(m) ? monthName(m).replace(" ", "_") : fmt(from).replace(/\//g, "-") + "_to_" + fmt(to).replace(/\//g, "-")}.xlsx`);
}

/* ---------- start ---------- */
/* this PC's clock: if it is wrong, the app uses the real time from the TKR app's server instead and says so */
let clockSkew = 0; const realNow = Date.now.bind(Date);
async function checkClock() { try { const r = await fetch(location.href.split("#")[0] + (location.href.includes("?") ? "&" : "?") + "t=" + realNow(), { method: "HEAD", cache: "no-store" }), h = r.headers.get("date"); if (!h) return;
  const sk = new Date(h).getTime() + 500 - realNow(); if (Math.abs(sk) < 3 * 6e4) { clockSkew = 0; Date.now = realNow; document.getElementById("clockWarn")?.remove(); return; }
  clockSkew = sk; Date.now = () => realNow() + clockSkew;
  if (!document.getElementById("clockWarn")) { const w = document.createElement("div"); w.id = "clockWarn"; w.className = "notice warn"; w.style.cssText = "margin:8px auto;max-width:1100px";
    w.innerHTML = `<b class="t">This PC's clock is wrong by ${hm(Math.abs(sk) / 36e5)} (${sk > 0 ? "behind" : "ahead"})</b>The New Control is using the correct time from the TKR app. Fix the date and time in Windows: Settings → Time & language → Set time automatically.`; app.before(w); } } catch {} }
(async () => {
  await checkClock(); setInterval(checkClock, 10 * 6e4);
  try { recs = await all(); bump(); } catch (e) { lastHtml = ""; app.innerHTML = '<div class="notice warn"><b class="t">This browser can\'t store the control room data</b>Open the app in a normal (not private) window.</div>'; return; }
  sync.last = await metaGet("syncLast") || 0;
  if (!(await metaGet("fix113"))) {               // once: drill rigs are TDR013, TDR014, TDR015 only; Muneer's example controller login removed
    const f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0];
    if (f) { const G = f.groups.map(([g, L]) => [g, g === "Drill rigs" ? L.filter(m => !["TDR016", "TDR017", "TDR018", "TDR019"].includes(m)) : L]); if (JSON.stringify(G) !== JSON.stringify(f.groups)) await put({ ...f, groups: G }); }
    for (const u of R("user").filter(u => /^muneer\b/i.test(u.name))) await put({ ...u, deleted: true });
    await metaSet("fix113", 1); }
  if (!(await metaGet("fix126"))) {               // once: the water bowser (TKR08) joins the control room list
    const f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0];
    if (f && !f.groups.some(([g, L]) => g === "Water bowser" || L.includes("TKR09"))) { const G = f.groups.map(([g, L]) => [g, [...L]]), i = G.findIndex(([g]) => g === "Lowbed"); G.splice(i < 0 ? G.length : i + 1, 0, ["Water bowser", ["TKR09"]]); await put({ ...f, groups: G }); }
    await metaSet("fix126", 1); }
  if (!(await metaGet("fix136"))) {               // once: TKRH012 taken off the control room list (Muneer, 16/11)
    const f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0];
    if (f && f.groups.some(([, L]) => L.includes("TKRH012"))) await put({ ...f, groups: f.groups.map(([g, L]) => [g, L.filter(m => m !== "TKRH012")]) }, "Removed machine TKRH012");
    await metaSet("fix136", 1); }
  if (!(await metaGet("fix130"))) {               // once: the water bowser is TKR09, not TKR08
    const f = R("fleet").sort((a, b) => b.editedAt - a.editedAt)[0];
    if (f && f.groups.some(([, L]) => L.includes("TKR08"))) await put({ ...f, groups: f.groups.map(([g, L]) => [g, L.map(m => m === "TKR08" ? "TKR09" : m)]) });
    await metaSet("fix130", 1); }
  try { await closeCarried(); } catch (e) { console.warn(e); }
  try { undo = (await metaGet("undo")) || []; } catch { undo = []; }
  const s = await metaGet("me");
  if (s && s.until > Date.now()) { const u = s.admin ? (ADMINS.find(a => a.id === s.id) ? { id: s.id, name: ADMINS.find(a => a.id === s.id).name + " (admin)" } : R("admin").find(a => a.id === s.id)) : R("user").find(u => u.id === s.id);
    if (u) { me = { ...u, admin: !!s.admin, sid: s.sid || "s_" + uid(), start: s.start || s.until - 14 * 36e5 }; if (!s.sid) await metaSet("me", { ...s, sid: me.sid, start: me.start });
      const x = dutyLive(); if (x && x.sid !== me.sid && (x.since || 0) >= me.start) dutyCheck(); else await setDuty(true); } }
  try { navigator.storage?.persist?.(); } catch {}
  render(); if (navigator.onLine) fire().catch(() => {});
})();
if ("serviceWorker" in navigator) navigator.serviceWorker.register("../sw.js", { updateViaCache: "none" }).then(r => r.update()).catch(() => {});
/* keep this PC on the newest version: check for an update each time the Control Room opens, and reload once when it arrives */
if ("serviceWorker" in navigator) { if (navigator.serviceWorker.controller) { let r = false; navigator.serviceWorker.addEventListener("controllerchange", () => { if (r) return; r = true; location.reload(); }); }
  navigator.serviceWorker.register("../sw.js", { scope: "../", updateViaCache: "none" }).then(r => r.update()).catch(() => {}); }
setInterval(() => { navigator.serviceWorker?.getRegistration?.("../").then(r => r?.update()).catch(() => {}); }, 5 * 6e4);
