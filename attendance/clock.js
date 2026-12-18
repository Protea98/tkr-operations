/* TKR Attendance – clocking by radius and face scan.
   An employee signs in with the username and password admin gave them, taps Clock in or Clock out, the phone checks
   that they are inside the radius of their office, then a live face scan (blink or head turn) is matched with the face
   HR enrolled. Both pass: accepted. Wrong place (outside the radius), weak GPS or wrong face: not clocked.
   Face matching runs on the phone (face-api, free, no paid cloud service). Only a 128-number face template is kept, never a photo. */
const FACE_LIB = "../lib/face/face-api.js", FACE_MODELS = "../lib/face/models";
const DEF_LOCS = [{ id: "head", name: "Head office", lat: null, lng: null, radius: 150 }, { id: "site", name: "Site office", lat: null, lng: null, radius: 150 }];
const pad = n => String(n).padStart(2, "0");
const isoD = d => d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate());
const tm = ms => { const d = new Date(ms); return pad(d.getHours()) + ":" + pad(d.getMinutes()); };
const hmOf = h => { const t = Math.round(h * 60); return Math.floor(t / 60) + ":" + pad(t % 60); };
const DOW = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const dmy = s => s.slice(8, 10) + "/" + s.slice(5, 7) + "/" + s.slice(0, 4);
function distM(a, b) { const R = 6371000, r = x => x * Math.PI / 180, dLat = r(b.lat - a.lat), dLng = r(b.lng - a.lng);
  const h = Math.sin(dLat / 2) ** 2 + Math.cos(r(a.lat)) * Math.cos(r(b.lat)) * Math.sin(dLng / 2) ** 2; return 2 * R * Math.asin(Math.sqrt(h)); }
const eDist = (a, b) => { let s = 0; for (let i = 0; i < a.length; i++) s += (a[i] - b[i]) ** 2; return Math.sqrt(s); };
const avg = L => L[0].map((_, i) => L.reduce((s, v) => s + v[i], 0) / L.length);
const ear = p => { const d = (a, b) => Math.hypot(a.x - b.x, a.y - b.y); return (d(p[1], p[5]) + d(p[2], p[4])) / (2 * d(p[0], p[3])); };


/* location and camera: ask the phone for permission, and when it was refused, say exactly where to switch it on */
const isIOS = /iPhone|iPad|iPod/i.test(navigator.userAgent), isAndroid = /Android/i.test(navigator.userAgent);
function permHelp(what) { const W = what === "camera" ? "Camera" : "Location";
  if (isIOS) return `${W} is switched off for this app. On the iPhone: open Settings → Safari → ${W} → choose "Allow"${what === "location" ? ' (and Settings → Privacy & Security → Location Services must be on)' : ""}. If you added the app to your home screen, open Settings → Privacy & Security → ${W === "Location" ? "Location Services → Safari Websites" : "Camera"} → Allow. Then come back and tap the button again.`;
  if (isAndroid) return `${W} is blocked for this app. In Chrome tap the ⋮ menu or the icon left of the web address → Permissions (or Site settings) → ${W} → Allow. ${what === "location" ? "Also pull down from the top of the screen and make sure Location is ON. " : ""}Then come back and tap the button again.`;
  return `${W} is blocked for this site. Click the icon left of the web address → Site settings → ${W} → Allow, then reload the page.`; }
async function permState(name) { try { const r = await navigator.permissions.query({ name }); return r.state; } catch (e) { return "prompt"; } }
/* the most accurate position the phone gives within about 20 seconds; falls back to a quicker, rougher fix */
export const userOf = s => String((s && (s.login || s.email)) || "").replace(/(--r\d+)?@mgr\.tkroperations\.app$/, "");
const lsGet = k => { try { return JSON.parse(localStorage.getItem(k) || "null"); } catch (e) { return null; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
const within = (p, ms) => Promise.race([p, new Promise(res => setTimeout(() => res(null), ms))]);
export const cacheMe = (email, d) => lsSet("ckMe:" + email, d), cachedMe = email => lsGet("ckMe:" + email);
function getPos() {
  if (!navigator.geolocation) return Promise.reject({ code: 9 });
  const once = o => new Promise((res, rej) => navigator.geolocation.getCurrentPosition(res, rej, o));
  return once({ enableHighAccuracy: true, timeout: 20000, maximumAge: 0 }).catch(e => { if (e && e.code === 1) throw e; return once({ enableHighAccuracy: false, timeout: 15000, maximumAge: 0 }); }); }
function posError(e) { return e && e.code === 1 ? permHelp("location") : e && e.code === 9 ? "This phone's browser can't give a location. Open the app in Chrome (Android) or Safari (iPhone)." : "Your location could not be found. Make sure Location is ON on the phone, go outside or near a window, and try again."; }

export function makeClock(X) {
  // X: { fs, fb, email(), isAdmin(), canWrite(), canView(), emps(), toast, esc, firebaseConfig }
  const { fs, fb, toast, esc } = X;
  let SET = null, setUnsub = null;
  let aMsg = "";
  const C = { from: null, to: null, list: [], key: "", loading: false, staff: null, staffUnsub: null, flagsUnsub: null, flags: [] };
  function watchSet(cb) { if (setUnsub) return; if (!SET || !Object.keys(SET).length) SET = lsGet("ckSet") || SET; setUnsub = fb.onSnapshot(fb.doc(fs, "config", "attClockSet"), d => { SET = d.exists() ? d.data() : {}; lsSet("ckSet", SET); cb && cb(); }, () => { SET = lsGet("ckSet") || {}; cb && cb(); }); }
  let draft = null;   // clocking places being edited, before Save
  const locs = () => { const L = (SET && SET.locations) || []; return L.length ? L.map(l => ({ radius: 150, ...l })) : DEF_LOCS.map(d => ({ ...d })); };
  /* coordinates typed or pasted: "-25.677571, 27.224534", a Google Maps link (…@-25.67,27.22… or ?q=-25.67,27.22) or degrees minutes seconds */
  function parseCoords(t) { t = String(t || "").trim(); if (!t) return null;
    let m = t.match(/@(-?\d+\.\d+),\s*(-?\d+\.\d+)/) || t.match(/[?&](?:q|query|ll|destination)=(-?\d+\.\d+)(?:,|%2C)\s*(-?\d+\.\d+)/i) || t.match(/!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/) || t.match(/^\s*(-?\d+(?:\.\d+)?)\s*[,; ]\s*(-?\d+(?:\.\d+)?)\s*$/);
    if (m) { const a = +m[1], b = +m[2]; return Math.abs(a) <= 90 && Math.abs(b) <= 180 ? { lat: a, lng: b } : null; }
    const D = [...t.matchAll(/(\d+(?:\.\d+)?)\s*°\s*(?:(\d+(?:\.\d+)?)\s*['′]\s*)?(?:(\d+(?:\.\d+)?)\s*["″]\s*)?([NSEW])/gi)];
    if (D.length === 2) { const v = x => (+x[1] + (+x[2] || 0) / 60 + (+x[3] || 0) / 3600) * (/[SW]/i.test(x[4]) ? -1 : 1); const A = D.find(x => /[NS]/i.test(x[4])), B = D.find(x => /[EW]/i.test(x[4])); if (A && B) return { lat: v(A), lng: v(B) }; }
    return null; }
  const thr = () => (SET && +SET.threshold) || 0.5, maxAcc = () => (SET && +SET.maxAcc) || 50;

  /* ---------- face scanning (shared by enrolment and clocking) ---------- */
  let faceReady = null;
  function loadFace() { if (faceReady) return faceReady;
    faceReady = new Promise((res, rej) => { if (window.faceapi) return res(); const s = document.createElement("script"); s.src = FACE_LIB; s.onload = res; s.onerror = () => rej(new Error("The face scanner could not load. Check your signal.")); document.head.appendChild(s); })
      .then(() => Promise.all([faceapi.nets.tinyFaceDetector.loadFromUri(FACE_MODELS), faceapi.nets.faceLandmark68Net.loadFromUri(FACE_MODELS), faceapi.nets.faceRecognitionNet.loadFromUri(FACE_MODELS)]))
      .catch(e => { faceReady = null; throw e; });
    return faceReady; }
  /* opens the camera in a panel, waits for a live face (a blink or a head turn), then returns the average template of 3 frames */
  function scanFace(title, hint) {
    return new Promise((resolve, reject) => {
      const host = document.getElementById("sheetHost"), wrap = document.createElement("div"); wrap.className = "scrim clk-bg";
      wrap.innerHTML = `<div class="panel clk-panel"><h3 style="margin:0 0 6px">${esc(title)}</h3><p class="note" id="ckHint" style="margin:0 0 10px">${esc(hint || "Loading the face scanner…")}</p>
        <div class="clk-cam"><video id="ckVid" playsinline muted autoplay></video><div class="clk-ring" id="ckRing"></div></div>
        <p class="clk-step" id="ckStep">Starting the camera…</p><button class="btn" id="ckCancel" type="button" style="width:100%;min-height:48px;margin-top:10px">Cancel</button></div>`;
      host.appendChild(wrap);
      let stream = null, stop = false, timer = null;
      const done = (err, val) => { stop = true; clearTimeout(timer); if (stream) stream.getTracks().forEach(t => t.stop()); wrap.remove(); err ? reject(err) : resolve(val); };
      wrap.querySelector("#ckCancel").onclick = () => done(new Error("cancel"));
      const step = t => { const el = wrap.querySelector("#ckStep"); if (el) el.textContent = t; };
      (async () => {
        try { await loadFace(); } catch (e) { return done(e); }
        try { stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "user", width: { ideal: 640 }, height: { ideal: 480 } }, audio: false }); }
        catch (e) { return done(new Error(e && (e.name === "NotAllowedError" || e.name === "SecurityError") ? permHelp("camera") : "The camera could not open. Close other apps using the camera and try again.")); }
        const v = wrap.querySelector("#ckVid"); v.srcObject = stream; await v.play().catch(() => {});
        /* a cap or hard hat shades the forehead and eyes, so the detector accepts a weaker face and looks closer every second frame */
        const optA = new faceapi.TinyFaceDetectorOptions({ inputSize: 416, scoreThreshold: 0.3 }), optB = new faceapi.TinyFaceDetectorOptions({ inputSize: 512, scoreThreshold: 0.25 }); let fr = 0;
        let base = null, closed = false, blink = false, nx0 = null, left = false, right = false, live = false; const t0 = Date.now(), got = [];
        wrap.querySelector("#ckHint").textContent = "Look at the camera with good light. Take off sunglasses. A cap or hard hat can stay on – tilt it up a little if your eyes are in shadow.";
        const loop = async () => { if (stop) return;
          if (Date.now() - t0 > 45000) return done(new Error("timeout"));
          const opt = (fr++ % 2) ? optB : optA; let r = null; try { r = await faceapi.detectSingleFace(v, opt).withFaceLandmarks(); } catch (e) {}
          if (stop) return;
          if (!r) { step("No face found – hold the phone in front of your face."); wrap.querySelector("#ckRing").className = "clk-ring"; timer = setTimeout(loop, 150); return; }
          wrap.querySelector("#ckRing").className = "clk-ring on";
          if (!live) { const P = r.landmarks.positions, e = (ear(P.slice(36, 42)) + ear(P.slice(42, 48))) / 2;
            base = base == null ? e : Math.max(base * 0.98, e);
            if (e < base * 0.72) closed = true; else if (closed && e > base * 0.88) blink = true;
            const eyeMid = (P[39].x + P[42].x) / 2, w = Math.abs(P[45].x - P[36].x) || 1, nx = (P[30].x - eyeMid) / w;
            if (nx0 == null) nx0 = nx; if (nx - nx0 > 0.12) right = true; if (nx0 - nx > 0.12) left = true;
            live = blink || (left && right);
            step(live ? "Live check passed – hold still…" : Date.now() - t0 > 8000 ? "Blink, or turn your head slowly left and right." : "Blink your eyes.");
            timer = setTimeout(loop, 90); return; }
          try { const d = await faceapi.detectSingleFace(v, opt).withFaceLandmarks().withFaceDescriptor(); if (d) got.push(Array.from(d.descriptor)); } catch (e) {}
          if (got.length >= 3) return done(null, { desc: avg(got), live: blink ? "blink" : "head turn" });
          timer = setTimeout(loop, 120); };
        loop();
      })();
    });
  }

  /* ---------- the employee's own page ---------- */
  async function staffView(main, me) {
    watchSet(() => paint());
    let busy = false, last = [], lastMsg = "";
    const loadMine = async () => { try { const s = await within(fb.getDocs(fb.query(fb.collection(fs, "attClock"), fb.where("email", "==", me.email))), 8000); if (s) last = s.docs.map(d => ({ id: d.id, ...d.data(), pending: !!(d.metadata && d.metadata.hasPendingWrites) })).sort((a, b) => b.at - a.at); } catch (e) {} paint(); };
    /* keep this person's face template and clocking places on the phone, so clocking works with no signal */
    const faceKey = "ckFace:" + me.email; within(fb.getDoc(fb.doc(fs, "attFaces", me.email)), 8000).then(F => { if (F && F.exists()) lsSet(faceKey, F.data()); }).catch(() => {});
    window.addEventListener("online", () => { if (!busy) loadMine(); });
    function paint() { if (busy) return;
      const today = isoD(new Date()), T = last.filter(x => x.date === today), lastOk = last.find(x => x.status !== "rejected"), nextDir = lastOk && lastOk.dir === "IN" && lastOk.date >= isoD(new Date(Date.now() - 864e5)) ? "OUT" : "IN";
      const L = locs().filter(l => (me.locations || []).includes(l.id));
      main.innerHTML = `<div class="clk-home"><h2 class="sheet-h" style="margin-top:6px">Hello ${esc(me.name || "")} <small>${esc(me.number || "")}</small></h2>
        <p class="note">${new Date().toLocaleDateString("en-ZA", { weekday: "long", day: "numeric", month: "long" })} · you clock at ${L.map(l => esc(l.name)).join(" or ") || "no office yet – ask admin"}</p>
        <div class="clk-btns"><button class="btn ${nextDir === "IN" ? "gold" : ""} clk-big" data-ck="IN">Clock in</button><button class="btn ${nextDir === "OUT" ? "gold" : ""} clk-big" data-ck="OUT">Clock out</button></div>
        <div id="ckPerm"></div>
        ${navigator.onLine ? "" : '<p class="note" style="color:var(--gold);font-weight:700">No signal – you can still clock. It is saved on this phone and sends by itself when there is signal.</p>'}<p class="clk-msg" id="ckMsg" role="status">${esc(lastMsg)}</p>
        <h2 class="sheet-h">Today</h2>${T.length ? `<div class="tbl-wrap"><table><thead><tr><th style="text-align:left">Time</th><th style="text-align:left">Clocking</th><th style="text-align:left">Result</th></tr></thead><tbody>${T.map(x => `<tr><td>${tm(x.at)}</td><td>${esc(x.locName || "")} ${x.dir}</td><td>${stTag(x)}${x.pending ? ' <small style="color:var(--gold)">· waiting for signal to send</small>' : ""}${x.status === "rejected" && x.why ? `<br><small style="color:var(--bad)">${esc(x.why)}</small>` : ""}</td></tr>`).join("")}</tbody></table></div>` : '<p class="note">No clockings yet today.</p>'}
        ${me.requireFace !== false && !me.enrolled ? '<p class="note" style="color:var(--bad)">Your face is not enrolled yet. Your clockings will go to your manager for approval until HR enrols your face.</p>' : ""}</div>`;
      main.querySelectorAll("[data-ck]").forEach(b => b.onclick = () => clockNow(b.dataset.ck)); paintMsg(); perms(); }
    /* before the first clocking: ask for location and camera with one tap, and show where to switch them on if they were refused */
    async function perms() { const L = await permState("geolocation"), Cm = me.requireFace === false ? "granted" : await permState("camera");
      const el = document.getElementById("ckPerm"); if (!el) return;
      if (L === "granted" && Cm === "granted") { el.innerHTML = ""; return; }
      const row = (n, st) => `<li><b>${n}:</b> ${st === "granted" ? '<span style="color:var(--ok,#4caf50)">allowed</span>' : st === "denied" ? '<span style="color:var(--bad)">blocked</span>' : "not asked yet"}</li>`;
      const blocked = [L === "denied" && "location", Cm === "denied" && "camera"].filter(Boolean);
      el.innerHTML = `<div class="clk-perm"><b>Before you clock, allow location${me.requireFace === false ? "" : " and the camera"}</b><ul>${row("Location", L)}${me.requireFace === false ? "" : row("Camera", Cm)}</ul>
        ${blocked.length ? blocked.map(w => `<p class="note" style="color:var(--fg)">${esc(permHelp(w))}</p>`).join("") : ""}
        <button class="btn gold" id="ckAllow" type="button" style="width:100%;min-height:52px">${blocked.length ? "I switched it on – check again" : "Allow location and camera"}</button></div>`;
      const ab = el.querySelector("#ckAllow"); if (!ab) return;
      ab.onclick = async () => { const b = ab; b.disabled = true; b.textContent = "Asking the phone…";
        try { await getPos(); } catch (e) { if (e && e.code !== 1) msgOut(posError(e)); }
        if (me.requireFace !== false) { try { const st = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "user" }, audio: false }); st.getTracks().forEach(t => t.stop()); } catch (e) {} }
        perms(); }; }
    const msgOut = t => { lastMsg = t; const el = document.getElementById("ckMsg"); if (el) el.textContent = t; };
    const paintMsg = () => { const el = document.getElementById("ckMsg"); if (el) { const bad = /^NOT CLOCKED/.test(lastMsg); el.style.color = bad ? "var(--bad,#e53935)" : ""; el.style.fontWeight = bad ? "800" : ""; } };
    async function clockNow(dir) { if (busy) return; busy = true; const msg = t => { lastMsg = t; const el = document.getElementById("ckMsg"); if (el) el.textContent = t; paintMsg(); };
      main.querySelectorAll("[data-ck]").forEach(b => b.disabled = true); msg("Checking where you are…");
      const L = locs().filter(l => (me.locations || []).includes(l.id) && l.lat != null && l.lng != null);
      const rec = { email: me.email, empId: me.empId || "", name: me.name || "", number: me.number || "", dir, at: Date.now(), date: isoD(new Date()), ua: navigator.userAgent.slice(0, 120), offline: !navigator.onLine };
      /* saved to the phone first (Firestore keeps it and sends it when there is signal); with no signal we don't wait for the server */
      const save = async r => { const ref = fb.doc(fb.collection(fs, "attClock")), p = fb.setDoc(ref, r); p.catch(e => toast("Not saved: " + (e.message || "try again")));
        last = [{ id: ref.id, ...r, pending: true }, ...last.filter(x => x.id !== ref.id)]; await within(p, navigator.onLine ? 6000 : 300).catch(() => {}); };
      const offNote = () => navigator.onLine ? "" : " No signal: saved on this phone, it sends by itself when there is signal.";
      try {
        if (!L.length) { msg("Your office location is not set up yet. Ask admin."); return; }
        let pos; try { pos = await getPos(); } catch (e) { msg(posError(e)); return; }
        const here = { lat: pos.coords.latitude, lng: pos.coords.longitude }, acc = Math.round(pos.coords.accuracy || 0);
        const near = L.map(l => ({ l, d: Math.round(distM(here, l)) })).sort((a, b) => (a.d - a.l.radius) - (b.d - b.l.radius))[0];
        Object.assign(rec, { lat: +here.lat.toFixed(6), lng: +here.lng.toFixed(6), acc, locId: near.l.id, locName: near.l.name, dist: near.d, radius: near.l.radius });
        const far = near.d >= 1000 ? (near.d / 1000).toFixed(1).replace(".0", "") + " km" : near.d + " m";
        if (near.d > near.l.radius) { await save({ ...rec, status: "rejected", why: `Wrong place: ${far} from ${near.l.name} (allowed ${near.l.radius} m)` });
          msg(`NOT CLOCKED – wrong place. You are ${far} from ${near.l.name}. You must be within ${near.l.radius} m.`); toast("Not clocked: wrong place"); return; }
        if (acc > maxAcc()) { await save({ ...rec, status: "rejected", why: `Location not exact (±${acc} m)` });
          msg(`NOT CLOCKED – the phone can't tell exactly where you are (±${acc} m). Switch on high-accuracy location, step outside and try again.`); return; }
        const flags = [];
        if (me.requireFace === false) { rec.face = "not required"; }
        else { const F0 = await within(fb.getDoc(fb.doc(fs, "attFaces", me.email)), navigator.onLine ? 8000 : 1500).catch(() => null), FC = F0 && F0.exists() ? F0.data() : lsGet(faceKey);
          if (FC && F0 && F0.exists()) lsSet(faceKey, FC); const F = FC ? { exists: () => true, data: () => FC } : null;
          if (!F || !F.exists()) { flags.push("Face not enrolled"); rec.face = "not enrolled"; }
          else { const FD = F.data(), T = [FD.desc, ...(FD.more || []).map(m => m.desc)].filter(Boolean); let best = 9, tries = 0, live = "";
            while (tries < 3) { tries++; msg(`Face scan ${tries} of 3…`);
              let s; try { s = await scanFace(`Clock ${dir === "IN" ? "in" : "out"} · face scan`, tries > 1 ? "Try again: face the camera straight, in good light." : ""); }
              catch (e) { if (e.message === "cancel") { msg("Clocking cancelled."); return; } if (e.message !== "timeout") { msg(e.message); return; } continue; }
              live = s.live; best = Math.min(best, ...T.map(t => eDist(s.desc, t))); if (best <= thr()) break; }
            rec.score = +best.toFixed(3); rec.tries = tries; rec.live = live;
            rec.score = best >= 9 ? null : rec.score;
            if (best >= 9) { await save({ ...rec, status: "rejected", face: "no scan", why: "No live face scan" }); msg("NOT CLOCKED – no live face scan. Face the camera in good light and blink."); return; }
            if (best > thr()) { await save({ ...rec, status: "rejected", face: "wrong face", why: `Wrong face – not ${me.name || "this employee"}` });
              msg(`NOT CLOCKED – WRONG FACE. This face is not ${me.name || "the face enrolled for this login"}.`); toast("Wrong face – not clocked"); return; }
            rec.face = "matched"; } }
        if (flags.length) { const why = prompt(`Your clocking needs your manager's approval (${flags.join(", ")}). Give a reason, e.g. dust, PPE, poor light:`) || "";
          await save({ ...rec, status: "flagged", why: flags.join(", "), reason: why.slice(0, 200) }); msg(`Saved for approval: ${flags.join(", ")}. Your manager will approve or reject it.` + offNote()); }
        else { await save({ ...rec, status: "accepted", why: "" }); msg(`Clocked ${dir === "IN" ? "in" : "out"} at ${tm(rec.at)} · ${rec.locName}, ${rec.dist} m away.` + offNote()); toast(`Clocked ${dir === "IN" ? "in" : "out"} ${tm(rec.at)}`); }
      } finally { busy = false; paint(); loadMine(); } }
    paint(); loadMine();
  }
  const stTag = x => (x.offline ? '<small style="color:var(--gold)">Clocked offline · </small>' : "") + stTag0(x);
  const stTag0 = x => x.status === "accepted" ? '<b style="color:var(--ok,#4caf50)">Accepted</b>' : x.status === "flagged" ? '<b style="color:var(--gold)">Waiting for approval</b>' : x.status === "approved" ? '<b style="color:var(--ok,#4caf50)">Approved</b>' : `<b style="color:var(--bad)">${x.status === "declined" ? "Declined" : "Rejected"}</b>`;

  /* ---------- the managers' page: approvals, the clocking record, and (admin) offices and employee access ---------- */
  function view(main, rerender) {
    watchSet(() => rerender());
    const today = isoD(new Date()); if (!C.from) { C.from = isoD(new Date(Date.now() - 6 * 864e5)); C.to = today; }
    if (!C.flagsUnsub) C.flagsUnsub = fb.onSnapshot(fb.query(fb.collection(fs, "attClock"), fb.where("status", "==", "flagged")), s => { C.flags = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => a.at - b.at); rerender(); }, () => {});
    if (X.isAdmin() && !C.staffUnsub) C.staffUnsub = fb.onSnapshot(fb.collection(fs, "attStaff"), s => { C.staff = s.docs.map(d => ({ id: d.id, ...d.data() })).sort((a, b) => (a.name || "").localeCompare(b.name || "")); rerender(); }, () => { C.staff = []; });
    const key = C.from + "|" + C.to; if (C.key !== key) { C.key = key; C.loading = true;
      fb.getDocs(fb.query(fb.collection(fs, "attClock"), fb.where("date", ">=", C.from), fb.where("date", "<=", C.to))).then(s => { C.list = s.docs.map(d => ({ id: d.id, ...d.data() })); C.loading = false; rerender(); }, e => { C.loading = false; C.list = []; toast("Could not load the clockings: " + (e.message || e)); }); }
    const fl = C.flags;
    let h = `<h2 class="sheet-h" style="margin-top:6px">Waiting for approval <small>${fl.length}</small></h2>`
      + (fl.length ? `<div class="tbl-wrap"><table><thead><tr><th style="text-align:left">Employee</th><th style="text-align:left">Clocking</th><th style="text-align:left">Why</th><th></th></tr></thead><tbody>${fl.map(x => `<tr><td><b>${esc(x.name)}</b><br><small class="note">${esc(x.number || "")}</small></td><td>${dmy(x.date)} ${tm(x.at)}<br><small class="note">${esc(x.locName || "")} ${x.dir} · ${x.dist ?? "-"} m${x.acc ? " · ±" + x.acc + " m" : ""}${x.score != null ? " · face " + x.score : ""}</small></td><td>${esc(x.why)}${x.reason ? `<br><small class="note">"${esc(x.reason)}"</small>` : ""}</td><td style="white-space:nowrap">${X.canWrite() ? `<button class="btn sm gold" data-ok="${x.id}">Approve</button> <button class="btn sm" data-no="${x.id}">Decline</button>` : ""}</td></tr>`).join("")}</tbody></table></div>` : '<p class="note">Nothing waiting.</p>');
    // clocking record, one row per day per employee, like the slide
    const ok = C.list.filter(x => x.status === "accepted" || x.status === "approved").sort((a, b) => a.at - b.at), by = {};
    ok.forEach(x => (by[x.email] = by[x.email] || { name: x.name, number: x.number, L: [] }).L.push(x));
    const rows = E => { const out = []; let open = null; for (const x of E.L) { if (x.dir === "IN") { if (open) out.push([open, null]); open = x; } else { out.push([open, x]); open = null; } } if (open) out.push([open, null]); return out; };
    h += `<h2 class="sheet-h">Clocking record <small>${dmy(C.from)} – ${dmy(C.to)}</small></h2>
      <div class="bar"><label class="note">From <input type="date" id="ckFrom" value="${C.from}"></label><label class="note">To <input type="date" id="ckTo" value="${C.to}" max="${today}"></label><button class="btn" id="ckXl">Download Excel</button></div>`
      + (C.loading ? '<p class="note">Loading…</p>' : !Object.keys(by).length ? '<p class="note">No clockings in these dates.</p>' : Object.values(by).sort((a, b) => (a.name || "").localeCompare(b.name || "")).map(E => { let tot = 0;
        const R = rows(E).map(([i, o]) => { const hrs = i && o ? (o.at - i.at) / 36e5 : null; if (hrs) tot += hrs; const d = (i || o).date; return `<tr><td>${dmy(d)}</td><td>${DOW[new Date(d + "T12:00").getDay()]}</td><td>${i ? tm(i.at) : "-"}</td><td>${i ? esc((i.locName || "").toUpperCase()) + " IN" : "-"}</td><td>${o ? esc((o.locName || "").toUpperCase()) + " OUT" : "-"}</td><td>${o ? tm(o.at) : "-"}</td><td>${hrs != null ? hmOf(hrs) : "-"}</td></tr>`; }).join("");
        return `<div class="tbl-wrap" style="margin-bottom:12px"><table><caption style="text-align:left;padding:8px 10px"><b>${esc(E.name)}</b> <span class="note">${esc(E.number || "")} · ${hmOf(tot)} h</span></caption><thead><tr><th>Date</th><th>Day</th><th>Time in</th><th>In terminal</th><th>Out terminal</th><th>Time out</th><th>Hours</th></tr></thead><tbody>${R}</tbody></table></div>`; }).join(""));
    const rej = C.list.filter(x => x.status === "rejected" || x.status === "declined").sort((a, b) => b.at - a.at);
    if (rej.length) h += `<h2 class="sheet-h">Rejected and declined <small>${rej.length}</small></h2><div class="tbl-wrap"><table><tbody>${rej.map(x => `<tr><td>${dmy(x.date)} ${tm(x.at)}</td><td>${esc(x.name)}</td><td>${x.dir}</td><td>${esc(x.why || "")}${x.note ? " – " + esc(x.note) : ""}${x.doneBy ? ` <small class="note">(${esc(x.doneBy)})</small>` : ""}</td></tr>`).join("")}</tbody></table></div>`;
    if (X.isAdmin()) h += adminHtml();
    main.innerHTML = h;
    const go = () => { C.from = document.getElementById("ckFrom").value || C.from; C.to = document.getElementById("ckTo").value || C.to; if (C.to < C.from) C.to = C.from; rerender(); };
    document.getElementById("ckFrom").onchange = go; document.getElementById("ckTo").onchange = go;
    document.getElementById("ckXl").onclick = () => xl(by, rows);
    main.querySelectorAll("[data-ok],[data-no]").forEach(b => b.onclick = async () => { const id = b.dataset.ok || b.dataset.no, yes = !!b.dataset.ok;
      const note = prompt(yes ? "Reason for approving (required):" : "Reason for declining (required):"); if (!note || !note.trim()) { toast("A reason is needed."); return; }
      try { await fb.updateDoc(fb.doc(fs, "attClock", id), { status: yes ? "approved" : "declined", note: note.trim().slice(0, 200), doneBy: X.email(), doneAt: Date.now() }); toast(yes ? "Approved" : "Declined"); C.key = ""; rerender(); } catch (e) { toast("Not saved: " + (e.message || "try again")); } });
    if (X.isAdmin()) wireAdmin(main, rerender);
  }
  function xl(by, rows) { if (!window.XLSX) { toast("Excel is still loading, try again."); return; }
    const A = [["Surname and name", "Company number", "Date", "Day", "Time in", "In terminal", "Out terminal", "Time out", "Hours"]];
    Object.values(by).forEach(E => rows(E).forEach(([i, o]) => { const d = (i || o).date; A.push([E.name, E.number || "", dmy(d), DOW[new Date(d + "T12:00").getDay()], i ? tm(i.at) : "", i ? (i.locName || "").toUpperCase() + " IN" : "", o ? (o.locName || "").toUpperCase() + " OUT" : "", o ? tm(o.at) : "", i && o ? hmOf((o.at - i.at) / 36e5) : ""]); }));
    const wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet(A); ws["!cols"] = [{ wch: 34 }, { wch: 14 }, { wch: 11 }, { wch: 6 }, { wch: 8 }, { wch: 18 }, { wch: 18 }, { wch: 8 }, { wch: 7 }];
    XLSX.utils.book_append_sheet(wb, ws, "Clockings"); XLSX.writeFile(wb, `TKR Clocking record ${C.from} to ${C.to}.xlsx`); }

  function adminHtml() { const L = locs(), S = C.staff || [], E = (X.emps() || []).filter(e => e.active !== false).sort((a, b) => a.name.localeCompare(b.name));
    const D = draft || L, same = D.filter(l => l.lat != null).some((a, i, A) => A.some((b, j) => j > i && distM(a, b) < 20));
    return `<h2 class="sheet-h">Clocking places <small>admin</small></h2><p class="note">Add as many places as you need. Type or paste the coordinates (e.g. <b>-25.677571, 27.224534</b>, or a Google Maps link), or stand at the place and tap "Use where I am". The radius is how far from that point people may clock, in metres (500 m at most). Anyone further away, or whose face does not match, is not clocked.</p>
      <div class="tbl-wrap"><table><thead><tr><th style="text-align:left">Place</th><th style="text-align:left">Coordinates</th><th>Radius (m)</th><th></th></tr></thead><tbody>${D.map(l => `<tr><td><input data-ln="${l.id}" value="${esc(l.name)}" style="width:150px" placeholder="e.g. Rompad"></td><td><input data-ll="${l.id}" value="${l.lat != null ? l.lat + ", " + l.lng : ""}" placeholder="latitude, longitude or Maps link" style="width:250px">${l.lat != null ? ` <a class="note" target="_blank" rel="noopener" href="https://www.google.com/maps?q=${l.lat},${l.lng}">check on map</a>` : ""}</td><td><input data-lr="${l.id}" inputmode="numeric" value="${l.radius}" style="width:70px"></td><td style="white-space:nowrap"><button class="btn sm" data-here="${l.id}">Use where I am</button> <button class="btn sm" data-rmloc="${l.id}">Remove</button></td></tr>`).join("")}</tbody></table></div>
      ${same ? '<p class="note" style="color:var(--bad)">Two places have the same coordinates. Set each place to its own location (stand at that place, or paste its coordinates).</p>' : ""}
      <div class="bar" style="margin-top:8px"><button class="btn" id="ckAddLoc">+ Add a clocking place</button><label class="note">Weak GPS above <input id="ckAcc" inputmode="numeric" value="${maxAcc()}" style="width:60px"> m</label><label class="note">Face match strictness <select id="ckThr">${[["0.45", "Strict"], ["0.5", "Normal"], ["0.55", "Easier (dust, PPE)"]].map(([v, t]) => `<option value="${v}" ${String(thr()) === v ? "selected" : ""}>${t}</option>`).join("")}</select></label><button class="btn gold" id="ckSaveLoc">Save clocking places</button></div>
      <h2 class="sheet-h">Employee access <small>${S.length} can clock</small></h2>
      <form class="form" id="ckAdd"><label>Employee<select id="ckEmp" required><option value="">Choose…</option>${E.map(e => `<option value="${esc(e.id)}">${esc(e.name)}${e.number ? " · " + esc(e.number) : ""}</option>`).join("")}</select></label>
        <label>Username<input id="ckUser" autocapitalize="none" placeholder="their company number" required></label><label>Password<input id="ckPw" type="text" placeholder="6+ characters, or empty if they already have one"></label>
        <fieldset style="border:0;padding:0;margin:0"><legend class="note">May clock at</legend>${L.map(l => `<label class="note" style="display:inline-flex;gap:6px;margin-right:12px"><input type="checkbox" data-al="${l.id}" checked> ${esc(l.name)}</label>`).join("")}</fieldset>
        <label class="note" style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="ckConsent"> Signed POPIA consent for the face scan is on file</label>
        <div style="display:flex;align-items:end"><button class="btn gold" type="submit">Give access</button></div></form><p class="note" id="ckAMsg" role="status">${esc(aMsg)}</p>
      ${S.length ? `<div class="tbl-wrap"><table><thead><tr><th style="text-align:left">Employee</th><th style="text-align:left">Username</th><th style="text-align:left">Offices</th><th style="text-align:left">Face</th><th></th></tr></thead><tbody>${S.map(s => `<tr><td><b>${esc(s.name)}</b><br><small class="note">${esc(s.number || "")}</small></td><td>${esc(userOf(s))}</td><td>${(s.locations || []).map(id => esc((L.find(l => l.id === id) || {}).name || id)).join(", ")}</td><td>${s.enrolled ? `Enrolled ${dmy(isoD(new Date(s.enrolled)))}` : s.consentAt ? '<span style="color:var(--gold)">Not enrolled</span>' : '<span style="color:var(--bad)">No consent</span>'}</td><td style="white-space:nowrap"><button class="btn sm ${s.enrolled ? "" : "gold"}" data-enrol="${esc(s.id)}">${s.enrolled ? "Enrol again" : "Enrol face"}</button>${s.enrolled ? ` <button class="btn sm" data-enrolcap="${esc(s.id)}" title="Scan them again wearing a cap, hard hat or PPE so they are recognised in it">+ Cap / PPE scan${s.extraScans ? " (" + s.extraScans + ")" : ""}</button>` : ""} <button class="btn sm" data-pw="${esc(s.id)}">Set password</button> <button class="btn sm" data-rmst="${esc(s.id)}">Remove</button></td></tr>`).join("")}</tbody></table></div>` : '<p class="note">No employees can clock yet.</p>'}
      <p class="note">Face matching runs on the phone with an open-source scanner, so there is no cost. Only a face template (128 numbers) is kept, never a photo. A phone cannot tell a fake-GPS app apart for certain; weak GPS is flagged and every approval is logged with who approved it and why.</p>`; }
  function wireAdmin(main, rerender) {
    const readDraft = () => (draft || locs()).map(l => { const ll = parseCoords(main.querySelector(`[data-ll="${l.id}"]`)?.value), r = parseInt(main.querySelector(`[data-lr="${l.id}"]`)?.value, 10);
      return { id: l.id, name: (main.querySelector(`[data-ln="${l.id}"]`)?.value || "").trim() || l.name, lat: ll ? +ll.lat.toFixed(6) : null, lng: ll ? +ll.lng.toFixed(6) : null, radius: r > 0 ? Math.min(r, 500) : 150, bad: !ll && !!(main.querySelector(`[data-ll="${l.id}"]`)?.value || "").trim() }; });
    main.querySelectorAll("[data-here]").forEach(b => b.onclick = () => { b.textContent = "Finding…"; getPos().then(p => { const id = b.dataset.here; main.querySelector(`[data-ll="${id}"]`).value = p.coords.latitude.toFixed(6) + ", " + p.coords.longitude.toFixed(6); b.textContent = `Got it (±${Math.round(p.coords.accuracy)} m)`; }, e => { b.textContent = "Use where I am"; alert(posError(e)); }); });
    document.getElementById("ckAddLoc").onclick = () => { draft = readDraft(); draft.push({ id: "p" + Date.now().toString(36), name: "", lat: null, lng: null, radius: 150 }); rerender(); setTimeout(() => { const L = main.querySelectorAll("[data-ln]"); L[L.length - 1]?.focus(); }, 50); };
    main.querySelectorAll("[data-rmloc]").forEach(b => b.onclick = () => { const used = (C.staff || []).filter(s => (s.locations || []).includes(b.dataset.rmloc)).length;
      if (used && !confirm(`${used} employee(s) may clock at this place. Remove it anyway?`)) return; draft = readDraft().filter(l => l.id !== b.dataset.rmloc); rerender(); });
    document.getElementById("ckSaveLoc").onclick = async () => { const L = readDraft(), bad = L.filter(l => l.bad), unnamed = L.filter(l => !l.name);
      if (bad.length) { toast(`Can't read the coordinates for ${bad.map(l => l.name || "a place").join(", ")}. Type them like -25.677571, 27.224534.`); return; }
      if (unnamed.length) { toast("Give every place a name."); return; }
      try { await fb.setDoc(fb.doc(fs, "config", "attClockSet"), { locations: L.map(({ bad, ...l }) => l), maxAcc: parseInt(document.getElementById("ckAcc").value, 10) || 50, threshold: parseFloat(document.getElementById("ckThr").value) || 0.5, by: X.email(), at: Date.now() }, { merge: true }); draft = null; toast("Clocking places saved"); rerender(); } catch (e) { toast("Not saved: " + (e.message || "try again")); } };
    const emp = document.getElementById("ckEmp"); emp.onchange = () => { const e = (X.emps() || []).find(x => x.id === emp.value); if (e && e.number) document.getElementById("ckUser").value = String(e.number).toLowerCase().replace(/[^a-z0-9]/g, ""); };
    document.getElementById("ckAdd").onsubmit = async ev => { ev.preventDefault(); const msgEl = document.getElementById("ckAMsg"), msg = { set textContent(t) { aMsg = t; const el = document.getElementById("ckAMsg"); if (el) el.textContent = t; } }, e = (X.emps() || []).find(x => x.id === emp.value);
      const user = document.getElementById("ckUser").value.trim(), pw = document.getElementById("ckPw").value, al = [...main.querySelectorAll("[data-al]")].filter(c => c.checked).map(c => c.dataset.al);
      if (!e) { msg.textContent = "Choose the employee."; return; } if (pw && pw.length < 6) { msg.textContent = "The password must be at least 6 characters (or leave it empty if they already have a sign-in)."; return; } if (!al.length) { msg.textContent = "Tick at least one office."; return; }
      const base = user.includes("@") ? user.toLowerCase() : user.toLowerCase().replace(/[^a-z0-9]/g, "") + "@mgr.tkroperations.app", had = (C.staff || []).find(x => userOf(x) === userOf({ email: base }) && x.email !== base), em = had ? had.email : base; msg.textContent = "Giving access…"; let note = "";
      /* make the sign-in (tries twice when the signal drops); the access is saved even when the sign-in can't be made right now */
      let signFail = "";
      if (pw && had) note = "To change their password use Set password.";
      else if (pw) { for (let t = 0; t < 2 && !note; t++) { const tmp = fb.initializeApp(X.firebaseConfig, "staff-" + Date.now() + t);
          try { await fb.createUserWithEmailAndPassword(fb.getAuth(tmp), em, pw); note = "Their sign-in is made."; signFail = ""; }
          catch (err) { const c = (err && err.code) || ""; if (c === "auth/email-already-in-use") note = "That username already had a sign-in, so its old password stays.";
            else signFail = c.includes("network") ? "The sign-in couldn't be made: no connection to Firebase (check the signal or Wi-Fi, then tap Give access again)." : "The sign-in couldn't be made: " + (err.message || "try again"); }
          fb.deleteApp(tmp).catch(() => {}); if (signFail && !String(signFail).includes("no connection")) break; if (signFail) await new Promise(r => setTimeout(r, 1500)); } }
      else note = "No password given, so their existing sign-in is used.";
      const consent = document.getElementById("ckConsent").checked;
      try { await fb.setDoc(fb.doc(fs, "attStaff", em), { email: em, empId: e.id, name: e.name, number: e.number || "", sheet: e.sheet || "", locations: al, requireFace: true, active: true, by: X.email(), at: Date.now(), ...(consent ? { consentAt: Date.now(), consentBy: X.email() } : {}) }, { merge: true });
        msg.textContent = signFail ? `${e.name}'s access is saved, but ${signFail.charAt(0).toLowerCase() + signFail.slice(1)}` : `${e.name} can now sign in with username "${userOf({ email: em })}". ${note}${pw ? " Give them the password yourself." : ""}`; if (!signFail) document.getElementById("ckPw").value = ""; }
      catch (err) { msg.textContent = String(err && (err.code || err.message)).includes("permission") ? `Not saved: the Firestore rules for clocking are not published yet. Publish firestore-rules.txt in Firebase, then tap Give access again for ${e.name} (the same username keeps its password).` : "Not saved: " + (err.message || "try again"); } };
    /* Set password: Firebase on the free plan can't change someone else's password from the app, so a fresh sign-in is made for the same username with
       the new password and their access and face move to it. The old sign-in keeps no access. Their username stays the same. */
    main.querySelectorAll("[data-pw]").forEach(b => b.onclick = async () => { const s = (C.staff || []).find(x => x.id === b.dataset.pw); if (!s) return; const user = userOf(s);
      const pw = prompt(`New password for ${s.name} (username ${user}). At least 6 characters:`); if (pw == null) return;
      if (pw.length < 6) { toast("The password must be at least 6 characters."); return; }
      b.disabled = true; b.textContent = "Setting…"; let em = "", fail = "";
      for (let n = 2; n < 40 && !em && !fail; n++) { const cand = `${user}--r${n}@mgr.tkroperations.app`, tmp = fb.initializeApp(X.firebaseConfig, "pw-" + Date.now() + n);
        try { await fb.createUserWithEmailAndPassword(fb.getAuth(tmp), cand, pw); em = cand; }
        catch (err) { const c = (err && err.code) || ""; if (c !== "auth/email-already-in-use") fail = c.includes("network") ? "no connection to Firebase. Check the signal and try again." : (err.message || "try again"); }
        fb.deleteApp(tmp).catch(() => {}); }
      if (!em) { toast("Password not changed: " + fail); b.disabled = false; b.textContent = "Set password"; return; }
      try { const { id, ...data } = s; await fb.setDoc(fb.doc(fs, "attStaff", em), { ...data, email: em, login: user, prevEmails: [...(s.prevEmails || []), s.email || id], pwBy: X.email(), pwAt: Date.now() });
        const F = await fb.getDoc(fb.doc(fs, "attFaces", id)).catch(() => null); if (F && F.exists()) await fb.setDoc(fb.doc(fs, "attFaces", em), F.data());
        await fb.deleteDoc(fb.doc(fs, "attStaff", id)); if (F && F.exists()) await fb.deleteDoc(fb.doc(fs, "attFaces", id)).catch(() => {});
        toast(`${s.name}'s password is changed. Username stays ${user}. Give them the new password yourself.`); }
      catch (err) { toast("Not saved: " + (err.message || "try again")); b.disabled = false; b.textContent = "Set password"; } });
    main.querySelectorAll("[data-rmst]").forEach(b => b.onclick = async () => { if (!b.dataset.armed) { b.dataset.armed = 1; b.textContent = "Tap again to remove"; b.classList.add("gold"); return; }
      try { await fb.deleteDoc(fb.doc(fs, "attStaff", b.dataset.rmst)); await fb.deleteDoc(fb.doc(fs, "attFaces", b.dataset.rmst)).catch(() => {}); toast("Access and face template removed"); } catch (e) { toast("Not saved: " + (e.message || "try again")); } });
    /* extra face templates (with a cap, hard hat, glasses): clocking matches against the closest one */
    main.querySelectorAll("[data-enrolcap]").forEach(b => b.onclick = async () => { const s = (C.staff || []).find(x => x.id === b.dataset.enrolcap); if (!s) return;
      try { const F = await fb.getDoc(fb.doc(fs, "attFaces", s.id)); if (!F.exists()) { toast("Enrol the face first."); return; } const FD = F.data(), more = FD.more || [];
        const L = []; for (let i = 0; i < 2; i++) { const r = await scanFace(`${s.name} with cap / PPE (${i + 1} of 2)`, `${s.name} wears the cap or hard hat they work in. They blink or turn their head.`); L.push(r.desc); }
        if (eDist(L[0], L[1]) > 0.55) { toast("The two scans don't look like the same face. Try again in better light."); return; }
        const d = avg(L), near = Math.min(...[FD.desc, ...more.map(m => m.desc)].map(t => eDist(d, t)));
        if (near > 0.68) { toast(`This doesn't look like ${s.name}'s enrolled face. Not saved.`); return; }
        const next = [...more, { desc: d.map(v => +v.toFixed(5)), at: Date.now(), by: X.email() }].slice(-4);
        await fb.setDoc(fb.doc(fs, "attFaces", s.id), { more: next }, { merge: true }); await fb.setDoc(fb.doc(fs, "attStaff", s.id), { extraScans: next.length }, { merge: true });
        toast(`Saved: ${s.name} will now be recognised in the cap / PPE.`); }
      catch (e) { if (e.message !== "cancel") toast(e.message === "timeout" ? "No live face found. Try again in better light." : e.message); } });
    main.querySelectorAll("[data-enrol]").forEach(b => b.onclick = async () => { const s = (C.staff || []).find(x => x.id === b.dataset.enrol); if (!s) return;
      if (!s.consentAt) { if (!confirm(`Is ${s.name}'s signed POPIA consent for the face scan on file?`)) return; await fb.setDoc(fb.doc(fs, "attStaff", s.id), { consentAt: Date.now(), consentBy: X.email() }, { merge: true }); }
      try { const L = []; for (let i = 0; i < 2; i++) { const r = await scanFace(`Enrol ${s.name} (${i + 1} of 2)`, `Point the camera at ${s.name}'s face. They blink or turn their head.`); L.push(r.desc); }
        if (eDist(L[0], L[1]) > 0.5) { toast("The two scans don't look like the same face. Try again in better light."); return; }
        await fb.setDoc(fb.doc(fs, "attFaces", s.id), { desc: avg(L).map(v => +v.toFixed(5)), more: [], at: Date.now(), by: X.email() }); await fb.setDoc(fb.doc(fs, "attStaff", s.id), { extraScans: 0 }, { merge: true });
        await fb.setDoc(fb.doc(fs, "attStaff", s.id), { enrolled: Date.now(), enrolledBy: X.email() }, { merge: true }); toast(`${s.name}'s face is enrolled`); }
      catch (e) { if (e.message !== "cancel") toast(e.message === "timeout" ? "No live face found. Try again in better light." : e.message); } });
  }
  return { view, staffView, watchSet };
}
