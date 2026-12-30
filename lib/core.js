/* =====================================================================
   McEnergy PCC — API on Microsoft 365 (SharePoint + Graph), runs on Vercel
   Same requests and answers as the old Apps Script (Code.gs), so the web app works unchanged.
   Storage, in the SharePoint site's Documents library, folder "PCC":
     db/index.json            {keys:{key:{v: version, u: updated ms, b: by}}}
     db/r/<key>.json          {key, ver, obj}  — one file per record
     db/s/*.json              private: passwords (pw), GM email memory (gmsent), project folders (folders)
     log/<yyyy-mm>/*.json     who changed what
     files/<project name>/…   attached files
   ===================================================================== */
"use strict";
const crypto = require("crypto");
const G = require("./graph");
const { CFG } = G;

const SESSION_DAYS = 30;
/* always allowed in, with every right — add the Developer's Microsoft 365 email here */
const DEV_EMAILS = (process.env.DEV_EMAILS || "faiso.mce@gmail.com").split(",").map(s => s.trim().toLowerCase()).filter(Boolean);
const BACKUP_LOGINS = { "admin": "Faiso Teh" };
const APP_URL = process.env.APP_URL || "https://mcenergy-pccio.vercel.app";

const ROLES_ALL = ["Admin", "Procurement", "Engineer", "PM", "GM", "CEO"];
const FIN_FIELDS = ["value", "approved", "spent", "ld"];
const WRITE = {
  "P": ["Admin", "PM", "GM"], "DOCS": ["Admin", "Engineer", "PM", "GM"], "BUCKETS": ["Procurement", "PM", "GM"], "WBS": ["PM", "GM"],
  "DAILYS": ["Engineer", "PM", "GM"], "SCHED": ["Admin", "Engineer", "PM", "GM"], "BOQS": ["Engineer", "Procurement", "PM", "GM", "CEO"],
  "KSTATE": ["PM", "GM"], "ATT": ROLES_ALL, "G:OWNERS": ["Admin", "PM", "GM"], "G:MYTASKS": ROLES_ALL, "G:EXC": ROLES_ALL,
  "G:SPANS": ["Admin", "PM", "GM"], "G:SNAP": ROLES_ALL, "G:SET": ["Admin", "GM"]
};
const UPLOAD = ROLES_ALL;
const MAX_FILE = 3 * 1024 * 1024;        // one-request upload (Vercel takes about 4.5 MB per request, base64 adds a third)
const MAX_TOTAL = 200 * 1024 * 1024;
const RANGE = 3 * 1024 * 1024;           // download piece
const FIN_LEVELS = ["Admin", "CEO", "GM", "PM"];
const GM_LEVELS = ["GM"];
const LV_TH = { Developer: "Developer", Admin: "Admin", CEO: "CEO", GM: "GM", PM: "PM", Engineer: "วิศวกร", Procurement: "จัดซื้อ", Viewer: "Viewer" };

const P_IDX = "PCC/db/index.json", P_REC = "PCC/db/r/", P_SEC = "PCC/db/s/";
/* attached files: Documents › Project › <project name> (earlier: PCC/files) */
const P_FILES = process.env.FILES_ROOT || "Project", P_FILES_OLD = "PCC/files";
const recPath = key => P_REC + Buffer.from(key, "utf8").toString("base64url") + ".json";
const kindOf = key => key.indexOf("G:") === 0 ? key : key.slice(0, key.indexOf(":"));
const pidOf = key => key.indexOf("G:") === 0 ? "" : key.slice(key.indexOf(":") + 1);

/* ---------- records, with a cache kept while this server instance is warm ---------- */
const CACHE = {};                                   // key -> {v, obj}
async function readIndex() { const r = await G.readJson(P_IDX); return { eTag: r.eTag, keys: (r.obj && r.obj.keys) || {} }; }
async function recGet(key, v) {
  const c = CACHE[key]; if (c && c.v === v) return { ok: true, obj: c.obj };
  const r = await G.readJson(recPath(key)); if (!r.obj) return { ok: false };
  if (r.obj.ver === v) CACHE[key] = { v, obj: r.obj.obj };
  return { ok: r.obj.ver === v, obj: r.obj.obj, ver: r.obj.ver };
}
async function recPut(key, ver, obj) { await G.writeJson(recPath(key), { key, ver, obj }); CACHE[key] = { v: ver, obj }; }
async function recDel(key) { await G.delPath(recPath(key)); delete CACHE[key]; }
async function pool(items, n, fn) { const out = new Array(items.length); let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, items.length) }, async () => { while (i < items.length) { const k = i++; out[k] = await fn(items[k], k); } })); return out; }
async function secret(name) { return (await G.readJson(P_SEC + name + ".json")).obj || {}; }
async function secretPut(name, obj) { await G.writeJson(P_SEC + name + ".json", obj); }
async function logRows(rows) {
  if (!rows.length) return; const d = new Date(), m = d.toISOString().slice(0, 7);
  try { await G.writeJson("PCC/log/" + m + "/" + d.toISOString().replace(/[:.]/g, "-") + "-" + crypto.randomBytes(3).toString("hex") + ".json", rows); } catch (x) { console.warn("log", x.message); }
}

/* ---------- users: the list in Settings › Access rights + DEV_EMAILS + backup user names ---------- */
async function setObj(idx) { const e = idx.keys["G:SET"]; if (!e) return {}; const r = await recGet("G:SET", e.v); return r.obj || {}; }
function usersFrom(set) {
  const o = {};
  (set.users || []).forEach(u => { const email = String(u.email || "").trim().toLowerCase(); if (!email) return;
    o[email] = { email, name: String(u.name || "").trim() || email.split("@")[0], role: "GM", level: u.level || "", ov: u.ov || {}, denied: !!u.denied }; });
  DEV_EMAILS.forEach(email => { o[email] = Object.assign({ name: email.split("@")[0] }, o[email] || {}, { email, role: "GM", level: "Developer" }); });
  Object.keys(BACKUP_LOGINS).forEach(k => { o[k] = { email: k, name: BACKUP_LOGINS[k], role: "GM", level: "Developer" }; });
  return o;
}
async function users_() { return usersFrom(await setObj(await readIndex())); }
function finOK_(u, set) {
  if (u.level === "Developer") return true;
  if (u.ov && "fin" in u.ov) return !!u.ov.fin;
  const p = set && set.perms && Array.isArray(set.perms.fin) ? set.perms.fin : FIN_LEVELS;
  return p.indexOf(u.level) >= 0;
}
function stripFin(kind, obj, fin) { if (kind !== "P" || fin || !obj) return obj; const c = Object.assign({}, obj); FIN_FIELDS.forEach(f => delete c[f]); return c; }

/* ---------- 🔒 BOQ secret chat: kept apart from the BOQ (PCC/db/s/bchat.json) and given only to people with the "boqSecret" right ---------- */
const SEC_DEF = ["CEO"];
function permOK_(u, set, k, def) {
  if (!u) return false; if (u.level === "Developer") return true; if (u.denied || u.level === "Pending") return false;
  if (u.ov && k in u.ov) return !!u.ov[k];
  const p = set && set.perms && Array.isArray(set.perms[k]) ? set.perms[k] : def;
  return p.indexOf(u.level) >= 0;
}
async function secUser_(u) { const set = await setObj(await readIndex()), me = usersFrom(set)[String(u.email || "").toLowerCase()]; return permOK_(me, set, "boqSecret", SEC_DEF) ? me : null; }
const secKey_ = req => { const pid = String(req.pid || "").slice(0, 80), bid = String(req.bid || "").slice(0, 80); return pid && bid ? pid + "|" + bid : ""; };
/* ---------- account info of a team member: only for people with the "userInfo" right (none by default) ---------- */
async function userInfo_(u, req) { const set = await setObj(await readIndex()), U = usersFrom(set), me = U[String(u.email || "").toLowerCase()];
  if (!permOK_(me, set, "userInfo", [])) return { error: "forbidden" };
  const e = String(req.email || "").trim().toLowerCase(); if (!/@/.test(e) || !U[e]) return { error: "not_found" };
  const p = (await secret("profiles"))[e] || null, sg = (await secret("signs"))[e] || null;
  return { profile: p ? { first: p.first || "", last: p.last || "", phone: p.phone || "", country: p.country || "", province: p.province || "", birth: p.birth || "", lang: p.lang || "" } : null, sign: sg || null, level: U[e].level || "" }; }
async function secGet_(u, req) { const me = await secUser_(u); if (!me) return { error: "forbidden" }; const k = secKey_(req); if (!k) return { error: "bad_request" };
  return { list: (await secret("bchat"))[k] || [] }; }
async function secPost_(u, req) { const me = await secUser_(u); if (!me) return { error: "forbidden" }; const k = secKey_(req); if (!k) return { error: "bad_request" };
  const t = String(req.text || "").trim().slice(0, 2000); if (!t) return { error: "empty" };
  const all = await secret("bchat"), L = (all[k] || []).slice(-499), now = new Date();
  L.push({ t, by: me.name || me.email, em: me.email, at: now.toISOString(), date: new Date(now.getTime() + 7 * 36e5).toISOString().slice(0, 10) });
  all[k] = L; await secretPut("bchat", all); return { list: L }; }

/* ---------- sessions: signed tokens (nothing to store) ---------- */
const SKEY = () => G.hmac(process.env.SESSION_SECRET || CFG.SECRET || "dev", "pcc-session-v1");
function newToken(email) { const p = Buffer.from(JSON.stringify({ e: email, exp: Date.now() + SESSION_DAYS * 864e5, n: crypto.randomBytes(6).toString("hex") })).toString("base64url");
  return p + "." + G.hmac(SKEY(), p).toString("base64url"); }
function readToken(t) { const [p, s] = String(t || "").split("."); if (!p || !s) return null;
  const want = G.hmac(SKEY(), p).toString("base64url"); if (want.length !== s.length || !crypto.timingSafeEqual(Buffer.from(want), Buffer.from(s))) return null;
  try { const o = JSON.parse(Buffer.from(p, "base64url").toString()); return o.exp > Date.now() ? o.e : null; } catch (x) { return null; } }
async function session_(token) { const e = readToken(token); if (!e) return null; return (await users_())[e] || null; }
async function newSession_(email, u, how, first) { await logRows([[new Date().toISOString(), email, how, ""]]); return { ok: true, token: newToken(email), user: u, first: !!first }; }

/* ---------- email + password (backup "admin"); same hash as the old Apps Script, so moved passwords keep working ---------- */
function pwHash_(pw, salt) { let h = salt + "|" + pw; for (let i = 0; i < 1200; i++) h = G.hmac(salt, h + pw).toString("base64"); return h; }
const pwOk_ = pw => typeof pw === "string" && pw.length >= 8 && pw.length <= 128;
async function setPw_(email, pw) { const all = await secret("pw"), salt = crypto.randomUUID(); all[email] = salt + ":" + pwHash_(pw, salt); await secretPut("pw", all); }
const FAILS = {};
async function login_(email, pw) {
  email = String(email || "").trim().toLowerCase(); pw = String(pw || "");
  const f = FAILS[email] || { n: 0, t: 0 }; if (f.t < Date.now() - 900000) { f.n = 0; f.t = Date.now(); }
  if (f.n >= 5) return { error: "locked" };
  const u = (await users_())[email]; if (!u) { f.n++; FAILS[email] = f; return { error: "bad_login" }; }
  const all = await secret("pw"), saved = all[email]; let first = false;
  if (!saved) {
    if (BACKUP_LOGINS[email] || DEV_EMAILS.indexOf(email) < 0) return { error: "no_password" };
    if (!pwOk_(pw)) return { error: "weak_password" };
    await setPw_(email, pw); first = true;
  } else { const i = saved.indexOf(":"); if (pwHash_(pw, saved.slice(0, i)) !== saved.slice(i + 1)) { f.n++; FAILS[email] = f; return { error: "bad_login" }; } }
  return newSession_(email, u, first ? "set password + sign in" : "sign in", first);
}
async function changePw_(u, old, pw) {
  const all = await secret("pw"), saved = all[u.email]; if (!saved) return { error: "no_password" };
  const i = saved.indexOf(":"); if (pwHash_(String(old || ""), saved.slice(0, i)) !== saved.slice(i + 1)) return { error: "bad_login" };
  if (!pwOk_(pw)) return { error: "weak_password" }; await setPw_(u.email, pw); return { ok: true };
}
async function setUserPw_(u, email, pw) {
  if (u.level !== "Developer") return { error: "forbidden" };
  email = String(email || "").trim().toLowerCase(); if (!(await users_())[email]) return { error: "not_registered" };
  if (!pwOk_(pw)) return { error: "weak_password" }; await setPw_(email, pw); return { ok: true };
}

/* ---------- Microsoft 365 sign-in: the Graph token must come from this tenant and this app; Graph confirms it (/me) ---------- */
async function loginMs_(at, photo) {
  if (!at || String(at).split(".").length < 2) return { error: "bad_login" };
  let p = {}; try { p = JSON.parse(Buffer.from(String(at).split(".")[1], "base64url").toString("utf8")); } catch (x) { return fail_("", "ms_token", "Microsoft token could not be read"); }
  if (p.tid !== CFG.TENANT) return fail_(p.upn || "", "ms_tenant", "account is not from the company Microsoft 365");
  if ((p.appid || p.azp) !== CFG.CLIENT_ID) return fail_(p.upn || "", "ms_token", "token was made for another app");
  if (+p.exp * 1000 < Date.now()) return fail_(p.upn || "", "ms_expired", "Microsoft sign-in expired");
  const r = await fetch(CFG.GRAPH + "/me?$select=mail,userPrincipalName,displayName", { headers: { Authorization: "Bearer " + at } });
  if (r.status !== 200) return fail_(p.upn || "", "ms_token", "Microsoft did not accept the sign-in (" + r.status + ")");
  const m = await r.json(), email = String(m.mail || m.userPrincipalName || "").toLowerCase().trim();
  if (!email || email.indexOf("@") < 0) return fail_("", "ms_token", "Microsoft account has no email");
  let u = (await users_())[email], first = false;
  if (!u) { u = await addViewer_(email, String(m.displayName || "").trim() || email.split("@")[0], "microsoft"); first = true; }
  if (photo !== undefined) { try { const pf = (await secret("profiles"))[email]; if (pf && pf.customPhoto) throw new Error("own photo kept"); await savePhoto_(email, photo); console.log("photo " + (photo ? "saved" : "removed") + " for " + email); } catch (x) { console.warn("photo", x.message); } }
  else console.log("photo not sent at sign-in for " + email);
  const res = await newSession_(email, u, first ? "first sign in (Microsoft) · waiting for approval" : "sign in (Microsoft)", false);
  res.pending = u.level === "Pending"; return res;
}
/* profile photos from Microsoft 365, kept small (64 px) — {email: data URL} */
async function savePhoto_(email, photo) {
  const ok = typeof photo === "string" && photo.length < 100000 && /^data:image\/(jpeg|png|gif|webp);base64,[A-Za-z0-9+/=]+$/.test(photo);
  const all = await secret("photos");
  if (ok) { if (all[email] === photo) return; all[email] = photo; } else if (photo === null) { if (!all[email]) return; delete all[email]; } else return;
  await secretPut("photos", all);
}
async function fail_(email, code, why) { await logRows([[new Date().toISOString(), email || "(Microsoft)", "sign in refused: " + why, ""]]); return { error: code }; }
/* a person who signs in for the first time joins the list as "Pending" — the Developer approves and sets the level */
async function addViewer_(email, name, via) {
  for (let a = 0; a < 5; a++) {
    const idx = await readIndex(), e = idx.keys["G:SET"], set = Object.assign({}, await setObj(idx));
    set.users = (set.users || []).slice();
    if (!set.users.some(x => String(x.email || "").toLowerCase() === email))
      set.users.push({ id: "g" + Date.now().toString(36), name, email, level: "Pending", ov: {}, via: via || "microsoft" });
    const ver = (e ? e.v : 0) + 1, keys = Object.assign({}, idx.keys, { "G:SET": { v: ver, u: Date.now(), b: "PCC (sign-in)" } });
    try { await G.writeJson(P_IDX, { keys }, idx.eTag); } catch (x) { if (x.status === 412) continue; throw x; }
    await recPut("G:SET", ver, set); break;
  }
  return { email, name, role: "GM", level: "Pending", ov: {} };
}

/* a tester (given the "devTest" right) switches test mode on or off for themselves only: set.devOff[email] */
async function devTestMe_(u, req) {
  for (let a = 0; a < 5; a++) {
    const idx = await readIndex(), e = idx.keys["G:SET"]; if (!e) return { error: "not_registered" };
    const set = Object.assign({}, await setObj(idx)), me = String(u.email || "").trim().toLowerCase();
    if (u.level === "Developer" || DEV_EMAILS.indexOf(me) >= 0) return { error: "use_global_switch" };
    if (!permOK_(u, set, "devTest", [])) return { error: "no_permission" };
    const off = Object.assign({}, set.devOff || {}); if (req.on) delete off[me]; else off[me] = true;
    if (!!(set.devOff || {})[me] === !req.on) return { ok: true, devOff: off };
    set.devOff = off;
    const ver = e.v + 1, keys = Object.assign({}, idx.keys, { "G:SET": { v: ver, u: Date.now(), b: u.email } });
    try { await G.writeJson(P_IDX, { keys }, idx.eTag); } catch (x) { if (x.status === 412) continue; throw x; }
    await recPut("G:SET", ver, set);
    await logRows([[new Date().toISOString(), u.email, "own test mode: " + (req.on ? "on" : "off"), ""]]);
    return { ok: true, devOff: off };
  }
  return { error: "busy" };
}
/* each person may change the name shown for them (only their own row in Access rights) */
async function myName_(u, name) {
  name = String(name || "").replace(/\s+/g, " ").trim();
  if (name.length < 2 || name.length > 60) return { error: "bad_name" };
  for (let a = 0; a < 5; a++) {
    const idx = await readIndex(), e = idx.keys["G:SET"]; if (!e) return { error: "not_registered" };
    const set = Object.assign({}, await setObj(idx)); set.users = (set.users || []).map(x => Object.assign({}, x));
    const me = set.users.find(x => String(x.email || "").trim().toLowerCase() === u.email); if (!me) return { error: "not_registered" };
    if (set.users.some(x => x !== me && String(x.name || "").trim().toLowerCase() === name.toLowerCase())) return { error: "name_taken" };
    if (String(me.name || "").trim() === name) return { ok: true, name };
    const old = me.name; me.name = name;
    const ver = e.v + 1, keys = Object.assign({}, idx.keys, { "G:SET": { v: ver, u: Date.now(), b: u.email } });
    try { await G.writeJson(P_IDX, { keys }, idx.eTag); } catch (x) { if (x.status === 412) continue; throw x; }
    await recPut("G:SET", ver, set);
    await logRows([[new Date().toISOString(), u.email, "own name: " + old + " → " + name, ""]]);
    return { ok: true, name };
  }
  return { error: "busy" };
}

/* ---------- my profile: personal details are private (only the owner gets them back); the name is what the team sees ---------- */
const PROF_FIELDS = { first: 60, last: 60, phone: 30, country: 60, province: 60, address: 400, gender: 20, birth: 10, edu: 200, work: 1000, lang: 2 };
const IMG_RE = /^data:image\/(jpeg|png|gif|webp);base64,[A-Za-z0-9+/=]+$/;
async function myProfile_(u, req) {
  const p = {}; Object.keys(PROF_FIELDS).forEach(k => { p[k] = String(req[k] == null ? "" : req[k]).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").trim().slice(0, PROF_FIELDS[k]); });
  p.newsEmail = req.newsEmail !== false;
  if (!p.first || !p.last) return { error: "name_required" };
  if (p.birth && !/^\d{4}-\d{2}-\d{2}$/.test(p.birth)) p.birth = "";
  const name = (p.first + " " + p.last).replace(/\s+/g, " ").trim();
  /* the name shown to the team (Access rights list) */
  const r = await myName_(u, name); if (r.error && r.error !== "not_registered") return r;
  const all = await secret("profiles"); all[u.email] = Object.assign({}, all[u.email] || {}, p, { at: new Date().toISOString() }); await secretPut("profiles", all);
  if (req.photo !== undefined) { const ph = req.photo; if (ph === null || (typeof ph === "string" && ph.length < 100000 && IMG_RE.test(ph))) { await savePhoto_(u.email, ph); all[u.email].customPhoto = ph !== null; await secretPut("profiles", all); } }
  if (req.sign !== undefined) { const sg = req.sign, signs = await secret("signs");
    if (sg === null) delete signs[u.email]; else if (typeof sg === "string" && sg.length < 200000 && IMG_RE.test(sg)) signs[u.email] = sg;
    await secretPut("signs", signs); }
  await logRows([[new Date().toISOString(), u.email, "own profile saved", ""]]);
  return { ok: true, name };
}

/* ---------- load / save ---------- */
async function load(u, since) {
  const now = Date.now(), idx = await readIndex(), set = await setObj(idx), fin = finOK_(u, set), keys = [], want = [];
  Object.keys(idx.keys).forEach(k => { const e = idx.keys[k]; keys.push([k, e.v]); if (!since || e.u > +since) want.push(k); });
  let low = now - 5000; const rows = [];
  await pool(want, 12, async k => { const e = idx.keys[k], r = await recGet(k, e.v);
    if (!r.ok) { low = Math.min(low, e.u - 1); return; }            // record still being written — sent next time
    rows.push({ key: k, ver: e.v, obj: stripFin(kindOf(k), r.obj, fin) }); });
  const res = { ok: true, user: u, now: low, rows, keys, folders: await projectFolders_() };
  if (!since) { res.photos = await secret("photos"); res.me = { profile: (await secret("profiles"))[u.email] || null, sign: (await secret("signs"))[u.email] || null };
    // signatures shown on the BOQ and the Final Cost PDF: the CEOs and GMs chosen in Settings › BOQ approval rights,
    // plus, in test mode, the testers (a tester's approval stands in for theirs, so a test PDF looks like the real one)
    const lcE = e => String(e || "").trim().toLowerCase(), U2 = usersFrom(set),
      tstr = e => DEV_EMAILS.indexOf(e) >= 0 || (!!U2[e] && (U2[e].level === "Developer" || (!(set.devOff || {})[e] && permOK_(U2[e], set, "devTest", []))));
    const want = [...new Set([...(set.apCEO || []), ...(set.apGM || [])].map(lcE).filter(Boolean).concat(set.devTest === false ? [] : Object.keys(U2).map(lcE).filter(tstr)))];
    if (want.length) { const signs = await secret("signs"), out = {}; Object.keys(signs).forEach(e => { if (want.indexOf(e.toLowerCase()) >= 0) out[e.toLowerCase()] = signs[e]; }); res.apSigns = out; } }
  return res;
}
async function save(u, ops) {
  const r = await save0_(u, ops);
  if (r && r.ok && (ops || []).some(op => /^(G:EXC|SCHED:)/.test(String(op.key)))) { try { await gmScan_(); } catch (x) { await logRows([[new Date().toISOString(), "(system)", "GM email failed: " + String(x && x.message || x).slice(0, 120), ""]]); } }
  return r;
}
async function save0_(u, ops) {
  for (let attempt = 0; attempt < 6; attempt++) {
    const idx = await readIndex(), set = await setObj(idx), fin = finOK_(u, set), now = Date.now();
    const keys = Object.assign({}, idx.keys), res = [], log = [], puts = [], dels = [], after = [];
    const dropP = {}; ops.forEach(op => { if (op.obj == null && kindOf(String(op.key || "")) === "P" && WRITE.P.indexOf(u.role) >= 0) dropP[pidOf(String(op.key))] = 1; });
    for (const op of ops) {
      const key = String(op.key || ""), kind = kindOf(key), pid = pidOf(key);
      if (!key || !WRITE[kind]) { res.push({ key, status: "bad_key" }); continue; }
      const ok = WRITE[kind].indexOf(u.role) >= 0 || (op.obj == null && dropP[pid]);
      if (!ok) { res.push({ key, status: "forbidden" }); continue; }
      const e = keys[key], cur = e ? e.v : 0;
      if ((+op.ver || 0) !== cur) { let obj = null; if (e) { const r = await recGet(key, cur); obj = stripFin(kind, r.obj, fin); } res.push({ key, status: "conflict", ver: cur, obj }); continue; }
      if (op.obj == null) {
        if (e) { delete keys[key]; dels.push(key); }
        res.push({ key, status: "ok", ver: 0 }); log.push([new Date(now).toISOString(), u.email, "delete", key]);
        if (kind === "P") after.push(() => markFolderDeleted_(pid));
        continue;
      }
      let obj = op.obj;
      if (kind === "P" && !fin) { const old = e ? ((await recGet(key, cur)).obj || {}) : {};
        obj = Object.assign({}, obj); FIN_FIELDS.forEach(f => { if (f in old) obj[f] = old[f]; else delete obj[f]; }); }
      if (key === "G:SET") { const old = e ? ((await recGet(key, cur)).obj || {}) : {}; after.push(() => inviteNew_(old.users, obj.users, u, log)); }
      keys[key] = { v: cur + 1, u: now, b: u.email }; puts.push([key, cur + 1, obj]);
      res.push({ key, status: "ok", ver: cur + 1 }); log.push([new Date(now).toISOString(), u.email, e ? "update" : "create", key]);
      if (kind === "P") after.push(() => projectFolder_(pid, obj.name).catch(() => {}));
    }
    if (puts.length || dels.length) {
      try { await G.writeJson(P_IDX, { keys }, idx.eTag); }
      catch (x) { if (x.status === 412 && attempt < 5) { await new Promise(z => setTimeout(z, 150 + Math.random() * 400)); continue; } throw x; }
      await pool(puts, 6, p => recPut(p[0], p[1], p[2]));
      await pool(dels, 6, k => recDel(k));
    }
    for (const f of after) { try { await f(); } catch (x) {} }
    await logRows(log);
    return { ok: true, results: res };
  }
  return { error: "busy" };
}

/* ---------- email to GM-level users (Critical / overdue issues, schedule updates with a blocker or Delay) — each item once ---------- */
const todayTH_ = () => new Date(Date.now() + 7 * 3600e3).toISOString().slice(0, 10);
const dnum_ = s => Math.floor(Date.parse(String(s).slice(0, 10) + "T00:00:00Z") / 864e5);
async function gmScan_() {
  const idx = await readIndex(), td = todayTH_(), today = dnum_(td), proj = {}, sched = {};
  const ks = Object.keys(idx.keys).filter(k => k === "G:SET" || k === "G:EXC" || k.indexOf("P:") === 0 || k.indexOf("SCHED:") === 0);
  let set = {}, exc = [];
  await pool(ks, 12, async k => { const o = (await recGet(k, idx.keys[k].v)).obj;
    if (k === "G:SET") set = o || {}; else if (k === "G:EXC") exc = o || []; else if (k.indexOf("P:") === 0) proj[k.slice(2)] = o || {}; else sched[k.slice(6)] = o || []; });
  const gmAfter = set.gmAfterDays != null && set.gmAfterDays !== "" ? +set.gmAfterDays : 3;
  const sent = await secret("gmsent"), items = [];
  exc.forEach(e => { if (!e || e.status === "Closed") return; const od = e.due ? today - dnum_(e.due) : 0;
    const crit = e.sev === "Critical"; if (!crit && !(od > gmAfter)) return;
    const key = "x:" + e.id; if (sent[key]) return; const p = proj[e.p] || {};
    items.push({ key, line: "• [" + (crit ? "Critical" : "เลยกำหนด " + od + " วัน") + "] " + e.title + "\n   โครงการ: " + (p.name || "—") + " · ผู้รับผิดชอบ: " + (e.owner || "—") + " · กำหนด: " + (e.due || "—") + (od > 0 ? " (เลยมา " + od + " วัน)" : "") + (e.impact ? "\n   ผลกระทบ: " + e.impact : "") }); });
  Object.keys(sched).forEach(pid => { const p = proj[pid]; if (!p || p.status === "Done") return;
    (sched[pid] || []).forEach(t => { const L = (t && t.log) || []; if (!L.length || (+t.pct || 0) >= 100) return;
      const gl = L.slice().sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0).pop();
      if (!gl || today - dnum_(gl.date) > 14 || gl.status === "Complete") return; const bl = String(gl.blocker || "").trim(); if (!bl && gl.status !== "Delay") return;
      const key = "s:" + pid + ":" + t.id + ":" + gl.date + ":" + (bl ? "b" : "d"); if (sent[key]) return;
      items.push({ key, line: "• [แผนงาน · " + (bl ? "มีปัญหา" : "ล่าช้า (Delay)") + "] " + t.name + "\n   โครงการ: " + p.name + " · อัปเดตวันที่ " + gl.date + (gl.by ? " · โดย " + gl.by : "") + (bl ? "\n   ปัญหา: " + bl : "") }); }); });
  if (!items.length) return 0;
  const U = usersFrom(set), to = Object.keys(U).map(k => U[k]).filter(x => GM_LEVELS.indexOf(x.level) >= 0 && /@/.test(x.email || "")).map(x => x.email);
  if (!to.length) return 0;
  await G.sendMail(to, "[McEnergy PCC] แจ้ง GM: " + items.length + " เรื่องต้องติดตาม",
    "เรื่องที่ส่งถึง GM\n\n" + items.map(x => x.line).join("\n\n") + "\n\nเปิดศูนย์ติดตามงาน: " + APP_URL + "#actions\n\n— McEnergy PCC (อีเมลอัตโนมัติ)");
  items.forEach(x => { sent[x.key] = td; });
  Object.keys(sent).forEach(k => { if (today - dnum_(sent[k]) > 60) delete sent[k]; });
  await secretPut("gmsent", sent);
  await logRows([[new Date().toISOString(), "(system)", "GM email: " + items.length + " item(s)", to.join(", ")]]);
  return items.length;
}

/* ---------- invitations and @mentions ---------- */
async function sendInvite_(e, name, lv, by) {
  await G.sendMail(e, "เชิญเข้าใช้งาน McEnergy PCC / Invitation to McEnergy PCC",
    "สวัสดีคุณ " + (name || e) + "\n\nคุณได้รับเชิญเข้าใช้งาน McEnergy Project Control Center ระดับ " + (LV_TH[lv] || lv) +
    "\nYou are invited to McEnergy PCC (level " + lv + ").\n\nเปิดแอป / Open the app: " + APP_URL +
    "\nกดปุ่ม \"เข้าสู่ระบบด้วย Microsoft 365\" แล้วใช้บัญชี " + e + " — เข้าใช้งานได้ทันที ไม่ต้องรออนุมัติ\nClick \"Sign in with Microsoft 365\" and use " + e + " — you can start right away." +
    "\n\nเชิญโดย / Invited by: " + by);
}
async function inviteNew_(oldL, newL, u, log) {
  const had = {}; (oldL || []).forEach(x => { const e = String(x.email || "").trim().toLowerCase(); if (e) had[e] = 1; });
  for (const x of newL || []) { const e = String(x.email || "").trim().toLowerCase();
    if (!e || had[e] || x.noInvite || x.level === "Pending" || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) continue;
    try { await sendInvite_(e, String(x.name || "").trim(), String(x.level || ""), u.name); log.push([new Date().toISOString(), u.email, "invite", e]); }
    catch (err) { log.push([new Date().toISOString(), u.email, "invite failed: " + String(err && err.message || err).slice(0, 120), e]); } }
}
async function mention_(u, req) {
  const U = await users_(), to = [];
  (req.emails || []).slice(0, 10).forEach(x => { const e = String(x || "").trim().toLowerCase(), t = U[e];
    if (t && t.level !== "Pending" && !t.denied && e !== String(u.email || "").toLowerCase() && to.indexOf(e) < 0 && /@/.test(e)) to.push(e); });
  const prof = await secret("profiles"); for (let i = to.length - 1; i >= 0; i--) if (prof[to[i]] && prof[to[i]].newsEmail === false) to.splice(i, 1);
  if (!to.length) return { ok: true, sent: 0 };
  const text = String(req.text || "").slice(0, 2000), where = String(req.where || "").slice(0, 200);
  const link = String(req.link || "").indexOf(APP_URL) === 0 ? String(req.link) : APP_URL;
  try { for (const e of to) await G.sendMail(e, "[McEnergy PCC] " + u.name + " แท็กคุณ · " + where,
    "คุณ " + (U[e].name || e) + "\n\n" + u.name + " แท็กคุณใน " + where + ":\n\n“" + text + "”\n\nเปิดดู / Open: " + link + "\n\n— McEnergy PCC (อีเมลอัตโนมัติ)"); }
  catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  await logRows([[new Date().toISOString(), u.email, "mention", to.join(", ")]]);
  return { ok: true, sent: to.length };
}
/* the last GM sent the Final Cost on to the CEOs: email both CEOs (once per send) */
async function boqNotify_(u, req) {
  const lc = x => String(x || "").trim().toLowerCase(), pid = String(req.pid || "").slice(0, 80), bid = String(req.bid || "").slice(0, 80);
  const idx = await readIndex(), e = idx.keys["BOQS:" + pid]; if (!e) return { error: "not_found" };
  const list = (await recGet("BOQS:" + pid, e.v)).obj || [], b = (Array.isArray(list) ? list : []).find(x => x && x.id === bid); if (!b) return { error: "not_found" };
  const ap = b.ap || {}, gm = ap.gm || [], me = lc(u.email), kind = req.kind === "gm" ? "gm" : req.kind === "pu" ? "pu" : "ceo";
  const set = await setObj(idx), U = usersFrom(set), apl = b.apl || {};
  const tester = e => DEV_EMAILS.indexOf(e) >= 0 || (!!U[e] && (U[e].level === "Developer" || (!(set.devOff || {})[e] && permOK_(U[e], set, "devTest", []))));   // a tester who switched test mode off is not one   // Developer, or anyone given the "devTest" right
  if (set.devTest !== false && (u.level === "Developer" || tester(me))) return { ok: true, sent: 0, test: true };   // test mode: a Developer / tester moving a BOQ along sends no e-mail
  if (kind === "pu") { if (b.step !== 5 || b.bucket || !b.puSentAt) return { error: "wrong_step" };
    if (u.level !== "Developer" && !(ap.ceo || []).some(x => lc(x.email) === me)) return { error: "forbidden" }; }
  else if (kind === "ceo") { if (b.step !== 4 || b.gmHold || !gm.length || (ap.ceo || []).length) return { error: "wrong_step" };
    if (u.level !== "Developer" && !gm.some(x => lc(x.email) === me)) return { error: "forbidden" }; }
  else if (b.step !== 4 || gm.length || (ap.ceo || []).length || !b.fcSentAt) return { error: "wrong_step" };
  let to;
  if (kind === "pu") {   // Purchase issues the documents: Procurement level, plus anyone given the "po" tick by hand; a Developer testing as CEO gets it alone
    const tst = set.devTest === false ? [] : (apl.ceo || []).map(lc).filter(tester);
    to = tst.length ? tst.slice(0, 1) : Object.keys(U).filter(k => { const x = U[k]; if (x.denied || x.level === "Pending" || x.level === "Developer" || !/@/.test(k)) return false;
      if (x.ov && "po" in x.ov) return !!x.ov.po; return x.level === "Procurement"; }); }
  else { to = ((apl[kind] && apl[kind].length ? apl[kind] : (kind === "gm" ? set.apGM : set.apCEO)) || []).map(lc).filter(x => /@/.test(x));
    const dv = set.devTest === false ? [] : to.filter(tester); if (dv.length) to = dv.slice(0, 1);   // test mode: a Developer in the list gets it alone
    if (!to.length) to = Object.keys(U).filter(k => U[k].level === (kind === "gm" ? "GM" : "CEO") && !U[k].denied); }
  if (!to.length) return { ok: true, sent: 0 };
  const key = pid + "|" + bid + "|" + kind + "|" + String((kind === "gm" ? b.fcSentAt : kind === "pu" ? b.puSentAt : b.gmSentAt) || ""), done = await secret("notified"); if (done[key]) return { ok: true, sent: 0, dup: true };
  const pn = await projectName_(pid), m = b.man || {}, fc = b.fc || {}, sell = m.sell != null ? +m.sell : (fc.poIn != null ? +fc.poIn : null);
  const cost = b.final && b.final.total != null ? +b.final.total : (m.cost != null ? +m.cost : null), money = v => v == null || !isFinite(v) ? "—" : v.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const pr = sell != null && cost != null ? sell - cost : null, pc = pr != null && sell ? (pr / sell * 100).toFixed(1) + "%" : "—";
  const who = gm.map(x => x.by).filter(Boolean).join(", "), link = APP_URL + "/#project/" + encodeURIComponent(pid), names = to.map(t => (U[t] && U[t].name) || t).join(", ");
  const ceoBy = (ap.ceo || []).map(x => x.by).filter(Boolean).join(", ");
  const subj = kind === "pu" ? "[McEnergy PCC] BOQ อนุมัติแล้ว — รอจัดซื้อออกเอกสาร (PR / PO) · " + String(b.title || "BOQ") + " · " + pn
    : "[McEnergy PCC] Final Cost รอ " + (kind === "gm" ? "GM" : "CEO") + " อนุมัติ · " + String(b.title || "BOQ") + " · " + pn;
  const lead = kind === "pu" ? "Final Cost ของ " + String(b.title || "BOQ") + " โครงการ " + pn + "\nได้รับการอนุมัติครบแล้ว — GM: " + who + " · CEO: " + ceoBy + "\nกรุณาออกเอกสาร (PR / PO) จาก BOQ นี้\n\n"
    : kind === "gm" ? "จัดซื้อส่ง Final Cost ของ " + String(b.title || "BOQ") + " โครงการ " + pn + " มาให้อนุมัติ\nผู้อนุมัติขั้นนี้: " + names + "\n\n"
    : "Final Cost ของ " + String(b.title || "BOQ") + " โครงการ " + pn + "\nได้รับการอนุมัติจาก GM ครบแล้ว (" + who + ") และส่งให้ CEO อนุมัติ\n\n";
  try { for (const t of to) await G.sendMail(t, subj,
    "เรียน คุณ " + ((U[t] && U[t].name) || t) + "\n\n" + lead +
    "ราคาขาย (PO In): " + money(sell) + " บาท\nต้นทุน (PO Out): " + money(cost) + " บาท\nกำไร: " + money(pr) + " บาท (" + pc + ")\n\nส่งโดย: " + u.name + "\n" + (kind === "pu" ? "เปิดดูและออกเอกสาร" : "เปิดดูและอนุมัติ") + " / Open: " + link + "\n\n— McEnergy PCC (อีเมลอัตโนมัติ)"); }
  catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  done[key] = new Date().toISOString(); await secretPut("notified", done);
  await logRows([[new Date().toISOString(), u.email, "boq → " + kind + " mail", to.join(", ")]]);
  return { ok: true, sent: to.length };
}
/* purchase request (ใบขอซื้อ) moved on a step: email the next people (once per step) — gm: the requester sent it · ceo: the GM approval is complete · pu: the CEO approval is complete */
async function prNotify_(u, req) {
  const lc = x => String(x || "").trim().toLowerCase(), pid = String(req.pid || "").slice(0, 80), bid = String(req.bid || "").slice(0, 80), id = String(req.id || "").slice(0, 80);
  const idx = await readIndex(), e = idx.keys["BUCKETS:" + pid]; if (!e) return { error: "not_found" };
  const L = (await recGet("BUCKETS:" + pid, e.v)).obj || [], bk = (Array.isArray(L) ? L : []).find(x => x && x.id === bid), r = bk && (bk.prs || []).find(x => x && x.id === id);
  if (!r) return { error: "not_found" };
  const f = r.f || {}, ap = r.ap || {}, apl = r.apl || {}, me = lc(u.email), kind = req.kind === "ceo" ? "ceo" : req.kind === "pu" ? "pu" : "gm";
  if (f.mail === false) return { ok: true, sent: 0, off: true };
  const set = await setObj(idx), U = usersFrom(set);
  const tester = x => DEV_EMAILS.indexOf(x) >= 0 || (!!U[x] && (U[x].level === "Developer" || (!(set.devOff || {})[x] && permOK_(U[x], set, "devTest", []))));
  if (set.devTest !== false && (u.level === "Developer" || tester(me))) return { ok: true, sent: 0, test: true };   // test mode: no e-mail
  if (kind === "gm") { if (r.step !== 1 || (ap.gm || []).length || lc(r.em) !== me) return { error: "wrong_step" }; }
  else if (kind === "ceo") { if (r.step !== 2 || (ap.ceo || []).length || !(ap.gm || []).some(x => lc(x.email) === me)) return { error: "wrong_step" }; }
  else if (r.step !== 3 || !(ap.ceo || []).some(x => lc(x.email) === me)) return { error: "wrong_step" };
  let to;
  if (kind === "pu") to = Object.keys(U).filter(k => { const x = U[k]; if (x.denied || x.level === "Pending" || x.level === "Developer" || !/@/.test(k)) return false; if (x.ov && "po" in x.ov) return !!x.ov.po; return x.level === "Procurement"; });
  else { to = (apl[kind] || []).map(lc).filter(x => /@/.test(x)); if (!to.length) to = Object.keys(U).filter(k => U[k].level === (kind === "gm" ? "GM" : "CEO") && !U[k].denied); }
  if (!to.length) return { ok: true, sent: 0 };
  const key = "pr|" + pid + "|" + id + "|" + kind + "|" + String((kind === "gm" ? r.sentAt : kind === "ceo" ? r.gmAt : r.ceoAt) || ""), done = await secret("notified"); if (done[key]) return { ok: true, sent: 0, dup: true };
  const pn = await projectName_(pid), tot = +req.total, money = v => !isFinite(v) ? "—" : v.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const lines = (f.lines || []).slice(0, 15).map((l, i) => (i + 1) + ". " + String(l.desc || "").slice(0, 120) + " · " + (l.qty || "") + " " + String(l.unit || "")).join("\n");
  const subj = "[McEnergy PCC] ใบขอซื้อ " + String(r.no || "") + (kind === "pu" ? " อนุมัติแล้ว — รอจัดซื้อออก PO" : " รอ " + (kind === "gm" ? "GM" : "CEO") + " อนุมัติ") + " · " + pn;
  const lead = kind === "pu" ? "ใบขอซื้อ " + r.no + " ได้รับการอนุมัติครบแล้ว กรุณาออกใบสั่งซื้อ (PO)\n\n" : kind === "ceo" ? "ใบขอซื้อ " + r.no + " ได้รับการอนุมัติจาก GM ครบแล้ว และส่งให้ CEO อนุมัติ\n\n" : "มีใบขอซื้อ " + r.no + " ส่งมาให้อนุมัติ\n\n";
  try { for (const t of to) await G.sendMail(t, subj, "เรียน คุณ " + ((U[t] && U[t].name) || t) + "\n\n" + lead +
    "โครงการ: " + pn + "\nBucket: " + String(bk.name || "") + "\nผู้ขาย: " + String(f.vendor || "—") + "\nกำหนดส่งสินค้า: " + String(f.deliv || "—") + "\nยอดรวม: " + money(tot) + " บาท\n\nรายการ:\n" + lines +
    "\n\nผู้ขอซื้อ: " + String(r.by || "") + "\nส่งโดย: " + u.name + "\nเปิดดู / Open: " + APP_URL + "/#procurement\n\n— McEnergy PCC (อีเมลอัตโนมัติ)"); }
  catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  done[key] = new Date().toISOString(); await secretPut("notified", done);
  await logRows([[new Date().toISOString(), u.email, "pr → " + kind + " mail", to.join(", ")]]);
  return { ok: true, sent: to.length };
}
async function invite_(u, email) {
  if (u.level !== "Developer") return { error: "forbidden" };
  const e = String(email || "").trim().toLowerCase(), x = (await users_())[e];
  if (!x || x.level === "Pending") return { error: "not_registered" };
  try { await sendInvite_(e, x.name, x.level, u.name); } catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  await logRows([[new Date().toISOString(), u.email, "invite (sent again)", e]]);
  return { ok: true };
}

/* ---------- files: one folder per project in PCC/files, named after the project ---------- */
const cleanName = s => String(s || "").replace(/["*:<>?/\\|#%~&{}\u0000-\u001f]+/g, " ").replace(/\s+/g, " ").trim().replace(/^\.+|\.+$/g, "").slice(0, 150);
async function projectFolders_() { const f = await secret("folders"), o = {}; Object.keys(f).forEach(k => { if (f[k] && f[k].url) o[k] = f[k].url; }); return o; }
async function projectName_(pid) { const idx = await readIndex(), e = idx.keys["P:" + pid]; if (!e) return ""; return String(((await recGet("P:" + pid, e.v)).obj || {}).name || ""); }
async function projectFolder_(pid, name) {
  const root = await G.ensureFolder(P_FILES);
  if (!pid || pid === "_") return root;
  const all = await secret("folders"), want = cleanName(name != null ? name : await projectName_(pid)) || ("Project " + pid), have = all[pid];
  if (have && have.id) {
    try { const it = (await G.g((await G.drive()).base + "/items/" + have.id + "?$select=id,name,webUrl")).json;
      if (name != null && it.name !== want) { const r = (await G.g((await G.drive()).base + "/items/" + have.id, { method: "PATCH", body: { name: want, "@microsoft.graph.conflictBehavior": "rename" } })).json; if (r.webUrl !== have.url) { all[pid] = { id: r.id, url: r.webUrl }; await secretPut("folders", all); } return r; }
      return it; } catch (x) { if (x.status !== 404) throw x; }
  }
  const D = await G.drive();
  const f = (await G.g(D.base + "/items/" + root.id + "/children", { method: "POST", body: { name: want, folder: {}, "@microsoft.graph.conflictBehavior": "rename" } })).json;
  all[pid] = { id: f.id, url: f.webUrl }; await secretPut("folders", all); return f;
}
async function markFolderDeleted_(pid) {
  const all = await secret("folders"), have = all[pid]; if (!have || !have.id) return; const D = await G.drive();
  try { const it = (await G.g(D.base + "/items/" + have.id + "?$select=id,name")).json;
    if (it.name.indexOf("(deleted) ") !== 0) await G.g(D.base + "/items/" + have.id, { method: "PATCH", body: { name: "(deleted) " + it.name, "@microsoft.graph.conflictBehavior": "rename" } }); } catch (x) {}
}
const folderForKey_ = key => projectFolder_(String(key || "").split(":")[1] || "");
/* the file must be inside PCC/files */
async function ownFile_(id) {
  const D = await G.drive();
  const it = (await G.g(D.base + "/items/" + encodeURIComponent(String(id)))).json;   // full item: SharePoint leaves out the download link when it is named in $select
  const p = decodeURIComponent(String((it.parentReference || {}).path || ""));
  if (p.indexOf("/root:/" + P_FILES) < 0 && p.indexOf("/root:/" + P_FILES_OLD) < 0) throw new Error("file_not_in_pcc_folder");
  return it;
}
async function upload(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const bytes = Buffer.from(String(req.data || ""), "base64"); if (bytes.length > MAX_FILE) return { error: "file_too_large" };
  const fo = await folderForKey_(req.key), D = await G.drive(), name = cleanName(req.name) || "file";
  const it = (await G.g(D.base + "/items/" + fo.id + ":/" + encodeURIComponent(name) + ":/content?@microsoft.graph.conflictBehavior=rename", { method: "PUT", body: bytes, headers: { "Content-Type": String(req.mime || "application/octet-stream") } })).json;
  return { ok: true, fileId: it.id, size: bytes.length };
}
async function upStart(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const size = +req.size || 0; if (size <= 0 || size > MAX_TOTAL) return { error: "file_too_large" };
  return { ok: true, session: await openUpload_(req.key, req.name) };
}
async function openUpload_(key, name) {
  const fo = await folderForKey_(key), D = await G.drive(), nm = cleanName(name) || "file";
  const s = (await G.g(D.base + "/items/" + fo.id + ":/" + encodeURIComponent(nm) + ":/createUploadSession", { method: "POST", body: { item: { "@microsoft.graph.conflictBehavior": "rename" } } })).json;
  return s.uploadUrl;
}
function goodSession_(s) { try { const h = new URL(s).hostname; return /\.sharepoint\.com$/i.test(h) || (process.env.UPLOAD_HOST && h === process.env.UPLOAD_HOST); } catch (x) { return false; } }
async function upChunk(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const s = String(req.session || ""); if (!goodSession_(s)) return { error: "bad_session" };
  const bytes = Buffer.from(String(req.data || ""), "base64"), start = +req.start || 0, total = +req.total || 0;
  const r = await G.g(s, { method: "PUT", noAuth: true, body: bytes, ok: [200, 201, 202], headers: { "Content-Range": "bytes " + start + "-" + (start + bytes.length - 1) + "/" + total } });
  if (r.status === 202) return { ok: true, done: false };
  return { ok: true, done: true, fileId: r.json.id };
}
async function download(u, id, start) {
  const it = await ownFile_(id), size = +it.size || 0, url = it["@microsoft.graph.downloadUrl"], mime = (it.file && it.file.mimeType) || "application/octet-stream";
  start = +start || 0; const end = Math.min(size, start + RANGE) - 1;
  const rh = size > RANGE ? { Range: "bytes=" + start + "-" + end } : {};
  const r = url ? await fetch(url, { headers: rh })
                : await fetch(CFG.GRAPH + "/drives/" + (await G.drive()).drive + "/items/" + encodeURIComponent(String(id)) + "/content", { headers: Object.assign({ Authorization: "Bearer " + await G.appToken() }, rh) });
  if (r.status !== 200 && r.status !== 206) return { error: "download_failed", code: r.status };
  return { ok: true, name: it.name, mime, size, data: Buffer.from(await r.arrayBuffer()).toString("base64") };
}
async function renameFile(u, id, name) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const n = cleanName(name).slice(0, 200); if (!n) return { error: "bad_name" };
  await ownFile_(id); const D = await G.drive(); await G.g(D.base + "/items/" + encodeURIComponent(String(id)), { method: "PATCH", body: { name: n } }); return { ok: true };
}
async function trash(u, id) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  await ownFile_(id); const D = await G.drive(); await G.g(D.base + "/items/" + encodeURIComponent(String(id)), { method: "DELETE" }); return { ok: true };   // goes to the site's recycle bin
}

/* ---------- moving from Google (called by exportToM365() in the old Apps Script, with MIGRATE_KEY) ---------- */
async function importOp(req) {
  const MK = process.env.MIGRATE_KEY || "";
  if (!MK || MK.length < 16 || String(req.migrateKey || "") !== MK) return { error: "forbidden" };
  if (req.op === "status") { const idx = await readIndex(); return { ok: true, records: Object.keys(idx.keys).length }; }
  if (req.op === "rows") {
    for (let a = 0; a < 6; a++) {
      const idx = await readIndex(), keys = Object.assign({}, idx.keys), puts = [];
      (req.rows || []).forEach(r => { const key = String(r.key || ""); if (!key || !WRITE[kindOf(key)]) return;
        const v = Math.max(+r.ver || 1, keys[key] ? keys[key].v + 1 : 1); keys[key] = { v, u: Date.now(), b: String(r.by || "import") }; puts.push([key, v, r.obj]); });
      try { await G.writeJson(P_IDX, { keys }, idx.eTag); } catch (x) { if (x.status === 412) continue; throw x; }
      await pool(puts, 6, p => recPut(p[0], p[1], p[2]));
      return { ok: true, n: puts.length };
    }
    return { error: "busy" };
  }
  if (req.op === "pw") { const all = await secret("pw"); Object.keys(req.pw || {}).forEach(e => { if (!all[e]) all[e] = String(req.pw[e]); }); await secretPut("pw", all); return { ok: true }; }
  if (req.op === "fileStart") return { ok: true, uploadUrl: await openUpload_(req.attKey, req.name) };
  if (req.op === "relayout") {                             /* move project folders into Documents › Project and make one for every project */
    const D = await G.drive(), root = await G.ensureFolder(P_FILES), all = await secret("folders"), out = { moved: 0, made: 0 };
    for (const pid of Object.keys(all)) { const f = all[pid]; if (!f || !f.id) continue;
      try { const it = (await G.g(D.base + "/items/" + f.id + "?$select=id,name,parentReference")).json;
        if ((it.parentReference || {}).id !== root.id) { const r = (await G.g(D.base + "/items/" + f.id, { method: "PATCH", body: { parentReference: { id: root.id }, name: it.name, "@microsoft.graph.conflictBehavior": "rename" } })).json; all[pid] = { id: r.id, url: r.webUrl }; out.moved++; } }
      catch (e) { out.err = (out.err || []).concat(pid + ": " + String(e.message || e).slice(0, 100)); } }
    await secretPut("folders", all);
    const idx = await readIndex();
    for (const k of Object.keys(idx.keys).filter(k => kindOf(k) === "P")) { const pid = pidOf(k); if (all[pid] && all[pid].id) continue;
      const o = (await recGet(k, idx.keys[k].v)).obj || {}; await projectFolder_(pid, o.name); out.made++; }
    try { const old = (await G.g(await G.itemPath(P_FILES_OLD) + "?$select=id,folder")).json; if (old.folder && !old.folder.childCount) await G.g(D.base + "/items/" + old.id, { method: "DELETE" }); } catch (x) {}
    return Object.assign({ ok: true }, out);
  }
  if (req.op === "check") {                                /* after the move: every record and every file link, with the file's size in SharePoint */
    const idx = await readIndex(), files = [];
    for (const k of Object.keys(idx.keys).filter(k => kindOf(k) === "ATT")) {
      const o = (await recGet(k, idx.keys[k].v)).obj || {};
      for (const x of Object.keys(o)) for (const f of (o[x] || [])) { if (!f || !f.drive) continue;
        let size = null, err = "", where = ""; try { const it = await ownFile_(f.drive); size = +it.size; where = decodeURIComponent(String((it.parentReference || {}).path || "")).replace(/^.*root:/, ""); } catch (e) { err = String(e.message || e).slice(0, 80); }
        files.push({ key: x, name: f.name, want: f.size || null, size, where, err }); }
    }
    return { ok: true, keys: Object.keys(idx.keys).map(k => k + "@" + idx.keys[k].v), files, folders: await secret("folders") };
  }
  if (req.op === "fileChunk") {                            /* a piece sent through this server (when the caller cannot reach SharePoint itself) */
    const s = String(req.uploadUrl || ""); if (!goodSession_(s)) return { error: "bad_session" };
    const bytes = Buffer.from(String(req.data || ""), "base64"), start = +req.start || 0, total = +req.total || 0;
    const r = await G.g(s, { method: "PUT", noAuth: true, body: bytes, ok: [200, 201, 202], headers: { "Content-Range": "bytes " + start + "-" + (start + bytes.length - 1) + "/" + total } });
    return r.status === 202 ? { ok: true, done: false } : { ok: true, done: true, fileId: r.json.id };
  }
  if (req.op === "map") {                                  /* swap old Google Drive ids for the new SharePoint ids in every file list */
    const map = req.map || {}; let changed = 0;
    for (let a = 0; a < 6; a++) {
      const idx = await readIndex(), keys = Object.assign({}, idx.keys), puts = [];
      for (const k of Object.keys(idx.keys).filter(k => kindOf(k) === "ATT")) {
        const o = JSON.parse(JSON.stringify((await recGet(k, idx.keys[k].v)).obj || {})); let n = 0;
        Object.keys(o).forEach(x => (o[x] || []).forEach(f => { if (f && f.drive && map[f.drive]) { f.drive = map[f.drive]; n++; } }));
        if (n) { const v = idx.keys[k].v + 1; keys[k] = { v, u: Date.now(), b: "import" }; puts.push([k, v, o]); changed += n; }
      }
      if (!puts.length) return { ok: true, changed: 0 };
      try { await G.writeJson(P_IDX, { keys }, idx.eTag); } catch (x) { if (x.status === 412) { changed = 0; continue; } throw x; }
      await pool(puts, 6, p => recPut(p[0], p[1], p[2]));
      return { ok: true, changed };
    }
    return { error: "busy" };
  }
  return { error: "unknown_action" };
}

/* ---------- request router (same actions as Code.gs) ---------- */
async function handle(req) {
  if (!req || typeof req !== "object") return { error: "bad_request" };
  if (req.action === "login") return login_(req.email, req.password);
  if (req.action === "loginMs") return loginMs_(req.accessToken, "photo" in req ? req.photo : undefined);
  if (req.action === "loginGoogle") return { error: "google_off" };
  if (req.action === "import") return importOp(req);
  const u = await session_(req.token);
  if (!u) return { error: "auth" };
  if (u.level === "Pending") { if (req.action === "logout") return { ok: true }; return { ok: true, pending: true, denied: !!u.denied, user: { email: u.email, name: u.name, level: "Pending" } }; }
  switch (req.action) {
    case "load": return load(u, req.since);
    case "save": return save(u, req.ops || []);
    case "upload": return upload(u, req);
    case "upStart": return upStart(u, req);
    case "upChunk": return upChunk(u, req);
    case "download": return download(u, req.fileId, req.start);
    case "trash": return trash(u, req.fileId);
    case "rename": return renameFile(u, req.fileId, req.name);
    case "logout": return { ok: true };
    case "changePw": return changePw_(u, req.old, req.password);
    case "setUserPw": return setUserPw_(u, req.email, req.password);
    case "invite": return invite_(u, req.email);
    case "mention": return mention_(u, req);
    case "myName": return myName_(u, req.name);
    case "devTestMe": return devTestMe_(u, req);
    case "myProfile": return myProfile_(u, req);
    case "boqNotify": return boqNotify_(u, req);
    case "prNotify": return prNotify_(u, req);
    case "userInfo": return userInfo_(u, req);
    case "secGet": return secGet_(u, req);
    case "secPost": return secPost_(u, req);
    default: return { error: "unknown_action" };
  }
}
module.exports = { handle, gmScan_, _cache: CACHE, _pwHash: pwHash_, _newToken: newToken };
