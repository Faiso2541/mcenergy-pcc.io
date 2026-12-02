/* =====================================================================
   McEnergy PCC — API on Google Sheets + Apps Script  (v1.1.0)
   - Data lives in this spreadsheet (sheet "Data"); "Projects" is a readable copy.
   - Users sign in with Google on the web app; every request carries a Google ID token.
     The token is checked here and the role comes from sheet "Users" — never from the browser.
   - Attached files are stored in a Drive folder owned by the script owner.
   Setup: see README.md (run setup() once, set CLIENT_ID, deploy as Web app).
   ===================================================================== */

/* Sign-in: "password" = email + password (users from Settings › Access rights; passwords kept hashed in Script properties)
             "google"   = Google sign-in (needs CLIENT_ID) · "none" = no sign-in (name and level picked in the web app)
   Keep the same value as CONFIG.LOGIN in index.html. */
const LOGIN_MODE = "password";
const REQUIRE_LOGIN = LOGIN_MODE !== "none";
const SESSION_DAYS = 30;
/* always allowed in, with every right (keep the same list as CONFIG.DEV_EMAILS in index.html) */
const DEV_EMAILS = ["faiso@mcenergy-evo.com", "faiso.mce@gmail.com"];
/* backup Developer sign-in by user name (not an email). Its password is set by a Developer in Settings › Access rights —
   never on first sign-in. Keep the same list as CONFIG.DEV_EMAILS in index.html. */
const BACKUP_LOGINS = { "admin": "Faiso Teh" };
const APP_URL = "https://mcenergy-pccio.vercel.app";   // link in the invitation email
/* Google sign-in: the web app's OAuth Client ID (a public value, same as CONFIG.CLIENT_ID in index.html).
   A CLIENT_ID in Script properties is also accepted. */
const WEB_CLIENT_ID = "355531147469-sq9vnmbue2jik65gmp319cjuq61vq67k.apps.googleusercontent.com";
/* Microsoft 365 sign-in (Entra app "McEnergy PCC", single tenant) — keep the same values as MS_CLIENT_ID / MS_TENANT in index.html */
const MS_CLIENT_ID = "9c4def46-f002-4c69-9783-c2c4d12f4979";
const MS_TENANT = "dc78cbfe-0f5d-4dde-b0b9-3cb2eac7a482";

const ROLES_ALL = ["Admin", "Procurement", "Engineer", "PM", "GM", "CEO"];
const FIN = ["PM", "GM", "CEO"];                         // may see contract value / cost
const FIN_FIELDS = ["value", "approved", "spent", "ld"]; // removed for other roles
/* who may write each kind of record (same rules as the web app buttons) */
const WRITE = {
  "P":        ["Admin", "PM", "GM"],
  "DOCS":     ["Admin", "Engineer", "PM", "GM"],
  "BUCKETS":  ["Procurement", "PM", "GM"],
  "WBS":      ["PM", "GM"],
  "DAILYS":   ["Engineer", "PM", "GM"],
  "SCHED":    ["Admin", "Engineer", "PM", "GM"],
  "BOQS":     ["Engineer", "Procurement", "PM", "GM", "CEO"],
  "KSTATE":   ["PM", "GM"],
  "ATT":      ROLES_ALL,
  "G:OWNERS": ["Admin", "PM", "GM"],
  "G:MYTASKS":["Admin", "Procurement", "Engineer", "PM", "GM", "CEO"],
  "G:EXC":    ["Admin", "Procurement", "Engineer", "PM", "GM", "CEO"],
  "G:SPANS":  ["Admin", "PM", "GM"],
  "G:SNAP":   ROLES_ALL,
  "G:SET":    ["Admin", "GM"]
};
const UPLOAD = ["Admin", "Procurement", "Engineer", "PM", "GM", "CEO"];
const CHUNK = 45000;          // a cell holds max 50,000 characters
const HEAD = ["key", "kind", "project", "version", "updated", "by", "parts"];   // then json part 1, 2, …
const MAX_FILE = 10 * 1024 * 1024;     // one-request upload (small files)
const MAX_TOTAL = 200 * 1024 * 1024;   // large files: sent in 8 MB pieces straight into Drive
const RANGE = 8 * 1024 * 1024;         // download piece size

/* ---------- one-time setup (run from the editor) ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const mk = (name, head) => { let sh = ss.getSheetByName(name); if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold"); sh.setFrozenRows(1); } return sh; };
  const users = mk("Users", ["email", "name", "role", "active"]);
  mk("Data", HEAD.concat(["json"]));
  mk("Projects", ["id", "name", "company", "location", "status", "PM", "job owner", "start", "end", "contract value", "cost approved", "updated", "by"]);
  mk("Log", ["time", "email", "action", "key"]);
  if (users.getLastRow() < 2) {
    const me = Session.getEffectiveUser().getEmail();
    users.appendRow([me, me.split("@")[0], "GM", "TRUE"]);
  }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("FOLDER_ID")) props.setProperty("FOLDER_ID", DriveApp.createFolder("McEnergy PCC files").getId());
  ["Sheet1", "แผ่น1"].forEach(n => { const s = ss.getSheetByName(n); if (s && ss.getSheets().length > 1 && s.getLastRow() === 0) ss.deleteSheet(s); });
  Logger.log("Setup done. Next: Project Settings › Script properties › add CLIENT_ID, then Deploy › New deployment › Web app.");
}

/* ---------- HTTP ---------- */
function doGet() { return out({ ok: true, app: "McEnergy PCC API", version: "1.1.0" }); }

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ error: "bad_request" }); }
  try {
    if (req.action === "login") return out(login_(req.email, req.password));
    if (req.action === "loginGoogle") return out(loginGoogle_(req.credential));
    if (req.action === "loginMs") return out(loginMs_(req.accessToken));
    const u = LOGIN_MODE === "password" ? session_(req.token) : LOGIN_MODE === "google" ? auth(req.token) : noLoginUser_(req.user);
    if (!u) return out({ error: "auth" });
    if (u.error) return out(u);
    if (u.level === "Pending") {          // signed in with Google but not yet approved by the Developer: no data at all
      if (req.action === "logout") return out(logout_(req.token));
      return out({ ok: true, pending: true, denied: !!u.denied, user: { email: u.email, name: u.name, level: "Pending" } });
    }
    switch (req.action) {
      case "load":     return out(load(u, req.since));
      case "save":     return out(save(u, req.ops || []));
      case "upload":   return out(upload(u, req));
      case "upStart":  return out(upStart(u, req));
      case "upChunk":  return out(upChunk(u, req));
      case "download": return out(download(u, req.fileId, req.start));
      case "trash":    return out(trash(u, req.fileId));
      case "rename":   return out(renameFile(u, req.fileId, req.name));
      case "logout":   return out(logout_(req.token));
      case "changePw": return out(changePw_(u, req.old, req.password));
      case "setUserPw":return out(setUserPw_(u, req.email, req.password));
      case "invite":   return out(invite_(u, req.email));
      case "mention":  return out(mention_(u, req));
      default:         return out({ error: "unknown_action" });
    }
  } catch (x) {
    return out({ error: String(x && x.message || x) });
  }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- sign-in: verify the Google ID token, then look the user up in "Users" ---------- */
function auth(token) {
  if (!token) return null;
  const cid = PropertiesService.getScriptProperties().getProperty("CLIENT_ID");
  if (!cid) return { error: "server_not_configured", message: "CLIENT_ID is not set in Script properties" };
  const cache = CacheService.getScriptCache();
  const h = "t:" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
  let email = cache.get(h);
  if (!email) {
    const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(token), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return null;
    const t = JSON.parse(r.getContentText());
    if (t.aud !== cid || String(t.email_verified) !== "true" || +t.exp * 1000 < Date.now()) return null;
    email = String(t.email).toLowerCase();
    const ttl = Math.floor(+t.exp - Date.now() / 1000);
    if (ttl > 30) cache.put(h, email, Math.min(21600, ttl));
  }
  const u = users_()[email];
  if (!u) return { error: "not_registered", email: email };
  return u;
}
/* ---------- email + password sign-in ---------- */
function pwHash_(pw, salt) { let h = salt + "|" + pw;
  for (let i = 0; i < 1200; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h + pw, salt));
  return h; }
function pwOk_(pw) { return typeof pw === "string" && pw.length >= 8 && pw.length <= 128; }
function setPw_(email, pw) { const salt = Utilities.getUuid(); PropertiesService.getScriptProperties().setProperty("PW_" + email, salt + ":" + pwHash_(pw, salt)); }
function tokenKey_(t) { return "SS_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t))).slice(0, 40); }
function login_(email, pw) {
  email = String(email || "").trim().toLowerCase(); pw = String(pw || "");
  const cache = CacheService.getScriptCache(), fk = "fail:" + email, fails = +(cache.get(fk) || 0);
  if (fails >= 5) return { error: "locked" };
  const u = users_()[email];
  if (!u) { cache.put(fk, String(fails + 1), 900); return { error: "bad_login" }; }
  const props = PropertiesService.getScriptProperties(), saved = props.getProperty("PW_" + email);
  let first = false;
  if (!saved) {
    if (DEV_EMAILS.map(x => x.toLowerCase()).indexOf(email) < 0) return { error: "no_password" };
    if (!pwOk_(pw)) return { error: "weak_password" };
    setPw_(email, pw); first = true;                       // first sign-in of a Developer email sets its password
  } else {
    const i = saved.indexOf(":"), salt = saved.slice(0, i);
    if (pwHash_(pw, salt) !== saved.slice(i + 1)) { cache.put(fk, String(fails + 1), 900); return { error: "bad_login" }; }
  }
  return newSession_(email, u, first ? "set password + sign in" : "sign in", first);
}
function newSession_(email, u, how, first) {
  const props = PropertiesService.getScriptProperties(), all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(k => { if (k.indexOf("SS_") === 0) { try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (x) { props.deleteProperty(k); } } });
  const token = Utilities.getUuid() + Utilities.getUuid();
  props.setProperty(tokenKey_(token), JSON.stringify({ e: email, exp: now + SESSION_DAYS * 864e5 }));
  SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), email, how, ""]);
  return { ok: true, token: token, user: u, first: !!first };
}
/* "Sign in with Google": the Google ID token is checked with Google, then the email must be in the user list */
const GOOGLE_LOGIN = false;   // Google sign-in turned off — staff sign in with Microsoft 365 (true = allow Google again)
function loginGoogle_(cred) {
  if (!GOOGLE_LOGIN) return gFail_("", "google_off", "Google sign-in is turned off");
  /* the Client ID may be pasted with spaces, quotes or a new line — clean it; several IDs may be separated by commas */
  const cids = (WEB_CLIENT_ID + "," + (PropertiesService.getScriptProperties().getProperty("CLIENT_ID") || "")).split(",").map(x => x.replace(/["'\s]/g, "")).filter(String);
  if (!cids.length) return { error: "google_not_set" };
  if (!cred) return { error: "bad_login" };
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(cred), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return gFail_("", "google_token", "Google did not accept the sign-in (" + r.getResponseCode() + ")");
  const t = JSON.parse(r.getContentText()), who = String(t.email || "").toLowerCase();
  if (cids.indexOf(t.aud) < 0) return gFail_(who, "google_client", "Client ID in Script properties does not match the web app (" + String(t.aud).slice(0, 14) + "…)");
  if (String(t.email_verified) !== "true") return gFail_(who, "google_unverified", "Google email not verified");
  if (+t.exp * 1000 < Date.now()) return gFail_(who, "google_expired", "Google sign-in expired");
  const email = String(t.email).toLowerCase(); let u = users_()[email], first = false;
  if (!u) { u = addViewer_(email, String(t.name || "").trim() || email.split("@")[0]); first = true; }   // first Google sign-in: waits for the Developer
  const res = newSession_(email, u, first ? "first sign in (Google) · waiting for approval" : "sign in (Google)", false);
  res.pending = u.level === "Pending"; return res;
}
/* "Sign in with Microsoft": the Microsoft Graph token must come from this company's tenant and this app; Graph itself confirms it (/me) and gives the email */
function loginMs_(at) {
  if (!at || String(at).split(".").length < 2) return { error: "bad_login" };
  let p = {};
  try { let b = String(at).split(".")[1].replace(/-/g, "+").replace(/_/g, "/"); while (b.length % 4) b += "="; p = JSON.parse(Utilities.newBlob(Utilities.base64Decode(b)).getDataAsString()); }
  catch (x) { return gFail_("", "ms_token", "Microsoft token could not be read", "Microsoft"); }
  if (p.tid !== MS_TENANT) return gFail_(p.upn || "", "ms_tenant", "account is not from the company Microsoft 365 (tenant " + String(p.tid || "").slice(0, 8) + "…)", "Microsoft");
  if ((p.appid || p.azp) !== MS_CLIENT_ID) return gFail_(p.upn || "", "ms_token", "token was made for another app", "Microsoft");
  if (+p.exp * 1000 < Date.now()) return gFail_(p.upn || "", "ms_expired", "Microsoft sign-in expired", "Microsoft");
  const r = UrlFetchApp.fetch("https://graph.microsoft.com/v1.0/me?$select=mail,userPrincipalName,displayName", { headers: { Authorization: "Bearer " + at }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return gFail_(p.upn || "", "ms_token", "Microsoft did not accept the sign-in (" + r.getResponseCode() + ")", "Microsoft");
  const m = JSON.parse(r.getContentText()), email = String(m.mail || m.userPrincipalName || "").toLowerCase().trim();
  if (!email || email.indexOf("@") < 0) return gFail_("", "ms_token", "Microsoft account has no email", "Microsoft");
  let u = users_()[email], first = false;
  if (!u) { u = addViewer_(email, String(m.displayName || "").trim() || email.split("@")[0], "microsoft"); first = true; }   // first sign-in: waits for the Developer
  const res = newSession_(email, u, first ? "first sign in (Microsoft) · waiting for approval" : "sign in (Microsoft)", false);
  res.pending = u.level === "Pending"; return res;
}
/* a refused Google / Microsoft sign-in is written to the Log sheet so the cause can be seen */
function gFail_(email, code, why, via) {
  try { SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), email || "(" + (via || "Google") + ")", "sign in refused: " + why, ""]); } catch (x) {}
  return { error: code };
}
function session_(token) {
  if (!token) return null;
  const raw = PropertiesService.getScriptProperties().getProperty(tokenKey_(token)); if (!raw) return null;
  let s = null; try { s = JSON.parse(raw); } catch (x) { return null; }
  if (!s || s.exp < Date.now()) return null;
  return users_()[s.e] || null;                            // removed from the list = signed out
}
function logout_(token) { if (token) PropertiesService.getScriptProperties().deleteProperty(tokenKey_(token)); return { ok: true }; }
function changePw_(u, old, pw) {
  const saved = PropertiesService.getScriptProperties().getProperty("PW_" + u.email); if (!saved) return { error: "no_password" };
  const i = saved.indexOf(":"); if (pwHash_(String(old || ""), saved.slice(0, i)) !== saved.slice(i + 1)) return { error: "bad_login" };
  if (!pwOk_(pw)) return { error: "weak_password" };
  setPw_(u.email, pw); return { ok: true };
}
/* a person who signs in with Google for the first time joins the user list as "Pending" (sees nothing); the Developer approves and sets the level */
function addViewer_(email, name, via) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = dataSheet(), v = sh.getDataRange().getValues(); let i = 0;
    for (let r = 1; r < v.length; r++) if (String(v[r][0]) === "G:SET") { i = r; break; }
    let set = {}; if (i) { try { set = JSON.parse(rowJson(v[i])); } catch (x) {} }
    set.users = set.users || [];
    if (!set.users.some(x => String(x.email || "").toLowerCase() === email))
      set.users.push({ id: "g" + Date.now().toString(36), name: name, email: email, level: "Pending", ov: {}, via: via || "google" });
    const s = JSON.stringify(set), parts = []; for (let p = 0; p < s.length; p += CHUNK) parts.push("~" + s.slice(p, p + CHUNK));
    const cur = i ? (+v[i][3] || 0) : 0, row = ["G:SET", "G:SET", "", cur + 1, Date.now(), "PCC (Google sign-in)", parts.length].concat(parts);
    const w = Math.max(row.length, i ? 7 + (+v[i][6] || 0) : 0); while (row.length < w) row.push("");
    if (sh.getMaxColumns() < row.length) sh.insertColumnsAfter(sh.getMaxColumns(), row.length - sh.getMaxColumns());
    sh.getRange(i ? i + 1 : sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
    try { CacheService.getScriptCache().remove("users_v1"); } catch (x) {}
  } finally { lock.releaseLock(); }
  return { email: email, name: name, role: "GM", level: "Pending", ov: {} };
}
/* Developer sets (or resets) a user's password */
function setUserPw_(u, email, pw) {
  if (u.level !== "Developer") return { error: "forbidden" };
  email = String(email || "").trim().toLowerCase(); if (!users_()[email]) return { error: "not_registered" };
  if (!pwOk_(pw)) return { error: "weak_password" };
  setPw_(email, pw); return { ok: true };
}
/* sign-in switched off: take the name and role sent by the web app */
function noLoginUser_(x) {
  x = x || {}; const role = String(x.role || "");
  if (ROLES_ALL.indexOf(role) < 0) return { error: "bad_role" };
  const name = String(x.name || "").trim().slice(0, 60) || role;
  return { email: name + " (" + role + ")", name: name, role: role };
}
/* who may sign in: the user list in the web app (Settings › Access rights), the sheet "Users", and DEV_EMAILS.
   Rights inside the app follow the level ticked in Settings › Access rights. */
function users_() {
  const c = CacheService.getScriptCache(), hit = c.get("users_v1"); if (hit) { try { return JSON.parse(hit); } catch (x) {} }
  const o = {}, sh = SpreadsheetApp.getActive().getSheetByName("Users");
  if (sh) { const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      const email = String(v[i][0] || "").trim().toLowerCase(), role = String(v[i][2] || "").trim(), act = String(v[i][3]).trim().toLowerCase();
      if (!email || ROLES_ALL.indexOf(role) < 0 || ["false", "no", "0", "n"].indexOf(act) >= 0) continue;
      o[email] = { email: email, name: String(v[i][1] || "").trim() || email.split("@")[0], role: role };
    } }
  const d = dataSheet().getDataRange().getValues();
  for (let i = 1; i < d.length; i++) if (String(d[i][0]) === "G:SET") {
    let set = {}; try { set = JSON.parse(rowJson(d[i])); } catch (x) {}
    (set.users || []).forEach(u => { const email = String(u.email || "").trim().toLowerCase(); if (!email) return;
      o[email] = { email: email, name: String(u.name || "").trim() || email.split("@")[0], role: "GM", level: u.level || "", ov: u.ov || {}, denied: !!u.denied }; });
  }
  DEV_EMAILS.forEach(e => { const email = String(e).trim().toLowerCase(); o[email] = Object.assign({ name: email.split("@")[0] }, o[email] || {}, { email: email, role: "GM", level: "Developer" }); });
  Object.keys(BACKUP_LOGINS).forEach(k => { o[k] = { email: k, name: BACKUP_LOGINS[k], role: "GM", level: "Developer" }; });
  try { c.put("users_v1", JSON.stringify(o), 60); } catch (x) {}
  return o;
}

/* ---------- records ---------- */
function kindOf(key) { return key.indexOf("G:") === 0 ? key : key.slice(0, key.indexOf(":")); }
function pidOf(key) { return key.indexOf("G:") === 0 ? "" : key.slice(key.indexOf(":") + 1); }
function rowJson(r) { const n = +r[6] || 0, parts = []; for (let j = 0; j < n; j++) parts.push(String(r[7 + j]).slice(1)); return parts.join(""); }
/* may this person see contract value / cost? — the "fin" right ticked in Settings › Access rights (per person, else by level) */
const FIN_LEVELS = ["Admin", "CEO", "GM", "PM"];
function setOf_(v) { for (let i = 1; i < v.length; i++) if (String(v[i][0]) === "G:SET") { try { return JSON.parse(rowJson(v[i])); } catch (x) {} } return {}; }
function finOK_(u, set) {
  if (!u.level) return FIN.indexOf(u.role) >= 0;            // sheet "Users" without a level: by role
  if (u.level === "Developer") return true;
  if (u.ov && "fin" in u.ov) return !!u.ov.fin;
  const p = set && set.perms && Array.isArray(set.perms.fin) ? set.perms.fin : FIN_LEVELS;
  return p.indexOf(u.level) >= 0;
}
function stripFin(kind, obj, fin) {
  if (kind !== "P" || fin || !obj) return obj;
  const c = Object.assign({}, obj); FIN_FIELDS.forEach(f => delete c[f]); return c;
}
function dataSheet() { return SpreadsheetApp.getActive().getSheetByName("Data"); }

function load(u, since) {
  const now = Date.now(), v = dataSheet().getDataRange().getValues(), rows = [], keys = [], fin = finOK_(u, setOf_(v));
  for (let i = 1; i < v.length; i++) {
    const key = String(v[i][0] || ""); if (!key) continue;
    keys.push([key, +v[i][3] || 0]);
    if (since && +v[i][4] <= +since) continue;
    let obj = null; try { obj = JSON.parse(rowJson(v[i])); } catch (x) { continue; }
    rows.push({ key: key, ver: +v[i][3] || 0, obj: stripFin(kindOf(key), obj, fin) });
  }
  return { ok: true, user: u, now: now - 5000, rows: rows, keys: keys, folders: projectFolders_() };
}

/* save, then (when issues or a schedule changed) email GM about anything newly escalated */
function save(u, ops) {
  const r = save0_(u, ops);
  if (r && r.ok && (ops || []).some(op => /^(G:EXC|SCHED:)/.test(String(op.key)))) { try { gmScan_(); } catch (x) { try { SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), "(system)", "GM email failed: " + String(x && x.message || x).slice(0, 120), ""]); } catch (y) {} } }
  return r;
}
function save0_(u, ops) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const sh = dataSheet(), v = sh.getDataRange().getValues(), idx = {}, res = [], now = Date.now(), log = [];
    for (let i = 1; i < v.length; i++) if (v[i][0]) idx[String(v[i][0])] = i;
    const fin = finOK_(u, setOf_(v));
    const dropP = {}; ops.forEach(op => { if (op.obj == null && kindOf(op.key) === "P" && WRITE.P.indexOf(u.role) >= 0) dropP[pidOf(op.key)] = 1; });
    const del = [];
    ops.forEach(op => {
      const key = String(op.key || ""), kind = kindOf(key), pid = pidOf(key);
      if (!key || !WRITE[kind]) { res.push({ key: key, status: "bad_key" }); return; }
      const ok = WRITE[kind].indexOf(u.role) >= 0 || (op.obj == null && dropP[pid]);
      if (!ok) { res.push({ key: key, status: "forbidden" }); return; }
      const i = idx[key], cur = i ? (+v[i][3] || 0) : 0;
      if ((+op.ver || 0) !== cur) {
        let obj = null; if (i) { try { obj = stripFin(kind, JSON.parse(rowJson(v[i])), fin); } catch (x) {} }
        res.push({ key: key, status: "conflict", ver: cur, obj: obj }); return;
      }
      if (op.obj == null) {
        if (i) { del.push(i + 1); delete idx[key]; }
        res.push({ key: key, status: "ok", ver: 0 }); log.push([new Date(now), u.email, "delete", key]);
        if (kind === "P") { mirror_(pid, null, u, now); markFolderDeleted_(pid); }
        return;
      }
      let obj = op.obj;
      if (kind === "P" && !fin) {                                // keep the money fields this user cannot see
        let old = {}; if (i) { try { old = JSON.parse(rowJson(v[i])); } catch (x) {} }
        obj = Object.assign({}, obj); FIN_FIELDS.forEach(f => { if (f in old) obj[f] = old[f]; else delete obj[f]; });
      }
      const s = JSON.stringify(obj), parts = [];
      for (let p = 0; p < s.length; p += CHUNK) parts.push("~" + s.slice(p, p + CHUNK));
      const row = [key, kind, pid, cur + 1, now, u.email, parts.length].concat(parts);
      const oldW = i ? v[i].length : 0, w = Math.max(row.length, i ? 7 + (+v[i][6] || 0) : 0);
      while (row.length < w) row.push("");
      if (sh.getMaxColumns() < row.length) sh.insertColumnsAfter(sh.getMaxColumns(), row.length - sh.getMaxColumns());
      if (i) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else { sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]); }
      if (key === "G:SET") { try { CacheService.getScriptCache().remove("users_v1"); } catch (x) {} let old = {}; if (i) { try { old = JSON.parse(rowJson(v[i])); } catch (x) {} } inviteNew_(old.users, obj.users, u, log, now); }
      res.push({ key: key, status: "ok", ver: cur + 1 }); log.push([new Date(now), u.email, i ? "update" : "create", key]);
      if (kind === "P") { mirror_(pid, obj, u, now); try { projectFolder_(pid, obj.name); } catch (x) {} }
    });
    del.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
    if (log.length) { const lg = SpreadsheetApp.getActive().getSheetByName("Log"); lg.getRange(lg.getLastRow() + 1, 1, log.length, 4).setValues(log); }
    return { ok: true, results: res };
  } finally { lock.releaseLock(); }
}

/* ---------- email to GM-level users ----------
   Action Center issue that is Critical, or overdue more than "gmAfterDays" (Settings › Escalation), and
   schedule task updates with an issue / blocker or status Delay. Each item is emailed once (kept in Script property GM_SENT). */
const GM_LEVELS = ["GM"];
function todayTH_() { return Utilities.formatDate(new Date(), "Asia/Bangkok", "yyyy-MM-dd"); }
function dnum_(s) { return Math.floor(Date.parse(String(s).slice(0, 10) + "T00:00:00Z") / 864e5); }
function gmScan_() {
  const v = dataSheet().getDataRange().getValues(), td = todayTH_(), today = dnum_(td), proj = {}, sched = {};
  let set = {}, exc = [];
  for (let i = 1; i < v.length; i++) { const k = String(v[i][0]); let o = null;
    if (k === "G:SET" || k === "G:EXC" || k.indexOf("P:") === 0 || k.indexOf("SCHED:") === 0) { try { o = JSON.parse(rowJson(v[i])); } catch (x) { continue; } } else continue;
    if (k === "G:SET") set = o || {}; else if (k === "G:EXC") exc = o || []; else if (k.indexOf("P:") === 0) proj[k.slice(2)] = o || {}; else sched[k.slice(6)] = o || []; }
  const gmAfter = set.gmAfterDays != null && set.gmAfterDays !== "" ? +set.gmAfterDays : 3;
  const props = PropertiesService.getScriptProperties(); let sent = {}; try { sent = JSON.parse(props.getProperty("GM_SENT") || "{}"); } catch (x) {}
  const items = [];
  exc.forEach(e => { if (!e || e.status === "Closed") return; const od = e.due ? today - dnum_(e.due) : 0;
    const crit = e.sev === "Critical"; if (!crit && !(od > gmAfter)) return;
    const key = "x:" + e.id; if (sent[key]) return; const p = proj[e.p] || {};
    items.push({ key, line: "• [" + (crit ? "Critical" : "เลยกำหนด " + od + " วัน") + "] " + e.title + "\n   โครงการ: " + (p.name || "—") + " · ผู้รับผิดชอบ: " + (e.owner || "—") + " · กำหนด: " + (e.due || "—") + (od > 0 ? " (เลยมา " + od + " วัน)" : "") + (e.impact ? "\n   ผลกระทบ: " + e.impact : "") }); });
  Object.keys(sched).forEach(pid => { const p = proj[pid]; if (!p || p.status === "Done") return;
    (sched[pid] || []).forEach(t => { const L = (t && t.log) || []; if (!L.length || (+t.pct || 0) >= 100) return;
      const g = L.slice().sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0).pop();
      if (!g || today - dnum_(g.date) > 14 || g.status === "Complete") return; const bl = String(g.blocker || "").trim(); if (!bl && g.status !== "Delay") return;
      const key = "s:" + pid + ":" + t.id + ":" + g.date + ":" + (bl ? "b" : "d"); if (sent[key]) return;
      items.push({ key, line: "• [แผนงาน · " + (bl ? "มีปัญหา" : "ล่าช้า (Delay)") + "] " + t.name + "\n   โครงการ: " + p.name + " · อัปเดตวันที่ " + g.date + (g.by ? " · โดย " + g.by : "") + (bl ? "\n   ปัญหา: " + bl : "") }); }); });
  if (!items.length) return 0;
  const U = users_(), to = Object.keys(U).map(k => U[k]).filter(x => GM_LEVELS.indexOf(x.level) >= 0 && /@/.test(x.email || "")).map(x => x.email);
  if (!to.length) return 0;                       // nobody at GM level yet — they are emailed once someone is
  MailApp.sendEmail({ to: to.join(","), name: "McEnergy PCC", subject: "[McEnergy PCC] แจ้ง GM: " + items.length + " เรื่องต้องติดตาม",
    body: "เรื่องที่ส่งถึง GM\n\n" + items.map(x => x.line).join("\n\n") + "\n\nเปิดศูนย์ติดตามงาน: " + APP_URL + "#actions\n\n— McEnergy PCC (อีเมลอัตโนมัติ)" });
  items.forEach(x => { sent[x.key] = td; });
  Object.keys(sent).forEach(k => { if (today - dnum_(sent[k]) > 60) delete sent[k]; });   // keep the list short
  props.setProperty("GM_SENT", JSON.stringify(sent));
  SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), "(system)", "GM email: " + items.length + " item(s)", to.join(", ")]);
  return items.length;
}
/* daily check at 08:00 (issues that become overdue with nobody saving anything) — run installDailyGM() once from the editor */
function gmDaily() { gmScan_(); }
function installDailyGM() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "gmDaily").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("gmDaily").timeBased().everyDays(1).atHour(8).inTimezone("Asia/Bangkok").create();
  Logger.log("Daily GM check installed (08:00 Bangkok)");
}

/* run once from the editor after pasting this version: allows sending invitation emails */
function authorize() { Logger.log("Emails left today: " + MailApp.getRemainingDailyQuota()); }
/* a person added in Settings › Access rights with a new email gets an invitation (sent from the Gmail that owns this script) */
/* invitation email — a person added with an email (Settings › Access rights) gets one and can sign in straight away:
   their level is already set, so they do not wait for the Developer's approval */
const LV_TH = { Developer: "Developer", Admin: "Admin", CEO: "CEO", GM: "GM", PM: "PM", Engineer: "วิศวกร", Procurement: "จัดซื้อ", Viewer: "Viewer" };
function sendInvite_(e, name, lv, by) {
  const how = LOGIN_MODE === "none"
    ? "ไปที่ ตั้งค่า › ชื่อของคุณ แล้วกรอกชื่อ: " + name + "\nGo to Settings › Your name and type: " + name
    : "กดปุ่ม \"ลงชื่อเข้าใช้ด้วย Google\" แล้วเลือกบัญชี " + e + " (ใช้รหัสผ่านบัญชี Google ของคุณ) — เข้าใช้งานได้ทันที ไม่ต้องรออนุมัติ\n" +
      "Click \"Sign in with Google\" and choose " + e + " (your own Google password) — you can start right away.";
  MailApp.sendEmail({ to: e, subject: "เชิญเข้าใช้งาน McEnergy PCC / Invitation to McEnergy PCC", name: "McEnergy PCC",
    body: "สวัสดีคุณ " + (name || e) + "\n\nคุณได้รับเชิญเข้าใช้งาน McEnergy Project Control Center ระดับ " + (LV_TH[lv] || lv) +
          "\nYou are invited to McEnergy PCC (level " + lv + ").\n\nเปิดแอป / Open the app: " + APP_URL + "\n" + how + "\n\nเชิญโดย / Invited by: " + by });
}
function inviteNew_(oldL, newL, u, log, now) {
  const had = {}; (oldL || []).forEach(x => { const e = String(x.email || "").trim().toLowerCase(); if (e) had[e] = 1; });
  (newL || []).forEach(x => { const e = String(x.email || "").trim().toLowerCase();
    if (!e || had[e] || x.noInvite || x.level === "Pending" || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) return;
    try { sendInvite_(e, String(x.name || "").trim(), String(x.level || ""), u.name); log.push([new Date(now), u.email, "invite", e]); }
    catch (err) { log.push([new Date(now), u.email, "invite failed: " + String(err && err.message || err).slice(0, 120), e]); }
  });
}
/* @mention in a discussion: email each tagged person (only people in the user list, at most 10, link only to this app) */
function mention_(u, req) {
  const U = users_(), to = [];
  (req.emails || []).slice(0, 10).forEach(x => { const e = String(x || "").trim().toLowerCase(), t = U[e];
    if (t && t.level !== "Pending" && !t.denied && e !== String(u.email || "").toLowerCase() && to.indexOf(e) < 0 && /@/.test(e)) to.push(e); });
  if (!to.length) return { ok: true, sent: 0 };
  const text = String(req.text || "").slice(0, 2000), where = String(req.where || "").slice(0, 200);
  const link = String(req.link || "").indexOf(APP_URL) === 0 ? String(req.link) : APP_URL;
  try {
    to.forEach(e => MailApp.sendEmail({ to: e, name: "McEnergy PCC", subject: "[McEnergy PCC] " + u.name + " แท็กคุณ · " + where,
      body: "คุณ " + (U[e].name || e) + "\n\n" + u.name + " แท็กคุณใน " + where + ":\n\n“" + text + "”\n\nเปิดดู / Open: " + link + "\n\n— McEnergy PCC (อีเมลอัตโนมัติ)" }));
  } catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  try { SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), u.email, "mention", to.join(", ")]); } catch (x) {}
  return { ok: true, sent: to.length };
}
/* Developer: send the invitation again */
function invite_(u, email) {
  if (u.level !== "Developer") return { error: "forbidden" };
  const e = String(email || "").trim().toLowerCase(), x = users_()[e];
  if (!x || x.level === "Pending") return { error: "not_registered" };
  try { sendInvite_(e, x.name, x.level, u.name); }
  catch (err) { return { error: "mail_failed", detail: String(err && err.message || err).slice(0, 200) }; }
  try { SpreadsheetApp.getActive().getSheetByName("Log").appendRow([new Date(), u.email, "invite (sent again)", e]); } catch (x2) {}
  return { ok: true };
}

/* readable copy of the projects for people who open the spreadsheet */
function mirror_(pid, p, u, now) {
  const sh = SpreadsheetApp.getActive().getSheetByName("Projects"); if (!sh) return;
  const v = sh.getDataRange().getValues(); let r = 0;
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === pid) { r = i + 1; break; }
  if (!p) { if (r) sh.deleteRow(r); return; }
  const row = [pid, p.name || "", p.company || "", p.loc || "", p.status || "", p.pm || "", p.jobOwner || "", p.start || "", p.end || "",
    p.value == null ? "" : p.value, p.approved == null ? "" : p.approved, new Date(now), u.email].map(x => typeof x === "string" && /^[=+\-@]/.test(x) ? "'" + x : x);
  if (r) sh.getRange(r, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
}

/* ---------- files (Drive folder) ---------- */
function folder_() { return DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty("FOLDER_ID")); }
/* one folder per project inside "McEnergy PCC files", named after the project (renamed when the project is renamed) */
function folderName_(name, pid) { return String(name || "").trim().slice(0, 150) || ("Project " + pid); }
function projectName_(pid) {
  const sh = SpreadsheetApp.getActive().getSheetByName("Projects"); if (!sh) return "";
  const v = sh.getDataRange().getValues(); for (let i = 1; i < v.length; i++) if (String(v[i][0]) === pid) return String(v[i][1] || ""); return "";
}
function projectFolder_(pid, name) {
  if (!pid || pid === "_") return folder_();
  const props = PropertiesService.getScriptProperties(), k = "PF_" + pid, want = folderName_(name != null ? name : projectName_(pid), pid);
  const id = props.getProperty(k);
  if (id) { try { const f = DriveApp.getFolderById(id); if (name != null && f.getName() !== want) f.setName(want); return f; } catch (x) {} }
  const f = folder_().createFolder(want); f.setDescription("McEnergy PCC project " + pid); props.setProperty(k, f.getId()); return f;
}
function folderForKey_(key) {
  const pid = String(key || "").split(":")[1] || "";
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try { return projectFolder_(pid); } finally { lock.releaseLock(); }
}
function markFolderDeleted_(pid) {
  const id = PropertiesService.getScriptProperties().getProperty("PF_" + pid); if (!id) return;
  try { const f = DriveApp.getFolderById(id); if (f.getName().indexOf("(deleted) ") !== 0) f.setName("(deleted) " + f.getName()); } catch (x) {}
}
function projectFolders_() { const o = {}, p = PropertiesService.getScriptProperties().getProperties(); Object.keys(p).forEach(k => { if (k.indexOf("PF_") === 0) o[k.slice(3)] = p[k]; }); return o; }
/* file must be in "McEnergy PCC files" or in one of its project folders */
function ownFile_(id) {
  const f = DriveApp.getFileById(String(id)), root = folder_().getId(), it = f.getParents();
  while (it.hasNext()) { const p = it.next(); if (p.getId() === root) return f; const up = p.getParents(); while (up.hasNext()) if (up.next().getId() === root) return f; }
  throw new Error("file_not_in_pcc_folder");
}
/* run once from the editor: make a folder for every project and move files uploaded earlier into it */
function organizeFiles() {
  const v = dataSheet().getDataRange().getValues(); let moved = 0, made = 0;
  for (let i = 1; i < v.length; i++) {
    const key = String(v[i][0] || ""), kind = kindOf(key), pid = pidOf(key);
    if (kind === "P") { let o = {}; try { o = JSON.parse(rowJson(v[i])); } catch (x) {} projectFolder_(pid, o.name); made++; }
  }
  for (let i = 1; i < v.length; i++) {
    const key = String(v[i][0] || ""); if (kindOf(key) !== "ATT") continue;
    let o = {}; try { o = JSON.parse(rowJson(v[i])); } catch (x) { continue; }
    const dest = projectFolder_(pidOf(key));
    Object.keys(o).forEach(k => (o[k] || []).forEach(a => { if (!a.drive) return;
      try { const f = DriveApp.getFileById(a.drive); const it = f.getParents(); let inDest = false; while (it.hasNext()) if (it.next().getId() === dest.getId()) inDest = true;
        if (!inDest) { f.moveTo(dest); moved++; } } catch (x) {} }));
  }
  Logger.log("Project folders: " + made + " · files moved: " + moved);
}
function upload(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const bytes = Utilities.base64Decode(String(req.data || ""));
  if (bytes.length > MAX_FILE) return { error: "file_too_large" };
  const f = folderForKey_(req.key).createFile(Utilities.newBlob(bytes, req.mime || "application/octet-stream", String(req.name || "file")));
  f.setDescription("Uploaded by " + u.email + (req.key ? " · " + req.key : ""));
  return { ok: true, fileId: f.getId(), size: bytes.length };
}
/* large files: open a Drive resumable upload, then the web app sends 8 MB pieces through upChunk */
function upStart(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const size = +req.size || 0;
  if (size <= 0 || size > MAX_TOTAL) return { error: "file_too_large" };
  const meta = { name: String(req.name || "file"), parents: [folderForKey_(req.key).getId()], description: "Uploaded by " + u.email + (req.key ? " · " + req.key : "") };
  const r = UrlFetchApp.fetch("https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id", {
    method: "post", contentType: "application/json; charset=UTF-8", payload: JSON.stringify(meta), muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken(), "X-Upload-Content-Type": String(req.mime || "application/octet-stream"), "X-Upload-Content-Length": String(size) }
  });
  const h = r.getHeaders(), loc = h.Location || h.location;
  if (r.getResponseCode() !== 200 || !loc) return { error: "upload_start_failed", detail: r.getContentText().slice(0, 300) };
  return { ok: true, session: loc };
}
function upChunk(u, req) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const s = String(req.session || "");
  if (s.indexOf("https://www.googleapis.com/upload/drive/") !== 0) return { error: "bad_session" };
  const bytes = Utilities.base64Decode(String(req.data || "")), start = +req.start || 0, total = +req.total || 0;
  const r = UrlFetchApp.fetch(s, { method: "put", payload: bytes, contentType: "application/octet-stream", muteHttpExceptions: true, followRedirects: false,
    headers: { "Content-Range": "bytes " + start + "-" + (start + bytes.length - 1) + "/" + total } });
  const c = r.getResponseCode();
  if (c === 308) return { ok: true, done: false };
  if (c === 200 || c === 201) return { ok: true, done: true, fileId: JSON.parse(r.getContentText()).id };
  return { error: "upload_chunk_failed", code: c, detail: r.getContentText().slice(0, 300) };
}
/* small files in one piece; large files 8 MB at a time (the web app joins the pieces) */
function download(u, id, start) {
  const f = ownFile_(id), size = f.getSize();
  if (size <= RANGE) { const b = f.getBlob(); return { ok: true, name: f.getName(), mime: b.getContentType(), size: size, data: Utilities.base64Encode(b.getBytes()) }; }
  start = +start || 0; const end = Math.min(size, start + RANGE) - 1;
  const r = UrlFetchApp.fetch("https://www.googleapis.com/drive/v3/files/" + encodeURIComponent(f.getId()) + "?alt=media", {
    headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken(), Range: "bytes=" + start + "-" + end }, muteHttpExceptions: true });
  const c = r.getResponseCode();
  if (c !== 206 && c !== 200) return { error: "download_failed", code: c };
  return { ok: true, name: f.getName(), mime: f.getMimeType(), size: size, data: Utilities.base64Encode(r.getContent()) };
}
function renameFile(u, id, name) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  const n = String(name || "").trim().slice(0, 200); if (!n) return { error: "bad_name" };
  ownFile_(id).setName(n); return { ok: true };
}
function trash(u, id) {
  if (UPLOAD.indexOf(u.role) < 0) return { error: "forbidden" };
  ownFile_(id).setTrashed(true); return { ok: true };
}

/* =====================================================================
   Move everything to Microsoft 365 — run exportToM365() from the editor.
   Before: Script properties › NEW_API = https://mcenergy-pccio.vercel.app/api/pcc
                               MIGRATE_KEY = the same text as MIGRATE_KEY in Vercel (at least 16 characters)
   It stops by itself after about 5 minutes — just run it again; it carries on where it stopped.
   Progress is kept in the sheet "Migrate" (old Drive file id → new SharePoint id).
   ===================================================================== */
function exportToM365() {
  const P = PropertiesService.getScriptProperties(), api = P.getProperty("NEW_API"), mk = P.getProperty("MIGRATE_KEY");
  if (!api || !mk) throw new Error("Set NEW_API and MIGRATE_KEY in Script properties first");
  const t0 = Date.now(), ss = SpreadsheetApp.getActive();
  const post = o => { const r = UrlFetchApp.fetch(api, { method: "post", contentType: "text/plain", muteHttpExceptions: true, payload: JSON.stringify(Object.assign({ action: "import", migrateKey: mk }, o)) });
    let j = {}; try { j = JSON.parse(r.getContentText()); } catch (x) { throw new Error("new API answered " + r.getResponseCode() + ": " + r.getContentText().slice(0, 200)); }
    if (j.error) throw new Error("new API: " + j.error); return j; };
  let mg = ss.getSheetByName("Migrate"); if (!mg) { mg = ss.insertSheet("Migrate"); mg.appendRow(["old id", "new id", "note", "time"]); }
  const done = {}, mv = mg.getDataRange().getValues(); let rowsDone = false;
  for (let i = 1; i < mv.length; i++) { if (mv[i][0] === "#rows") rowsDone = true; else if (mv[i][1]) done[mv[i][0]] = mv[i][1]; }
  const v = dataSheet().getDataRange().getValues();
  /* 1. all records + passwords (once) */
  if (!rowsDone) {
    let batch = [], size = 0, n = 0;
    const flush = () => { if (batch.length) { post({ op: "rows", rows: batch }); n += batch.length; } batch = []; size = 0; };
    for (let i = 1; i < v.length; i++) { const key = String(v[i][0] || ""); if (!key) continue; let obj; try { obj = JSON.parse(rowJson(v[i])); } catch (x) { continue; }
      const s = JSON.stringify(obj).length; if (batch.length && size + s > 2500000) flush(); batch.push({ key: key, ver: +v[i][3] || 1, by: String(v[i][5] || ""), obj: obj }); size += s; }
    flush();
    const pw = {}, all = P.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf("PW_") === 0) pw[k.slice(3)] = all[k]; });
    if (Object.keys(pw).length) post({ op: "pw", pw: pw });
    mg.appendRow(["#rows", n, "records moved", new Date()]); Logger.log("Records moved: " + n);
  }
  /* 2. files, one by one, in 5 MB pieces straight into SharePoint */
  const todo = [];
  for (let i = 1; i < v.length; i++) { const key = String(v[i][0] || ""); if (kindOf(key) !== "ATT") continue; let o = {}; try { o = JSON.parse(rowJson(v[i])); } catch (x) { continue; }
    Object.keys(o).forEach(k => (o[k] || []).forEach(a => { if (a && a.drive && !done[a.drive] && !todo.some(t => t.id === a.drive)) todo.push({ attKey: k, id: a.drive }); })); }
  let moved = 0, failed = 0;
  for (const t of todo) {
    if (Date.now() - t0 > 300000) { Logger.log("Stopped for time — " + (todo.length - moved - failed) + " files left. Run exportToM365() again."); return; }
    try {
      const f = DriveApp.getFileById(t.id), size = f.getSize(); if (!size) throw new Error("empty file");
      const s = post({ op: "fileStart", attKey: t.attKey, name: f.getName() }), CH = 5242880; let res = null;
      for (let at = 0; at < size; at += CH) { const end = Math.min(size, at + CH) - 1;
        const part = size <= CH ? f.getBlob().getBytes() : UrlFetchApp.fetch("https://www.googleapis.com/drive/v3/files/" + encodeURIComponent(t.id) + "?alt=media", { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken(), Range: "bytes=" + at + "-" + end } }).getContent();
        res = UrlFetchApp.fetch(s.uploadUrl, { method: "put", payload: part, contentType: "application/octet-stream", muteHttpExceptions: true, headers: { "Content-Range": "bytes " + at + "-" + (at + part.length - 1) + "/" + size } });
        if ([200, 201, 202].indexOf(res.getResponseCode()) < 0) throw new Error("upload " + res.getResponseCode() + " " + res.getContentText().slice(0, 150)); }
      const nid = JSON.parse(res.getContentText()).id; done[t.id] = nid; mg.appendRow([t.id, nid, f.getName(), new Date()]); moved++;
    } catch (e) { mg.appendRow([t.id, "", "failed: " + String(e && e.message || e).slice(0, 150), new Date()]); failed++; }
  }
  /* 3. point every file list at the new SharePoint files */
  const r = post({ op: "map", map: done });
  mg.appendRow(["#done", r.changed, "file links switched", new Date()]);
  Logger.log("Done. Files moved now: " + moved + " · failed: " + failed + " · links switched: " + r.changed + ". Check the sheet Migrate for failed files.");
}
