/* Microsoft Graph helpers for the PCC backend (app-only token: client credentials).
   Settings come from Vercel Environment Variables — the secret is never written in the code. */
"use strict";
const crypto = require("crypto");

const CFG = {
  TENANT: process.env.MS_TENANT || "dc78cbfe-0f5d-4dde-b0b9-3cb2eac7a482",
  CLIENT_ID: process.env.MS_CLIENT_ID || "9c4def46-f002-4c69-9783-c2c4d12f4979",
  SECRET: process.env.MS_CLIENT_SECRET || "",
  SITE: process.env.SP_SITE || "",                 // e.g. https://contoso.sharepoint.com/sites/McEnergyPCC
  MAIL_FROM: process.env.MAIL_FROM || "",          // mailbox the alerts are sent from
  GRAPH: process.env.GRAPH_BASE || "https://graph.microsoft.com/v1.0",
  LOGIN: process.env.LOGIN_BASE || "https://login.microsoftonline.com",
  ROOT: "PCC"                                      // top folder in the site's Documents library
};

let TOK = { t: "", exp: 0 };
async function appToken() {
  if (TOK.t && TOK.exp > Date.now() + 60000) return TOK.t;
  if (!CFG.SECRET) throw new Error("server_not_configured");
  const r = await fetch(CFG.LOGIN + "/" + CFG.TENANT + "/oauth2/v2.0/token", {
    method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ client_id: CFG.CLIENT_ID, client_secret: CFG.SECRET, grant_type: "client_credentials", scope: "https://graph.microsoft.com/.default" })
  });
  const j = await r.json().catch(() => ({}));
  if (!j.access_token) throw new Error("graph_token_failed: " + String(j.error_description || j.error || r.status).split("\n")[0].slice(0, 160));
  TOK = { t: j.access_token, exp: Date.now() + (+j.expires_in || 3600) * 1000 };
  return TOK.t;
}

/* one Graph call; returns {status, headers, json, buf} — throws on statuses not listed in ok */
async function g(path, o = {}) {
  const url = /^https?:/.test(path) ? path : CFG.GRAPH + path;
  const h = Object.assign({}, o.headers || {});
  if (!o.noAuth) h.Authorization = "Bearer " + await appToken();
  let body = o.body;
  if (body != null && !(body instanceof Buffer) && !(body instanceof Uint8Array) && typeof body !== "string") { body = JSON.stringify(body); h["Content-Type"] = "application/json"; }
  for (let attempt = 0; ; attempt++) {
    const r = await fetch(url, { method: o.method || "GET", headers: h, body, redirect: "follow" });
    if ((r.status === 429 || r.status === 503 || r.status === 504) && attempt < 3) {          // throttled: wait as told
      const w = Math.min(8, +(r.headers.get("retry-after") || (attempt + 1))) * 1000; await new Promise(z => setTimeout(z, w)); continue; }
    const ok = o.ok || [200, 201, 202, 204];
    const res = { status: r.status, headers: r.headers };
    if (o.raw) res.buf = Buffer.from(await r.arrayBuffer());
    else { const t = await r.text(); try { res.json = t ? JSON.parse(t) : {}; } catch (x) { res.json = { text: t }; } }
    if (ok.indexOf(r.status) < 0) { const e = new Error("graph_" + r.status + ": " + ((res.json && res.json.error && (res.json.error.code + " " + (res.json.error.message || ""))) || "").slice(0, 200)); e.status = r.status; e.res = res; throw e; }
    return res;
  }
}

/* site + Documents library */
let SITE = null;
async function drive() {
  if (SITE) return SITE;
  if (!CFG.SITE) throw new Error("server_not_configured");
  const u = new URL(CFG.SITE), path = u.pathname.replace(/\/+$/, "");
  const s = (await g("/sites/" + u.hostname + ":" + path)).json;
  const d = (await g("/sites/" + s.id + "/drive?$select=id,webUrl")).json;
  SITE = { site: s.id, drive: d.id, base: "/drives/" + d.id };
  return SITE;
}
const segs = p => String(p).split("/").filter(Boolean).map(encodeURIComponent).join("/");
async function itemPath(p) { const D = await drive(); return D.base + "/root:/" + segs(p); }

/* folders are made on demand and remembered for this warm instance */
const MADE = {};
async function ensureFolder(p) {
  if (MADE[p]) return MADE[p];
  const D = await drive();
  try { MADE[p] = (await g(await itemPath(p) + "?$select=id,webUrl")).json; return MADE[p]; }
  catch (e) { if (e.status !== 404) throw e; }
  const parts = p.split("/").filter(Boolean), name = parts.pop(), parent = parts.join("/");
  const at = parent ? (await ensureFolder(parent), await itemPath(parent) + ":/children") : D.base + "/root/children";
  try { MADE[p] = (await g(at, { method: "POST", body: { name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" } })).json; }
  catch (e) { if (e.status !== 409) throw e; MADE[p] = (await g(await itemPath(p) + "?$select=id,webUrl")).json; }
  return MADE[p];
}

/* JSON files: read (with eTag) / write (optionally only if unchanged) */
async function readJson(p) {
  try {
    const m = (await g(await itemPath(p) + "?$select=id,eTag,size,lastModifiedDateTime")).json;
    const c = await g(await itemPath(p) + ":/content", { raw: true });
    let obj = null; try { obj = JSON.parse(c.buf.toString("utf8")); } catch (x) {}
    return { id: m.id, eTag: m.eTag, obj };
  } catch (e) { if (e.status === 404) return { id: null, eTag: null, obj: null }; throw e; }
}
async function writeJson(p, obj, eTag) {
  const dir = p.slice(0, p.lastIndexOf("/")); if (dir) await ensureFolder(dir);   // folders are not made by an upload
  const buf = Buffer.from(JSON.stringify(obj), "utf8"), h = { "Content-Type": "application/json" };
  if (eTag) h["If-Match"] = eTag;
  if (buf.length <= 3.5 * 1024 * 1024) return (await g(await itemPath(p) + ":/content", { method: "PUT", body: buf, headers: h })).json;
  /* large: upload session (the eTag check is made when the session opens) */
  const s = (await g(await itemPath(p) + ":/createUploadSession", { method: "POST", body: { item: { "@microsoft.graph.conflictBehavior": "replace" } }, headers: eTag ? { "If-Match": eTag } : {} })).json;
  const CH = 10 * 327680; let last = null;
  for (let st = 0; st < buf.length; st += CH) { const part = buf.subarray(st, Math.min(buf.length, st + CH));
    last = await g(s.uploadUrl, { method: "PUT", noAuth: true, body: part, headers: { "Content-Range": "bytes " + st + "-" + (st + part.length - 1) + "/" + buf.length } }); }
  return last.json;
}
async function delPath(p) { try { await g(await itemPath(p), { method: "DELETE" }); } catch (e) { if (e.status !== 404) throw e; } }

/* email from the alerts mailbox */
async function sendMail(to, subject, text) {
  if (!CFG.MAIL_FROM) throw new Error("mail_not_configured");
  const list = (Array.isArray(to) ? to : String(to).split(",")).map(x => String(x).trim()).filter(Boolean);
  if (!list.length) return;
  await g("/users/" + encodeURIComponent(CFG.MAIL_FROM) + "/sendMail", { method: "POST", body: {
    message: { subject, body: { contentType: "Text", content: text }, toRecipients: list.map(a => ({ emailAddress: { address: a } })) }, saveToSentItems: false } });
}

const hmac = (k, v) => crypto.createHmac("sha256", k).update(v).digest();
module.exports = { CFG, g, drive, itemPath, ensureFolder, readJson, writeJson, delPath, sendMail, segs, hmac, appToken, _reset: () => { TOK = { t: "", exp: 0 }; SITE = null; Object.keys(MADE).forEach(k => delete MADE[k]); } };
