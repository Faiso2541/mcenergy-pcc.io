/* McEnergy PCC API (Microsoft 365) — POST JSON {action, token, …}; same answers as the old Apps Script */
"use strict";
const { handle } = require("../lib/core");
async function body(req) {
  if (req.body && typeof req.body === "object" && !Buffer.isBuffer(req.body)) {
    if (req.body.action) return req.body;
    const k = Object.keys(req.body); if (k.length === 1 && /^\s*\{/.test(k[0])) return JSON.parse(k[0]);   // JSON sent as a form by a tool
    return req.body; }
  let s = typeof req.body === "string" ? req.body : Buffer.isBuffer(req.body) ? req.body.toString("utf8") : null;
  if (s == null) { s = await new Promise((ok, no) => { let d = ""; req.setEncoding("utf8"); req.on("data", c => d += c); req.on("end", () => ok(d)); req.on("error", no); }); }
  return JSON.parse(s || "{}");
}
module.exports = async (req, res) => {
  res.setHeader("Content-Type", "application/json; charset=utf-8");
  res.setHeader("Cache-Control", "no-store");
  if (req.method === "GET") { res.statusCode = 200; res.end(JSON.stringify({ ok: true, app: "McEnergy PCC API", version: "2.0.0", store: "Microsoft 365" })); return; }
  if (req.method !== "POST") { res.statusCode = 405; res.end(JSON.stringify({ error: "method" })); return; }
  let out;
  try { const b = await body(req); out = await handle(b); }
  catch (x) { console.error("pcc", x && x.stack || x); out = { error: String(x && x.message || x).slice(0, 300) }; }
  res.statusCode = 200; res.end(JSON.stringify(out));
};
