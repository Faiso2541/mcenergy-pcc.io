/* daily GM check (Vercel Cron, 08:00 Bangkok = 01:00 UTC) — issues that become overdue with nobody saving anything */
"use strict";
const { gmScan_ } = require("../lib/core");
module.exports = async (req, res) => {
  const want = process.env.CRON_SECRET; res.setHeader("Content-Type", "application/json");
  if (want && req.headers.authorization !== "Bearer " + want) { res.statusCode = 401; res.end('{"error":"auth"}'); return; }
  try { const n = await gmScan_(); res.statusCode = 200; res.end(JSON.stringify({ ok: true, sent: n })); }
  catch (x) { res.statusCode = 500; res.end(JSON.stringify({ error: String(x && x.message || x) })); }
};
