// AI Prompt Assistant POC – type a request, the AI turns it into a search or a draft record, the user checks and confirms.
// For test tenants and fictitious data only. Listens on this computer only (127.0.0.1).
"use strict";
const http = require("http");
const fs = require("fs");
const path = require("path");
const plan = require("./lib/plan");
const rules = require("./lib/rules");
const { createSim } = require("./lib/sim");
const { createAiHub } = require("./lib/aihub");
const { createLive } = require("./lib/live");
const { merge } = require("./lib/merge");

const PORT = Number(process.env.PORT || 8091);
const PUBLIC = path.join(__dirname, "public");
const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8" };
const ALLOWED_HOSTS = new Set([`localhost:${PORT}`, `127.0.0.1:${PORT}`, ...String(process.env.ALLOW_HOST || "").split(",").filter(Boolean)]);

function buildApp(env = process.env, deps = {}) {
  const backends = { simulated: createSim() };
  if (env.SCV2_URL && env.SCV2_USER && env.SCV2_PASSWORD)
    backends.live = (deps.createLive || createLive)({ base: env.SCV2_URL.replace(/\/+$/, ""), user: env.SCV2_USER, password: env.SCV2_PASSWORD, fetch: deps.fetch });
  let ai = null, aiError = "";
  if (env.AICORE_SERVICE_KEY_FILE) {
    try {
      const key = JSON.parse(fs.readFileSync(env.AICORE_SERVICE_KEY_FILE, "utf8"));
      ai = (deps.createAiHub || createAiHub)({ key, resourceGroup: env.AICORE_RESOURCE_GROUP || "default", model: env.AICORE_MODEL || "gpt-4o-mini",
        masking: env.AICORE_MASKING !== "off", deploymentUrl: env.AICORE_DEPLOYMENT_URL || "", fetch: deps.fetch });
    } catch (e) { aiError = `AI Hub service key could not be read: ${e.message}`; }
  }
  const backend = (mode) => {
    const b = backends[mode === "live" ? "live" : "simulated"];
    if (!b) throw Object.assign(new Error("Test tenant mode is not started. Use start-live.cmd."), { status: 400 });
    return b;
  };

  const routes = {
    "GET /api/status": async () => ({
      modes: Object.keys(backends),
      ai: ai ? { provider: "SAP Generative AI Hub (orchestration)", model: ai.model, masking: ai.masking } : { provider: "Offline rules (no AI)", error: aiError || undefined },
      caseTypes: plan.CASE_TYPE_NAME,
    }),
    "POST /api/interpret": async (b) => {
      const prompt = plan.clean(b.prompt, 500);
      if (!prompt) throw Object.assign(new Error("Type a request first."), { status: 400 });
      if (ai) {
        try {
          const raw = await ai.interpret(prompt);
          return { plan: plan.validate(merge(raw, prompt)), engine: `AI Hub – ${ai.model}${ai.masking ? ", personal data masked" : ""}` };
        } catch (e) {
          const p = plan.validate(rules.interpret(prompt));
          return { plan: p, engine: "Offline rules", warning: `AI Hub not used: ${e.message}` };
        }
      }
      return { plan: plan.validate(rules.interpret(prompt)), engine: "Offline rules" };
    },
    "POST /api/search": async (b) => {
      const p = plan.validate({ ...b.plan, intent: "search" });
      const results = await backend(b.mode).search(p);
      return { plan: p, results: results.slice(0, 50), count: results.length };
    },
    "POST /api/check": async (b) => {
      const p = plan.validate({ intent: "create", entity: b.entity, create: b.fields });
      return { plan: p, duplicates: p.missing.length ? [] : await backend(b.mode).duplicates(p.entity, p.create) };
    },
    "POST /api/create": async (b) => {
      const p = plan.validate({ intent: "create", entity: b.entity, create: b.fields });
      if (p.missing.length) throw Object.assign(new Error(`Missing: ${p.missing.join(", ")}`), { status: 400 });
      if (b.confirmed !== true) throw Object.assign(new Error("Creation needs the user's confirmation."), { status: 400 });
      const be = backend(b.mode);
      const dup = await be.duplicates(p.entity, p.create);
      if (dup.length && b.acceptDuplicates !== true) return { duplicates: dup, created: null };
      return { created: await be.create(p.entity, p.create), entity: p.entity };
    },
  };

  return async function handle(req, res) {
    const send = (code, body, type = "application/json; charset=utf-8") => {
      res.writeHead(code, { "Content-Type": type, "X-Content-Type-Options": "nosniff", "Cache-Control": "no-store",
        "Content-Security-Policy": "default-src 'self'; frame-ancestors 'self' https://*.crm.cloud.sap https://*.ondemand.com" });
      res.end(typeof body === "string" ? body : JSON.stringify(body));
    };
    if (!ALLOWED_HOSTS.has(req.headers.host)) return send(403, { error: "Host not allowed." });
    const url = new URL(req.url, "http://x");
    const key = `${req.method} ${url.pathname}`;
    if (routes[key]) {
      if (req.method === "POST" && req.headers["x-poc"] !== "1") return send(403, { error: "Missing request header." });
      let data = "";
      try {
        for await (const chunk of req) { data += chunk; if (data.length > 20000) throw Object.assign(new Error("Request too large."), { status: 413 }); }
        const out = await routes[key](data ? JSON.parse(data) : {});
        return send(200, out);
      } catch (e) {
        return send(e.status || 500, { error: e.message });
      }
    }
    if (req.method !== "GET") return send(405, { error: "Not allowed." });
    const file = path.join(PUBLIC, url.pathname === "/" ? "index.html" : path.normalize(url.pathname).replace(/^([\\/])+/, ""));
    if (!file.startsWith(PUBLIC) || !TYPES[path.extname(file)] || !fs.existsSync(file)) return send(404, "Not found", "text/plain");
    return send(200, fs.readFileSync(file, "utf8"), TYPES[path.extname(file)]);
  };
}

if (require.main === module) {
  const handle = buildApp();
  http.createServer(handle).listen(PORT, "127.0.0.1", () => console.log(`AI Prompt Assistant POC: http://localhost:${PORT}  (Ctrl+C to stop)`));
}
module.exports = { buildApp };
