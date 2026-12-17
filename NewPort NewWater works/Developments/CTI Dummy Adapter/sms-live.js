// Creates the case and the SMS interaction in a real SAP Service Cloud V2 test tenant.
// Paths and fields: SAP Business Accelerator Hub, Case, Interaction Chat, Hyper Notes, Individual Customer and Account Service (17 December 2026).
const { createService } = require("./public/sms-service.js");

const CASE_OBJECT = "2886"; // SAP object type of a case. Check in the tenant: the specification lists the code, but not its name
const escapeHtml = (t) => t.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
const last10 = (t) => String(t || "").replace(/\D/g, "").slice(-10);

function createLive({ base, user, password, fetch: call = fetch }) {
  const root = base + "/sap/c4c/api/v1/", auth = "Basic " + Buffer.from(`${user}:${password}`).toString("base64");
  const sap = async (method, path, body) => {
    const r = await call(root + path, { method, headers: { Authorization: auth, Accept: "application/json", ...(body && { "Content-Type": "application/json" }) }, body: body && JSON.stringify(body), redirect: "error", signal: AbortSignal.timeout(20000) });
    const text = await r.text(); let data = {};
    try { data = JSON.parse(text); } catch { /* error page instead of JSON */ }
    if (!r.ok) throw Object.assign(new Error(`${method} ${path.split("?")[0]}: ${r.status} ${data.error?.message || r.statusText}`), { status: r.status });
    return data.value ?? data;
  };

  // The same number can be saved with or without +1 and spaces: search, then compare the last 10 digits.
  async function findCustomers(number) {
    const found = new Map();
    for (const [path, kind] of [["individual-customer-service/individualCustomers", "individualCustomer"], ["account-service/accounts", "account"]])
      for (const term of [number, last10(number)])
        for (const c of await sap("GET", `${path}?$top=50&$search=${encodeURIComponent(term)}`)) {
          const numbers = [c.defaultCommunication, ...(c.addresses || [])].flatMap((x) => (x ? [x.phoneFormattedNumber, x.mobileFormattedNumber] : []));
          if (numbers.some((n) => last10(n) === last10(number))) found.set(c.id, { id: c.id, kind, bp: c.displayId, name: c.formattedName || c.name || c.displayId, phone: number });
        }
    return [...found.values()];
  }

  const service = createService();
  let types = [], priorities = [], line = Promise.resolve();
  const start = async () => {
    priorities = await sap("GET", "case-service/priorities");
    types = (await sap("GET", "case-type-service/caseTypes?$top=100")).map((t) => ({ code: t.code ?? t.caseType, name: t.description || t.name || "" })).filter((t) => t.code);
    return types;
  };

  async function save(result, msg, fallbackType) {
    const c = result.case, created = result.action === "created", link = c.customer ? { [c.customer.kind]: { id: c.customer.id } } : {};
    const text = c.messages.at(-1).text;
    if (created) {
      const type = types.find((t) => t.code === c.type)?.code || fallbackType;
      if (!type) throw new Error("Select a case type first.");
      const priority = priorities.find((p) => String(p.description).toLowerCase().includes(c.priority.toLowerCase()))?.code;
      const note = await sap("POST", "note-service/notes", { htmlContent: `<p>SMS from ${escapeHtml(msg.from)}</p><p>${escapeHtml(text)}</p>` });
      const saved = await sap("POST", "case-service/cases", { subject: c.subject, caseType: type, ...(priority && { priority }), description: { noteId: note.id }, ...link });
      const local = String(c.number), number = saved.displayId || saved.id;
      Object.assign(c, { number, sapId: saved.id, type });
      result.steps = result.steps.map((s) => s.replace(`Case ${local} `, `Case ${number} `));
      if (result.reply) result.reply = result.reply.replace(local, number);
    }
    // The case exists now. A problem with the interaction must not create a second case, so it is only reported.
    const chat = { subject: c.subject, direction: "INBOUND", phoneNumber: msg.from, channel: "SMS", startDateTime: new Date().toISOString(), transcript: `${msg.from} : ${text}`, ...link, relatedObjects: [{ objectId: c.sapId, type: CASE_OBJECT }] };
    try {
      try { await sap("POST", "chat-service/chats", chat); }
      catch (e) { if (e.status !== 400) throw e; delete chat.channel; await sap("POST", "chat-service/chats", chat); }
      result.steps.push("The SMS was saved as an interaction and linked to the case.");
    } catch (e) { result.steps.push("The SMS interaction was NOT saved. " + e.message); }
  }

  // One message after the other, so that two quick messages do not create two cases.
  const receive = (msg, fallbackType) => (line = line.catch(() => {}).then(async () => {
    const open = service.cases.filter((c) => c.from === msg.from && c.status !== "Closed").at(-1);
    if (open) { const c = await sap("GET", "case-service/cases/" + open.sapId); if (/clos|complet/i.test(c.lifeCycleStatus || "")) open.status = "Closed"; }
    const result = service.receive(msg, Date.now(), await findCustomers(msg.from));
    if (["created", "added"].includes(result.action)) {
      try { await save(result, msg, fallbackType); } catch (e) { service.undo(msg.id); throw e; }
    }
    return result;
  }));

  // Web part. Returns true if the request was answered here.
  function handle(req, res, port) {
    if (!req.url.startsWith("/api/")) return false;
    const send = (status, data) => { res.writeHead(status, { "Content-Type": "application/json", "Cache-Control": "no-store" }); res.end(JSON.stringify(data)); return true; };
    const own = `localhost:${port}`;
    if (req.headers.host !== own || (req.headers.origin && req.headers.origin !== "http://" + own) || ["cross-site", "same-site"].includes(req.headers["sec-fetch-site"])) return send(403, { error: "Only for this computer" });
    if (req.method === "GET" && req.url === "/api/info") { start().then((t) => send(200, { tenant: base, types: t }), (e) => send(502, { error: e.message })); return true; }
    if (req.method !== "POST" || req.url !== "/api/sms" || req.headers["content-type"] !== "application/json") return send(404, { error: "Not found" });
    let raw = "";
    req.on("data", (d) => { raw += d; if (raw.length > 10000) req.destroy(); });
    req.on("end", () => {
      let m; try { m = JSON.parse(raw); } catch { return send(400, { error: "No valid message" }); }
      if (!/^\+\d{8,15}$/.test(m.from) || typeof m.id !== "string" || typeof m.body !== "string" || m.body.length > 1600) return send(400, { error: "No valid message" });
      receive({ id: m.id, from: m.from, body: m.body, pictures: Number(m.pictures) || 0 }, String(m.caseType || "")).then((result) => send(200, { result, cases: service.cases }), (e) => send(502, { error: e.message }));
    });
    return true;
  }
  return { tenant: base, start, receive, findCustomers, handle, service };
}

function fromEnvironment() {
  const url = new URL(process.env.SCV2_URL);
  if (url.protocol !== "https:" || !/\.crm\.cloud\.sap$/i.test(url.hostname)) throw new Error("SCV2_URL must be https://<tenant>.crm.cloud.sap");
  return createLive({ base: url.origin, user: process.env.SCV2_USER, password: process.env.SCV2_PASSWORD });
}
module.exports = { createLive, fromEnvironment };
