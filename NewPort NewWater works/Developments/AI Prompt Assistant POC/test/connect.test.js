"use strict";
// AI Hub and live-tenant modules against a fake network: checks the requests we send and how answers are read.
const test = require("node:test");
const assert = require("node:assert");
const plan = require("../lib/plan");
const { createAiHub } = require("../lib/aihub");
const { merge } = require("../lib/merge");
const { createLive } = require("../lib/live");
const { buildApp } = require("../server");

const KEY = { clientid: "cid", clientsecret: "sec", url: "https://sub.authentication.example.com", serviceurls: { AI_API_URL: "https://api.ai.example.com" } };
const reply = (status, body) => ({ ok: status < 300, status, statusText: "x", text: async () => JSON.stringify(body) });

function fakeAiCore(answer) {
  const calls = [];
  const f = async (url, opts) => {
    calls.push({ url, opts });
    if (url.endsWith("/oauth/token")) return reply(200, { access_token: "T", expires_in: 3600 });
    if (url.includes("/v2/lm/deployments")) return reply(200, { count: 1, resources: [{ id: "d1", status: "RUNNING", deploymentUrl: "https://api.ai.example.com/v2/inference/deployments/d1" }] });
    if (url.endsWith("/v2/completion")) return typeof answer === "function" ? answer() : reply(200, { request_id: "r", final_result: { choices: [{ index: 0, message: { role: "assistant", content: JSON.stringify(answer) } }] } });
    return reply(404, {});
  };
  return { f, calls };
}

test("AI Hub: token, deployment lookup and v2 completion request with masking", async () => {
  const { f, calls } = fakeAiCore({ intent: "search", entity: "case", search: { caseType: "ZHBL", customerName: "Smith" } });
  const ai = createAiHub({ key: KEY, resourceGroup: "nnww", fetch: f });
  const raw = await ai.interpret("open high bill cases for Smith");
  assert.deepStrictEqual(raw.search, { caseType: "ZHBL", customerName: "Smith" });
  assert.strictEqual(calls[0].opts.headers.Authorization, "Basic " + Buffer.from("cid:sec").toString("base64"));
  assert.strictEqual(calls[0].opts.body, "grant_type=client_credentials");
  assert.match(calls[1].url, /\/v2\/lm\/deployments\?scenarioId=orchestration&status=RUNNING$/);
  assert.strictEqual(calls[1].opts.headers["AI-Resource-Group"], "nnww");
  const c = calls[2];
  assert.strictEqual(c.url, "https://api.ai.example.com/v2/inference/deployments/d1/v2/completion");
  assert.strictEqual(c.opts.headers.Authorization, "Bearer T");
  const body = JSON.parse(c.opts.body);
  assert.strictEqual(body.placeholder_values.request, "open high bill cases for Smith");
  assert.strictEqual(body.config.modules.prompt_templating.model.name, "gpt-4o-mini");
  assert.deepStrictEqual(body.config.modules.prompt_templating.prompt.response_format, { type: "json_object" });
  assert.match(body.config.modules.prompt_templating.prompt.template[1].content, /\{\{\?request\}\}/);
  const m = body.config.modules.masking.providers[0];
  assert.deepStrictEqual([m.type, m.method, m.entities.map((e) => e.type)], ["sap_data_privacy_integration", "pseudonymization", ["profile-person", "profile-email", "profile-phone", "profile-address"]]);
  await ai.interpret("again");                       // token and deployment are reused
  assert.strictEqual(calls.length, 4);
});

test("AI Hub: masking can be switched off; errors carry SAP's message", async () => {
  const { f } = fakeAiCore(() => reply(400, { error: { code: 400, message: "Model gpt-x not found", location: "LLM Module" } }));
  const ai = createAiHub({ key: { credentials: KEY }, masking: false, fetch: f });
  assert.strictEqual(ai.body("x").config.modules.masking, undefined);
  await assert.rejects(ai.interpret("x"), /HTTP 400 – Model gpt-x not found \(LLM Module\)/);
});

test("merge: splits an unmasked full name and address, fills gaps from rules", () => {
  const prompt = "new residential customer Jane Sample, 45 Oak Ave Newport News 23607, 757-555-0199";
  const ai = { intent: "create", entity: "individualCustomer", create: { givenName: "Jane Sample", street: "45 Oak Ave, Newport News 23607" } };
  const p = plan.validate(merge(ai, prompt));
  assert.deepStrictEqual([p.create.givenName, p.create.familyName, p.create.street, p.create.city, p.create.postalCode, p.create.phone],
    ["Jane", "Sample", "45 Oak Ave", "Newport News", "23607", "+1 757 555 0199"]);
});

test("server: AI answer used when AI Hub works, offline rules when it fails", async () => {
  const run = async (answer) => {
    const { f } = fakeAiCore(answer);
    const fs = require("fs"), os = require("os"), path = require("path");
    const keyFile = path.join(os.tmpdir(), `aikey-${process.pid}.json`); fs.writeFileSync(keyFile, JSON.stringify(KEY));
    const handle = buildApp({ AICORE_SERVICE_KEY_FILE: keyFile }, { fetch: f });
    fs.unlinkSync(keyFile);
    return call(handle, "POST", "/api/interpret", { prompt: "brown water cases in Hampton" });
  };
  const ok = await run({ intent: "search", entity: "case", search: { caseType: "ZWQL", city: "Hampton" } });
  assert.match(ok.engine, /AI Hub – gpt-4o-mini, personal data masked/);
  assert.strictEqual(ok.plan.search.caseType, "ZWQL");
  const bad = await run(() => reply(503, {}));
  assert.strictEqual(bad.engine, "Offline rules");
  assert.match(bad.warning, /HTTP 503/);
  assert.strictEqual(bad.plan.search.caseType, "ZWQL");
});

async function call(handle, method, url, body) {
  const { Readable } = require("stream");
  const req = Readable.from(body ? [JSON.stringify(body)] : []);
  Object.assign(req, { method, url, headers: { host: "localhost:8091", "x-poc": "1" } });
  let out = "";
  await new Promise((resolve) => handle(req, { writeHead() {}, end(s) { out = s; resolve(); } }));
  return JSON.parse(out);
}

test("live: search maps SCv2 records and filters on the plan", async () => {
  const seen = [];
  const f = async (url, opts) => {
    seen.push(url);
    assert.strictEqual(opts.headers.Authorization, "Basic " + Buffer.from("u:p").toString("base64"));
    return reply(200, { value: [
      { id: "a", displayId: "1001", formattedName: "Robert Smith", defaultAddress: { houseNumber: "418", street: "Main Street", city: "Newport News", postalCode: "23601" }, defaultCommunication: { phoneFormattedNumber: "+1 757 555 0105" } },
      { id: "b", displayId: "1002", formattedName: "Linda Smith", defaultAddress: { street: "Oak Ave", city: "Hampton", postalCode: "23666" } }] });
  };
  const live = createLive({ base: "https://t.example.com", user: "u", password: "p", fetch: f });
  const r = await live.search(plan.validate({ intent: "search", entity: "individualCustomer", search: { name: "Smith", street: "Main St" } }));
  assert.deepStrictEqual(r.map((x) => [x.displayId, x.street, x.phone]), [["1001", "418 Main Street", "+1 757 555 0105"]]);
  assert.strictEqual(seen[0], "https://t.example.com/sap/c4c/api/v1/individual-customer-service/individualCustomers?$top=100&$search=Smith");
});

test("live: create payload follows the field names of an existing record", async () => {
  const posts = [];
  const sample = { id: "s", formattedName: "X", addresses: [{ streetName: "A", cityName: "B", postalCode: "1", countryCode: "US", regionCode: "VA" }], defaultCommunication: { eMail: "" } };
  const f = async (url, opts) => {
    if (opts.method === "POST") { posts.push(JSON.parse(opts.body)); return reply(201, { value: { id: "new", displayId: "1009", formattedName: "Jane Sample" } }); }
    return reply(200, { value: [sample] });
  };
  const live = createLive({ base: "https://t.example.com", user: "u", password: "p", fetch: f });
  const c = plan.validate({ intent: "create", entity: "individualCustomer", create: { givenName: "Jane", familyName: "Sample", street: "45 Oak Ave", city: "Newport News", postalCode: "23607", email: "jane@example.com" } }).create;
  const saved = await live.create("individualCustomer", c);
  assert.deepStrictEqual(saved, { id: "new", displayId: "1009", name: "Jane Sample" });
  assert.deepStrictEqual(posts[0], { givenName: "Jane", familyName: "Sample",
    addresses: [{ streetName: "Oak Ave", houseNumber: "45", cityName: "Newport News", postalCode: "23607", regionCode: "VA", countryCode: "US" }],
    defaultCommunication: { eMail: "jane@example.com" } });
});
