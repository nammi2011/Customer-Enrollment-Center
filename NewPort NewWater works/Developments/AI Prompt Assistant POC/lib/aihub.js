// SAP Generative AI Hub (SAP AI Core) – orchestration service, API v2.
// Shapes from SAP's published OpenAPI specs (SAP/ai-sdk-js: packages/orchestration/src/spec/api.yaml v1.13.2 and AI_CORE_API.yaml):
//   token      POST {url}/oauth/token  (client credentials from the service key)
//   deployment GET  {AI_API_URL}/v2/lm/deployments?scenarioId=orchestration&status=RUNNING  -> resources[].deploymentUrl
//   completion POST {deploymentUrl}/v2/completion  -> final_result.choices[0].message.content
// Masking: SAP Data Privacy Integration, pseudonymization – names, e-mails, phone numbers and addresses are replaced
// before the prompt reaches the model and restored in the answer.
"use strict";
const { CASE_TYPE_NAME } = require("./plan");

const SYSTEM = [
  "You turn a request typed by a customer-service agent of a water utility into JSON for SAP Service Cloud.",
  "Reply with one JSON object only, no other text:",
  '{"intent":"search"|"create","entity":"individualCustomer"|"account"|"contact"|"case","search":{},"create":{},"notes":""}',
  "search keys: name, customerName (for case searches), street, city, postalCode, phone, email, caseType, status (open or closed), text.",
  "create keys: givenName, familyName, name (account name), street (house number and street), city, postalCode, region, country, phone, mobile, email, accountName (the account of a new contact).",
  "A person or residential customer is individualCustomer; a business or company is account; a person who works for a company is contact.",
  "Requests about cases, tickets, complaints or problems are a search for entity case. Never create a case.",
  "Case types (use the code): " + Object.entries(CASE_TYPE_NAME).map(([c, n]) => `${c} ${n}`).join("; ") + ".",
  "Use only values that are in the request; leave a key out when it is not given. Do not guess.",
  "Some values are masked placeholders. Copy a placeholder unchanged into the key where it belongs:",
  "a masked person name goes into givenName (create) or name / customerName (search); a masked address goes into street.",
  "notes: one short sentence on anything unclear, or empty.",
].join("\n");

function createAiHub({ key, resourceGroup = "default", model = "gpt-4o-mini", masking = true, deploymentUrl = "", fetch: call = fetch }) {
  const creds = key.credentials || key;              // a service key file, or a binding with a "credentials" object
  for (const k of ["clientid", "clientsecret", "url"]) if (!creds[k]) throw new Error(`service key has no "${k}"`);
  const apiUrl = creds.serviceurls?.AI_API_URL;
  if (!apiUrl && !deploymentUrl) throw new Error('service key has no "serviceurls.AI_API_URL"');
  let token = null, tokenUntil = 0, depUrl = deploymentUrl.replace(/\/+$/, "");

  async function http(url, opts, what) {
    const r = await call(url, { ...opts, redirect: "error", signal: AbortSignal.timeout(30000) });
    const text = await r.text(); let data = {};
    try { data = JSON.parse(text); } catch { /* not JSON */ }
    if (!r.ok) {
      const e = data.error && !Array.isArray(data.error) ? data.error : Array.isArray(data.error) ? data.error[0] : data;
      throw new Error(`${what}: HTTP ${r.status}${e?.message ? ` – ${e.message}` : ""}${e?.location ? ` (${e.location})` : ""}`);
    }
    return data;
  }

  async function getToken() {
    if (token && Date.now() < tokenUntil) return token;
    const basic = Buffer.from(`${creds.clientid}:${creds.clientsecret}`).toString("base64");
    const d = await http(creds.url.replace(/\/+$/, "") + "/oauth/token", {
      method: "POST", headers: { Authorization: `Basic ${basic}`, "Content-Type": "application/x-www-form-urlencoded" }, body: "grant_type=client_credentials" }, "AI Core sign-in");
    token = d.access_token; tokenUntil = Date.now() + Math.max(60, (d.expires_in || 3600) - 120) * 1000;
    return token;
  }
  const headers = async () => ({ Authorization: `Bearer ${await getToken()}`, "AI-Resource-Group": resourceGroup });

  async function deployment() {
    if (depUrl) return depUrl;
    const d = await http(apiUrl.replace(/\/+$/, "") + "/v2/lm/deployments?scenarioId=orchestration&status=RUNNING", { headers: await headers() }, "Find orchestration deployment");
    const dep = (d.resources || []).find((x) => x.deploymentUrl);
    if (!dep) throw new Error(`no RUNNING orchestration deployment in resource group "${resourceGroup}"`);
    depUrl = dep.deploymentUrl.replace(/\/+$/, "");
    return depUrl;
  }

  function body(prompt) {
    const modules = {
      prompt_templating: {
        prompt: {
          template: [{ role: "system", content: SYSTEM }, { role: "user", content: "Request: {{?request}}" }],
          defaults: {},
          response_format: { type: "json_object" },
        },
        model: { name: model, version: "latest", params: { temperature: 0, max_tokens: 400 } },
      },
    };
    if (masking)
      modules.masking = { providers: [{ type: "sap_data_privacy_integration", method: "pseudonymization",
        entities: ["profile-person", "profile-email", "profile-phone", "profile-address"].map((type) => ({ type })) }] };
    return { config: { modules }, placeholder_values: { request: prompt } };
  }

  async function interpret(prompt) {
    const url = (await deployment()) + "/v2/completion";
    const d = await http(url, { method: "POST", headers: { ...(await headers()), "Content-Type": "application/json" }, body: JSON.stringify(body(prompt)) }, "AI Hub");
    const text = d.final_result?.choices?.[0]?.message?.content;
    if (!text) throw new Error("AI Hub answer had no text");
    const json = text.replace(/^```(?:json)?\s*|\s*```$/g, "").trim();
    try { return JSON.parse(json.slice(json.indexOf("{"), json.lastIndexOf("}") + 1)); }
    catch { throw new Error("AI Hub answer was not JSON"); }
  }

  return { interpret, body, model, masking, resourceGroup };
}

module.exports = { createAiHub, SYSTEM };
