// Live mode: search and create in a real SAP Service Cloud V2 TEST tenant with the public REST APIs (/sap/c4c/api/v1/).
// Proven in the SMS POC (sms-live.js): $search on individual customers and accounts, the fields displayId, formattedName,
// defaultCommunication and addresses[].phoneFormattedNumber, and case-service/cases.
// NOT yet proven: the create payloads. Before the first create of each kind, one existing record is read ($top=1) and the
// payload follows the field names that record uses. SAP's error text is shown unchanged so the mapping can be corrected.
"use strict";
const { digits, normStreet, CASE_TYPE_NAME } = require("./plan");

const PATH = {
  individualCustomer: "individual-customer-service/individualCustomers",
  account: "account-service/accounts",
  contact: "contact-person-service/contactPersons",
  case: "case-service/cases",
};
const low = (v) => String(v ?? "").toLowerCase();
const first = (...v) => v.find((x) => x !== undefined && x !== null && x !== "") ?? "";

function row(kind, r) {
  const addr = r.defaultAddress || (Array.isArray(r.addresses) ? r.addresses.find((a) => a.isDefault || a.isMain) || r.addresses[0] : null) || {};
  const com = r.defaultCommunication || {};
  const base = { id: r.id, kind, displayId: first(r.displayId, r.id),
    name: first(r.formattedName, r.name, [r.givenName, r.familyName].filter(Boolean).join(" ")),
    street: [first(addr.houseNumber), first(addr.street, addr.streetName)].filter(Boolean).join(" "), city: first(addr.city, addr.cityName),
    postalCode: first(addr.postalCode, addr.zipCode), phone: first(com.phoneFormattedNumber, addr.phoneFormattedNumber, com.mobileFormattedNumber, addr.mobileFormattedNumber),
    email: first(com.eMail, com.email, com.emailAddress, addr.eMail, addr.email) };
  if (kind === "contact") base.accountName = first(r.account?.formattedName, r.account?.name, r.accountName);
  if (kind === "case") {
    const cu = r.individualCustomer || r.account || r.customer || {};
    Object.assign(base, { name: first(r.subject, r.name), caseType: first(r.caseType, r.caseTypeCode),
      status: /clos|complet|resolv|cancel/i.test(first(r.lifeCycleStatus, r.status)) ? "closed" : "open",
      customerName: first(cu.formattedName, cu.name, cu.displayId) });
    base.caseTypeName = CASE_TYPE_NAME[base.caseType] || base.caseType;
  }
  return base;
}

function createLive({ base, user, password, fetch: call = fetch }) {
  const root = base + "/sap/c4c/api/v1/", auth = "Basic " + Buffer.from(`${user}:${password}`).toString("base64");
  const sap = async (method, path, body) => {
    const r = await call(root + path, { method, headers: { Authorization: auth, Accept: "application/json", ...(body && { "Content-Type": "application/json" }) },
      body: body && JSON.stringify(body), redirect: "error", signal: AbortSignal.timeout(20000) });
    const text = await r.text(); let data = {};
    try { data = JSON.parse(text); } catch { /* error page instead of JSON */ }
    if (!r.ok) throw Object.assign(new Error(`SCv2 ${method} ${path.split("?")[0]}: ${r.status} ${data.error?.message || r.statusText}`), { status: r.status >= 500 ? 502 : 400 });
    return data.value ?? data;
  };
  const shapes = {};
  async function shape(entity) {          // field layout of one existing record (keys only are used)
    if (!(entity in shapes)) shapes[entity] = (await sap("GET", `${PATH[entity]}?$top=1`))[0] || null;
    return shapes[entity];
  }

  async function search(plan) {
    const s = plan.search, e = plan.entity;
    const term = s.phone || s.email || s.name || s.customerName || s.text || s.street || s.postalCode || s.city || "";
    const terms = s.phone ? [s.phone, `+1${s.phone}`] : [term];
    const found = new Map();
    for (const t of terms)
      for (const r of await sap("GET", `${PATH[e]}?$top=100${t ? `&$search=${encodeURIComponent(t)}` : ""}`)) found.set(r.id, row(e, r));
    const nameOk = (n, w) => !w || low(w).split(/\s+/).every((x) => low(n).split(/[\s,-]+/).some((y) => y.startsWith(x)));
    return [...found.values()].filter((r) =>
      nameOk(e === "case" ? r.customerName : r.name, s.name || s.customerName) &&
      (!s.street || normStreet(r.street).includes(normStreet(s.street))) && (!s.city || low(r.city).includes(low(s.city))) &&
      (!s.postalCode || String(r.postalCode).startsWith(s.postalCode)) && (!s.email || low(r.email) === low(s.email)) &&
      (!s.phone || digits(r.phone).endsWith(s.phone)) && (!s.caseType || r.caseType === s.caseType) && (!s.status || r.status === s.status));
  }

  async function duplicates(entity, c) {
    const out = new Map();
    const name = entity === "account" ? c.name : `${c.givenName || ""} ${c.familyName || ""}`.trim();
    const probes = [[name, "same name"], [c.phone && digits(c.phone).slice(-10), "same phone"], [c.email, "same e-mail"]].filter(([v]) => v);
    for (const [v, why] of probes)
      for (const r of await sap("GET", `${PATH[entity]}?$top=20&$search=${encodeURIComponent(v)}`)) {
        const x = row(entity, r);
        const hit = why === "same name" ? low(x.name) === low(name) && (!c.postalCode || !x.postalCode || x.postalCode.startsWith(c.postalCode))
          : why === "same phone" ? digits(x.phone).endsWith(digits(c.phone).slice(-10)) : low(x.email) === low(c.email);
        if (hit) out.set(x.id, { id: x.displayId, name: x.name, street: x.street, city: x.city, why: out.has(x.id) ? `${out.get(x.id).why}, ${why}` : why });
      }
    return [...out.values()];
  }

  // Builds the create payload in the layout the tenant's own records use.
  function payload(entity, c, sample) {
    const has = (k) => !sample || k in sample;
    const addrSample = sample?.defaultAddress || sample?.addresses?.[0] || {};
    const ak = (cands) => cands.find((k) => k in addrSample) || cands[0];
    const [houseNumber, ...st] = /^\d/.test(c.street || "") ? c.street.split(" ") : ["", ...(c.street || "").split(" ")];
    const address = c.street ? {
      [ak(["street", "streetName"])]: st.join(" "), ...(houseNumber && { [ak(["houseNumber"])]: houseNumber }),
      [ak(["city", "cityName"])]: c.city, [ak(["postalCode", "zipCode"])]: c.postalCode,
      [ak(["region", "regionCode"])]: c.region, [ak(["country", "countryCode"])]: c.country } : null;
    const comSample = sample?.defaultCommunication || {};
    const ck = (cands) => cands.find((k) => k in comSample) || cands[0];
    const com = {};
    if (c.phone) com[ck(["phoneFormattedNumber", "phoneNumber"])] = c.phone;
    if (c.mobile) com[ck(["mobileFormattedNumber", "mobileNumber"])] = c.mobile;
    if (c.email) com[ck(["eMail", "email", "emailAddress"])] = c.email;
    const body = {};
    if (entity === "account") { body[has("formattedName") && !has("name") ? "formattedName" : "name"] = c.name; body.roles = [{ role: "CRM000" }]; }
    else { body.givenName = c.givenName; body.familyName = c.familyName; }
    if (address) { if (sample && "addresses" in sample && !("defaultAddress" in sample)) body.addresses = [address]; else body.defaultAddress = address; }
    if (Object.keys(com).length) body.defaultCommunication = com;
    return body;
  }

  async function create(entity, c) {
    const sample = await shape(entity);
    const body = payload(entity, c, sample);
    if (entity === "contact") {
      const acc = (await sap("GET", `${PATH.account}?$top=5&$search=${encodeURIComponent(c.accountName)}`)).find((a) => low(a.formattedName || a.name) === low(c.accountName));
      if (!acc) throw Object.assign(new Error(`No account named "${c.accountName}" in the test tenant.`), { status: 400 });
      if (sample && "accountId" in sample) body.accountId = acc.id; else body.account = { id: acc.id };
    }
    const saved = await sap("POST", PATH[entity], body);
    return { id: saved.id, displayId: saved.displayId || saved.id, name: saved.formattedName || saved.name || [c.givenName, c.familyName].filter(Boolean).join(" ") || c.name };
  }

  return { search, duplicates, create, payload, mode: "live" };
}

module.exports = { createLive, row };
