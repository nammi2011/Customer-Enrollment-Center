// The "plan" is what the AI (or the offline rules) understood from a typed prompt.
// Every plan is checked here before anything is searched or created: unknown keys are dropped,
// values are trimmed and limited, and case types must come from the NNWW list.
"use strict";

const ENTITIES = ["individualCustomer", "account", "contact", "case"];
const ENTITY_LABEL = { individualCustomer: "Individual customer", account: "Account", contact: "Contact", case: "Case" };

// NNWW case types (Configuration Guide v1.7, 5.0.0H) and the words customers and CSRs use for them.
const CASE_TYPES = {
  ZACC: ["account maintenance", "change of customer data", "name change", "mailing address"],
  ZADJ: ["adjustment", "credit", "refund", "leak adjustment"],
  ZBIL: ["billing", "bill question", "billing inquiry", "invoice"],
  ZBKF: ["backflow"],
  ZBPM: ["back-office exception", "bpem", "exception"],
  ZCMP: ["complaint", "compliment"],
  ZCOL: ["collections", "disconnection", "disconnect", "shut off", "shutoff", "reconnection", "reconnect"],
  ZFLD: ["field service", "field visit", "field"],
  ZHBL: ["high bill", "high usage", "high-bill", "high consumption"],
  ZINC: ["main break", "leak", "no water", "incident", "outage"],
  ZMOV: ["move", "move-in", "move-out", "move in", "move out", "transfer"],
  ZMTR: ["meter", "ami", "meter read", "reading"],
  ZNSV: ["new service", "new connection", "tap"],
  ZPAY: ["payment", "payment plan", "payment arrangement", "promise to pay"],
  ZTPJ: ["third party", "third-party"],
  ZWQL: ["water quality", "discolored", "discoloured", "taste", "odor", "odour", "brown water"],
};
const CASE_TYPE_NAME = {
  ZACC: "Account maintenance", ZADJ: "Adjustment / credit", ZBIL: "Billing inquiry", ZBKF: "Backflow", ZBPM: "Back-office exception",
  ZCMP: "Complaint / compliment", ZCOL: "Collections / disconnection", ZFLD: "Field service", ZHBL: "High bill / usage", ZINC: "Main break / leak",
  ZMOV: "Move", ZMTR: "Meter / AMI", ZNSV: "New service", ZPAY: "Payment / arrangement", ZTPJ: "Third party", ZWQL: "Water quality",
};

const SEARCH_KEYS = ["text", "name", "street", "city", "postalCode", "phone", "email", "caseType", "status", "customerName"];
const CREATE_KEYS = ["givenName", "familyName", "name", "street", "houseNumber", "city", "postalCode", "region", "country", "phone", "mobile", "email", "accountName"];
const REQUIRED = {
  individualCustomer: ["givenName", "familyName", "street", "city", "postalCode"],
  account: ["name", "street", "city", "postalCode"],
  contact: ["givenName", "familyName", "accountName"],
};

const clean = (v, max = 120) => (typeof v === "string" || typeof v === "number" ? String(v).replace(/[\u0000-\u001f<>]/g, " ").replace(/\s+/g, " ").trim().slice(0, max) : "");
// "Main Street" and "Main St" are the same street: compare streets in this short form.
const ABBR = { street: "st", avenue: "ave", road: "rd", boulevard: "blvd", drive: "dr", lane: "ln", court: "ct", place: "pl", parkway: "pkwy", circle: "cir", terrace: "ter", highway: "hwy", trail: "trl", square: "sq" };
const normStreet = (v) => String(v || "").toLowerCase().replace(/\./g, "").split(/\s+/).map((w) => ABBR[w] || w).join(" ").trim();
const digits = (v) => clean(v).replace(/\D/g, "");

function normPhone(v) {
  let d = digits(v);
  if (d.length === 11 && d.startsWith("1")) d = d.slice(1);
  return d.length === 10 ? `+1 ${d.slice(0, 3)} ${d.slice(3, 6)} ${d.slice(6)}` : clean(v, 25);
}

function caseTypeFromWords(text) {
  const t = ` ${String(text || "").toLowerCase()} `;
  let best = null, len = 0;
  for (const [code, words] of Object.entries(CASE_TYPES))
    for (const w of words)
      if (t.includes(` ${w} `) || t.includes(` ${w}s `) || t.includes(` ${w},`) || t.includes(` ${w}.`))
        if (w.length > len) { best = code; len = w.length; }
  return best;
}

function pick(obj, keys) {
  const out = {};
  for (const k of keys) {
    const v = clean(obj?.[k]);
    if (v) out[k] = v;
  }
  return out;
}

// Turns whatever came back from the AI into a safe plan, or throws with a readable reason.
function validate(raw) {
  if (!raw || typeof raw !== "object") throw new Error("The AI answer was not a JSON object.");
  const intent = raw.intent === "create" ? "create" : raw.intent === "search" ? "search" : null;
  if (!intent) throw new Error("The AI answer has no intent (search or create).");
  let entity = ENTITIES.includes(raw.entity) ? raw.entity : null;
  if (!entity) entity = intent === "search" ? "individualCustomer" : null;
  if (!entity) throw new Error("The AI answer has no entity to create.");
  if (intent === "create" && entity === "case") throw new Error("Cases are created in the Case screen; this POC creates customers, accounts and contacts.");
  const plan = { intent, entity, notes: clean(raw.notes, 300) };
  if (intent === "search") {
    const s = pick(raw.search || {}, SEARCH_KEYS);
    if (s.caseType) {
      const code = s.caseType.toUpperCase();
      s.caseType = CASE_TYPES[code] ? code : caseTypeFromWords(s.caseType) || undefined;
      if (!s.caseType) delete s.caseType;
    }
    if (s.status) s.status = /closed|completed|resolved/i.test(s.status) ? "closed" : /open|active|in process|new/i.test(s.status) ? "open" : undefined;
    if (!s.status) delete s.status;
    if (s.phone) s.phone = digits(s.phone).slice(-10);
    if (s.postalCode) s.postalCode = digits(s.postalCode).slice(0, 5);
    if ((s.caseType || s.status) && entity !== "case") plan.entity = "case";
    if (!Object.keys(s).length) throw new Error("Nothing to search for was found in the prompt.");
    plan.search = s;
  } else {
    const c = pick(raw.create || {}, CREATE_KEYS);
    if (c.phone) c.phone = normPhone(c.phone);
    if (c.mobile) c.mobile = normPhone(c.mobile);
    if (c.postalCode) c.postalCode = digits(c.postalCode).slice(0, 5);
    if (c.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c.email)) { plan.notes = (plan.notes + " E-mail looked invalid and was dropped.").trim(); delete c.email; }
    if (entity === "contact") for (const k of ["street", "houseNumber", "city", "postalCode", "region", "country"]) delete c[k];
    else { c.region = c.region || "VA"; c.country = c.country || "US"; }
    if (c.region) c.region = c.region.toUpperCase().slice(0, 3);
    if (c.country) c.country = c.country.toUpperCase().slice(0, 2);
    plan.create = c;
    plan.missing = REQUIRED[entity].filter((k) => !c[k]);
  }
  return plan;
}

module.exports = { ENTITIES, ENTITY_LABEL, CASE_TYPES, CASE_TYPE_NAME, REQUIRED, SEARCH_KEYS, CREATE_KEYS, validate, caseTypeFromWords, normPhone, normStreet, digits, clean };
