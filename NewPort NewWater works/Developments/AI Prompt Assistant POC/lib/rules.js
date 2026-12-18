// Offline fallback: reads common phrasings without any AI. Used when the AI Hub is not configured or not reachable.
// It returns the same raw plan shape as the AI, so plan.validate() checks both the same way.
"use strict";
const { caseTypeFromWords } = require("./plan");

const CITIES = ["Newport News", "Hampton", "Williamsburg", "Yorktown", "York County", "Poquoson", "James City County", "Toano", "Seaford", "Grafton", "Lanexa"];
const STREET_TYPES = "St|Street|Ave|Avenue|Rd|Road|Blvd|Boulevard|Dr|Drive|Ln|Lane|Ct|Court|Way|Pl|Place|Pkwy|Parkway|Cir|Circle|Ter|Terrace|Hwy|Highway|Trl|Trail|Sq|Square";
const STOP = new Set(["new", "create", "add", "register", "set", "up", "find", "show", "open", "closed", "search", "list", "get", "all", "the", "for", "with", "on", "at",
  "in", "of", "and", "customer", "customers", "residential", "individual", "account", "accounts", "business", "company", "commercial", "contact", "contacts",
  "case", "cases", "ticket", "tickets", "named", "called", "phone", "mobile", "email", "e-mail", "street", "high", "bill", "who", "lives", "living", "me", "please"]);

const EMAIL = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/;
const PHONE = /(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]?\d{3}[\s.-]?\d{4}/g;
const ZIP = /\b(2\d{4})(?:-\d{4})?\b/;
const STREET = new RegExp(`\\b(\\d{1,6})\\s+((?:[A-Z0-9][\\w'.-]*\\s+){0,4}?(?:${STREET_TYPES}))\\b\\.?`, "i");
const STREET_NO_NUM = new RegExp(`\\b(?:on|at)\\s+((?:[A-Z0-9][\\w'.-]*\\s+){0,3}?(?:${STREET_TYPES}))\\b`, "i");

function interpret(prompt) {
  let p = String(prompt || "").replace(/\s+/g, " ").trim();
  const low = p.toLowerCase();
  const intent = /\b(new|create|add|register|set up|sign up|open an account for)\b/.test(low) && !/\b(find|show|search|list)\b/.test(low) ? "create" : "search";
  const entity = /\bcontact( person)?s?\b/.test(low) ? "contact"
    : /\b(account|business|company|commercial|llc|inc)\b/.test(low) && !/\bcontract account\b/.test(low) ? "account"
    : /\b(case|cases|ticket|tickets|complaint|complaints)\b/.test(low) || caseTypeFromWords(low) ? (intent === "create" ? "individualCustomer" : "case")
    : "individualCustomer";

  const f = {};
  const email = p.match(EMAIL); if (email) { f.email = email[0]; p = p.replace(email[0], " "); }
  const phones = [...p.matchAll(PHONE)].map((m) => m[0]);
  for (const ph of phones) p = p.replace(ph, " ");
  const zip = p.match(ZIP); if (zip) { f.postalCode = zip[1]; p = p.replace(zip[0], " "); }
  const city = CITIES.find((c) => new RegExp(`\\b${c}\\b`, "i").test(p)); if (city) { f.city = city; p = p.replace(new RegExp(`\\b${city}\\b,?`, "i"), " "); }
  const st = p.match(STREET);
  if (st) { f.houseNumber = st[1]; f.street = st[2].replace(/\s+/g, " "); p = p.replace(st[0], " "); }
  else { const s2 = p.match(STREET_NO_NUM); if (s2) { f.street = s2[1]; p = p.replace(s2[0], " "); } }
  p = p.replace(/\b(VA|Virginia)\b/g, " ");

  // Name: capitalised words that are not keywords; "for Smith", "named Jane Test", "Jane Test,".
  const words = p.replace(/[,;:()]/g, " ").split(" ").filter((w) => /^[A-Z][a-zA-Z'.-]+$/.test(w) && !STOP.has(w.toLowerCase()));
  const caseType = caseTypeFromWords(low);

  if (intent === "search") {
    const search = {};
    if (words.length) search[entity === "case" ? "customerName" : "name"] = words.join(" ");
    for (const k of ["street", "city", "postalCode", "email"]) if (f[k]) search[k] = f[k];
    if (phones[0]) search.phone = phones[0];
    if (entity === "case") {
      if (caseType) search.caseType = caseType;
      if (/\b(open|active|in process|pending)\b/.test(low)) search.status = "open";
      if (/\b(closed|completed|resolved)\b/.test(low)) search.status = "closed";
    }
    return { intent, entity, search };
  }
  const create = { ...f };
  delete create.houseNumber;
  if (f.houseNumber) create.street = `${f.houseNumber} ${f.street}`;
  if (phones[0]) create.phone = phones[0];
  if (phones[1]) create.mobile = phones[1];
  if (entity === "account") create.name = words.join(" ");
  else {
    // "for Acme Plumbing" names the account of a new contact
    const acc = String(prompt).match(/\b(?:at|for|of)\s+([A-Z][\w&'.-]*(?:\s+[A-Z][\w&'.-]*){0,4})/);
    const personWords = acc && entity === "contact" ? words.filter((w) => !acc[1].split(" ").includes(w)) : words;
    if (acc && entity === "contact") create.accountName = acc[1];
    if (personWords.length) { create.givenName = personWords[0]; if (personWords.length > 1) create.familyName = personWords.slice(1).join(" "); }
  }
  return { intent, entity, create };
}

module.exports = { interpret };
