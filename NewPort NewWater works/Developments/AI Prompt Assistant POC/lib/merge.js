// With masking on, the model sees "MASKED_PERSON_1" for "Jane Sample" and one placeholder for a whole address,
// so it cannot split them. After the answer is unmasked, this step splits names and addresses and fills
// any key the AI left empty from the offline rules. The AI decides intent, entity and case type; the rules never override it.
"use strict";
const rules = require("./rules");

function splitAddress(text) {
  const r = rules.interpret(`new customer at ${text}`).create || {};
  return { street: r.street, city: r.city, postalCode: r.postalCode };
}

function merge(ai, prompt) {
  const out = { ...ai, search: { ...(ai.search || {}) }, create: { ...(ai.create || {}) } };
  const fallback = rules.interpret(prompt);
  if (out.intent !== "search" && out.intent !== "create") { out.intent = fallback.intent; out.entity = out.entity || fallback.entity; }
  if (out.intent === "create") {
    const c = out.create;
    if (c.givenName && !c.familyName && /\s/.test(c.givenName.trim()) && out.entity !== "account") {
      const parts = c.givenName.trim().split(/\s+/);
      c.givenName = parts[0]; c.familyName = parts.slice(1).join(" ");
    }
    if (c.street && (/\b2\d{4}\b/.test(c.street) || /,/.test(c.street))) {
      const a = splitAddress(c.street);
      if (a.street) Object.assign(c, Object.fromEntries(Object.entries(a).filter(([, v]) => v)));
    }
    if (fallback.intent === "create" && fallback.entity === out.entity)
      for (const [k, v] of Object.entries(fallback.create || {})) if (!c[k] && v) c[k] = v;
    delete out.search;
  } else {
    if (fallback.intent === "search")
      for (const k of ["phone", "email", "postalCode"]) if (!out.search[k] && fallback.search?.[k]) out.search[k] = fallback.search[k];
    delete out.create;
  }
  return out;
}

module.exports = { merge };
