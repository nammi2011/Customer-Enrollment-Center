// Simulated mode: fictitious customers, accounts, contacts and cases kept in memory (555 phone numbers, example.com e-mails).
// Nothing is saved to disk and nothing is sent anywhere.
"use strict";
const { CASE_TYPE_NAME, digits, normStreet } = require("./plan");

function seed() {
  const ic = (id, givenName, familyName, street, city, postalCode, phone, email) =>
    ({ id, kind: "individualCustomer", displayId: id, givenName, familyName, name: `${givenName} ${familyName}`, street, city, postalCode, region: "VA", country: "US", phone, email });
  const customers = [
    ic("1001480", "Jane", "Testwell", "12 Oak Ave", "Newport News", "23607", "+1 757 555 0101", "jane.testwell@example.com"),
    ic("1001481", "Robert", "Smith", "418 Main St", "Newport News", "23601", "+1 757 555 0102", "r.smith@example.com"),
    ic("1001482", "Linda", "Smith", "77 Main St", "Hampton", "23661", "+1 757 555 0103", "linda.smith@example.com"),
    ic("1001483", "Carlos", "Demo", "9 River Rd", "Williamsburg", "23185", "+1 757 555 0104", "carlos.demo@example.com"),
    ic("1001484", "Mei", "Sample", "250 J Clyde Morris Blvd", "Newport News", "23601", "+1 757 555 0105", "mei.sample@example.com"),
    ic("1001485", "Kevin", "Placeholder", "31 Harbor Dr", "Poquoson", "23662", "+1 757 555 0106", "k.placeholder@example.com"),
    ic("1001486", "Aisha", "Fictive", "1400 Warwick Blvd", "Newport News", "23606", "+1 757 555 0107", "aisha.fictive@example.com"),
    ic("1001487", "John", "Smithson", "5 Main St", "Yorktown", "23690", "+1 757 555 0108", "john.smithson@example.com"),
  ];
  const ac = (id, name, street, city, postalCode, phone, email) => ({ id, kind: "account", displayId: id, name, street, city, postalCode, region: "VA", country: "US", phone, email });
  const accounts = [
    ac("2000101", "Harbor View Apartments LLC", "600 Harbor View Pkwy", "Newport News", "23602", "+1 757 555 0201", "office@harborview.example.com"),
    ac("2000102", "Oak Ave Laundromat", "20 Oak Ave", "Newport News", "23607", "+1 757 555 0202", "info@oaklaundry.example.com"),
    ac("2000103", "Main Street Dental", "410 Main St", "Newport News", "23601", "+1 757 555 0203", "frontdesk@msdental.example.com"),
  ];
  const contacts = [
    { id: "3000201", kind: "contact", displayId: "3000201", givenName: "Paula", familyName: "Manager", name: "Paula Manager", accountId: "2000101", accountName: "Harbor View Apartments LLC", phone: "+1 757 555 0211", email: "paula@harborview.example.com" },
    { id: "3000202", kind: "contact", displayId: "3000202", givenName: "Sam", familyName: "Owner", name: "Sam Owner", accountId: "2000102", accountName: "Oak Ave Laundromat", phone: "+1 757 555 0212", email: "sam@oaklaundry.example.com" },
  ];
  const cs = (id, caseType, status, customerId, subject) => {
    const cu = [...customers, ...accounts].find((c) => c.id === customerId);
    return { id, kind: "case", displayId: id, caseType, caseTypeName: CASE_TYPE_NAME[caseType], status, customerId, customerName: cu.name, street: cu.street, city: cu.city, postalCode: cu.postalCode, name: subject };
  };
  const cases = [
    cs("500101", "ZHBL", "open", "1001481", "High bill – usage doubled in November"),
    cs("500102", "ZHBL", "closed", "1001482", "High bill – leak found and repaired"),
    cs("500103", "ZBIL", "open", "1001480", "Question about late fee"),
    cs("500104", "ZINC", "open", "1001484", "No water since this morning"),
    cs("500105", "ZWQL", "open", "1001486", "Brown water after hydrant flushing"),
    cs("500106", "ZCOL", "closed", "1001483", "Reconnection after payment"),
    cs("500107", "ZHBL", "open", "1001487", "High usage alert from AMI"),
    cs("500108", "ZCMP", "open", "2000101", "Complaint about repair crew"),
    cs("500109", "ZMOV", "closed", "1001485", "Move-in exception – premise not found"),
    cs("500110", "ZADJ", "open", "1001481", "Leak adjustment request"),
  ];
  return { individualCustomer: customers, account: accounts, contact: contacts, case: cases };
}

const low = (v) => String(v || "").toLowerCase();
const has = (field, value) => !value || low(field).includes(low(value));
const nameMatch = (name, wanted) => !wanted || low(wanted).split(/\s+/).every((w) => low(name).split(/[\s-]+/).some((n) => n.startsWith(w)));

function createSim() {
  const db = seed();
  let next = { individualCustomer: 1001900, account: 2000900, contact: 3000900 };

  function search(plan) {
    const s = plan.search, rows = db[plan.entity];
    return rows.filter((r) =>
      nameMatch(plan.entity === "case" ? r.customerName : r.name, s.name || s.customerName) &&
      (!s.street || normStreet(r.street).includes(normStreet(s.street))) && has(r.city, s.city) && has(r.postalCode, s.postalCode) && has(r.email, s.email) &&
      (!s.phone || digits(r.phone).endsWith(s.phone)) &&
      (!s.caseType || r.caseType === s.caseType) && (!s.status || r.status === s.status) &&
      (!s.text || JSON.stringify(r).toLowerCase().includes(low(s.text))));
  }

  // Same checks as the SCv2 duplicate check proposal (Configuration Guide 3.1): name + postal code, phone, e-mail.
  function duplicates(entity, c) {
    const list = entity === "contact" ? db.contact : entity === "account" ? db.account : db.individualCustomer;
    const name = entity === "account" ? c.name : `${c.givenName || ""} ${c.familyName || ""}`.trim();
    const out = [];
    for (const r of list) {
      const why = [];
      if (name && low(r.name) === low(name) && (!c.postalCode || r.postalCode === c.postalCode)) why.push("same name" + (c.postalCode ? " and ZIP" : ""));
      if (c.phone && digits(r.phone).slice(-10) === digits(c.phone).slice(-10)) why.push("same phone");
      if (c.email && low(r.email) === low(c.email)) why.push("same e-mail");
      if (why.length) out.push({ id: r.id, name: r.name, street: r.street, city: r.city, why: why.join(", ") });
    }
    return out;
  }

  function create(entity, c) {
    const id = String(next[entity]++);
    let rec;
    if (entity === "contact") {
      const acc = db.account.find((a) => low(a.name) === low(c.accountName));
      if (!acc) throw new Error(`No account named "${c.accountName}" in the simulated data. Create the account first.`);
      rec = { id, kind: "contact", displayId: id, givenName: c.givenName, familyName: c.familyName, name: `${c.givenName} ${c.familyName}`, accountId: acc.id, accountName: acc.name, phone: c.phone || "", email: c.email || "" };
    } else {
      rec = { id, kind: entity, displayId: id, ...c, name: entity === "account" ? c.name : `${c.givenName} ${c.familyName}` };
    }
    db[entity].push(rec);
    return { id, displayId: id, name: rec.name };
  }

  return { search, duplicates, create, mode: "simulated" };
}

module.exports = { createSim };
