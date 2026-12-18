"use strict";
const test = require("node:test");
const assert = require("node:assert");
const plan = require("../lib/plan");
const rules = require("../lib/rules");
const { createSim } = require("../lib/sim");

const read = (p) => plan.validate(rules.interpret(p));

test("search for cases by type, status, customer and street", () => {
  const p = read("open high bill cases for Smith on Main Street");
  assert.deepStrictEqual([p.intent, p.entity, p.search.caseType, p.search.status, p.search.customerName], ["search", "case", "ZHBL", "open", "Smith"]);
  assert.deepStrictEqual(createSim().search(p).map((r) => r.id), ["500101", "500107"]);
});

test("search by phone ignores formatting", () => {
  const p = read("find customer with phone (757) 555-0101");
  assert.strictEqual(p.search.phone, "7575550101");
  assert.deepStrictEqual(createSim().search(p).map((r) => r.id), ["1001480"]);
});

test("draft individual customer from one sentence", () => {
  const p = read("new residential customer Jane Sample, 45 Oak Ave Newport News 23607, 757-555-0199, jane.sample@example.com");
  assert.strictEqual(p.intent, "create");
  assert.deepStrictEqual(p.create, { givenName: "Jane", familyName: "Sample", street: "45 Oak Ave", city: "Newport News", postalCode: "23607",
    phone: "+1 757 555 0199", email: "jane.sample@example.com", region: "VA", country: "US" });
  assert.deepStrictEqual(p.missing, []);
});

test("contact links to its account and gets no address", () => {
  const p = read("add contact Tom Baker at Oak Ave Laundromat, tom@oaklaundry.example.com");
  assert.deepStrictEqual(p.create, { givenName: "Tom", familyName: "Baker", email: "tom@oaklaundry.example.com", accountName: "Oak Ave Laundromat" });
});

test("missing required fields are listed", () => {
  const p = read("new customer Jane Sample");
  assert.deepStrictEqual(p.missing, ["street", "city", "postalCode"]);
});

test("duplicate check finds same name and ZIP, and same phone", () => {
  const sim = createSim();
  assert.match(sim.duplicates("individualCustomer", { givenName: "Robert", familyName: "Smith", postalCode: "23601" })[0].why, /same name/);
  assert.match(sim.duplicates("individualCustomer", { givenName: "X", familyName: "Y", phone: "757.555.0105" })[0].why, /same phone/);
});

test("validate drops unknown keys, bad e-mail, unknown case types and markup", () => {
  const p = plan.validate({ intent: "create", entity: "account", create: { name: "<b>Acme</b>", email: "not-an-email", evil: "x", postalCode: "23607-1234" } });
  assert.deepStrictEqual(Object.keys(p.create).sort(), ["country", "name", "postalCode", "region"]);
  assert.ok(!/[<>]/.test(p.create.name));
  assert.strictEqual(p.create.postalCode, "23607");
  const s = plan.validate({ intent: "search", entity: "case", search: { caseType: "ZZZZ", text: "x" } });
  assert.strictEqual(s.search.caseType, undefined);
  assert.throws(() => plan.validate({ intent: "delete", entity: "account" }), /intent/);
  assert.throws(() => plan.validate({ intent: "create", entity: "case", create: {} }), /Case screen/);
});

test("case type words map to NNWW codes", () => {
  assert.strictEqual(plan.caseTypeFromWords("customer has brown water"), "ZWQL");
  assert.strictEqual(plan.caseTypeFromWords("main break on Oak"), "ZINC");
  assert.strictEqual(plan.caseTypeFromWords("asks for a payment plan"), "ZPAY");
});

test("simulated create adds the record and finds it again", () => {
  const sim = createSim();
  const c = sim.create("individualCustomer", { givenName: "Ann", familyName: "Example", street: "1 Test St", city: "Hampton", postalCode: "23666" });
  assert.strictEqual(sim.search(plan.validate({ intent: "search", entity: "individualCustomer", search: { name: "Ann Example" } }))[0].id, c.id);
  assert.throws(() => sim.create("contact", { givenName: "A", familyName: "B", accountName: "Unknown Co" }), /Create the account first/);
});
