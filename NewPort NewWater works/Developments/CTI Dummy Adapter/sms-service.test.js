const { test } = require("node:test"), assert = require("node:assert/strict");
const { createService, topicOf, mask, DAYS_OPEN } = require("./public/sms-service.js");
const A = "+17575550123", B = "+17575550150", X = "+17575550199";
const setup = () => { let n = 0; const s = createService({ customers: [{ name: "Alex", phone: A }, { name: "R", phone: B }, { name: "P", phone: B }] });
  return Object.assign(s, { sms: (from, body, now, extra) => s.receive({ id: "SM" + ++n, from, body, ...extra }, now) }); };

test("topic, case type and priority", () => {
  for (const [text, type, priority] of [
    ["There is a water leak in front of my house.", "ZINC", "Immediate"], ["We have no water since this morning", "ZINC", "Immediate"],
    ["HELP there is a leak", "ZINC", "Immediate"], ["Pipe burst!!", "ZINC", "Immediate"], ["Hay una fuga de agua", "ZINC", "Immediate"], ["I have not seen a leak", "ZINC", "Immediate"],
    ["My kids are sick after drinking the water", "ZWQL", "Immediate"], ["The water is brown", "ZWQL", "Normal"], ["My water smells bad", "ZWQL", "Normal"],
    ["My bill is high but I see no leak", "ZHBL", "Normal"], ["I am sick of this high bill", "ZHBL", "Normal"], ["I can't pay, can I get a payment plan?", "ZPAY", "Normal"],
    ["Did you get my payment?", "ZBIL", "Normal"], ["I am moving out on Friday", "ZMOV", "Normal"], ["Please check my meter", "ZMTR", "Normal"],
    ["When do you open?", "ZACC", "Normal"], ["I'll be there", "ZACC", "Normal"],
  ]) { const t = topicOf(text); assert.deepEqual([t.type, t.priority], [type, priority], text); }
});
test("one customer: case with customer and reply", () => {
  const r = setup().sms(A, "Water leak");
  assert.equal(r.action, "created"); assert.equal(r.case.customer.name, "Alex"); assert.equal(r.case.team, "Field Services Dispatch"); assert.match(r.reply, /5001.*dangerous/);
});
test("several or no customers: case without customer", () => {
  const s = setup(), b = s.sms(B, "My bill?"), x = s.sms(X, "My bill?");
  assert.equal(b.case.customer, null); assert.equal(b.case.matches, 2); assert.equal(x.case.customer, null); assert.equal(x.case.matches, 0);
});
test("second SMS goes into the open case, without a reply", () => {
  const s = setup(); s.sms(A, "My bill is too high"); const r = s.sms(A, "Thanks");
  assert.equal(r.action, "added"); assert.equal(r.reply, undefined); assert.equal(s.cases.length, 1); assert.equal(s.cases[0].messages.length, 2);
});
test("urgent topic gets its own case, the second urgent SMS does not", () => {
  const s = setup(); s.sms(A, "Question about my bill"); s.sms(A, "Now there is a leak"); s.sms(A, "The leak is worse");
  assert.deepEqual(s.cases.map((c) => c.type), ["ZBIL", "ZINC"]); assert.equal(s.cases[1].messages.length, 2);
});
test("water quality case becomes urgent when someone is ill", () => {
  const s = setup(); s.sms(A, "The water is brown"); const r = s.sms(A, "Now my son is ill");
  assert.equal(r.action, "added"); assert.equal(s.cases[0].priority, "Immediate");
});
test("new case after closing and after the time limit", () => {
  const s = setup(); s.sms(A, "My bill?", 0); s.close(5001); assert.equal(s.sms(A, "My bill again?", 1).action, "created");
  assert.equal(s.sms(A, "One more bill question", 1 + DAYS_OPEN * 864e5).action, "added");
  assert.equal(s.sms(A, "And another bill question", 2 + 2 * DAYS_OPEN * 864e5).action, "created");
});
test("same message twice creates one case", () => {
  const s = setup(), m = { id: "SM1", from: A, body: "leak" }; s.receive(m); assert.equal(s.receive(m).action, "duplicate"); assert.equal(s.cases.length, 1); assert.equal(s.cases[0].messages.length, 1);
});
test("STOP, START, HELP and short answers create no case", () => {
  const s = setup();
  assert.equal(s.sms(A, "Stop.").action, "opt-out"); assert.equal(s.sms(A, "HELP").reply, null);
  const r = s.sms(A, "leak in my street"); assert.equal(r.action, "created"); assert.equal(r.reply, null); // case yes, reply no
  assert.equal(s.sms(A, "START").action, "opt-in"); assert.equal(s.sms(X, "ok").action, "ignored"); assert.equal(s.sms(X, "").action, "ignored");
  assert.match(s.sms(X, "help").reply, /STOP/); assert.equal(s.cases.length, 1);
});
test("picture without text", () => { const r = setup().sms(A, "", undefined, { pictures: 1 }); assert.equal(r.case.type, "ZACC"); assert.equal(r.case.messages[0].pictures, 1); });
test("sensitive numbers", () => {
  assert.equal(mask("card 4111 1111 1111 1111 ok"), "card [number removed] ok"); assert.equal(mask("123-45-6789"), "[number removed]");
  assert.equal(mask("account 210000045678, phone +17575550123"), "account 210000045678, phone +17575550123");
});
test("interruption: nothing is lost, nothing is double", () => {
  const s = setup(); s.setAvailable(false); const m = { id: "Q1", from: A, body: "leak" };
  assert.equal(s.receive(m).action, "queued"); s.receive(m); s.sms(A, "still leaking"); assert.equal(s.cases.length, 0);
  assert.deepEqual(s.setAvailable(true).map((x) => x.result.action), ["created", "added"]); assert.equal(s.waiting.length, 0);
});
