// Uses a pretend SAP tenant. Nothing is sent to a real system.
const { test } = require("node:test"), assert = require("node:assert/strict");
const { createLive } = require("./sms-live.js");
function pretendSap(fail = {}) {
  const posts = []; let n = 100; const state = { posts, status: "OPEN", fail };
  state.fetch = async (url, o) => {
    const u = new URL(url), path = u.pathname.replace("/sap/c4c/api/v1/", ""), body = o.body && JSON.parse(o.body);
    assert.equal(o.headers.Authorization, "Basic " + Buffer.from("u:p").toString("base64"));
    const code = state.fail[path]; if (code && o.method === "POST") { const s = typeof code === "function" ? code(body) : code; if (s) return new Response(JSON.stringify({ error: { message: "problem" } }), { status: s }); }
    if (o.method === "POST") { posts.push({ path, body }); return Response.json({ value: { id: "id-" + ++n, displayId: String(n) } }, { status: 201 }); }
    if (path.endsWith("priorities")) return Response.json({ value: [{ code: "1", description: "Immediate" }, { code: "3", description: "Normal" }] });
    if (path.endsWith("caseTypes")) return Response.json({ value: [{ code: "SMPL", description: "Sample" }] });
    if (path.endsWith("individualCustomers")) return Response.json({ value: [{ id: "c1", displayId: "1001500", formattedName: "CTI Test", defaultCommunication: { mobileFormattedNumber: "+1 757-555-0123" } }, { id: "c2", defaultCommunication: { phoneFormattedNumber: "+1 757-555-9999" } }] });
    if (path.startsWith("case-service/cases/")) return Response.json({ value: { lifeCycleStatus: state.status } });
    return Response.json({ value: [] });
  };
  return state;
}
const setup = async (fail) => { const sap = pretendSap(fail), live = createLive({ base: "https://t.crm.cloud.sap", user: "u", password: "p", fetch: sap.fetch }); await live.start(); return { sap, live }; };
const sms = (id, body, from = "+17575550123") => ({ id, from, body });

test("note, case and linked interaction", async () => {
  const { sap, live } = await setup(), r = await live.receive(sms("1", "Leak <b> in street"), "SMPL");
  assert.deepEqual(sap.posts.map((p) => p.path), ["note-service/notes", "case-service/cases", "chat-service/chats"]);
  assert.match(sap.posts[0].body.htmlContent, /Leak &lt;b&gt; in street/);
  assert.deepEqual(sap.posts[1].body, { subject: "SMS: Leak <b> in street", caseType: "SMPL", priority: "1", description: { noteId: "id-101" }, individualCustomer: { id: "c1" } });
  assert.deepEqual(sap.posts[2].body.relatedObjects, [{ objectId: "id-102", type: "2886" }]); assert.equal(sap.posts[2].body.phoneNumber, "+17575550123");
  assert.equal(r.case.number, "102"); assert.match(r.reply, /case number is 102/);
});
test("two quick messages: one case, two interactions", async () => {
  const { sap, live } = await setup(); await Promise.all([live.receive(sms("1", "My bill?"), "SMPL"), live.receive(sms("2", "Hello?"), "SMPL")]);
  assert.equal(sap.posts.filter((p) => p.path.endsWith("cases")).length, 1); assert.equal(sap.posts.filter((p) => p.path.endsWith("chats")).length, 2);
});
test("closed in SAP: next message creates a new case", async () => {
  const { sap, live } = await setup(); await live.receive(sms("1", "My bill?"), "SMPL"); sap.status = "CLOSED";
  assert.equal((await live.receive(sms("2", "Bill again?"), "SMPL")).action, "created");
});
test("unknown number: case without customer", async () => {
  const { sap, live } = await setup(); await live.receive(sms("1", "My bill?", "+17575550199"), "SMPL");
  assert.equal(sap.posts[1].body.individualCustomer, undefined);
});
test("case fails: nothing is remembered, the same message can be sent again", async () => {
  const { sap, live } = await setup({ "case-service/cases": 403 }); await assert.rejects(live.receive(sms("1", "leak"), "SMPL"), /403 problem/);
  sap.fail = {}; assert.equal((await live.receive(sms("1", "leak"), "SMPL")).action, "created");
});
test("interaction fails: case stays and the problem is shown", async () => {
  const { live } = await setup({ "chat-service/chats": 403 }), r = await live.receive(sms("1", "leak"), "SMPL");
  assert.equal(r.action, "created"); assert.match(r.steps.at(-1), /NOT saved.*403/);
});
test("unknown channel value: second try without it", async () => {
  const { sap, live } = await setup({ "chat-service/chats": (b) => b.channel && 400 }); await live.receive(sms("1", "leak"), "SMPL");
  assert.equal(sap.posts.at(-1).path, "chat-service/chats"); assert.equal(sap.posts.at(-1).body.channel, undefined);
});
test("STOP writes nothing in SAP", async () => { const { sap, live } = await setup(); await live.receive(sms("1", "STOP"), "SMPL"); assert.equal(sap.posts.length, 0); });
