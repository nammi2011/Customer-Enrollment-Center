const test = require("node:test"), assert = require("node:assert");
const { toE164, buildEvent, encode, readRequest, trusted } = require("./public/events.js");

test("number format", () => {
  for (const n of ["7575550123", "17575550123", "(757) 555-0123", "+1 757 555 0123"]) assert.equal(toE164(n), "+17575550123");
  for (const n of ["", "anonymous", "12345", null]) assert.equal(toE164(n), "");
});
test("events follow the SAP guide", () => {
  const call = { id: "A1", number: "+17575550123", ivr: { Custom_1: "210000045678", Custom_2: "" }, recordingId: "REC_1" };
  assert.deepEqual(buildEvent("NOTIFY", call), { Type: "CALL", EventType: "INBOUND", Action: "NOTIFY", ANI: "+17575550123", ExternalReferenceID: "A1", Custom_1: "210000045678" });
  assert.deepEqual(buildEvent("END", call), { Type: "CALL", EventType: "UPDATEACTIVITY", Action: "END", ANI: "+17575550123", ExternalReferenceID: "A1", RecordingId: "REC_1" });
  assert.ok(!("ANI" in buildEvent("NOTIFY", { id: "A2", number: "" })));
});
test("formats", () => {
  const e = { Action: "NOTIFY", Custom_2: "A&B <x>" };
  assert.match(encode(e, "xml"), /<Action>NOTIFY<\/Action><Custom_2>A&amp;B &lt;x&gt;<\/Custom_2>/);
  assert.match(encode(e, "xml-action"), /<ACTION>NOTIFY<\/ACTION>/);
  assert.deepEqual(JSON.parse(encode(e, "json")), e);
  assert.deepEqual(JSON.parse(encode(e, "json-payload")).payload, e);
});
test("requests from Service Cloud V2", () => {
  const r = { Direction: "OUT", PhoneNumber: "+1 7575550123", currentSessionId: "x" };
  assert.equal(readRequest(r).kind, "call");
  assert.equal(readRequest(JSON.stringify(r)).number, "+1 7575550123");
  assert.equal(readRequest({ type: "recordingPlayback", RecordingId: "REC_1" }).recordingId, "REC_1");
  for (const x of ["hello", null, {}, 5]) assert.equal(readRequest(x), null);
});
test("trusted addresses", () => {
  assert.ok(trusted("https://my1000001.us1.test.crm.cloud.sap", "http://localhost:8080"));
  for (const o of ["https://evil.com", "https://cloud.sap.evil.com", "http://a.cloud.sap", "https://evilcloud.sap"]) assert.ok(!trusted(o, "http://localhost:8080"), o);
});
test("chat", () => {
  const c = { channel: "chat", id: "C1", email: "a@example.com", lines: [{ from: "a@example.com", text: "Hi" }, { from: "service@example.com", text: "Hello" }] };
  assert.deepEqual(buildEvent("NOTIFY", c), { Type: "CHAT", EventType: "INBOUND", Action: "NOTIFY", Email: "a@example.com", ExternalReferenceID: "C1" });
  const t = "a@example.com : Hi\nservice@example.com : Hello";
  assert.deepEqual(buildEvent("END", c), { Type: "CHAT", EventType: "UPDATEACTIVITY", Action: "END", Email: "a@example.com", ExternalReferenceID: "C1", Transcript: t });
  assert.deepEqual(buildEvent("UPDATE", c), { Type: "CHAT", EventType: "UPDATEACTIVITY", Email: "a@example.com", ExternalReferenceID: "C1", Transcript: t });
});
test("SMS", () => {
  const c = { channel: "sms", id: "S1", number: "+17575550123", text: "Hi", lines: [{ from: "+17575550123", text: "Hi" }] };
  assert.deepEqual(buildEvent("ACCEPT", c), { Type: "MESSAGE", EventType: "INBOUND", Action: "ACCEPT", ANI: "+17575550123", Text: "Hi", ExternalReferenceID: "S1" });
  assert.deepEqual(buildEvent("END", c), { Type: "MESSAGE", EventType: "UPDATEACTIVITY", Action: "END", ExternalReferenceID: "S1", Transcript: "+17575550123 : Hi" });
});
test("messaging apps", () => {
  for (const channel of ["whatsapp", "messenger", "instagram"]) {
    const c = { channel, id: "W1", number: "+17575550123", subject: "Bill", text: "Hi", lines: [{ from: "+17575550123", text: "Hi" }] };
    assert.deepEqual(buildEvent("NOTIFY", c), { Type: "MESSAGE", EventType: "INBOUND", Action: "NOTIFY", ANI: "+17575550123", Subject: "Bill", Transcript: "Hi", ExternalReferenceID: "W1", ChannelId: channel });
    assert.deepEqual(buildEvent("END", c), { Type: "MESSAGE", EventType: "UPDATEACTIVITY", Action: "END", ExternalReferenceID: "W1", Transcript: "+17575550123 : Hi", ChannelId: channel });
  }
});
test("email", () => {
  const c = { channel: "email", id: "E1", email: "a@example.com", subject: "Bill", to: "service@example.com" };
  assert.deepEqual(buildEvent("ACCEPT", c), { Type: "EMAIL", EventType: "INBOUND", Action: "ACCEPT", Email: "a@example.com", Subject: "Bill", ExternalReferenceID: "E1", ToAddress: "service%40example.com" });
});
