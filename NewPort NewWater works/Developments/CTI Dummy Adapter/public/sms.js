"use strict";
const $ = (id) => document.getElementById(id);
const el = (tag, text, parent, cls) => { const e = document.createElement(tag); if (text !== undefined) e.textContent = text; if (cls) e.className = cls; if (parent) parent.append(e); return e; };
const { toE164 } = CtiEvents;
const KNOWN = "+17575550123", SHARED = "+17575550150", UNKNOWN = "+17575550199";
const CUSTOMERS = [
  { name: "Alex Sample", bp: "1000123456", phone: KNOWN },
  { name: "Robin Example", bp: "1000123457", phone: SHARED },
  { name: "Example Property Management", bp: "1000123458", phone: SHARED },
];
const TESTS = [
  ["A01", "Leak, one customer", KNOWN, "There is a water leak in front of my house.", "A new case with priority Immediate and the customer. The customer gets the case number."],
  ["A02", "Second SMS to the same case", KNOWN, "The water is now on the street. Please hurry.", "After A01: no new case. The text is added to the open case."],
  ["A03", "High bill", SHARED, "My bill is much higher than last month.", "Two customers have this number: a new case without a customer. The agent selects one."],
  ["A04", "Unknown number", UNKNOWN, "The water is brown since this morning.", "A new case without a customer. The agent searches."],
  ["A05", "Only a short answer", "+17575550160", "Thanks", "No case, because no case is open for this number."],
  ["A06", "Customer sends STOP", UNKNOWN, "STOP", "No case. The customer gets no more replies."],
  ["A07", "Customer sends HELP", "+17575550160", "HELP", "No case. The customer gets the standard help text."],
  ["A08", "Card number in the text", "+17575550161", "Please pay my bill with card 4111 1111 1111 1111", "A new case. The card number is removed."],
];
const service = SmsService.createService({ customers: CUSTOMERS, phone: "757-555-0100" });
let live = false, last = null;

TESTS.forEach(([id, name], i) => $("test").add(new Option(`${id} ${name}`, i)));
const apply = () => { const [, , from, body, expect] = TESTS[$("test").value]; $("from").value = from; $("body").value = body; $("expect").textContent = expect; };
$("test").addEventListener("change", apply); apply();

function bubble(text, cls) { const li = el("li", text, $("lines"), cls); li.scrollIntoView({ block: "nearest" }); }
function showSteps(title, steps) {
  $("idle").hidden = true;
  const li = el("li"); el("b", title, li); const ul = el("ul", undefined, li);
  for (const s of steps) el("li", s, ul);
  $("steps").prepend(li);
}
function showCases(cases) {
  $("nocase").hidden = cases.length > 0; $("cases").replaceChildren();
  for (const c of [...cases].reverse()) {
    const box = el("article", undefined, $("cases")); el("h3", `Case ${c.number}: ${c.topic}`, box);
    const dl = el("dl", undefined, box);
    for (const [k, v] of [["Status", c.status], ["Priority", c.priority], ["Type", c.type], ["Team", c.team], ["Source", c.source],
      ["Customer", c.customer ? `${c.customer.name}, ${c.customer.bp}` : c.matches ? `Not assigned. ${c.matches} customers have this number` : "Not assigned. Number is unknown"], ["Phone", c.from]]) { el("dt", k, dl); el("dd", v, dl); }
    const ul = el("ul", undefined, box, "texts");
    for (const m of c.messages) el("li", m.text, ul);
    if (!live && c.status !== "Closed") el("button", "Close case", box).onclick = () => { service.close(c.number); showCases(service.cases); };
  }
}
const TITLE = { created: "New case", added: "Added to the open case", duplicate: "Same SMS again: ignored", queued: "Waiting", ignored: "No case", "opt-out": "No more SMS", "opt-in": "SMS allowed again", help: "Help" };
function show(result, msg) { showSteps(`${TITLE[result.action]}: "${SmsService.mask(msg.body).slice(0, 40)}"`, result.steps); if (result.reply) bubble(result.reply, "agent"); }

async function deliver(msg) {
  $("warn").textContent = "";
  if (!live) { show(service.receive(msg), msg); showCases(service.cases); return; }
  $("send").disabled = $("again").disabled = true;
  try {
    const r = await fetch("/api/sms", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ...msg, caseType: $("type").value }) }), data = await r.json();
    if (data.error) { showSteps("Error from SAP", [data.error]); $("warn").textContent = "The case was not saved. See step 2."; } else { show(data.result, msg); showCases(data.cases); }
  } catch { $("warn").textContent = "The service on this computer does not answer."; }
  $("send").disabled = $("again").disabled = false;
}
$("send").onclick = () => {
  const from = toE164($("from").value);
  if (!from) { $("warn").textContent = "Enter a valid phone number."; return; }
  last = { id: "SM" + crypto.randomUUID().replace(/-/g, ""), from, body: $("body").value };
  bubble($("body").value || "(empty)", "customer"); $("again").disabled = false; deliver(last);
};
$("again").onclick = () => deliver(last);
$("down").onchange = () => { for (const { msg, result } of service.setAvailable(!$("down").checked)) show(result, msg); showCases(service.cases); };

// Started with start-sms-live.cmd? Then this page creates real cases.
fetch("/api/info").then(async (r) => {
  if (r.status === 404) return;
  const data = await r.json(); live = true; $("down").closest("label").hidden = true;
  if (data.error) { $("mode").textContent = "No connection to SAP. " + data.error; $("mode").className = "bad"; $("send").disabled = true; return; }
  $("mode").textContent = `Real cases are created in ${data.tenant}. Use a test tenant and fictitious customers only. No real SMS is sent.`; $("mode").className = "bad";
  $("typebox").hidden = false; for (const t of data.types) $("type").add(new Option(`${t.code} ${t.name}`, t.code));
}).catch(() => {});
