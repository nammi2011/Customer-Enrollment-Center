"use strict";
const $ = (id) => document.getElementById(id);
const { CHANNELS, toE164, buildEvent, encode, readRequest, trusted } = CtiEvents;

// ---- Which page shows this adapter? Messages go only to that address, and only if it is trusted.
const embedded = window.parent !== window;
let host = "";
if (embedded) {
  const list = window.location.ancestorOrigins;
  try { host = list && list.length ? list[0] : new URL(document.referrer).origin; } catch { host = ""; }
}
const connected = embedded && trusted(host, location.origin);
$("link").textContent = connected ? "Connected to " + host
  : embedded ? "Not connected. This address is not allowed: " + (host || "unknown")
  : "Not inside Service Cloud V2. Messages are only shown below.";
$("link").classList.toggle("bad", embedded && !connected);

// ---- Test cases. T = phone, IDs as in the Phone (CTI) Integration Setup Guide, section 9. The other channels have their own letter.
const PHONE_CASES = [
  ["T01", "One customer has the number", "known", {}, "After Answer, the Agent Desktop opens with this customer."],
  ["T04", "Several customers have the number", "shared", {}, "The agent can choose. The system does not pick one by itself."],
  ["T05", "Number is not in the system", "unknown", {}, "No customer is shown. The agent can search."],
  ["T06", "Hidden number", "hidden", {}, "No wrong customer is shown."],
  ["T07", "Number without +1", "known", { raw: true }, "Write down the result. The real adapter must correct the number."],
  ["T08", "IVR account, unknown number", "unknown", { ivr: true }, "Write down if the customer is found, with Call Attached Data set to Custom 1."],
];
const LETTER = { chat: "C", sms: "S", whatsapp: "W", messenger: "F", instagram: "I", email: "E" };
function casesFor(channel) {
  if (channel === "phone") return PHONE_CASES;
  const L = LETTER[channel], what = CHANNELS[channel].by === "email" ? "email" : "number";
  const list = [
    [L + "01", `One customer has the ${what}`, "known", {}, "After Accept, the Agent Desktop opens with this customer."],
    [L + "02", `Several customers have the ${what}`, "shared", {}, "The agent can choose. The system does not pick one by itself."],
    [L + "03", `Unknown ${what}`, "unknown", {}, "No customer is shown. The agent can search."],
  ];
  if (channel !== "email") list.push(
    [L + "04", `No ${what} is known`, "none", {}, "No wrong customer is shown. The agent can search."],
    [L + "05", `Bot asked for the account, unknown ${what}`, "unknown", { ivr: true }, "Write down if the customer is found, with Call Attached Data set to Custom 1."]);
  return list;
}
let cases = PHONE_CASES;
const DEFAULTS = {
  "n-known": "7575550123", "n-shared": "7575550150", "n-unknown": "7575550199", "n-account": "210000045678",
  "m-known": "alex.sample@example.com", "m-shared": "family@example.com", "m-unknown": "new.person@example.com", "m-team": "service@example.com",
  format: "xml", channel: "phone",
};
const CUSTOMER_TEXT = ["Hello, my water bill is much higher than last month.", "My account number is 210000045678.", "No, I have not seen a leak.", "Yes, please check the meter.", "Thank you, goodbye."];
const AGENT_TEXT = ["Hello, I will help you with this.", "Thank you. Have you seen a leak in your home?", "I can send a technician to check the meter. Is that OK?", "Done. You will get a confirmation.", "You are welcome. Goodbye."];

function load(key) { try { return localStorage.getItem("cti-" + key) ?? DEFAULTS[key]; } catch { return DEFAULTS[key]; } }
for (const [key, c] of Object.entries(CHANNELS)) $("channel").add(new Option(c.name, key));
for (const key of Object.keys(DEFAULTS)) {
  $(key).value = load(key);
  $(key).addEventListener("change", () => {
    try { localStorage.setItem("cti-" + key, $(key).value); } catch { /* storage blocked in the frame: keep the value for this session */ }
    if (key === "channel") applyChannel(); else if (key !== "format") applyCase();
  });
}
const channel = () => $("channel").value;
const hasText = (c) => !["phone", "email"].includes(c);

function applyChannel() {
  const c = channel(), by = CHANNELS[c].by;
  const fields = { phone: c === "phone", number: by === "number", email: by === "email", subject: Boolean(CHANNELS[c].channelId) || c === "email", first: hasText(c) };
  for (const l of document.querySelectorAll("[data-for]")) l.hidden = !fields[l.dataset.for];
  cases = casesFor(c);
  $("scenario").replaceChildren(...cases.map(([id, name], i) => new Option(`${id} ${name}`, i)));
  $("subject").value = c === "email" ? "Question about my water bill" : "Water bill";
  $("first").value = CUSTOMER_TEXT[0];
  applyCase(); show("idle", c === "phone" ? "No call" : "No open " + CHANNELS[c].name + " contact");
}
function applyCase() {
  const [, , source, opt, expect] = cases[$("scenario").value];
  const raw = source === "hidden" ? "anonymous" : source === "none" ? "" : $("n-" + source).value;
  $("number").value = opt.raw ? raw.replace(/\D/g, "").slice(-10) : raw;
  $("email").value = ["hidden", "none"].includes(source) ? "" : $("m-" + source).value;
  $("fix").checked = !opt.raw;
  $("CustomerID").value = "";
  $("Custom_1").value = opt.ivr ? $("n-account").value : "";
  $("Custom_2").value = opt.ivr ? "BILLING" : "";
  $("Custom_3").value = opt.ivr ? "Y" : "";
  $("Custom_4").value = "";
  if (opt.ivr) $("ivrbox").open = true;
  $("expect").textContent = expect;
}
$("scenario").addEventListener("change", applyCase);

// ---- Log
const log = [];
function addLog(direction, title, data) {
  const text = typeof data === "string" ? data : JSON.stringify(data);
  const time = new Date().toLocaleTimeString("en-US", { hour12: false });
  log.push(`${time} ${direction} ${title}\n${text}`);
  const li = document.createElement("li"), b = document.createElement("b"), code = document.createElement("code");
  b.textContent = `${time}  ${direction} ${title}`; code.textContent = text;
  li.append(b, code); $("log").prepend(li); $("count").textContent = log.length;
}
$("clear").onclick = () => { log.length = 0; $("log").replaceChildren(); $("count").textContent = 0; };
$("copy").onclick = async () => {
  try { await navigator.clipboard.writeText(log.join("\n\n")); $("copy").textContent = "Copied"; }
  catch { // clipboard is often blocked in a frame: select the text instead
    getSelection().selectAllChildren($("log")); $("copy").textContent = "Press Ctrl+C";
  }
  setTimeout(() => ($("copy").textContent = "Copy"), 2500);
};

// ---- Contact: a call, a chat, a message or an email
let call = null, phase = "idle", since = 0;

function send(step) {
  const message = encode(buildEvent(step, call), $("format").value);
  if (connected) window.parent.postMessage(message, host);
  addLog(connected ? "Sent" : "Not sent", `${CHANNELS[call.channel].name} ${step === "UPDATE" ? "transcript" : step}`, message);
}
function newContact(number, outbound) {
  const c = channel(), clean = $("fix").checked || outbound ? toE164(number) : /[a-z]/i.test(number) ? "" : number.trim();
  const ivr = {};
  if (!outbound) for (const k of ["CustomerID", "Custom_1", "Custom_2", "Custom_3", "Custom_4"]) ivr[k] = $(k).value.trim();
  return { id: crypto.randomUUID(), channel: c, number: clean, email: $("email").value.trim(), outbound, ivr,
    subject: $("subject").value.trim(), to: $("m-team").value.trim(), text: "", lines: [] };
}
const customerName = () => (CHANNELS[call.channel].by === "email" ? call.email : call.number) || (call.channel === "phone" ? "Hidden number" : "Unknown customer");
function say(asAgent, text) {
  const n = call.lines.filter((l) => l.agent === asAgent).length, samples = asAgent ? AGENT_TEXT : CUSTOMER_TEXT;
  const line = { agent: asAgent, from: asAgent ? $("m-team").value.trim() || "Agent" : customerName(), text: text || samples[Math.min(n, samples.length - 1)] };
  call.lines.push(line);
  const li = document.createElement("li");
  li.className = asAgent ? "agent" : "customer"; li.textContent = line.text;
  $("lines").append(li); li.scrollIntoView({ block: "nearest" });
  return line.text;
}
function show(next, text) {
  phase = next; since = Date.now();
  const c = channel(), phone = c === "phone", mail = c === "email";
  $("state").textContent = text;
  $("who").textContent = call ? customerName() : "";
  $("callbox").dataset.phase = next;
  $("channel").disabled = next !== "idle";
  $("ring").hidden = next !== "idle";
  $("ring").textContent = phone ? "Ring" : mail ? "Email arrives" : "Customer writes";
  $("outbound").hidden = next !== "idle" || CHANNELS[c].type !== "MESSAGE";
  $("answer").hidden = next !== "ringing";
  $("answer").textContent = phone ? "Answer" : "Accept";
  $("transfer").hidden = next !== "talking";
  $("hangup").hidden = next === "idle" || (mail && next === "ringing");
  $("hangup").textContent = next === "ringing" ? (phone ? "Caller hangs up" : "Customer leaves") : phone ? "Hang up" : mail ? "Done" : "End " + (c === "chat" ? "chat" : "conversation");
  $("talk").hidden = !(call && hasText(c));
  for (const id of ["text", "say", "reply"]) $(id).disabled = next !== "talking";
  $("update").hidden = c !== "chat"; $("update").disabled = next !== "talking";
  tick();
}
function tick() {
  if (phase !== "talking" || channel() === "email") { $("timer").textContent = ""; return; }
  const s = Math.floor((Date.now() - since) / 1000);
  $("timer").textContent = `${Math.floor(s / 60)}:${String(s % 60).padStart(2, "0")}`;
}
setInterval(tick, 1000);

function finish(text) { call = null; $("text").value = ""; show("idle", text); }
function away() {
  $("warn").textContent = $("agent").value === "Away" ? "The agent is away. Set the agent to Available first." : "";
  return $("agent").value === "Away";
}
$("agent").addEventListener("change", () => ($("warn").textContent = ""));
$("ring").onclick = () => {
  if (away()) return;
  const typed = $("number").value;
  call = newContact(typed, false); $("lines").replaceChildren();
  if (CHANNELS[call.channel].by === "number" && !call.number && !/anonymous/i.test(typed) && typed.trim()) $("warn").textContent = "This number is not valid. The contact is sent without a number.";
  if (hasText(call.channel)) call.text = say(false, $("first").value.trim());
  send("NOTIFY"); show("ringing", call.channel === "phone" ? "Ringing" : "New " + CHANNELS[call.channel].name + (call.channel === "chat" ? " request" : call.channel === "email" ? "" : " message"));
};
$("outbound").onclick = () => {
  if (away()) return;
  if (!toE164($("number").value)) { $("warn").textContent = "Enter a valid customer number first."; return; }
  call = newContact($("number").value, true); $("lines").replaceChildren();
  call.text = say(true, "Hello, this is your water service. Your meter check is tomorrow at 10 AM. Is this OK?");
  send("ACCEPT"); show("talking", "Conversation started by the agent");
};
$("answer").onclick = () => { send("ACCEPT"); show("talking", call.channel === "phone" ? "Call is active" : CHANNELS[call.channel].name + " is active"); };
$("say").onclick = () => { say(true, $("text").value.trim()); $("text").value = ""; };
$("reply").onclick = () => { say(false, $("text").value.trim()); $("text").value = ""; };
$("text").addEventListener("keydown", (ev) => { if (ev.key === "Enter") $("say").click(); });
$("update").onclick = () => send("UPDATE");
$("transfer").onclick = () => { send("TRANSFER"); finish(call.channel === "phone" ? "Call was transferred" : "Contact was transferred"); };
$("hangup").onclick = () => {
  const answered = phase === "talking", c = call.channel;
  if (c === "email") return finish("Email is done"); // SAP describes no END event for email
  if (c === "phone" && answered && $("record").checked) call.recordingId = "REC_" + call.id.replace(/-/g, "").toUpperCase();
  if (!answered) call.lines = [];
  send("END");
  finish(c === "phone" ? (answered ? "Call ended" : "Caller hung up") : answered ? "Conversation ended. The transcript was sent." : "Customer left");
};

// ---- Messages from Service Cloud V2
window.addEventListener("message", (ev) => {
  if (!connected || ev.source !== window.parent || ev.origin !== host) return;
  const request = readRequest(ev.data);
  if (!request) return addLog("Received", "other message", ev.data);
  addLog("Received", request.kind === "call" ? "click to call" : "play recording", ev.data);
  $("warn").textContent = "";
  if (request.kind === "play") { $("warn").textContent = "Playing the test tone for " + (request.recordingId || "unknown recording"); return tone(); }
  if (phase !== "idle") { $("warn").textContent = "A contact is already active. The new call was not started."; return; }
  if (!toE164(request.number)) { $("warn").textContent = "Invalid phone number: " + request.number; return; }
  if (channel() !== "phone") { $("channel").value = "phone"; applyChannel(); }
  call = newContact(request.number, true);
  send("ACCEPT"); show("talking", "Outbound call is active");
});

function tone() {
  try {
    const a = new AudioContext(), o = a.createOscillator(), g = a.createGain();
    g.gain.value = 0.1; o.connect(g).connect(a.destination); o.start(); o.stop(a.currentTime + 1.5);
    o.onended = () => a.close();
  } catch { /* no sound device */ }
}

applyChannel();
