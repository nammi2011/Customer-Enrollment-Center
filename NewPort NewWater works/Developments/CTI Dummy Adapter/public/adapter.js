"use strict";
const $ = (id) => document.getElementById(id);
const { toE164, buildEvent, encode, readRequest, trusted } = CtiEvents;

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

// ---- Test cases. IDs are those of the Phone (CTI) Integration Setup Guide, section 9.
const CASES = [
  ["T01", "One customer has the number", "known", {}, "After Answer, the Agent Desktop opens with this customer."],
  ["T04", "Several customers have the number", "shared", {}, "The agent can choose. The system does not pick one by itself."],
  ["T05", "Number is not in the system", "unknown", {}, "No customer is shown. The agent can search."],
  ["T06", "Hidden number", "hidden", {}, "No wrong customer is shown."],
  ["T07", "Number without +1", "known", { raw: true }, "Write down the result. The real adapter must correct the number."],
  ["T08", "IVR account, unknown number", "unknown", { ivr: true }, "Write down if the customer is found, with Call Attached Data set to Custom 1."],
];
const DEFAULTS = { "n-known": "7575550123", "n-shared": "7575550150", "n-unknown": "7575550199", "n-account": "210000045678", format: "xml" };

function load(key) { try { return localStorage.getItem("cti-" + key) ?? DEFAULTS[key]; } catch { return DEFAULTS[key]; } }
for (const key of Object.keys(DEFAULTS)) {
  $(key).value = load(key);
  $(key).addEventListener("change", () => {
    try { localStorage.setItem("cti-" + key, $(key).value); } catch { /* storage blocked in the frame: keep the value for this session */ }
    if (key !== "format") applyCase();
  });
}
CASES.forEach(([id, name], i) => $("scenario").add(new Option(`${id} ${name}`, i)));

function applyCase() {
  const [, , source, opt, expect] = CASES[$("scenario").value];
  const raw = source === "hidden" ? "anonymous" : $("n-" + source).value;
  $("number").value = opt.raw ? raw.replace(/\D/g, "").slice(-10) : raw;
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

// ---- Call
let call = null, phase = "idle", since = 0;

function send(step) {
  const message = encode(buildEvent(step, call), $("format").value);
  if (connected) window.parent.postMessage(message, host);
  addLog(connected ? "Sent" : "Not sent", step, message);
}
function newCall(number, outbound) {
  const clean = $("fix").checked || outbound ? toE164(number) : /[a-z]/i.test(number) ? "" : number.trim();
  const ivr = {};
  if (!outbound) for (const k of ["CustomerID", "Custom_1", "Custom_2", "Custom_3", "Custom_4"]) ivr[k] = $(k).value.trim();
  return { id: crypto.randomUUID(), number: clean, outbound, ivr };
}
function show(next, text) {
  phase = next; since = Date.now();
  $("state").textContent = text;
  $("who").textContent = call ? call.number || "Hidden number" : "";
  $("callbox").dataset.phase = next;
  $("ring").hidden = next !== "idle";
  $("answer").hidden = next !== "ringing";
  $("transfer").hidden = next !== "talking";
  $("hangup").hidden = next === "idle";
  $("hangup").textContent = next === "ringing" ? "Caller hangs up" : "Hang up";
  tick();
}
function tick() {
  if (phase !== "talking") { $("timer").textContent = ""; return; }
  const s = Math.floor((Date.now() - since) / 1000);
  $("timer").textContent = `${Math.floor(s / 60)}:${String(s % 60).padStart(2, "0")}`;
}
setInterval(tick, 1000);

$("agent").addEventListener("change", () => ($("warn").textContent = ""));
$("ring").onclick = () => {
  $("warn").textContent = "";
  if ($("agent").value === "Away") { $("warn").textContent = "The agent is away. Set the agent to Available first."; return; }
  const typed = $("number").value;
  call = newCall(typed, false);
  if (!call.number && !/anonymous/i.test(typed) && typed.trim()) $("warn").textContent = "This number is not valid. The call is sent without a number.";
  send("NOTIFY"); show("ringing", "Ringing");
};
$("answer").onclick = () => { send("ACCEPT"); show("talking", "Call is active"); };
$("transfer").onclick = () => { send("TRANSFER"); show("idle", "Call was transferred"); call = null; };
$("hangup").onclick = () => {
  const answered = phase === "talking";
  if (answered && $("record").checked) call.recordingId = "REC_" + call.id.replace(/-/g, "").toUpperCase();
  send("END");
  call = null; show("idle", answered ? "Call ended" : "Caller hung up");
};

// ---- Messages from Service Cloud V2
window.addEventListener("message", (ev) => {
  if (!connected || ev.source !== window.parent || ev.origin !== host) return;
  const request = readRequest(ev.data);
  if (!request) return addLog("Received", "other message", ev.data);
  addLog("Received", request.kind === "call" ? "click to call" : "play recording", ev.data);
  $("warn").textContent = "";
  if (request.kind === "play") { $("warn").textContent = "Playing the test tone for " + (request.recordingId || "unknown recording"); return tone(); }
  if (phase !== "idle") { $("warn").textContent = "A call is already active. The new call was not started."; return; }
  if (!toE164(request.number)) { $("warn").textContent = "Invalid phone number: " + request.number; return; }
  call = newCall(request.number, true);
  send("ACCEPT"); show("talking", "Outbound call is active");
});

function tone() {
  try {
    const a = new AudioContext(), o = a.createOscillator(), g = a.createGain();
    g.gain.value = 0.1; o.connect(g).connect(a.destination); o.start(); o.stop(a.currentTime + 1.5);
    o.onended = () => a.close();
  } catch { /* no sound device */ }
}

applyCase(); show("idle", "No call");
