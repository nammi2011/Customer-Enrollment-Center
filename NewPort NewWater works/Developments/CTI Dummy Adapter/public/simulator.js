"use strict";
const $ = (id) => document.getElementById(id);
const CUSTOMERS = [
  { name: "Alex Sample", bp: "1000123456", ca: "210000045678", phone: "+17575550123", email: "alex.sample@example.com" },
  { name: "Robin Example", bp: "1000123457", ca: "210000045679", phone: "+17575550150", email: "family@example.com" },
  { name: "Example Property Management", bp: "1000123458", ca: "210000045680", phone: "+17575550150", email: "family@example.com" },
];
const NAMES = { CALL: "Phone", CHAT: "Chat", MESSAGE: "SMS", EMAIL: "Email" };
const channelName = (e) => ({ whatsapp: "WhatsApp", messenger: "Messenger", instagram: "Instagram" })[e.ChannelId] || NAMES[e.Type];
const frame = $("adapter"), calls = new Map();

const el = (tag, text, parent) => { const e = document.createElement(tag); if (text !== undefined) e.textContent = text; if (parent) parent.append(e); return e; };
const button = (text, parent, click) => { const b = el("button", text, parent); b.className = "linkbtn"; b.onclick = click; return b; };
const clock = () => new Date().toLocaleTimeString("en-US", { hour12: false });
const toAdapter = (data) => frame.contentWindow.postMessage(data, location.origin);

function parse(data) {
  if (data && typeof data === "object") return data.payload || data;
  if (typeof data !== "string") return null;
  if (data.trim().startsWith("<")) {
    const root = new DOMParser().parseFromString(data, "text/xml").documentElement, o = {};
    if (root.nodeName !== "payload") return null;
    for (const c of root.children) o[c.nodeName === "ACTION" ? "Action" : c.nodeName] = c.textContent;
    return o;
  }
  try { const o = JSON.parse(data); return o.payload || o; } catch { return null; }
}
function find(e) {
  const hits = CUSTOMERS.filter((c) => (e.ANI ? c.phone === e.ANI : e.Email && c.email === e.Email.toLowerCase()));
  if (hits.length || !$("cad").value) return hits;
  const v = e[$("cad").value];
  return v ? CUSTOMERS.filter((c) => c.bp === v || c.ca === v) : [];
}
function ivrText(e) {
  const t = ["CustomerID", "Custom_1", "Custom_2", "Custom_3", "Custom_4"].filter((k) => e[k]).map((k) => `${k}: ${e[k]}`);
  return t.length ? "IVR data: " + t.join(", ") : "";
}
function open(customer, call) {
  if (call) { call.customer = customer.name; draw(); }
  const d = $("desk-body"); d.replaceChildren();
  el("p", customer.name, d).style.fontWeight = "600";
  el("p", `Business partner ${customer.bp}, contract account ${customer.ca}, phone ${customer.phone}, email ${customer.email}`, d);
}
function showHits(e, call) {
  const hits = find(e), d = $("desk-body");
  if (hits.length === 1) open(hits[0], call);
  else {
    d.replaceChildren();
    el("p", hits.length ? "Several customers match. Select the correct one:" : "No customer was found. The agent searches by name, address or contract account.", d);
    for (const c of hits) button(`${c.name}, ${c.ca}`, el("p", undefined, d), () => open(c, call));
  }
  if (ivrText(e)) { const p = el("p", ivrText(e), d); p.className = "note"; }
}
function draw() {
  const t = $("timeline"); t.replaceChildren();
  for (const c of [...calls.values()].reverse()) {
    const r = el("tr", undefined, t);
    for (const v of [c.channel, c.start, c.end || "", c.direction, c.from || "Unknown", c.customer || "Not assigned"]) el("td", v, r);
    const cell = el("td", undefined, r);
    if (c.rec) button("Play", cell, () => toAdapter({ type: "recordingPlayback", InteractionId: c.id, RecordingId: c.rec }));
    if (c.text) { const x = el("details", undefined, cell); el("summary", c.subject || "Transcript", x); el("pre", c.text, x); }
  }
}

window.addEventListener("message", (ev) => {
  if (ev.source !== frame.contentWindow || ev.origin !== location.origin) return;
  const e = parse(ev.data); if (!e || !NAMES[e.Type]) return;
  const id = e.ExternalReferenceID;
  $("notice").hidden = e.Action !== "NOTIFY";
  if (e.Action === "NOTIFY") { $("n-title").textContent = "New contact: " + channelName(e); $("n-text").textContent = [e.ANI || e.Email || "Unknown customer", e.Subject, e.Text || e.Transcript].filter(Boolean).join(" | "); $("n-ivr").textContent = ivrText(e); }
  if (e.Action === "ACCEPT") {
    const call = { id, channel: channelName(e), start: clock(), direction: e.EventType === "OUTBOUND" ? "Out" : "In", from: e.ANI || e.Email, subject: e.Subject, text: e.Text || e.Transcript || e.Subject };
    calls.set(id, call); showHits(e, call); draw();
  }
  if (e.EventType === "UPDATEACTIVITY" && calls.has(id)) {
    const call = calls.get(id);
    if (e.Action === "END") { call.end = clock(); call.rec = e.RecordingId; }
    if (e.Transcript) call.text = e.Transcript;
    draw();
  }
});

for (const c of CUSTOMERS) {
  const r = el("tr", undefined, $("customers"));
  button(c.name, el("td", undefined, r), () => open(c));
  el("td", c.bp, r); el("td", c.ca, r); el("td", c.email, r);
  button(c.phone, el("td", undefined, r), () => toAdapter({ Direction: "OUT", PhoneNumber: c.phone, currentSessionId: crypto.randomUUID() }));
}
