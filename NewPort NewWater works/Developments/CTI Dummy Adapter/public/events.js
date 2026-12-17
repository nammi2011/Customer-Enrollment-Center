// Builds the messages for SAP Service Cloud V2 (SAP guide "Third-Party CTI Providers", 19 August 2026).
// Used by the adapter page and by the automatic tests.
(function (root) {
  "use strict";

  // SAP KBA 3705829: the number needs + and country code.
  // Returns "" for a hidden or unusable number.
  function toE164(input) {
    const text = String(input || "").trim(), digits = text.replace(/\D/g, "");
    if (/[a-z]/i.test(text)) return "";
    if (text.startsWith("+")) return digits.length >= 8 && digits.length <= 15 ? "+" + digits : "";
    if (digits.length === 10) return "+1" + digits;
    if (digits.length === 11 && digits[0] === "1") return "+" + digits;
    return "";
  }

  const IVR = ["CustomerID", "Custom_1", "Custom_2", "Custom_3", "Custom_4"];

  // Type and ChannelId as in the SAP guide. "by" is the value that identifies the customer.
  const CHANNELS = {
    phone: { name: "Phone", type: "CALL", by: "number" },
    chat: { name: "Chat", type: "CHAT", by: "email" },
    sms: { name: "SMS", type: "MESSAGE", by: "number" },
    whatsapp: { name: "WhatsApp", type: "MESSAGE", by: "number", channelId: "whatsapp" },
    messenger: { name: "Facebook Messenger", type: "MESSAGE", by: "number", channelId: "messenger" },
    instagram: { name: "Instagram", type: "MESSAGE", by: "number", channelId: "instagram" },
    email: { name: "Email", type: "EMAIL", by: "email" },
  };

  // SAP accepts plain text only: one line for each message, "sender : text".
  const transcript = (lines) => (lines || []).map((l) => `${l.from} : ${l.text}`).join("\n");

  // step: NOTIFY, ACCEPT, TRANSFER, END, or UPDATE (transcript during a chat, sent without Action)
  function buildEvent(step, c) {
    const ch = CHANNELS[c.channel || "phone"], closing = step === "END" || step === "UPDATE";
    const e = { Type: ch.type, EventType: closing ? "UPDATEACTIVITY" : c.outbound ? "OUTBOUND" : "INBOUND" };
    if (step !== "UPDATE") e.Action = step;
    if (ch.by === "email") { if (c.email) e.Email = c.email; }
    else if (c.number && !(closing && ch.type === "MESSAGE")) e.ANI = c.number;
    if (!closing && ch.channelId) { e.Subject = c.subject; e.Transcript = c.text; }
    else if (!closing && ch.type === "MESSAGE") e.Text = c.text;
    if (ch.type === "EMAIL") e.Subject = c.subject;
    e.ExternalReferenceID = c.id;
    if (step === "TRANSFER") e.ExternalOriginalReferenceID = c.id;
    if (ch.type === "EMAIL") e.ToAddress = encodeURIComponent(c.to || ""); // SAP sample: support%40...
    if (closing) {
      if (c.recordingId) e.RecordingId = c.recordingId;
      if (c.lines && c.lines.length) e.Transcript = transcript(c.lines);
    } else {
      for (const k of IVR) if (c.ivr && c.ivr[k]) e[k] = c.ivr[k];
    }
    if (ch.channelId) e.ChannelId = ch.channelId;
    return e;
  }

  const esc = (v) => String(v).replace(/[<>&'"]/g, (c) => ({ "<": "&lt;", ">": "&gt;", "&": "&amp;", "'": "&apos;", '"': "&quot;" })[c]);

  // format: xml, xml-action (tag ACTION as in one SAP sample), json, json-payload, object
  function encode(event, format) {
    if (format === "json") return JSON.stringify(event);
    if (format === "json-payload") return JSON.stringify({ payload: event });
    if (format === "object") return { ...event };
    const tag = (k) => (format === "xml-action" && k === "Action" ? "ACTION" : k);
    return '<?xml version="1.0" encoding="UTF-8"?><payload>' +
      Object.entries(event).map(([k, v]) => `<${tag(k)}>${esc(v)}</${tag(k)}>`).join("") + "</payload>";
  }

  // Message from Service Cloud V2: click to call, or play a recording. Returns null for anything else.
  function readRequest(data) {
    let d = data;
    if (typeof d === "string") { try { d = JSON.parse(d); } catch { return null; } }
    if (!d || typeof d !== "object") return null;
    if (d.payload && typeof d.payload === "object") d = d.payload;
    if (String(d.Direction).toUpperCase() === "OUT" && d.PhoneNumber) return { kind: "call", number: String(d.PhoneNumber) };
    if (d.type === "recordingPlayback") return { kind: "play", recordingId: String(d.RecordingId || ""), interactionId: String(d.InteractionId || "") };
    return null;
  }

  const trusted = (origin, own) => origin === own || /^https:\/\/([a-z0-9-]+\.)+cloud\.sap$/i.test(origin);

  const api = { CHANNELS, toE164, buildEvent, encode, readRequest, trusted };
  if (typeof module !== "undefined") module.exports = api; else root.CtiEvents = api;
})(globalThis);
