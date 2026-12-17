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

  // step: NOTIFY, ACCEPT, TRANSFER or END
  function buildEvent(step, call) {
    const e = {
      Type: "CALL",
      EventType: step === "END" ? "UPDATEACTIVITY" : call.outbound ? "OUTBOUND" : "INBOUND",
      Action: step,
    };
    if (call.number) e.ANI = call.number;
    e.ExternalReferenceID = call.id;
    if (step === "TRANSFER") e.ExternalOriginalReferenceID = call.id;
    if (step === "END") {
      if (call.recordingId) e.RecordingId = call.recordingId;
    } else {
      for (const k of IVR) if (call.ivr && call.ivr[k]) e[k] = call.ivr[k];
    }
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

  const api = { toE164, buildEvent, encode, readRequest, trusted };
  if (typeof module !== "undefined") module.exports = api; else root.CtiEvents = api;
})(globalThis);
