// SMS service: decides what happens with an inbound SMS before an agent is involved (design SC-I07).
// This file has no screen and no connection, so that the rules can be tested. Used by sms.html and by the automatic tests.
(function (root) {
  "use strict";

  const DAYS_OPEN = 7; // a new SMS belongs to the open case if the last message is not older than this
  const STOP = ["stop", "stopall", "unsubscribe", "cancel", "end", "quit"], START = ["start", "unstop"], HELP = ["help", "info"];
  const SMALL_TALK = /^(ok(ay)?|thanks?( you)?( (so|very) much)?|thx|yes|no|got it|great|bye|gracias|si)$/;

  // First match wins. Case types, priorities and teams as in the Configuration Guide (5.0.0A, 5.0.0Q).
  const TOPICS = [
    { name: "Water quality, illness", type: "ZWQL", priority: "Immediate", team: "Water Quality", words: /\b(sick\b(?! of)|ill\b|vomit|nausea|rash\b|enferm)/ },
    { name: "Leak, main break or no water", type: "ZINC", priority: "Immediate", team: "Field Services Dispatch", words: /\b(leak|burst|broken (pipe|main)|main break|flood|gush|water in the street|(no|without|lost) (running )?water\b|water (is|went|has been) (off|out)\b|fuga|sin agua)/ },
    { name: "Water quality", type: "ZWQL", priority: "Normal", team: "Water Quality", words: /\b(brown|yellow|cloudy|dirty|discolou?red|smell|odou?r|taste|rust|agua sucia)/ },
    { name: "High bill", type: "ZHBL", priority: "Normal", team: "Customer Service Center", words: /\b(high(er)? (water )?bill|bill .{0,30}\b(high|higher|too much|doubled)|factura .{0,20}alta)/ },
    { name: "Payment", type: "ZPAY", priority: "Normal", team: "Credit & Collections", words: /\b(payment (plan|arrangement)|more time to pay|can(not|'t|’t) pay|extension)/ },
    { name: "Billing", type: "ZBIL", priority: "Normal", team: "Customer Service Center", words: /\b(bill|invoice|charge|paid|payment|factura)/ },
    { name: "Moving", type: "ZMOV", priority: "Normal", team: "Customer Service Center", words: /\b(mov(e|ing) (in|out)|moving|transfer (my )?service|new address|mudanza)/ },
    { name: "Meter", type: "ZMTR", priority: "Normal", team: "Metering & AMI", words: /\b(meter|medidor)/ },
  ];
  const OTHER = { name: "Other question", type: "ZACC", priority: "Normal", team: "Customer Service Center" };

  // "No leak" must not create an urgent case. Other ways to say it stay urgent: that is the safe side.
  const topicOf = (text) => {
    const t = text.toLowerCase().replace(/\b(no|without)( (a|any|visible|signs? of))* leaks?\b/g, "");
    return TOPICS.find((x) => x.words.test(t)) || OTHER;
  };

  // Card and social security numbers are removed before anything is saved. A contract account (12 digits) stays.
  const mask = (text) => text.replace(/\b\d(?:[ -]?\d){12,18}\b/g, "[number removed]").replace(/\b\d{3}-\d{2}-\d{4}\b/g, "[number removed]");

  function createService({ customers = [], phone = "[phone number]", firstCase = 5001 } = {}) {
    const cases = [], seen = new Set(), optedOut = new Set(), waiting = [];
    let next = firstCase, available = true;

    // msg: { id, from, body, pictures }. "found": customers with this number, if they were read from a real tenant.
    function receive(msg, now = Date.now(), found) {
      const steps = [], done = (action, rest = {}) => ({ action, steps, ...rest });
      if (seen.has(msg.id)) { steps.push("The message ID is already known. The SMS is ignored."); return done("duplicate"); }
      steps.push("The message ID is new.");
      if (!available) {
        if (!waiting.some((w) => w.msg.id === msg.id)) waiting.push({ msg, now });
        steps.push("Service Cloud V2 does not answer. The SMS waits in the queue and is tried again.");
        return done("queued");
      }
      seen.add(msg.id);

      const body = mask(String(msg.body || "").trim()), word = body.toLowerCase().replace(/[.!,]/g, "").trim();
      if (body !== String(msg.body || "").trim()) steps.push("A card or social security number was removed from the text.");
      if (STOP.includes(word)) { optedOut.add(msg.from); steps.push("The customer wants no more SMS. No case."); return done("opt-out"); }
      if (START.includes(word)) { optedOut.delete(msg.from); steps.push("The customer allows SMS again. No case."); return done("opt-in"); }
      const answer = (text) => { if (optedOut.has(msg.from)) { steps.push("No reply, because the customer sent STOP before."); return null; } return text; };
      if (HELP.includes(word)) { steps.push("Standard help text. No case."); return done("help", { reply: answer(`Newport News Waterworks. Write your question, or call ${phone}. Reply STOP for no more messages.`) }); }
      if (!body && !msg.pictures) { steps.push("The SMS is empty. No case."); return done("ignored"); }

      const entry = { id: msg.id, at: now, text: body || "Picture without text", pictures: msg.pictures || 0 };
      const topic = topicOf(body);
      const old = cases.filter((c) => c.from === msg.from && c.status !== "Closed" && now - c.messages.at(-1).at <= DAYS_OPEN * 864e5).at(-1);
      const reported = cases.find((c) => c.from === msg.from && c.status !== "Closed" && c.type === topic.type);
      const target = topic.priority === "Immediate" ? reported : old;
      if (target) {
        target.messages.push(entry);
        if (topic.priority === "Immediate") target.priority = "Immediate";
        steps.push(`Case ${target.number} from this number is still open. The SMS is added to it. No new case, no reply.`);
        return done("added", { case: target });
      }
      if (SMALL_TALK.test(word)) { steps.push("Only a short answer, and no open case. No case."); return done("ignored"); }
      steps.push(old ? `Case ${old.number} is open, but this is a different and urgent topic. A new case is needed.` : "No open case from this number.");

      const hits = found || customers.filter((c) => c.phone === msg.from);
      const customer = hits.length === 1 ? hits[0] : null;
      steps.push(customer ? `Customer found by phone number: ${customer.name}.`
        : hits.length ? `${hits.length} customers have this number. The case has no customer. The agent selects one.`
        : "The number is unknown. The case has no customer. The agent searches.");
      steps.push(`Topic: ${topic.name}. Case type ${topic.type}, priority ${topic.priority}, team ${topic.team}.`);
      const item = { number: next++, from: msg.from, customer, matches: hits.length, topic: topic.name, type: topic.type, priority: topic.priority, team: topic.team,
        source: "SMS", status: "Open", subject: "SMS: " + (entry.text.length > 60 ? entry.text.slice(0, 57) + "..." : entry.text), messages: [entry] };
      cases.push(item);
      steps.push(`Case ${item.number} was created with the text of the SMS.`);
      const urgent = topic.priority === "Immediate" ? ` If it is dangerous, call ${phone} now.` : "";
      return done("created", { case: item, reply: answer(`Thank you. We received your message. Your case number is ${item.number}.${urgent}`) });
    }

    // After an interruption: the waiting messages are processed in the original order, each one once.
    function setAvailable(value) {
      available = value;
      return value ? waiting.splice(0).map((w) => ({ msg: w.msg, result: receive(w.msg, w.now) })) : [];
    }
    // Saving in a real tenant failed: take back the last message, so that it can be sent again.
    function undo(id) {
      seen.delete(id);
      for (const c of cases) c.messages = c.messages.filter((m) => m.id !== id);
      cases.splice(0, cases.length, ...cases.filter((c) => c.messages.length));
    }
    function close(number) { const c = cases.find((x) => x.number === number); if (c) c.status = "Closed"; }
    return { receive, setAvailable, close, undo, cases, waiting };
  }

  const api = { createService, topicOf, mask, DAYS_OPEN };
  if (typeof module !== "undefined") module.exports = api; else root.SmsService = api;
})(globalThis);
