"use strict";
const $ = (id) => document.getElementById(id);
const EXAMPLES = [
  "open high bill cases for Smith on Main Street",
  "find customer with phone 757-555-0101",
  "brown water cases in Newport News",
  "new residential customer Jane Sample, 45 Oak Ave Newport News 23607, 757-555-0199, jane.sample@example.com",
  "create account Riverside Bakery, 12 Mercury Blvd Hampton 23666, phone 757 555 0299",
  "add contact Tom Baker at Oak Ave Laundromat, tom@oaklaundry.example.com",
];
const FIELDS = {
  individualCustomer: [["givenName", "First name"], ["familyName", "Last name"], ["street", "Street and number"], ["city", "City"], ["postalCode", "ZIP"], ["region", "State"], ["country", "Country"], ["phone", "Phone"], ["mobile", "Mobile"], ["email", "E-mail"]],
  account: [["name", "Account name"], ["street", "Street and number"], ["city", "City"], ["postalCode", "ZIP"], ["region", "State"], ["country", "Country"], ["phone", "Phone"], ["email", "E-mail"]],
  contact: [["givenName", "First name"], ["familyName", "Last name"], ["accountName", "Account"], ["phone", "Phone"], ["email", "E-mail"]],
};
const REQUIRED = { individualCustomer: ["givenName", "familyName", "street", "city", "postalCode"], account: ["name", "street", "city", "postalCode"], contact: ["givenName", "familyName", "accountName"] };
const LABEL = { individualCustomer: "individual customer", account: "account", contact: "contact", case: "case" };
let caseTypes = {}, current = null;

async function api(path, body) {
  const r = await fetch(path, body ? { method: "POST", headers: { "Content-Type": "application/json", "X-POC": "1" }, body: JSON.stringify(body) } : {});
  const data = await r.json().catch(() => ({ error: `HTTP ${r.status}` }));
  if (!r.ok) throw new Error(data.error || `HTTP ${r.status}`);
  return data;
}
const show = (id, on = true) => $(id).classList.toggle("hidden", !on);
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text != null) e.textContent = text; if (cls) e.className = cls; return e; };
const mode = () => $("mode").value;
function error(msg) { $("error").textContent = msg || ""; show("error", !!msg); }

async function init() {
  for (const x of EXAMPLES) { const b = el("button", x, "example"); b.type = "button"; b.onclick = () => { $("prompt").value = x; $("ask").requestSubmit(); }; $("examples").append(b); }
  try {
    const s = await api("/api/status");
    caseTypes = s.caseTypes;
    $("engine").textContent = s.ai.provider + (s.ai.model ? ` · ${s.ai.model}` : "") + (s.ai.masking ? " · masking on" : "");
    $("engine").title = s.ai.error || "";
    if (s.ai.error) $("engine").classList.add("warnchip");
    if (s.modes.includes("live")) $("mode").append(new Option("Test tenant (live)", "live"));
  } catch (e) { error(e.message); }
}

$("ask").addEventListener("submit", async (ev) => {
  ev.preventDefault();
  error(""); ["understood", "results", "draft"].forEach((x) => show(x, false));
  const prompt = $("prompt").value.trim();
  if (!prompt) return;
  $("go").disabled = true; $("go").textContent = "Thinking…";
  try {
    const r = await api("/api/interpret", { prompt });
    current = r.plan;
    renderPlan(r);
    if (r.plan.intent === "search") await runSearch(r.plan); else renderDraft(r.plan);
  } catch (e) { error(e.message); }
  finally { $("go").disabled = false; $("go").textContent = "Go"; }
});

function renderPlan(r) {
  const p = r.plan, box = $("planChips");
  box.replaceChildren(el("span", p.intent === "search" ? "Search" : "Create", "chip strong"), el("span", LABEL[p.entity], "chip strong"));
  for (const [k, v] of Object.entries(p.search || p.create || {}))
    box.append(el("span", `${k}: ${k === "caseType" ? `${v} ${caseTypes[v] || ""}` : v}`, "chip"));
  $("engineUsed").textContent = `Read by: ${r.engine}${p.notes ? ` – ${p.notes}` : ""}`;
  $("warning").textContent = r.warning || ""; show("warning", !!r.warning);
  show("understood");
}

async function runSearch(p) {
  const r = await api("/api/search", { plan: p, mode: mode() });
  $("resultsTitle").textContent = `${r.count} ${LABEL[r.plan.entity]}${r.count === 1 ? "" : "s"} found${r.count > 50 ? " (first 50 shown)" : ""}`;
  const cols = r.plan.entity === "case" ? [["displayId", "Case"], ["caseTypeName", "Type"], ["status", "Status"], ["customerName", "Customer"], ["name", "Subject"]]
    : r.plan.entity === "contact" ? [["displayId", "ID"], ["name", "Name"], ["accountName", "Account"], ["phone", "Phone"], ["email", "E-mail"]]
    : [["displayId", "ID"], ["name", "Name"], ["street", "Street"], ["city", "City"], ["postalCode", "ZIP"], ["phone", "Phone"]];
  const hr = el("tr"); cols.forEach(([, h]) => hr.append(el("th", h))); $("resHead").replaceChildren(hr);
  $("resBody").replaceChildren(...r.results.map((row) => { const tr = el("tr"); cols.forEach(([k]) => tr.append(el("td", row[k] ?? ""))); return tr; }));
  if (!r.results.length) { const tr = el("tr"); const td = el("td", "No match. Try fewer words.", "muted"); td.colSpan = cols.length; tr.append(td); $("resBody").append(tr); }
  show("results");
}

function renderDraft(p) {
  const f = $("draftForm"); f.replaceChildren();
  $("draftTitle").textContent = `Draft – new ${LABEL[p.entity]}`;
  for (const [k, label] of FIELDS[p.entity]) {
    const req = REQUIRED[p.entity].includes(k);
    const lab = el("label", label + (req ? " *" : ""));
    const inp = el("input"); inp.name = k; inp.value = p.create[k] || ""; inp.maxLength = 120;
    if (req && !inp.value) inp.classList.add("missing");
    inp.addEventListener("input", () => inp.classList.toggle("missing", req && !inp.value.trim()));
    lab.append(inp); f.append(lab);
  }
  show("dups", false); show("created", false); $("create").disabled = false;
  show("draft");
}
const fields = () => Object.fromEntries([...$("draftForm").elements].map((i) => [i.name, i.value.trim()]).filter(([, v]) => v));

function renderDups(d) {
  const box = $("dups"); box.replaceChildren(el("strong", `Possible duplicates (${d.length}):`));
  const ul = el("ul"); d.forEach((x) => ul.append(el("li", `${x.id} ${x.name}${x.street ? `, ${x.street}` : ""}${x.city ? ` ${x.city}` : ""} – ${x.why}`))); box.append(ul);
  show("dups", d.length > 0);
}

$("check").onclick = async () => {
  error("");
  try {
    const r = await api("/api/check", { entity: current.entity, fields: fields(), mode: mode() });
    if (r.plan.missing.length) return error(`Fill in: ${r.plan.missing.join(", ")}`);
    renderDups(r.duplicates);
    if (!r.duplicates.length) { $("created").textContent = "No duplicates found."; show("created"); }
  } catch (e) { error(e.message); }
};

$("create").onclick = async () => {
  error("");
  const where = mode() === "live" ? "the TEST TENANT" : "the simulated data";
  if (!confirm(`Create this ${LABEL[current.entity]} in ${where}?`)) return;
  try {
    let r = await api("/api/create", { entity: current.entity, fields: fields(), mode: mode(), confirmed: true });
    if (r.duplicates && !r.created) {
      renderDups(r.duplicates);
      if (!confirm(`${r.duplicates.length} possible duplicate(s) found. Create anyway?`)) return;
      r = await api("/api/create", { entity: current.entity, fields: fields(), mode: mode(), confirmed: true, acceptDuplicates: true });
    }
    $("created").textContent = `Created ${LABEL[r.entity]} ${r.created.displayId || r.created.id} – ${r.created.name} (${where}).`;
    show("created"); $("create").disabled = true;
  } catch (e) { error(e.message); }
};
$("cancel").onclick = () => { show("draft", false); current = null; };
init();
