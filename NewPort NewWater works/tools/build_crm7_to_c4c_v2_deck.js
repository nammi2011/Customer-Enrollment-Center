// CRM 7.0 to SAP Sales / Service Cloud V2 - presentation version of the questions and answers document (client-neutral).
// Usage: node build_crm7_to_c4c_v2_deck.js <apply_theme.js> <out.pptx>     (needs pptxgenjs on NODE_PATH)
// Yellow = facts only the presenter can supply. Never fill them with invented projects.
const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.argv[2]);
const OUT = process.argv[3];
const LOGO = "C:/Users/jnamm/OneDrive/Documents/SAP Standard Material/Nammiai Templates/Logo/logo_banner.png";
const THEME = {
  name: "Nammiai", headFontFace: "Segoe UI Semibold", bodyFontFace: "Segoe UI",
  colors: { dk1: "1F2A24", lt1: "FFFFFF", dk2: "0F5132", lt2: "EEF5F0", accent1: "1B8A4C", accent2: "8CC63F", accent3: "E0A100",
            accent4: "5B6B62", accent5: "CFE3D6", accent6: "FFF2A8", hlink: "1B8A4C", folHlink: "5B6B62" } };
const P = new pptxgen();
P.layout = "LAYOUT_WIDE"; P.title = "From SAP CRM 7.0 to C4C V2"; P.author = "Nammiai";
P.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = P.SchemeColor, K = P.ShapeType;
P.defineSlideMaster({ title: "Dark", background: { color: C.text2 }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 2.45, w: 11.5, h: 1.3, fontSize: 44, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
  { placeholder: { options: { name: "sub", type: "body", x: 0.7, y: 3.95, w: 10.5, h: 1.0, fontSize: 20, color: C.accent5, align: "left", valign: "top", margin: 0 }, text: "" } }] });
P.defineSlideMaster({ title: "Content", background: { color: C.background1 },
  slideNumber: { x: 12.05, y: 7.0, w: 0.65, h: 0.3, fontSize: 10, color: C.accent4, align: "right" }, objects: [
  { text: { text: "SAP CRM 7.0 to C4C V2", options: { x: 0.6, y: 7.0, w: 6, h: 0.3, fontSize: 10, color: C.accent4, margin: 0, isTextBox: true } } },
  { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 1.05, fontSize: 28, color: C.text2, align: "left", valign: "middle", margin: 0 }, text: "" } }] });

let sec;
const section = t => { sec = t; P.addSection({ title: t }); };
const slide = (title, notes) => {
  const s = P.addSlide({ masterName: "Content", sectionTitle: sec });
  s.addText(title, { placeholder: "title" });
  if (notes) s.addNotes(notes);
  return s;
};
const T = (s, t, x, y, w, h, o = {}) => s.addText(t, { x, y, w, h, fontSize: 14, color: C.text1, margin: 0, valign: "top", isTextBox: true, ...o });
const box = (s, x, y, w, h, fill = C.background2, round = true) =>
  s.addShape(round ? K.roundRect : K.rect, { x, y, w, h, fill: { color: fill }, line: { color: fill, width: 0 }, ...(round ? { rectRadius: 0.08 } : {}) });
const label = (s, t, x, y, w, h, fill, fs = 16) =>
  s.addText(t, { shape: K.roundRect, rectRadius: 0.08, x, y, w, h, fill: { color: fill }, color: C.background1, bold: true, fontSize: fs, align: "center", valign: "middle", margin: 0.04 });
const card = (s, x, y, w, h, head, body, o = {}) => {
  const hh = o.hh || 0.38, dark = !!o.dark;
  box(s, x, y, w, h, o.fill);
  T(s, head, x + 0.22, y + 0.17, w - 0.44, hh, { fontSize: o.hs || 16, bold: true, color: dark ? C.background1 : C.text2 });
  T(s, body, x + 0.22, y + 0.22 + hh, w - 0.44, h - hh - 0.35, { fontSize: o.fs || 14, color: dark ? C.background1 : C.text1 });
};
const disc = (s, n, x, y, d = 0.5) =>
  s.addText(String(n), { shape: K.ellipse, x, y, w: d, h: d, fill: { color: C.accent1 }, color: C.background1, bold: true, fontSize: 15, align: "center", valign: "middle", margin: 0 });
const arrow = (s, x, y, w = 0.45) => s.addShape(K.rightArrow, { x, y, w, h: 0.34, fill: { color: C.accent2 }, line: { color: C.accent2, width: 0 } });
const src = (s, t) => T(s, t, 0.6, 6.68, 12.1, 0.28, { fontSize: 10, color: C.accent4 });
const bullets = (l, after = 8) => l.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < l.length - 1, paraSpaceAfter: after } }));
const OPEN = t => ({ open: true, t });
const table = (s, head, rows, colW, o = {}) => s.addTable([
  head.map(h => ({ text: h, options: { bold: true, color: C.background1, fill: { color: C.text2 } } })),
  ...rows.map((r, i) => r.map((c, j) => ({ text: c.open ? c.t : c, options: { fill: { color: c.open ? C.accent6 : (i % 2 ? C.background2 : C.background1) }, bold: j === 0, color: C.text1 } })))],
  { x: 0.6, y: o.y || 1.6, w: colW.reduce((a, b) => a + b, 0), colW, fontSize: o.fs || 13, rowH: o.rowH || 0.5, valign: "middle", margin: [0.04, 0.1, 0.04, 0.1], border: { type: "solid", pt: 0.75, color: C.accent5 } });

// ------------------------------------------------------------ opening
section("Opening");
{
  const s = P.addSlide({ masterName: "Dark", sectionTitle: sec });
  box(s, 0.7, 0.6, 3.35, 1.0, C.background1);
  s.addImage({ path: LOGO, x: 0.89, y: 0.7, w: 2.97, h: 0.8, altText: "Nammiai logo" });
  s.addText("From SAP CRM 7.0 to C4C V2", { placeholder: "title" });
  s.addText("Why customers move, what makes it hard, and how to migrate", { placeholder: "sub" });
  T(s, "14 December 2026", 0.7, 6.6, 5, 0.35, { color: C.accent5 });
  s.addNotes("C4C V1 is SAP Cloud for Customer. V2 is SAP Sales Cloud and SAP Service Cloud Version 2. Slides 16 and 17 have yellow fields that the presenter must complete or remove before the meeting.");
}
{
  const s = slide("The short answer: go straight to V2, and plan a new implementation", "This slide answers the main questions in one view. The other slides give the detail.");
  [["Why move?", "CRM 7.0 mainstream maintenance ends in 2027. S/4HANA programmes force a decision, and SAP's embedded AI is in V2."],
   ["What is hard?", "Nothing converts from CRM 7.0. Custom code, customer IDs, history and agent habits need most of the work."],
   ["Why are others waiting?", "It is a full project with a separate licence. For V1 customers, no end date was found."],
   ["What do we recommend?", "Move directly to V2. Rebuild what agents use, migrate selected history and archive the rest."]]
  .forEach(([h, b], i) => card(s, 0.6 + (i % 2) * 6.2, 1.65 + Math.floor(i / 2) * 2.6, 5.9, 2.35, h, b, { hs: 22, hh: 0.5, fs: 20, fill: i === 3 ? C.text2 : C.background2, dark: i === 3 }));
}

// ------------------------------------------------------------ market view
section("Market view");
{
  const s = slide("The 2027 date starts the move, S/4HANA and AI shape it", "Extended maintenance is optional and costs two percentage points more on the maintenance basis. After 2030 only customer-specific maintenance remains. Sources 1 and 2.");
  const L = 1.2, R = 12.1, Y = 2.35, X = y => L + (y - 2026.95) / 4.05 * (R - L);
  box(s, X(2026.95), Y, X(2028) - X(2026.95), 0.3, C.accent1, false);
  box(s, X(2028), Y, X(2031) - X(2028), 0.3, C.accent3, false);
  [[2026.95, "Today", "December 2026", "left", 2.0], [2028, "31 Dec 2027", "Mainstream maintenance ends", "center", 3.6], [2031, "31 Dec 2030", "Optional extended maintenance ends", "right", 3.8]]
  .forEach(([y, a, b, al, w]) => {
    const x = al === "left" ? X(y) : al === "right" ? X(y) - w : X(y) - w / 2;
    T(s, a, x, 1.58, w, 0.34, { align: al, bold: true, fontSize: 16, color: C.text2 });
    T(s, b, x, 1.94, w, 0.3, { align: al, fontSize: 13 });
  });
  [["S/4HANA programme", "One programme can share testing, training and cutover."], ["SAP invests in V2", "Embedded AI is in V2 and will not be added to V1."], ["Less custom code", "Standard and configuration replace years of own ABAP."],
   ["Better agent work", "One desktop instead of many CRM and SAP GUI screens."], ["Open integration", "APIs and events to S/4HANA, phone, portal and analytics."], ["Lower running effort", "SAP runs and updates the software."]]
  .forEach(([h, b], i) => card(s, 0.6 + (i % 3) * 4.1, 3.1 + Math.floor(i / 3) * 1.75, 3.9, 1.55, h, b));
  src(s, "Sources 1, 2 and 3. The other benefits are our assessment.");
}
{
  const s = slide("On every path it is a new implementation, not an upgrade", "SAP states in KBA 3731134 that V2 is not a direct technical upgrade of V1, needs a migration project and separate licensing. The V1 transition tools do not take CRM 7.0 as a source.");
  [["Recommended", "One project, one training, one cutover. Selected records move."], ["Only with a strong interim reason", "Two projects, two trainings, two cutovers."], ["For customers already on V1", "SAP's tools help to move data, not own logic."]]
  .forEach(([h, b], i) => {
    const y = 1.65 + i * 1.35;
    box(s, 0.6, y, 12.1, 1.2, i ? C.background2 : C.accent5);
    if (i === 1) {
      label(s, "CRM 7.0", 0.85, y + 0.22, 1.75, 0.75, C.accent4); arrow(s, 2.7, y + 0.43, 0.6);
      label(s, "V1", 3.4, y + 0.22, 1.95, 0.75, C.accent1); arrow(s, 5.45, y + 0.43, 0.6);
    } else {
      label(s, i ? "V1" : "CRM 7.0", 0.85, y + 0.22, 2.2, 0.75, i ? C.accent1 : C.accent4); arrow(s, 3.15, y + 0.43, 2.9);
    }
    label(s, "V2", 6.15, y + 0.22, 2.2, 0.75, C.text2);
    T(s, h, 8.65, y + 0.16, 3.9, 0.32, { bold: true, fontSize: 15, color: C.text2 });
    T(s, b, 8.65, y + 0.5, 3.9, 0.6, { fontSize: 14 });
  });
  T(s, "Also compare S/4HANA for Customer Management where agents mainly work in ERP transactions.", 0.6, 5.85, 12.1, 0.4, { fontSize: 15 });
  src(s, "Source 3: SAP KBA 3731134. Paths and recommendation are our assessment.");
}
{
  const s = slide("Why many wait: the effort is clear, the deadline is not", "No published figure on the number of migrations was found. This slide is an assessment based on product facts and project work. The V1 end date statement comes from an SAP partner and should be confirmed with SAP.");
  [["No pressure yet", ["No announced end of maintenance for V1 was found", "CRM 7.0 runs until 2027, or 2030 with extended maintenance", "S/4HANA is decided first"]],
   ["High effort", ["A full project, also from V1", "A separate V2 licence", "Extensions must be rebuilt", "The same experts are busy with S/4HANA"]],
   ["Open questions", ["Are our industry functions covered?", "Would another product fit better?", "Who like us is already live?"]]]
  .forEach(([h, l], i) => {
    const x = 0.6 + i * 4.1;
    box(s, x, 1.65, 3.9, 3.55);
    T(s, h, x + 0.25, 1.85, 3.4, 0.45, { fontSize: 20, bold: true, color: C.text2 });
    T(s, bullets(l), x + 0.25, 2.45, 3.4, 2.65, { fontSize: 15 });
  });
  box(s, 0.6, 5.45, 12.1, 1.05, C.text2);
  T(s, "Waiting also has a cost: the 2027 date puts many customers on the same consultants at the same time.", 0.9, 5.45, 11.5, 1.05, { color: C.background1, fontSize: 17, valign: "middle" });
  src(s, "Sources 1, 3 and 4. No published migration figures were found, so this is our assessment.");
}

// ------------------------------------------------------------ challenges
section("Challenges");
{
  const s = slide("Technology: nothing converts, so every function needs a decision", "Different checks: SAP documents a move-out that is stopped by an error in CRM or S/4HANA but goes through in V2 without a message (KBA 3755860). Utilities objects are not in the Data Transfer Tool (KBA 3670358); premise and contract account can be imported by file or replicated.");
  table(s, ["Challenge", "Why it is hard", "What helps"], [
    ["Custom code", "ABAP, PPF actions, workflows and Z fields do not run in V2", "Inventory with usage; decide standard, configure, build or retire"],
    ["Data model", "One CRM document can become a case, an activity or nothing", "Mapping rules per transaction type; limited history; archive"],
    ["Middleware", "BDocs and queues have no direct equivalent", "Agree the owner of each data object; test retries and monitoring"],
    ["Customer identity", "CRM, ECC and S/4HANA numbers may conflict", "Clean the partners first; complete the ID mapping before any import"],
    ["Industry functions", "Utilities objects are not in SAP's Data Transfer Tool", "Replicate them from S/4HANA; prove the add-on early"],
    ["Different checks", "A move-out blocked in CRM can pass in V2 without a message", "Test the negative cases, not only the good ones"]], [2.1, 5.0, 5.0], { rowH: 0.66, fs: 14 });
  src(s, "Sources 5 and 6: SAP KBA 3670358 and 3755860. Other rows are project experience.");
}
{
  const s = slide("Process: the risk is rebuilding yesterday's workarounds", "Other points from the document: some CRM functions move to S/4HANA, the portal or the contact centre, so a process map must show the system per step. Regular SAP updates need a small regression set and an owner.");
  T(s, "Today in CRM 7.0", 0.6, 1.6, 5.2, 0.4, { fontSize: 17, bold: true, color: C.accent4 });
  T(s, "Target in V2", 7.0, 1.6, 5.6, 0.4, { fontSize: 17, bold: true, color: C.text2 });
  [["Every contact is a record", "A case only when work remains"], ["Many status and action profiles", "Few statuses per case type, with clear targets"], ["“We have always done it this way”", "A gap needs a business owner and a reason"],
   ["Exceptions are followed up by e-mail", "Exception linked to the case, one person closes it"], ["Reports on CRM transactions", "New key figures, old values kept as a baseline"]]
  .forEach(([a, b], i) => {
    const y = 2.1 + i * 0.9;
    box(s, 0.6, y, 5.4, 0.72); T(s, a, 0.85, y, 5.0, 0.72, { fontSize: 15, valign: "middle" });
    arrow(s, 6.27, y + 0.19);
    box(s, 7.0, y, 5.7, 0.72, C.accent5); T(s, b, 7.25, y, 5.3, 0.72, { fontSize: 15, valign: "middle", bold: true, color: C.text2 });
  });
}
{
  const s = slide("People: experienced agents lose speed first, so plan for it", "Reserve named business owners and backfill critical roles. Let agents score the prototypes.");
  [["Agents know CRM by heart", "Train with real calls and timed simulations. Add floor support and extra capacity at go-live."], ["New skills are needed", "ABAP and CRM experts learn configuration, APIs, Integration Suite and BTP."], ["V2 experience is scarce", "Check the references of the named people, not only of the company."],
   ["Undocumented knowledge", "Watch live work and record shortcuts, exceptions and workarounds."], ["Acceptance takes time", "Put key users into the design and show working software often."], ["Same experts everywhere", "Agree and fund their time before S/4HANA and CRM compete for them."]]
  .forEach(([h, b], i) => {
    const x = 0.6 + (i % 3) * 4.1, y = 1.7 + Math.floor(i / 3) * 2.5;
    box(s, x, y, 3.9, 2.25); disc(s, i + 1, x + 0.22, y + 0.2, 0.45);
    T(s, h, x + 0.8, y + 0.2, 3.0, 0.45, { bold: true, fontSize: 15, color: C.text2, valign: "middle" });
    T(s, b, x + 0.22, y + 0.85, 3.46, 1.3, { fontSize: 14 });
  });
}

// ------------------------------------------------------------ experience
section("Migration experience");
{
  const s = slide("Current project: from CRM 7.0 directly to V2 at a US water utility", "Status: end of design phase. Data has not been migrated to production. Planning figures only. Check that they may be shared before presenting. Original date, agent and CRM number are kept in own fields because the import sets its own creation date and user.");
  label(s, "S/4HANA Utilities", 0.6, 1.65, 2.4, 1.5, C.accent1, 18);
  label(s, "CRM 7.0", 0.6, 3.45, 2.4, 1.55, C.accent4, 18);
  label(s, "Service Cloud V2", 10.3, 1.65, 2.4, 2.5, C.text2, 18);
  label(s, "Archive", 10.3, 4.3, 2.4, 0.7, C.accent4, 16);
  [["Replicate", "customers, contract accounts, premises", 1.65], ["Read live", "bills, payments, meter readings, contracts", 2.45], ["Import", "24 months of contacts; open requests as cases", 3.45], ["Archive", "older history and all attachments", 4.3]]
  .forEach(([h, t, y]) => {
    s.addShape(K.rightArrow, { x: 3.15, y, w: 7.0, h: 0.7, fill: { color: C.accent5 }, line: { color: C.accent5, width: 0 } });
    T(s, [{ text: h + "  ", options: { bold: true, color: C.text2 } }, { text: t }], 3.4, y, 6.3, 0.7, { fontSize: 14, valign: "middle" });
  });
  [["≈ 357,000", "customers to convert"], ["≈ 130,000", "service points"], ["≈ 230,000", "contact records"], ["≤ 50", "Service Cloud users"]]
  .forEach(([n, t], i) => {
    const x = 0.6 + i * 3.05;
    box(s, x, 5.3, 2.95, 1.2);
    T(s, n, x + 0.2, 5.38, 2.6, 0.6, { fontSize: 26, bold: true, color: C.accent1, valign: "middle" });
    T(s, t, x + 0.2, 5.98, 2.6, 0.4, { fontSize: 14 });
  });
  src(s, "Planning figures. The project is in design and not live. Scope: Service, not Sales.");
}
{
  const s = slide("Cutover: history waits until the customer IDs are mapped", "Three mock loads come first. History is extracted and transformed four weeks before go-live but imported only on the cutover Saturday. If the ID mapping fails, isolate the affected records, correct the mapping and validate again. If open work or required history is missing, hold the cutover. The targets are proposals to agree with operations.");
  box(s, 0.9, 2.35, 11.5, 0.08, C.accent5, false);
  [["4 weeks before", "Extract and transform the history. No import yet."], ["Friday evening", "CRM becomes read-only. Last changes are collected."], ["Saturday", "Load customers, check the ID mapping, then import history and open cases."], ["Sunday", "Reconcile, business check, go or no-go decision."], ["Monday", "Start in V2. CRM stays read-only for a period."]]
  .forEach(([h, t], i) => {
    const x = 0.6 + i * 2.46;
    disc(s, i + 1, x, 2.12, 0.55);
    T(s, h, x, 2.85, 2.25, 0.4, { bold: true, fontSize: 17, color: C.text2 });
    T(s, t, x, 3.28, 2.2, 1.4, { fontSize: 14 });
  });
  T(s, "Proposed targets before calls are switched", 0.6, 4.9, 12, 0.4, { fontSize: 17, bold: true, color: C.text2 });
  [["100%", "critical customer mappings and open cases reconciled"], ["100%", "critical end-to-end scenarios passed"], ["≤ 3 s", "screen pop, bill display and history search"]]
  .forEach(([n, t], i) => {
    const x = 0.6 + i * 4.1;
    box(s, x, 5.4, 3.9, 1.1);
    T(s, n, x + 0.2, 5.4, 1.2, 1.1, { fontSize: 24, bold: true, color: C.accent1, valign: "middle" });
    T(s, t, x + 1.45, 5.4, 2.3, 1.1, { fontSize: 14, valign: "middle" });
  });
}
{
  const s = slide("If a load fails: stop, correct, then continue", "These steps are rehearsed in the mock loads. The fallback includes how contacts are recorded while neither system is complete. Contacts taken in that time are added and checked afterwards.");
  [["Customer numbers do not match", ["Set the affected records aside", "Correct the mapping in the leading system", "Validate again, then load them"], "Other records can go on"],
   ["Only part of the history is loaded", ["Compare the record keys", "Find the missing records", "Load only those, without duplicates"], "Never repeat the full load blindly"],
   ["Open work or required history is missing", ["Hold the cutover", "Use the rehearsed fallback", "Agents go on recording contacts"], "Business owner approves any limited start"]]
  .forEach(([h, l, f], i) => {
    const x = 0.6 + i * 4.1, last = i === 2;
    box(s, x, 1.65, 3.9, 4.75);
    T(s, h, x + 0.25, 1.85, 3.4, 0.75, { fontSize: 18, bold: true, color: C.text2 });
    l.forEach((t, j) => { disc(s, j + 1, x + 0.25, 2.85 + j * 0.8, 0.45); T(s, t, x + 0.85, 2.85 + j * 0.8, 2.85, 0.5, { fontSize: 15, valign: "middle" }); });
    box(s, x + 0.2, 5.35, 3.5, 0.85, last ? C.text2 : C.accent5);
    T(s, f, x + 0.35, 5.35, 3.2, 0.85, { fontSize: 14, bold: true, valign: "middle", color: last ? C.background1 : C.text2 });
  });
}
{
  const s = slide("What the project has taught us so far", "Design-phase lessons. 101 known CRM-dependent developments were reviewed one by one; 12 developments remain in the agreed design, some of them optional. The CRM custom code has not been scanned yet, so 101 is the known list and not a proven complete one.");
  box(s, 0.6, 1.65, 4.1, 4.83, C.text2);
  T(s, "101", 0.9, 1.95, 3.5, 1.1, { fontSize: 66, bold: true, color: C.accent2, valign: "middle" });
  T(s, "known CRM-dependent developments reviewed", 0.9, 3.1, 3.5, 0.7, { fontSize: 16, color: C.background1 });
  T(s, "12", 0.9, 4.05, 3.5, 1.1, { fontSize: 66, bold: true, color: C.accent2, valign: "middle" });
  T(s, "developments remain in the agreed design, some of them optional", 0.9, 5.2, 3.5, 1.0, { fontSize: 16, color: C.background1 });
  [["The import sets its own date and user", "Keep the original date and agent in own fields."], ["Attachments cannot be imported by file", "Archive them and link from the record."], ["One issue exists as several CRM tasks", "Merge them into one case with its follow-ups."], ["Old tasks nobody works on", "Close them before cutover; move only real work."], ["S/4HANA and CRM change together", "Use one cutover plan with common go / no-go points."]]
  .forEach(([h, t], i) => {
    const y = 1.65 + i * 0.99;
    box(s, 4.95, y, 7.75, 0.87);
    T(s, h, 5.2, y + 0.1, 7.3, 0.33, { bold: true, fontSize: 15, color: C.text2 });
    T(s, t, 5.2, y + 0.45, 7.3, 0.33, { fontSize: 14 });
  });
}
{
  const s = slide("Scope: which CRM objects go where, for Sales and for Service", "The current project covers Service only. Sales shows the usual target of each object. A functional equivalent does not guarantee that an object can be imported: verify create and update support per object, with child records and custom fields.");
  table(s, ["Area", "CRM 7.0", "V1", "V2", "Current project"], [
    ["Both", "Business partner, contact", "Account, contact", "Account, individual customer, contact", "Replicated from S/4HANA"],
    ["Both", "Activity, interaction record", "Phone call, e-mail, task", "Phone call, e-mail, task", "24 months imported"],
    ["Service", "Service request, complaint", "Ticket", "Case", "Open ones imported"],
    ["Service", "Service order", "ERP order", "S/4HANA order linked to the case", "Stays in S/4HANA"],
    ["Service", "Contract account, premise", "Utilities integration", "Utilities add-on", "Replicated"],
    ["Service", "Installed base", "Installed base, registered product", "Installed base, registered product", "Not used"],
    ["Sales", "Lead, opportunity", "Lead, opportunity", "Lead, opportunity", "Not in scope"],
    ["Sales", "Quotation, order, contract", "Sales quote; order in ERP", "Sales quote; order in S/4HANA", "Not in scope"]], [1.1, 2.75, 2.7, 3.15, 2.4], { rowH: 0.53, fs: 13 });
}
{
  const s = slide("WebIC: translate the agent's task, not the screen", "WebIC is read here as the CRM Interaction Center WebClient. BSP components, screen settings and business roles cannot be converted. For every launcher link, test that the right customer opens after the agent changes the account.");
  table(s, ["IC WebClient", "V1", "V2"], [
    ["Account identification, phone toolbar", "Live Activity Center", "Agent Desktop with screen pop"],
    ["Interaction record, wrap-up", "Phone call or ticket", "Phone call; case only for follow-up"],
    ["Agent inbox", "Ticket queues", "Case lists, teams and routing"],
    ["Fact sheet", "Customer overview, mashups", "Customer view, timeline, live data"],
    ["Transaction launcher", "Mashups and links", "Live data, guided step or link"],
    ["Alerts", "Mashup or rule", "Alerts supplied by the back end"],
    ["Scripts, knowledge search", "Knowledge base integration", "Knowledge base integration, guided steps"],
    ["Z fields, own components", "Key-user fields, SDK", "Key-user fields, extension on BTP"],
    ["Actions, workflows", "Workflow rules", "Autoflow, external hooks, Integration Suite"]], [4.1, 3.6, 4.4], { rowH: 0.48, fs: 14 });
}
{
  const s = slide("WebIC: prototype the hardest calls before the design", "Example walkthrough: a high-bill call from a customer with more than one premise. The agent must find the right premise, tell estimated from actual readings, open the right bill and see earlier contacts. If the back end is down, the agent still records one follow-up, without duplicates.");
  [["Watch", "Sit with agents for a day. Note which screens, links and fields they really use."], ["Count", "Take launcher links, Z fields and transaction types from the system, with usage."], ["Decide", "Standard, simplify, rebuild, keep in the back end or retire. One owner per screen."], ["Prototype", "Real agents, real calls. Let them score the result."], ["Measure", "Handling time and clicks in CRM now, then in the new desktop."]]
  .forEach(([h, t], i) => {
    const y = 1.65 + i * 0.97;
    disc(s, i + 1, 0.65, y + 0.12, 0.55);
    T(s, h, 1.45, y, 1.6, 0.8, { bold: true, fontSize: 18, color: C.text2, valign: "middle" });
    T(s, t, 3.05, y, 4.4, 0.8, { fontSize: 14, valign: "middle" });
  });
  box(s, 7.8, 1.65, 4.9, 4.75, C.text2);
  T(s, "Calls to prototype", 8.1, 1.85, 4.3, 0.45, { fontSize: 20, bold: true, color: C.background1 });
  T(s, bullets(["Incoming call with a shared phone number", "High bill, caller with several premises", "Payment question and arrangement", "Move-in, move-out and a blocked move", "Suspected leak with a service order", "Complaint that goes to the back office"], 10), 8.1, 2.5, 4.35, 3.7, { fontSize: 16, color: C.background1 });
}
{
  const s = slide("My role, and the earlier V1 project", "YELLOW FIELDS: complete them with real facts or delete the slide. If there was no CRM 7.0 to V1 project, remove the V1 column and present the V2 project only.");
  table(s, ["Question", "V2 project (current)", "V1 project"], [
    ["Customer and sector", "US water utility, public sector", OPEN("[customer type, sector]")],
    ["Period", OPEN("[from – to]"), OPEN("[from – to, go-live]")],
    ["Role", OPEN("[official role]"), OPEN("[official role]")],
    ["Responsible for", OPEN("[your responsibilities]"), OPEN("[your responsibilities]")],
    ["Approach", "Replicate, import, read live, archive", OPEN("[how data and functions moved]")],
    ["Upgrade or reimplementation", "Reimplementation with selective migration", OPEN("[name used in the contract]")],
    ["Challenges", "See slide 12", OPEN("[two or three real examples]")],
    ["Scope and volume", "Service; figures on slide 9", OPEN("[Sales / Service, objects, records]")],
    ["Result", "Design complete, not live", OPEN("[one result you can prove]")]], [3.3, 4.4, 4.4], { rowH: 0.49, fs: 14 });
}
{
  const s = slide("Customer references: published examples and our own", "The two published examples are work by other companies. Do not present them as own projects. The Canadian case does not name the customer or the Service Cloud version. The Tessenderlo article is from May 2022 and speaks of SAP Sales Cloud without a version. Yellow fields: name a customer only with written approval.");
  T(s, "Published by others: SAP CRM replaced", 0.6, 1.55, 12, 0.4, { fontSize: 17, bold: true, color: C.text2 });
  card(s, 0.6, 2.05, 5.9, 2.05, "Canadian electric utility (Capgemini)", "SAP CRM to SAP Service Cloud, with data migration and shutdown of the old CRM. Reported: faster response and lower maintenance cost.");
  card(s, 6.8, 2.05, 5.9, 2.05, "Tessenderlo Group (Flexso)", "On-premise SAP CRM to SAP Sales Cloud for three business units, close to standard. Reported: easier to use and lower maintenance cost.");
  T(s, "Own references", 0.6, 4.3, 12, 0.4, { fontSize: 17, bold: true, color: C.text2 });
  table(s, ["Customer", "Products and status", "Contact", "Approval"], [
    ["US water utility (name on request)", "CRM 7.0 to Service Cloud V2, in design", OPEN("[name, role]"), OPEN("[yes / no]")],
    [OPEN("[customer 2]"), OPEN("[products, live since]"), OPEN("[name, role]"), OPEN("[yes / no]")]], [3.9, 4.2, 2.2, 1.8], { y: 4.8, rowH: 0.5, fs: 14 });
  src(s, "Sources 7 and 8. The published examples are not our projects.");
}

// ------------------------------------------------------------ close
section("Next steps");
{
  const s = slide("Plan 9 to 15 months; build and integration take longest", "Planning assumption for a mid-sized utility with much WebIC customization. It is not a measured value and not the plan of the current project. Work packages overlap, so the weeks must not be added up. Confirm the estimate after discovery, above all if S/4HANA is introduced at the same time.");
  const w = [["Discovery and assessment", 4, 6], ["Fit-to-standard and design", 6, 8], ["Configuration and extensions", 12, 20], ["Integration development", 12, 20], ["Migration preparation", 10, 16], ["Integration testing", 6, 8], ["User acceptance testing", 4, 6], ["Training and readiness", 4, 6], ["Cutover preparation", 2, 4], ["Support after go-live", 4, 8]];
  const cat = w.map(([n, a, b]) => `${n}: ${a}–${b}`);
  s.addChart(P.charts.BAR, [{ name: "Minimum", labels: cat, values: w.map(x => x[1]) }, { name: "Up to maximum", labels: cat, values: w.map(x => x[2] - x[1]) }], {
    x: 0.5, y: 1.5, w: 8.3, h: 5.1, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 45, chartColors: [C.accent1, C.accent2], altText: "Weeks per work package, minimum and maximum",
    catAxisOrientation: "maxMin", catAxisLabelFontSize: 13, catAxisLabelFontFace: "+mn-lt", catAxisLabelColor: C.text1, catGridLine: { style: "none" },
    valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 20, valGridLine: { style: "none" },
    showLegend: true, legendPos: "b", legendFontSize: 12, legendFontFace: "+mn-lt", legendColor: C.text1, showTitle: true, title: "Weeks per work package", titleFontSize: 14, titleFontFace: "+mn-lt", titleColor: C.text2 });
  box(s, 9.1, 1.65, 3.6, 4.85, C.text2);
  T(s, "9–15", 9.4, 1.85, 3.1, 0.95, { fontSize: 54, bold: true, color: C.accent2, valign: "middle" });
  T(s, "months for a mid-sized utility with much WebIC customization", 9.4, 2.85, 3.05, 1.0, { fontSize: 16, color: C.background1 });
  T(s, bullets(["Work packages overlap; do not add up the weeks", "Confirm after discovery", "An S/4HANA programme at the same time can change it"], 8), 9.4, 4.05, 3.1, 2.3, { fontSize: 14, color: C.background1 });
  src(s, "Planning assumption from the CRM 7.0 to C4C V2 utilities assessment, not a measured value.");
}
{
  const s = slide("Five things a CRM 7.0 customer can start now", "A six-to-eight-week assessment with a proof of concept can cover steps 1 to 4. These steps stay useful whichever product is chosen.");
  [["Inventory", "Transaction types, custom code, launcher links, interfaces and reports, with usage and owner"], ["Clean the customer data", "Duplicates, addresses and numbers, before S/4HANA and V2 need them"], ["Decide on history", "How many months move, what is archived and who may see it"], ["Prove the hard calls", "Prototype the most frequent and the most difficult calls with agents"], ["Align with S/4HANA", "Which system goes live first, and when customer numbers become stable"]]
  .forEach(([h, t], i) => {
    const y = 1.65 + i * 0.84;
    box(s, 0.6, y, 12.1, 0.72); disc(s, i + 1, 0.8, y + 0.11, 0.5);
    T(s, h, 1.55, y, 3.3, 0.72, { bold: true, fontSize: 18, color: C.text2, valign: "middle" });
    T(s, t, 4.9, y, 7.6, 0.72, { fontSize: 15, valign: "middle" });
  });
  box(s, 0.6, 5.95, 12.1, 0.8, C.text2);
  T(s, "Suggested start: an assessment with proof of concept, six to eight weeks", 0.9, 5.95, 11.5, 0.8, { color: C.background1, fontSize: 18, bold: true, valign: "middle" });
}
{
  const s = slide("Sources");
  [["SAP Support: maintenance strategy for SAP Business Suite 7 and SAP S/4HANA", "https://support.sap.com/en/release-upgrade-maintenance/maintenance-information/maintenance-strategy/s4hana-business-suite7.html"],
   ["SAP News, 7 October 2026: Beyond 2030, SAP Business Suite 7 and SAP NetWeaver", "https://news.sap.com/2026/10/beyond-2030-sap-business-suite-7-sap-netweaver-customers-third-party-databases-java/"],
   ["SAP KBA 3731134: Transitioning to SAP C4C Version 2 with embedded AI capabilities", "https://userapps.support.sap.com/sap/support/knowledge/en/3731134"],
   ["Spadoom (SAP partner), 27 September 2026: SAP Service Cloud V2 compared with V1", "https://www.spadoom.com/en/blog/sap-service-cloud-v2-whats-different/"],
   ["SAP KBA 3670358: Absence of utility-related objects in data transfer", "https://userapps.support.sap.com/sap/support/knowledge/en/3670358"],
   ["SAP KBA 3755860: Checks that run during move-out in CRM or S/4HANA do not run in Service Cloud V2", "https://userapps.support.sap.com/sap/support/knowledge/en/3755860"],
   ["Capgemini client story: Canadian electric utility, SAP CRM modernization", "https://www.capgemini.com/us-en/news/client-stories/electric-utility-company-improves-customer-service-experiences-with-sap-crm-modernization/"],
   ["Flexso, 31 May 2022: Tessenderlo Group, benefits of moving to a cloud CRM", "https://www.flexso.com/en/cases/benefits-cloud-crm-sap"]]
  .forEach(([t, u], i) => {
    const y = 1.6 + i * 0.58;
    disc(s, i + 1, 0.65, y, 0.42);
    T(s, [{ text: t, options: { hyperlink: { url: u } } }], 1.3, y, 11.4, 0.42, { fontSize: 14, valign: "middle" });
  });
  T(s, "Statements without a source are our assessment or come from the current project's design documents.", 0.6, 6.4, 12.1, 0.4, { fontSize: 12, color: C.accent4 });
}
(async () => { await P.writeFile({ fileName: OUT }); await applyTheme(OUT, THEME); console.log("written", OUT); })().catch(e => { console.error(e); process.exit(1); });
