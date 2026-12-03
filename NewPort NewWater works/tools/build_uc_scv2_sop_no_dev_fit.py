# -*- coding: utf-8 -*-
"""The 55 existing NNWW SOPs on SAP Service Cloud V2 without development.

For each SOP (nnww_sop_register): how it is performed with standard SvC / Utilities add-on capability,
configuration, S/4HANA standard, the Zoom platform or a no-development workaround; and, only where the
workaround is not acceptable, the development it depends on with its details. Development classes and
details come from build_uc_scv2_no_dev_fit.py (CRM process fit), so both documents stay consistent.

Output: Utility_Client_SCv2_SOP_Fit_No_Development_v1.0.docx and .xlsx in Solution Design/Service Cloud.
Usage: python build_uc_scv2_sop_no_dev_fit.py
"""
import os, re, sys, datetime
from collections import Counter, OrderedDict
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from nnww_docx_style import BrandedDoc
from nnww_ami_common import xlsx
import nnww_sop_register as R

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
BASE = os.path.join(ROOT, "Solution Design", "Service Cloud", "Utility_Client_SCv2_SOP_Fit_No_Development_v1.0")
DATE = datetime.date.today().strftime("%d %B %Y")

src = open(os.path.join(HERE, "build_uc_scv2_no_dev_fit.py"), encoding="utf-8").read()
F = {"__file__": os.path.join(HERE, "build_uc_scv2_no_dev_fit.py")}
exec(compile(src[:src.index("# ---------------------------------------------------------------- workbook")], "no_dev_fit", "exec"), F)
NODEV, DEVS, EFFORT, RANK = F["NODEV"], F["DEVS"], F["EFFORT"], F["RANK"]
CFG, WA, SAP, DEV = F["CFG"], F["WA"], F["SAP"], F["DEV"]
PROC = {p[0]: p for g in F["PROCESSES"] for p in g[2]}

# SOP-level wording of the no-development option per development
SHORT = {
    "SC-I01": "Zoom client used side by side; agent searches the caller and logs the call manually (no screen-pop, no recording link) – development recommended unless Zoom delivers an SvC connector",
    "SC-I02": "IVR self-service on S/4HANA standard APIs through API Management (outside the agent desktop)",
    "SC-I03": "SAP-delivered service-order integration with the Support for Utilities extension; extra details in the order text",
    "SC-I04": "S/4HANA e-mail to an SvC shared mailbox creates the case (e-mail channel rules); BPEM visible in the Exceptions tab",
    "SC-I05": "S/4HANA standard address check (regional structure) when the change replicates, instead of USPS validation",
    "SC-I06": "Portal / payment interface between SEW and S/4HANA (outside SvC); payments show in SvC payment history",
    "SC-E01": "Agent creates the field order manually from the case with a decision checklist – development recommended",
    "SC-E02": "Standard S/4HANA move validations and an agent checklist – development recommended",
    "SC-E03": "Bankruptcy / collection holds as S/4HANA lock reasons on the standard Locks tab plus an account note, instead of a priority alert",
    "SC-E04": "Back office adds sewer / solid-waste contracts in S/4HANA until SAP confirms",
    "SC-E05": "Standard reading reasons; other reasons entered by the back office in S/4HANA",
    "SC-W01": "SvC case with a standard approval step; the back office posts the charge, credit or refund in S/4HANA",
    "SC-X01": "Letter-request case to the back office; e-mail letters from SvC templates",
    "SC-X02": "Deep link / URL mashup to the S/4HANA app (configuration)",
    "SC-X03": "Field created as an SvC extension field (key-user configuration) and kept in SvC; not replicated to S/4HANA",
    "SC-F01": "Caller transferred to the Zoom IVR payment flow or guided to the SEW portal; card tokens stay with the gateway",
    "SC-R01": "Standard SvC dashboards next to the Zoom reports (configuration)",
    "SC-C01": "Standard Data Workbench import of limited history",
    "SC-C02": "Standard initial-load reports",
}
assert set(SHORT) == set(DEVS)

LBL = {None: "Standard / configuration", CFG: "Standard / configuration", WA: "Covered by workaround", SAP: "Pending SAP confirmation", DEV: "Development recommended",
       "S4": "S/4HANA standard – no SvC development", "CONFIRM": "To confirm in workshop"}
ORDER = [LBL[None], LBL["S4"], LBL[WA], LBL[SAP], LBL[DEV], LBL["CONFIRM"]]


def devs_for(s):
    refs = re.findall(r"SC-[A-Z]\d\d", s[6])
    if s[5] in ("SCv2", "SCv2+S4", "CC"):
        p = PROC.get(s[4].split()[0])
        if p:
            refs += [d.strip() for d in p[4].replace("—", "").split(",") if d.strip()]
    if s[0] in (1, 2, 3):          # Zoom SOPs whose SvC part is the CTI integration
        refs.append("SC-I01")
    skip = {10: {"SC-I05"}, 11: {"SC-I05"}}  # address-hierarchy override uses standard address usage, no validation service
    return list(OrderedDict.fromkeys(d for d in refs if d in DEVS and d not in skip.get(s[0], ())))


rows, use = [], {}
for s in R.S:
    ds = devs_for(s)
    clean = re.sub(r"\s*\((?:SC-[A-Z]\d\d(?:\s*/\s*SC-[A-Z]\d\d)*(?: fields)?)\)", "", s[6]).replace("per SC-E02", "per the move validations")
    if s[5] == "CONFIRM":
        fit, how, dev = LBL["CONFIRM"], clean + ". No development expected once the S/4HANA object is confirmed.", "–"
    elif s[5] == "S4":
        fit, how, dev = LBL["S4"], clean + ". SvC shows the result with standard Utilities facets.", "–"
        ds = []
    else:
        worst = max((NODEV[d][0] for d in ds), key=lambda c: RANK[c], default=None)
        wa = [d for d in ds if NODEV[d][0] != CFG]
        how = clean + (". Without development: " + "; ".join(SHORT[d] for d in wa) if wa else "")
        if s[5] == "CC":
            how = clean + (". SvC side without development: " + "; ".join(SHORT[d] for d in wa) if wa else ". SvC side is standard / configuration.")
        fit = LBL[worst]
        dev = ", ".join(f"{d} {DEVS[d][2]}" for d in wa) or "–"
    for d in ds:
        if NODEV[d][0] != CFG:
            use.setdefault(d, []).append(s[0])
    rows.append([s[0], s[1], s[2], s[3], s[4], s[5], fit, how, dev])
fit = Counter(r[6] for r in rows)

# ---------------------------------------------------------------- workbook
xlsx(BASE + ".xlsx", [
    ("SOP fit", ["SOP #", "Functional area", "SOP (current)", "BPD", "SCv2 process", "Disposition", "No-development fit", "How the SOP runs without development", "Development only if the workaround is not accepted"], rows),
    ("Developments", ["ID", "Title", "Recommendation", "SOPs affected", "No-development option", "Limitation", "Development scope (if built)", "Technology", "Complexity", "Indicative effort"],
     [[d, DEVS[d][2], NODEV[d][0], ", ".join(map(str, use[d])), NODEV[d][2], NODEV[d][3], DEVS[d][3], DEVS[d][4], DEVS[d][5], EFFORT.get(DEVS[d][5], "")]
      for d in sorted(use, key=lambda d: (-RANK[NODEV[d][0]], d))]),
    ("Summary", ["No-development fit", "SOPs"], [[k, fit[k]] for k in ORDER] + [["Total", len(rows)]]),
])

# ---------------------------------------------------------------- document
D = BrandedDoc("Utility Client  |  SCv2 SOP Fit without Development", f"v1.0  |  {DATE}")
D.title("Existing SOPs on Service Cloud V2 without Development",
        "How each of the 55 current Standard Operating Procedures runs on standard Service Cloud V2, configuration, S/4HANA standard or a workaround – and the development details where no standard option is acceptable",
        "Utility Client – CRM ICWeb to SAP Service Cloud V2 with the Add-On for Utilities")
D.table(["Item", "Detail"], [
    ["Scope", f"{len(rows)} SOPs in 7 functional areas, mapped to BPD-01 … BPD-08 and the SCv2 processes (SOP to SCv2 BPD Alignment v1.0)"],
    ["Method", "Each SOP inherits the no-development option of the SvC capability it uses (CRM Process Fit without Development v1.0): standard, configuration, workaround or development"],
    ["SOW position", "Custom integrations or extensions beyond SAP-delivered standard content are out of scope unless explicitly agreed; developments listed here need that agreement"],
    ["Status", "Proposal for validation with the SOP owners in the BPD workshops; effort figures are indicative"],
], [1.3, 5.7], size=8.2)

D.h("1. Summary", 1)
D.body(f"{len(rows) - fit[LBL[DEV]] - fit[LBL['CONFIRM']]} of the {len(rows)} SOPs run without any development: {fit[LBL[None]]} on standard SvC or configuration, "
       f"{fit[LBL['S4']]} as S/4HANA back-office procedures that SvC only displays, and {fit[LBL[WA]]} with a documented workaround. "
       f"{fit[LBL[DEV]]} depend on a development recommended to build, and {fit[LBL['CONFIRM']]} need the S/4HANA object confirmed in the workshop.")
D.table(["No-development fit", "SOPs"], [[k, str(fit[k])] for k in ORDER] + [["Total", str(len(rows))]], [4.0, 1.2], size=8)
D.table(["Development the SOPs depend on", "Recommendation", "SOPs"],
        [[f"{d} {DEVS[d][2]}", NODEV[d][0], ", ".join(map(str, use[d]))] for d in sorted(use, key=lambda d: (-RANK[NODEV[d][0]], d))], [3.6, 1.4, 2.0], size=7.6)

D.h("2. SOP-by-SOP Fit", 1)
areas = list(OrderedDict.fromkeys(r[1] for r in rows))
for i, a in enumerate(areas, start=1):
    grp = [r for r in rows if r[1] == a]
    D.h(f"2.{i} {a} ({len(grp)} SOPs)", 2)
    D.table(["#", "SOP", "BPD / disp.", "Fit", "How the SOP runs without development", "Development (only if not accepted)"],
            [[str(r[0]), r[2], f"{r[3]} / {r[5]}", r[6], r[7], r[8]] for r in grp], [0.3, 1.3, 0.75, 0.9, 2.65, 1.1], size=6.5)

D.h("3. Development Details – Where No Standard Option Is Acceptable", 1)
D.body("Only the developments that the SOPs depend on. Recommendation: Workaround = adopt the no-development option unless the SOP owner rejects the limitation; "
       "Development = build, subject to agreement under the SOW. Full details for all 19 developments are in the CRM Process Fit without Development v1.0.")
for d in sorted(use, key=lambda d: (-RANK[NODEV[d][0]], d)):
    c, why, opt, lim, steps = NODEV[d]
    t = DEVS[d]
    D.h(f"{d} {t[2]} – recommendation: {c}", 2)
    D.table(["Aspect", "Detail"], [
        ["SOPs affected", ", ".join(f"SOP {n} {next(s[2] for s in R.S if s[0] == n)}" for n in use[d])],
        ["Why standard does not cover it", why],
        ["No-development option", opt],
        ["Limitation", lim],
        ["Development scope (if built)", t[3]],
        ["Type / technology", f"{t[1]} – {t[4]}"],
        ["Complexity / indicative effort", f"{t[5]} – {EFFORT.get(t[5], '')}"],
        ["Development steps", "; ".join(steps)],
    ], [1.8, 5.2], size=7.2)

D.h("4. Next Steps with the SOP Owners", 1)
for t in [
    "Walk each SOP owner through their rows; accept or reject the workaround. A rejected workaround becomes a WRICEF item for agreement under the SOW.",
    "Resolve the five SOPs to confirm (OIS sync, Override Revert One Time, memo payments, the two loan-payment SOPs) – none is expected to need development.",
    "Rewrite the SOPs for the future state using the 'How the SOP runs' column as the outline, with screens from the configured tenant.",
    "Hand the S/4HANA back-office SOPs to the S/4HANA (FI-CA, IS-U) team for the S/4HANA 2025 / Fiori rewrite.",
]:
    D.bullet(t)
D.save(BASE + ".docx")
if __name__ == "__main__":
    import nnww_client_alias as CA
    print(BASE + ".docx", "client name left:", CA.alias_docx(BASE + ".docx"), dict(fit), {d: v for d, v in use.items()})
