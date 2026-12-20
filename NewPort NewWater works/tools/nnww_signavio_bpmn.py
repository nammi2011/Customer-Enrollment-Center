# -*- coding: utf-8 -*-
"""NNWW – SAP Signavio process models: collect the NNWW process architecture (SCv2 + AMI) and write one BPMN 2.0
model (XML with diagram interchange) per process, importable into SAP Signavio Process Manager.

Lanes: business roles from the BPD step tables, plus one lane per system for automated steps. Human steps become user
tasks, system steps service tasks; step detail (system, SAP object, notes) goes into the task documentation.
"""
import os, re, sys
from xml.sax.saxutils import escape, quoteattr

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import nnww_enrich as EN

SYSNAME = {"SCv2": "SAP Service Cloud V2", "S/4HANA": "SAP S/4HANA Utilities", "Integration Suite": "SAP Integration Suite", "Sentryx": "Mueller Sentryx",
           "Clevest": "Clevest field mobility", "SEW": "Avertra MiPortal", "MiPortal": "Avertra MiPortal", "MiCustomer": "Avertra MiPortal", "MiComm": "Avertra MiComm",
           "IVR": "IVR", "Cityworks": "Cityworks", "S/4": "SAP S/4HANA Utilities", "S/4 FI-CA": "SAP S/4HANA Utilities", "S/4HANA FI-CA": "SAP S/4HANA Utilities"}
SYS_ORDER = ["Avertra MiPortal", "Avertra MiComm", "IVR", "SAP Service Cloud V2", "SAP Integration Suite", "SAP S/4HANA Utilities", "Mueller Sentryx", "Clevest field mobility", "Cityworks"]
ROLE_NORM = {"Metering & AMI (master data)": "Metering & AMI"}
AMI_LANE = {"C": "Customer", "A": "NNWW user", "S": "SAP S/4HANA Utilities", "I": "SAP Integration Suite", "P": "Mueller Sentryx", "F": "Clevest field mobility"}
FIT = {"STD": "Standard", "CFG": "Configuration", "DEV": "Development", "EXT": "Extension", "GAP": "Gap"}


# ------------------------------------------------------------------ process architecture
def _load_scv2():
    src = open(os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py"), encoding="utf-8").read()
    ns = {"__file__": os.path.join(HERE, "build_nnww_scv2_bpd_drafts.py")}
    exec(compile(src[:src.index("# ---------------------------------------------------------------- template helpers")], "bpd", "exec"), ns)
    return ns


def architecture():
    """List of L2 groups: dict(l1, bpd, title, owner, coowner, wave, areas=[dict(id, name, desc, procs=[dict(...)])])."""
    S = _load_scv2()
    out = []
    import nnww_bpd09 as B9  # BPD Catalogue v2.0: BPD-03 split into BPD-03 and BPD-09
    for x in B9.cons9(S["CONS"]):
        areas = []
        for c in x[2]:
            ch = S["BYID"][c]
            procs = []
            for pid in ch[4]:
                pr = S["PROC"][pid]
                procs.append(dict(id=pid, name=pr[1], fit=pr[2], desc=pr[3], dev=pr[4], legacy=pr[5], sap=S["SAP_OBJ"].get(pid, ""), steps=EN.steps(x[0], pid)))
            if x[0] == "BPD-09" and c == "CS-06":   # proposals 1.8 (SC-I07) and 1.9 (SC-I08) – model status Proposal
                for pid, pr in B9.PROC_PROPOSALS.items():
                    procs.append(dict(id=pid, name=pr[1], fit=pr[2], desc=pr[3], dev=pr[4], legacy=pr[5], sap=B9.SAP_OBJ_PROPOSALS[pid],
                                      steps=EN.steps(x[0], pid), proposal=True))
            areas.append(dict(id=c, name=ch[1], desc=ch[3], procs=procs))
        out.append(dict(l1="Customer Service and Engagement", track="SCv2", bpd=x[0], title=x[1], owner=x[3], coowner=x[4], wave=x[5], areas=areas))
    import nnww_ami_master as M
    for b in M.CONS:
        areas = []
        for c in b[2]:
            ch = M.CH[c]
            procs = []
            for pid in ch[4]:
                pr = M.PROC[pid]
                st = EN.steps(b[0], pid) or [dict(no=str((i + 1) * 10), step=t, role=("System" if l not in "CA" else AMI_LANE[l]),
                                                  system={"S": "S/4HANA", "I": "Integration Suite", "P": "Sentryx", "F": "Clevest"}.get(l, ""), object="", notes="")
                                             for i, (l, t) in enumerate(M.FLOWS[pid]) if l in AMI_LANE]
                procs.append(dict(id=pid, name=pr[1], fit=pr[2], desc=pr[3], dev=pr[4], legacy=pr[5], sap=M.SAP_OBJ.get(pid, ""), steps=st))
            areas.append(dict(id=c, name=ch[1], desc=ch[3], procs=procs))
        out.append(dict(l1="Meter to Cash – Advanced Metering (AMI)", track="AMI", bpd=b[0], title=b[1], owner=b[3], coowner=b[4], wave=b[5], areas=areas))
    return _from_bpds(out)


# ------------------------------------------------------------------ the released BPD documents are the master
BPD_DIR = os.path.join(os.path.dirname(HERE), "Solution Design", "Service Cloud", "BPD Drafts")
BPD_META = {"BPD-10": dict(title="New Services and Development Requests", owner="Engineering (New Services)", coowner="Customer Service", wave=2)}
_SEW = [(r"SEW customer portal", "MiPortal"), (r"SEW portal", "MiPortal"), (r"\bSEW\b", "MiPortal"),
        # notices are sent by MiComm (decision MP-D07); card payments come through the payment processor (MP-D05)
        (r"MiPortal notification", "MiComm notification"), (r"MiPortal alert", "MiComm alert"), (r"via MiPortal / SMS", "by MiComm (e-mail / SMS)"),
        (r"MiPortal / SMS (notice )?optional", lambda m: f"MiComm e-mail / SMS {m.group(1) or ''}optional"), (r"print / e-bill / MiPortal", "print / e-bill; MiComm notice"),
        (r"Real-time for MiPortal / IVR\.", "MiPortal and IVR payments come through the payment processor (payment lot, timing to confirm).")]


def _mip(t):
    """SEW is decommissioned (18 December 2026): Avertra MiPortal is the portal."""
    if isinstance(t, str):
        for a, b in _SEW:
            t = re.sub(a, b, t)
    return t


def latest_bpds(folder=None):
    """{'BPD-08': path of the newest 'BPD 08 … vX.Y.docx'}."""
    best = {}
    for f in os.listdir(folder or BPD_DIR):
        m = re.match(r"BPD (\d\d) (.+) v(\d+)\.(\d+)\.docx$", f)
        if m:
            k, v = "BPD-" + m.group(1), (int(m.group(3)), int(m.group(4)))
            if k not in best or v > best[k][0]:
                best[k] = (v, os.path.join(folder or BPD_DIR, f), m.group(2))
    return {k: (p, t) for k, (v, p, t) in sorted(best.items())}


def read_bpd(path):
    """Processes of one BPD document: [dict(id, name, area, desc, steps)] in the order of 'Business Process Flows'."""
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    d = docx.Document(path)
    els = list(d.element.body.iterchildren())
    pid_rx = re.compile(r"^([A-Z]?\d+(?:\.\d+)+)\s+(.*)$")
    h1 = area = cur = None
    design, flows = {}, []
    for i, el in enumerate(els):
        if el.tag.endswith("}p"):
            p = Paragraph(el, d)
            st, tx = p.style.name, p.text.strip()
            if st == "Heading 1":
                h1, cur = tx, None
            elif h1 == "Business Process Design":
                m = pid_rx.match(tx)
                if st == "Heading 2":
                    area, cur = tx, None
                elif st == "Heading 3":
                    cur = None
                    if m:
                        cur = design[m.group(1)] = dict(area=area, desc="")
                elif cur is not None and tx and not cur["desc"] and not re.match(r"US-\d", tx):
                    cur["desc"] = tx
            elif h1 == "Business Process Flows" and st == "Heading 2":
                m = pid_rx.match(tx)
                cur = None
                if m:
                    cur = dict(id=m.group(1), name=m.group(2), steps=[])
                    flows.append(cur)
        elif el.tag.endswith("}tbl") and h1 == "Business Process Flows" and cur is not None and not cur["steps"]:
            t = Table(el, d)
            if [c.text.strip() for c in t.rows[0].cells][:2] != ["Step", "Description"]:
                continue
            for r in t.rows[1:]:
                c = [x.text.strip() for x in r.cells]
                m = re.search(r"\n\[(.*)\]\s*$", c[1], re.S)
                step, extra = (c[1][:m.start()].strip(), m.group(1)) if m else (c[1], "")
                sysn, _, notes = extra.partition(";")
                cur["steps"].append(dict(no=c[0], step=re.sub(r"\s+", " ", step), role=c[3], system=sysn.strip(), object="" if c[2] in ("N/A", "—") else c[2], notes=notes.strip()))
    for f in flows:
        f.update(design.get(f["id"], dict(area=None, desc="")))
    return [f for f in flows if f["steps"]]


def _lane_fields(st):
    """First role of 'A / B' decides the lane; 'System' lanes use the first system of 'X → Y'."""
    role = re.split(r"\s*/\s*|;", st["role"])[0]
    role = re.sub(r"\s*\(.*$", "", role).strip()
    sysn = re.split(r"\s*(?:→|/|\+|\()\s*", st["system"].replace("S/4", "S4"))[0].replace("S4", "S/4").strip()
    if sysn in ("—", "Outside SCv2") or len(sysn) > 30 or re.match(r"T\d", sysn):
        sysn = ""
    if role == "System" and not sysn:               # no system given: take it from the step text
        sysn = next((v for k, v in (("MiComm", "MiComm"), ("MiPortal", "MiPortal"), ("IVR", "IVR")) if k in st["step"][:60]), "SCv2")
    return role, sysn


def _from_bpds(out):
    """Overlay: process list, names, descriptions and steps of the SCv2 track come from the newest BPD documents."""
    if not os.path.isdir(BPD_DIR):
        return out
    old = {p["id"]: p for g in out for a in g["areas"] for p in a["procs"]}
    area_id = {a["name"]: a["id"] for g in out for a in g["areas"]}
    old_area = {p["id"]: a["id"] for g in out for a in g["areas"] for p in a["procs"]}
    groups = {g["bpd"]: g for g in out}
    res, nxt = [], 22
    for bpd, (path, ftitle) in latest_bpds().items():
        g = groups.get(bpd) or dict(l1="Customer Service and Engagement", track="SCv2", bpd=bpd, **BPD_META.get(bpd, dict(title=ftitle, owner="Customer Service", coowner="—", wave=2)))
        g = dict(g, coowner=_mip(g["coowner"]), source=os.path.basename(path), areas=[])
        for pr in read_bpd(path):
            an = pr["area"] or (g["areas"][-1]["name"] if g["areas"] else g["title"])
            o = old.get(pr["id"], {})
            if an not in area_id:                    # renamed area keeps the ID of its processes
                area_id[an] = old_area.get(pr["id"]) or f"CS-{nxt}"
                nxt += 0 if old_area.get(pr["id"]) else 1
            ar = next((x for x in g["areas"] if x["name"] == an), None)
            if ar is None:
                ar = dict(id=area_id[an], name=an, desc="", procs=[])
                g["areas"].append(ar)
            steps = []
            for st in pr["steps"]:
                role, sysn = _lane_fields(st)
                if role in ("", "—") and steps:      # continuation step: stays in the lane of the step before
                    role, sysn = steps[-1]["role"], steps[-1]["system"]
                steps.append(dict(st, role_text=st["role"], system_text=st["system"], role=role, system=sysn))
            p = dict(id=pr["id"], name=pr["name"], fit=o.get("fit", "CFG"), desc=pr["desc"] or _mip(o.get("desc", "")), dev=_mip(o.get("dev", "—")),
                     legacy=o.get("legacy", "—"), sap=_mip(o.get("sap", "")), steps=steps)
            if o.get("proposal"):
                p["proposal"] = True
            ar["procs"].append(p)
        res.append(g)
    for g in out:                                   # AMI track: generator data, portal renamed
        if g["track"] == "AMI":
            for a in g["areas"]:
                for p in a["procs"]:
                    for k in ("name", "desc", "dev", "sap"):
                        p[k] = _mip(p[k])
                    p["steps"] = [{k: _mip(v) for k, v in st.items()} for st in p["steps"]]
                    for st in p["steps"]:           # a step that MiComm sends sits in the MiComm lane
                        if st.get("system") == "MiPortal" and "MiComm" in st.get("step", ""):
                            st["system"] = "MiComm"
            res.append(g)
    return res


# ------------------------------------------------------------------ lanes and labels
def lane_of(st):
    role = ROLE_NORM.get(st.get("role", "").strip(), st.get("role", "").strip())
    sysn = SYSNAME.get(st.get("system", "").strip(), st.get("system", "").strip())
    if role in ("System", "") or role.lower().startswith("system"):
        return sysn or "System", True
    return role, False


def short(t, n=80):
    t = re.sub(r"\s+", " ", t).strip()
    for sep in ("; ", " – ", " ("):
        if sep in t and t.index(sep) > 20:
            t = t[:t.index(sep)]
    t = t.rstrip(".")
    if len(t) <= n:
        return t
    return t[:t.rfind(" ", 0, n)] + " …"


def layout(proc):
    """Lane order, positioned nodes and flows for one process."""
    steps = proc["steps"]
    lanes, human, systems = [], [], []
    for st in steps:
        ln, is_sys = lane_of(st)
        (systems if is_sys else human).append(ln)
    hum = list(dict.fromkeys(["Customer"] if "Customer" in human else []) ) + [h for h in dict.fromkeys(human) if h != "Customer"]
    sy = [s for s in SYS_ORDER if s in systems] + [s for s in dict.fromkeys(systems) if s not in SYS_ORDER]
    lanes = hum + sy
    LH, X0, DX, TW, TH = 120, 160, 165, 120, 70
    nodes = []
    y_of = {ln: i * LH for i, ln in enumerate(lanes)}
    first = lane_of(steps[0])[0]
    nodes.append(dict(id="start", kind="start", lane=first, x=X0 - 85, y=y_of[first] + LH / 2 - 18, w=36, h=36, name="Start"))
    for i, st in enumerate(steps):
        ln, is_sys = lane_of(st)
        nodes.append(dict(id=f"t{i + 1}", kind="service" if is_sys else ("task" if ln == "Customer" else "user"), lane=ln,
                          x=X0 + i * DX, y=y_of[ln] + (LH - TH) / 2, w=TW, h=TH, name=short(st.get("step", "")), step=st))
    last = lane_of(steps[-1])[0]
    nodes.append(dict(id="end", kind="end", lane=last, x=X0 + len(steps) * DX + 10, y=y_of[last] + LH / 2 - 18, w=36, h=36, name="End"))
    flows = [(nodes[i], nodes[i + 1]) for i in range(len(nodes) - 1)]
    width = X0 + len(steps) * DX + 90
    return lanes, y_of, LH, nodes, flows, width


def _wp(a, b):
    ax, ay = a["x"] + a["w"], a["y"] + a["h"] / 2
    bx, by = b["x"], b["y"] + b["h"] / 2
    if abs(ay - by) < 1:
        return [(ax, ay), (bx, by)]
    mx = (ax + bx) / 2
    return [(ax, ay), (mx, ay), (mx, by), (bx, by)]


# ------------------------------------------------------------------ BPMN 2.0 XML
def bpmn_xml(group, area, proc):
    lanes, y_of, LH, nodes, flows, width = layout(proc)
    pid = "P" + re.sub(r"[^A-Za-z0-9]", "_", proc["id"])  # xs:ID must start with a letter
    PX, PL = 0, 30  # pool x and pool label band
    LX = PX + PL
    pool_w = width + LX
    doc = (f"{proc['desc']}\nFit to standard: {FIT.get(proc['fit'], proc['fit'])}."
           + (f" Development / extension: {proc['dev']}." if proc['dev'] not in ("—", "", None) else "")
           + (f" Replaces legacy objects: {proc['legacy']}." if proc['legacy'] not in ("—", "", "New", None) else "")
           + (f"\nSAP standard object / process: {proc['sap']}" if proc["sap"] else "")
           + f"\nBPD: {group['bpd']} {group['title']} · Process area: {area['id']} {area['name']} · Owner: {group['owner']}")
    E = []
    a = E.append
    a('<?xml version="1.0" encoding="UTF-8"?>')
    a('<definitions xmlns="http://www.omg.org/spec/BPMN/20100524/MODEL" xmlns:bpmndi="http://www.omg.org/spec/BPMN/20100524/DI" '
      'xmlns:dc="http://www.omg.org/spec/DD/20100524/DC" xmlns:di="http://www.omg.org/spec/DD/20100524/DI" '
      'xmlns:signavio="http://www.signavio.com" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
      f'id="defs_{pid}" targetNamespace="http://www.signavio.com/bpmn20" exporter="Nammiai NNWW model generator" exporterVersion="1.0">')
    a(f'  <collaboration id="collab_{pid}">')
    a(f'    <participant id="pool_{pid}" name={quoteattr("Newport News Waterworks – " + proc["id"] + " " + proc["name"])} processRef="proc_{pid}"/>')
    a('  </collaboration>')
    a(f'  <process id="proc_{pid}" name={quoteattr(proc["id"] + " " + proc["name"])} isExecutable="false">')
    a(f'    <documentation>{escape(doc)}</documentation>')
    a(f'    <laneSet id="ls_{pid}">')
    for i, ln in enumerate(lanes):
        a(f'      <lane id="lane_{pid}_{i}" name={quoteattr(ln)}>')
        for n in nodes:
            if n["lane"] == ln:
                a(f'        <flowNodeRef>{pid}_{n["id"]}</flowNodeRef>')
        a('      </lane>')
    a('    </laneSet>')
    for k, n in enumerate(nodes):
        nid = f'{pid}_{n["id"]}'
        inc = f'<incoming>{pid}_f{k}</incoming>' if k > 0 else ""
        out = f'<outgoing>{pid}_f{k + 1}</outgoing>' if k < len(nodes) - 1 else ""
        if n["kind"] == "start":
            a(f'    <startEvent id="{nid}" name="Start">{out}</startEvent>')
        elif n["kind"] == "end":
            a(f'    <endEvent id="{nid}" name="End">{inc}</endEvent>')
        else:
            st = n["step"]
            d = "; ".join(x for x in (st.get("step", ""), f"System: {st.get('system', '')}" if st.get("system") else "",
                                      f"SAP object: {st.get('object', '')}" if st.get("object") else "", st.get("notes", "")) if x)
            tag = {"service": "serviceTask", "user": "userTask", "task": "task"}[n["kind"]]
            col = {"service": "#E6EEF7", "user": "#E8F4EC", "task": "#F1F2F1"}[n["kind"]]
            a(f'    <{tag} id="{nid}" name={quoteattr(st.get("no", "") + " " + n["name"])}>')
            a(f'      <documentation>{escape(d)}</documentation>')
            a(f'      <extensionElements><signavio:signavioMetaData metaKey="bgcolor" metaValue="{col}"/></extensionElements>')
            a(f'      {inc}{out}')
            a(f'    </{tag}>')
    for k, (s1, s2) in enumerate(flows, start=1):
        a(f'    <sequenceFlow id="{pid}_f{k}" sourceRef="{pid}_{s1["id"]}" targetRef="{pid}_{s2["id"]}"/>')
    a('  </process>')
    a(f'  <bpmndi:BPMNDiagram id="dia_{pid}" name={quoteattr(proc["id"] + " " + proc["name"])}>')
    a(f'    <bpmndi:BPMNPlane id="plane_{pid}" bpmnElement="collab_{pid}">')
    a(f'      <bpmndi:BPMNShape id="pool_{pid}_di" bpmnElement="pool_{pid}" isHorizontal="true"><dc:Bounds x="{PX}" y="0" width="{pool_w}" height="{len(lanes) * LH}"/></bpmndi:BPMNShape>')
    for i, ln in enumerate(lanes):
        a(f'      <bpmndi:BPMNShape id="lane_{pid}_{i}_di" bpmnElement="lane_{pid}_{i}" isHorizontal="true"><dc:Bounds x="{LX}" y="{y_of[ln]}" width="{pool_w - PL}" height="{LH}"/></bpmndi:BPMNShape>')
    for n in nodes:
        a(f'      <bpmndi:BPMNShape id="{pid}_{n["id"]}_di" bpmnElement="{pid}_{n["id"]}"><dc:Bounds x="{n["x"] + LX:.0f}" y="{n["y"]:.0f}" width="{n["w"]}" height="{n["h"]}"/></bpmndi:BPMNShape>')
    for k, (s1, s2) in enumerate(flows, start=1):
        pts = "".join(f'<di:waypoint x="{x + LX:.0f}" y="{y:.0f}"/>' for x, y in _wp(s1, s2))
        a(f'      <bpmndi:BPMNEdge id="{pid}_f{k}_di" bpmnElement="{pid}_f{k}">{pts}</bpmndi:BPMNEdge>')
    a('    </bpmndi:BPMNPlane>')
    a('  </bpmndi:BPMNDiagram>')
    a('</definitions>')
    import nnww_scv2_alignment as _A
    return _A.realign("\n".join(E)), lanes


# ------------------------------------------------------------------ preview image (same layout)
def preview_png(proc, path, title=None):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch, Rectangle, Circle
    lanes, y_of, LH, nodes, flows, width = layout(proc)
    H = len(lanes) * LH
    sc = 1 / 72
    fig, ax = plt.subplots(figsize=(max(8, (width + 40) * sc * 0.9), max(2.2, (H + 40) * sc * 0.9)), dpi=110)
    ax.set_xlim(-40, width + 10); ax.set_ylim(H + 10, -30); ax.axis("off")
    ax.add_patch(Rectangle((-40, 0), 40, H, facecolor="#0F5132", edgecolor="#0F5132"))
    ax.text(-20, H / 2, "NNWW", rotation=90, color="white", ha="center", va="center", fontsize=8, fontweight="bold")
    for i, ln in enumerate(lanes):
        ax.add_patch(Rectangle((0, y_of[ln]), width, LH, facecolor="#F7F8F5" if i % 2 == 0 else "#EDF2EC", edgecolor="#B7C9BD", lw=0.8))
        ax.text(6, y_of[ln] + LH / 2, ln, rotation=0, ha="left", va="center", fontsize=6.5, color="#0F5132", fontweight="bold", wrap=True)
    for s1, s2 in flows:
        pts = _wp(s1, s2)
        xs, ys = zip(*pts)
        ax.plot(xs, ys, color="#4A5550", lw=0.9)
        ax.annotate("", xy=pts[-1], xytext=(pts[-1][0] - 6, pts[-1][1]), arrowprops=dict(arrowstyle="-|>", color="#4A5550", lw=0.9))
    for n in nodes:
        if n["kind"] in ("start", "end"):
            ax.add_patch(Circle((n["x"] + 18, n["y"] + 18), 16, facecolor="white", edgecolor="#0F5132", lw=1.2 if n["kind"] == "start" else 3))
            continue
        col = {"service": "#E6EEF7", "user": "#E8F4EC", "task": "#F1F2F1"}[n["kind"]]
        edge = {"service": "#2F5F8F", "user": "#1B8A4C", "task": "#6B716D"}[n["kind"]]
        ax.add_patch(FancyBboxPatch((n["x"], n["y"]), n["w"], n["h"], boxstyle="round,pad=0,rounding_size=8", facecolor=col, edgecolor=edge, lw=1))
        import textwrap
        ax.text(n["x"] + n["w"] / 2, n["y"] + n["h"] / 2, "\n".join(textwrap.wrap(n["name"], 24)[:4]), ha="center", va="center", fontsize=5.2, color="#1C1F1D")
    if title:
        ax.text(-40, -14, title, fontsize=9, fontweight="bold", color="#0F5132", ha="left")
    fig.savefig(path, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ------------------------------------------------------------------ copy into a delivery folder
def copy_package(src, dst):
    r"""Copy the Signavio package (Solution Design\Signavio) into a delivery section with short model folder names
    ("01 SCv2" / "02 AMI" and the BPD ID) so paths stay under the Windows 260-character limit. Returns files copied."""
    import shutil
    n = 0
    for dp, _, fs in os.walk(src):
        for f in fs:
            if f.startswith("~$") or f.endswith(".tmp"):
                continue
            parts = os.path.relpath(os.path.join(dp, f), src).split(os.sep)
            if len(parts) == 1 and not (f == "README.md" or re.fullmatch(r"NNWW_.+_v\d+\.\d+\.(docx|xlsx|pptx)", f)):
                continue  # only the package's own files (not exports or copies saved in the folder)
            if parts[0] in ("01 BPMN Models", "02 Model Previews") and len(parts) >= 4:
                parts[1] = "01 SCv2" if parts[1].startswith("01") else "02 AMI"
                parts[2] = parts[2].split(" ")[0]
            tgt = os.path.join(dst, *parts)
            lp = (lambda x: "\\\\?\\" + os.path.abspath(x)) if os.name == "nt" else (lambda x: x)  # Windows long-path prefix
            os.makedirs(lp(os.path.dirname(tgt)), exist_ok=True)
            shutil.copy2(lp(os.path.join(dp, f)), lp(tgt))
            n += 1
    return n


# ------------------------------------------------------------------ page-width flow pictures for the BPD documents
def flow_bands_png(proc, prefix, per_row=4, width_in=7.0):
    """Same content as the model (lanes, steps, order), drawn in bands of `per_row` steps so that it reads on a
    portrait page. Writes <prefix>_<n>.png per band and returns the file list."""
    import textwrap
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch, Rectangle, Circle
    order = layout(proc)[0]
    steps = proc["steps"]
    X0, DX, TW, TH, LH, PADR = 95, 150, 128, 74, 92, 35
    W = X0 + per_row * DX + PADR
    u = width_in / W
    files = []
    chunks = [steps[i:i + per_row] for i in range(0, len(steps), per_row)]
    for bi, ch in enumerate(chunks):
        used = {lane_of(s)[0] for s in ch}
        lanes = [l for l in order if l in used]
        y_of = {l: i * LH for i, l in enumerate(lanes)}
        H = len(lanes) * LH
        fig = plt.figure(figsize=(width_in, (H + 8) * u), dpi=200)
        ax = fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(0, W); ax.set_ylim(H + 4, -4); ax.axis("off")
        for i, ln in enumerate(lanes):
            ax.add_patch(Rectangle((0, y_of[ln]), W, LH, facecolor="#F7F8F5" if i % 2 == 0 else "#EDF2EC", edgecolor="#B7C9BD", lw=0.6))
            ax.add_patch(Rectangle((0, y_of[ln]), X0 - 22, LH, facecolor="#0F5132", edgecolor="#0F5132", lw=0.6))
            ax.text((X0 - 22) / 2, y_of[ln] + LH / 2, "\n".join(textwrap.wrap(ln, 14, break_long_words=False)[:4]), ha="center", va="center", fontsize=5.6 if max(map(len, ln.split())) < 13 else 4.9, color="white", fontweight="bold")
        pos = []
        for i, st in enumerate(ch):
            ln, is_sys = lane_of(st)
            pos.append(dict(x=X0 + i * DX, y=y_of[ln] + (LH - TH) / 2, w=TW, h=TH, sys=is_sys, cust=(ln in ("Customer", "Requestor")), st=st))
        def arrow(pts):
            xs, ys = zip(*pts)
            ax.plot(xs, ys, color="#4A5550", lw=0.8, solid_capstyle="round")
            ax.annotate("", xy=pts[-1], xytext=(pts[-1][0] - 5, pts[-1][1]), arrowprops=dict(arrowstyle="-|>", color="#4A5550", lw=0.8, mutation_scale=7))
        for a, b in zip(pos, pos[1:]):
            arrow(_wp(a, b))
        first, last = pos[0], pos[-1]
        cy0, cy1 = first["y"] + TH / 2, last["y"] + TH / 2
        if bi == 0:
            ax.add_patch(Circle((X0 - 11, cy0), 6, facecolor="white", edgecolor="#0F5132", lw=1.0))
            arrow([(X0 - 5, cy0), (first["x"], cy0)])
        else:
            arrow([(X0 - 20, cy0), (first["x"], cy0)])
        if bi == len(chunks) - 1:
            arrow([(last["x"] + TW, cy1), (last["x"] + TW + 14, cy1)])
            ax.add_patch(Circle((last["x"] + TW + 21, cy1), 6, facecolor="white", edgecolor="#0F5132", lw=2.4))
        else:
            arrow([(last["x"] + TW, cy1), (W - 3, cy1)])
        for n in pos:
            col, edge = ("#E6EEF7", "#2F5F8F") if n["sys"] else (("#F1F2F1", "#6B716D") if n["cust"] else ("#E8F4EC", "#1B8A4C"))
            ax.add_patch(FancyBboxPatch((n["x"], n["y"]), n["w"], n["h"], boxstyle="round,pad=0,rounding_size=7", facecolor=col, edgecolor=edge, lw=0.9))
            ax.text(n["x"] + 5, n["y"] + 9, n["st"].get("no", ""), ha="left", va="center", fontsize=5.6, color=edge, fontweight="bold")
            ax.text(n["x"] + n["w"] / 2, n["y"] + n["h"] / 2 + 6, "\n".join(textwrap.wrap(short(n["st"].get("step", ""), 125), 27)[:5]), ha="center", va="center", fontsize=5.5, color="#1C1F1D", linespacing=1.05)
        f = f"{prefix}_{bi + 1}.png"
        fig.savefig(f, facecolor="white")
        plt.close(fig)
        files.append(f)
    return files
