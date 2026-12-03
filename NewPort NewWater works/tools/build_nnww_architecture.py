#!/usr/bin/env python3
"""NNWW target architecture diagram - Sentryx AMI <-> SAP S/4HANA via BTP.

Visio-friendly SVG: plain rect/line/text, inline attributes, no CSS/
transforms/gradients. Parse-checked before write.
"""
import xml.dom.minidom, io, os

W, H = 1560, 960
INK = '#0e2a2f'; TEAL = '#0f6e78'; TEALD = '#0a4a52'; AMBER = '#b45309'
SOFT = '#ecf3f4'; MUTED = '#5a6a70'; WHITE = '#ffffff'; GOOD = '#1e7a46'
RED = '#b02e2e'

parts = []
def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def box(x, y, w, h, fill=WHITE, stroke=TEAL, sw=1.5, dash=None, rx=8):
    d = f' stroke-dasharray="{dash}"' if dash else ''
    parts.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rx}" '
                 f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{d}/>')

def txt(x, y, s, size=13, fill=INK, bold=False, anchor='start'):
    w = ' font-weight="bold"' if bold else ''
    parts.append(f'<text x="{x}" y="{y}" font-family="Segoe UI, Arial" '
                 f'font-size="{size}" fill="{fill}" text-anchor="{anchor}"{w}>{esc(s)}</text>')

def node(x, y, w, h, title, sub, stroke=TEAL, tcol=TEALD, fill=WHITE):
    box(x, y, w, h, fill=fill, stroke=stroke)
    txt(x + w/2, y + 22, title, 13.5, tcol, True, 'middle')
    if sub:
        for i, line in enumerate(sub):
            txt(x + w/2, y + 40 + i*15, line, 11, MUTED, False, 'middle')

def arrow(x1, y1, x2, y2, color=TEALD, sw=1.8, dash=None, label=None, lx=None, ly=None):
    d = f' stroke-dasharray="{dash}"' if dash else ''
    parts.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" '
                 f'stroke="{color}" stroke-width="{sw}"{d} marker-end="url(#arr)"/>')
    if label:
        txt(lx if lx else (x1+x2)/2, ly if ly else (y1+y2)/2 - 6, label, 10.5, color, False, 'middle')

def lane(x, y, w, h, title, stroke=MUTED):
    box(x, y, w, h, fill=SOFT, stroke=stroke, sw=1, dash='6 4', rx=10)
    txt(x + 14, y + 22, title, 12.5, MUTED, True)

# ---- canvas ----
parts.append(f'<rect x="0" y="0" width="{W}" height="{H}" fill="{WHITE}"/>')
txt(40, 42, 'Newport News Waterworks - Target Architecture: Mueller Sentryx AMI integrated with SAP S/4HANA Utilities', 21, INK, True)
txt(40, 66, 'Client state: AMI deployed and reading; SAP AMI features NOT yet enabled. Amber items are what the enablement project switches on.', 12.5, AMBER)

# ---- Lane 1: Field ----
lane(40, 90, 320, 820, 'FIELD  -  deployed, working')
node(70, 130, 260, 78, '420 RDM Meters', ['133,500 meters', 'remote disconnect valves', 'totalized register (GAL)'], GOOD, GOOD)
node(70, 232, 260, 64, 'Mi.Net Nodes / MIUs', ['LoRaWAN Class B', 'hourly data, 2-way commands'], GOOD, GOOD)
node(70, 320, 260, 64, 'Collectors + Repeaters', ['34 collectors, ~100 repeaters', '900 MHz, cellular backhaul'], GOOD, GOOD)
arrow(200, 208, 200, 232)
arrow(200, 296, 200, 320)

# ---- Lane 2: Mueller cloud ----
lane(390, 90, 320, 820, 'MUELLER CLOUD (AWS)  -  deployed, working')
node(420, 130, 260, 64, 'Mi.Net Head End / NOC', ['network operations', 'command delivery'], GOOD, GOOD)
node(420, 218, 260, 148, 'Sentryx Water Intelligence', ['MDMS + HES in one platform', 'interval history (1.17 B/yr)', 'VEE, alarms, DMA analytics', 'operational UI'], GOOD, GOOD)
node(420, 392, 260, 118, 'Sentryx Integration API', ['Billing - Consumption', 'Device Control - Installation', 'Networking - Events', 'contract: MUELLER to supply'], AMBER, AMBER)
arrow(550, 194, 550, 218)
arrow(550, 366, 550, 392)
arrow(360, 170, 390, 170, GOOD)

# ---- Lane 3: SAP BTP ----
lane(740, 90, 380, 820, 'SAP BTP  -  NEW: the integration layer')
node(770, 130, 320, 60, 'API Management', ['Sentryx auth, rate limits, quotas'], AMBER, AMBER)
node(770, 214, 320, 168, 'Integration Suite - iFlows AMI-01..18', [
    'F1 device create/registers', 'F2 location + PoD sync',
    'F4 daily + billing reads (133,500/day)', 'F5 on-demand read',
    'F6 valve close/open (CategoryCode 1/2)', 'F8 events (storm-mode filter)'], AMBER, AMBER)
node(770, 406, 320, 74, 'Event Mesh', ['nnww/ami/command/result/v1', 'nnww/ami/alert/usage/v1 + 4 topics'], AMBER, AMBER)
node(770, 504, 320, 64, 'Data Store', ['correlation id <-> Sentryx command id', 'dedupe 7d - command keys 90d'], AMBER, AMBER)
node(770, 592, 320, 74, 'AMI Message Cockpit  (optional wave 2+)', ['monitor - recovery - volume control', 'moratorium - reconciliation'], MUTED, MUTED)
arrow(710, 430, 770, 430, AMBER, 1.8, None, 'REST / webhooks', 738, 420)

# ---- Lane 4: S/4 ----
lane(1150, 90, 370, 820, 'SAP S/4HANA UTILITIES  -  AMI features to ENABLE')
node(1180, 130, 310, 92, 'AMI Enterprise Services (activate)', [
    'UtilitiesDeviceERPSmartMeter*', 'MeterReadingDocumentERPResult*',
    'SmartMeterUtilitiesConnStatusChg*'], AMBER, AMBER)
node(1180, 246, 310, 78, 'Business Functions (SFW5)', ['ISU_UTIL_1 set - ISU_AMI_1 - ISU_AMI_2', 'inbound proxies + FEH'], AMBER, AMBER)
node(1180, 348, 310, 78, 'AMI Configuration', ['advanced metering system (AMS) def.', 'PoD external IDs - register groups'], AMBER, AMBER)
node(1180, 450, 310, 120, 'IS-U Core  (running today)', ['device management - installations',
    'billing on register reads', 'FI-CA dunning', 'move-in / move-out'], GOOD, GOOD)
node(1180, 594, 310, 60, 'Disconnection Orders', ['EC85/86 - EAMIDISCSEND01', 'order statuses 26/27'], AMBER, AMBER)
arrow(1120, 300, 1180, 300, AMBER, 1.8, None, 'SOAP A2A async', 1148, 290)

# ---- Side systems ----
node(770, 700, 150, 64, 'Clevest', ['field work', 'fallback (P9)'], MUTED, MUTED)
node(950, 700, 140, 64, 'SEW portal', ['leak alerts', 'usage (P11)'], MUTED, MUTED)
node(1180, 700, 310, 60, 'SAP Datasphere  (analytics, P11)', ['CDS delta + Sentryx exports'], MUTED, MUTED)
arrow(845, 676, 845, 700, MUTED, 1.4)
arrow(1020, 676, 1020, 700, MUTED, 1.4)

# ---- Flow annotations bottom ----
box(40, 840, 1480, 96, fill=SOFT, stroke=MUTED, sw=1, rx=10)
txt(60, 866, 'The three claims this architecture makes:', 12.5, INK, True)
txt(60, 888, '1  One command path: every valve command is an SAP disconnection order -> standard service -> BTP -> Sentryx Device Control. The cockpit and CSRs trigger orders, never Sentryx directly.', 11.5, INK)
txt(60, 906, '2  Interval data stays in Sentryx (1.17 B reads/yr). SAP receives register reads for billing - midnight and bill-cycle - via the standard bulk upload service.', 11.5, INK)
txt(60, 924, '3  Timeout is UNKNOWN, never success or failure: BTP answers SAP only after a determined device outcome; the operational-state query resolves the unknowns.', 11.5, INK)

svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
       f'viewBox="0 0 {W} {H}">'
       '<defs><marker id="arr" markerWidth="9" markerHeight="7" refX="8" refY="3.5" orient="auto">'
       f'<polygon points="0 0, 9 3.5, 0 7" fill="{TEALD}"/></marker></defs>'
       + ''.join(parts) + '</svg>')

xml.dom.minidom.parseString(svg)  # parse before write
out = r'C:\Users\jnamm\Downloads\NewPort NewWater works\1-solution-design\NNWW_Target_Architecture.svg'
io.open(out, 'w', encoding='utf8').write(svg)
print('wrote', out, len(svg), 'bytes [XML ok]')
