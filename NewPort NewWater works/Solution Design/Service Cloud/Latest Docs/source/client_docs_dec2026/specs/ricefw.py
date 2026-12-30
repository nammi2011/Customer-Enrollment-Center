"""Build NNWW_RICEFW_Disposition_Register_v1.2.xlsx from v1.1 (IMP-58, 66, 73, 80, 82, 91).
Run from the repo root: python -P <this file>
"""
import collections
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE = 'Solution Design/AMi Solution/AMI Delivery/'
SRC = BASE + 'NNWW_RICEFW_Disposition_Register_v1.1.xlsx'
OUT = BASE + 'NNWW_RICEFW_Disposition_Register_v1.2.xlsx'

RET = 'Retain – clean-core rebuild'
REV = 'Review in fit-to-standard'
RS4 = 'Replace – S/4 standard'
RPL = 'Re-platform – Integration Suite / SCv2'

wb = openpyxl.load_workbook(SRC)
ws = wb['Register']

# disposition -> fill / font of column I (taken from existing rows)
dfmt = {}
for r in range(2, ws.max_row + 1):
    c = ws.cell(r, 9)
    if c.value and c.value not in dfmt:
        dfmt[c.value] = (copy(c.fill), copy(c.font))

rowof = {ws.cell(r, 1).value: r for r in range(2, ws.max_row + 1)}


def setrow(num, **cols):
    r = rowof[num]
    letters = 'ABCDEFGHIJKLM'
    for k, v in cols.items():
        col = letters.index(k) + 1
        ws.cell(r, col).value = v
        if k == 'I':
            f, fo = dfmt[v]
            ws.cell(r, col).fill = copy(f)
            ws.cell(r, col).font = copy(fo)


# --- in-place corrections -------------------------------------------------
GISJ = ('Integration Suite flows on standard technical master data APIs / CDS extracts; nightly scope: '
        'TMD changes, consumption per device, Water Quality flags (BPD-07) and deletion indicator')
setrow(40, J=GISJ,
       K='Retained, re-platformed; scope is not TMD only (Excergy GIS review p.4); WQ data question 07.31 (v1.2, IMP-91)')
setrow(444, H='GIS',
       J='Part of the nightly SAP to GIS sync (#40): Integration Suite scheduled extract (CDS view → file/API) with TMD changes, '
         'consumption per device, WQ flags and deletion indicator',
       K='Attachment A text says HRSD (copied from #445, the HRSD sync); title and Excergy GIS review say GIS – treated as GIS [confirm] (v1.2, IMP-91)')
setrow(93, I=REV,
       J='Standard device replacement (EG30) from the Clevest completion; if the SWAP file continues after deployment: '
         'AM-I09 SWAP file inbound to device replacement (SFTP iFlow → standard device replacement API, completes the ZSMA order, '
         'errors to BPEM WDM1, daily summary) [confirm]',
       K='Daily ME_SWAP CSV (3-day lag) from Mi.Host; AM-I09 only if the file continues, else retire – AMI-BPD-01 A1.3 / A1.7, '
         'question 01.R6 (v1.2, IMP-80)')
setrow(94, I=REV,
       J='ZAMI_MME_SO (alias of #94) creates ZSMA orders per MRU; retire after deployment, or keep as campaign tool [confirm]; '
         'ZSMA not sent to Clevest, not printed',
       K='If kept, output fields stay: MRU, premise, device location, Socket ID, route sequence, order number, installation type, '
         'meter serial, description (ME-01 FSD s.4.3); question 06.40 (v1.2, IMP-73, IMP-80)')
setrow(95, I=RS4,
       J='Standard device removal on replacement (EG30 / EG32 from the Clevest completion); deletion flag for scrapped meters '
         'by standard mass maintenance [confirm]',
       K='Aligned with AMI-BPD-01 v0.3 A1.3 (standard replaces #95) (v1.2)')
setrow(254, I=RS4,
       J='S/4 maintenance plan creates the annual on-site test orders (ZMTT) for large meters; repair orders from the test result [confirm]',
       K='Aligned with AMI-BPD-01 v0.3 (annual large-meter test) (v1.2, IMP-75)')
setrow(393, K='Dashboards retired; ZMOB_DB close job also replaced (row 508) (v1.2, IMP-58)')
setrow(396, K='Dashboards retired; bulk work-order completion (ZBWC, row 509) by SC-X02 link M17 [confirm, 06.33] (v1.2, IMP-66)')
setrow(2, K='Daily SFTP file pair replaced by standard services; ECC uploads the response with program ZCS_METERREAD_UPLOAD (ZDM10, job Z_MASTER_MAIN) – MD-06 FSD (v1.2, IMP-78)')
setrow(98, K='Repair/mass tools not needed when lifecycle is standard; see ZBWC (row 509) (v1.2, IMP-66)')
setrow(105, K='Repair/mass tools not needed when lifecycle is standard; see ZBWC (row 509) (v1.2, IMP-66)')

# --- new rows (objects from the client documents, not in Attachment A) ---
RE = 'R/E – Report, tool or enhancement'
new = [
    (507, RE, 'Master List IS-U (Billing)', 'Customer Billing Stop BR3 Dunning Job (ZAMI_STOP_DUNN)',
     'Custom job that stops the BR3 (AMI) dunning / remote disconnection run', None, '[confirm]', 'AMI / disconnection', RS4,
     'AM-E07 run suspension (daily limit 0 / run lock) and emergency-stop flag; a supervisor suspends and resumes the run with audit (AMI-BPD-03 A3.7)',
     'Not in Attachment A; what BR3 is to confirm (questions 03.R4 / 05.42) (v1.2, IMP-58)', 'B – AMI'),
    (508, RE, 'Master List IS-U (Billing)', 'Close General & Meter Service Orders (ZMOB_DB)',
     'Custom job that closes general and meter service orders', None, '[confirm]', 'Service orders', RS4,
     'Standard order completion; Clevest completion via Integration Suite (see #393)',
     'Not in Attachment A; same need as #393 (v1.2, IMP-58)', 'Core S/4 conversion'),
    (509, RE, 'Disconnections and Reconnections.pptx s.12, 17; ME-01 SWAP FSD s.4.1',
     'Bulk Work order Completion (ZBWC)',
     'Batch job that completes disconnection documents and closes service orders in bulk; SWAP errors are fixed here', None,
     '[confirm]', 'AMI / disconnection', RS4,
     'S/4 completes the document on the AMI confirmation (status 27 + read) or the Clevest completion; EC86 for manual edit; '
     'Clevest posts EG30 / EG31 / EG32; rework in BPEM WDM1; bulk completion by SC-X02 link M17 [confirm, 06.33]',
     'Not in Attachment A; see #98 / #105, #396; question 06.33 (v1.2, IMP-66)', 'B – AMI'),
    (510, RE, 'ME-01 SWAP FSD s.4.3 ME-01-B', 'Service order print job (Z_CHILD_SERVICE_ORDER_CS)',
     'Regular service order printing job; ZSMA orders are excluded', None, '[confirm]', 'Print / output', RS4,
     'S/4 output management for service orders, or retire (orders go to Clevest) [confirm]; no print for ZSMA',
     'Not in Attachment A (v1.2, IMP-73)', 'Core S/4 conversion'),
    (511, 'I – Interface', 'Excergy GIS review p.3, 6-11', 'AMI network and alert data to GIS (Sentryx / Mi.Host)',
     'Sentryx reports to GIS: GPS coordinates, collectors, device to hub, meter alerts, ArkNET full export', 'Sentryx → GIS',
     '[confirm]', 'GIS', REV,
     'Route A: direct Sentryx export to GIS, no SAP object; route B: Integration Suite flow AM-I10 (proposed, AMI Development Design Register v1.1), IF_AMI_GIS in CDD-A06 [confirm]',
     'Not in Attachment A; live reports and route to confirm (AMI-BPD-05 A5.7, questions 05.R3-05.R5) (v1.2, IMP-82)', 'B – AMI'),
]
tmpl = ws.max_row  # last data row (style template)
for vals in new:
    r = ws.max_row + 1
    for col, v in enumerate(vals + (None,), start=1):
        c = ws.cell(r, col)
        t = ws.cell(tmpl, col)
        c.font, c.fill, c.border, c.alignment, c.number_format = (copy(t.font), copy(t.fill), copy(t.border),
                                                                   copy(t.alignment), t.number_format)
        c.value = v
        if col == 9:
            f, fo = dfmt[v]
            c.fill, c.font = copy(f), copy(fo)
ws.auto_filter.ref = 'A1:M%d' % ws.max_row

# --- Interfaces sheet ---------------------------------------------------------
wi = wb['Interfaces']
for r in range(2, wi.max_row + 1):
    if wi.cell(r, 1).value == 'GIS (Nightly Sync)':
        wi.cell(r, 7).value = GISJ
tr = wi.max_row
nr = tr + 1
ivals = ('AMI network and alert data to GIS (Sentryx / Mi.Host)',
         'Sentryx reports to GIS: GPS coordinates, collectors, device to hub, meter alerts, ArkNET full export (new in v1.2, IMP-82)',
         'Sentryx → GIS', '[confirm]', 'GIS', REV,
         'Route A: direct Sentryx export to GIS, no SAP object; route B: Integration Suite flow AM-I10 (proposed, AMI Development Design Register v1.1), IF_AMI_GIS in CDD-A06 [confirm]')
for col, v in enumerate(ivals, start=1):
    c, t = wi.cell(nr, col), wi.cell(tr, col)
    c.font, c.fill, c.border, c.alignment = copy(t.font), copy(t.fill), copy(t.border), copy(t.alignment)
    c.value = v
    if col == 6 and v in dfmt:
        c.fill, c.font = copy(dfmt[v][0]), copy(dfmt[v][1])
wi.auto_filter.ref = 'A1:G%d' % nr

# --- Consolidation moves ------------------------------------------------------
wc = wb['Consolidation moves']
wc['E3'].value = wc['E3'].value + '; AM-I09 SWAP file inbound only if the SWAP file continues (v1.2, IMP-80)'

# --- Summary (recount from the register) -------------------------------------
rows = [[ws.cell(r, c).value for c in range(1, 14)] for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value is not None]
total = len(rows)
disp = collections.Counter(x[8] for x in rows)
su = wb['Summary']
su['A2'].value = su['A2'].value + ' Rows 507-511 (v1.2) come from the client documents received 23-30 Dec 2026 and are not in Attachment A.'
su['A3'].value = 'Version 1.2 – 30 December 2026. See sheet “Changes v1.2”.'
for r in range(5, 11):
    d = su.cell(r, 1).value
    su.cell(r, 3).value = disp[d]
    su.cell(r, 4).value = '%d%%' % round(100 * disp[d] / total)
su.cell(11, 3).value = total
colmap = {'Retire': 2, RS4: 3, 'Replace – CDS / Fiori analytics': 4, RPL: 5, RET: 6, REV: 7}
typemap = {'Interface': 'I – Interface', 'Workflow': 'W – Workflow', 'Report/Enhancement': RE, 'Form': 'F – Form'}


def fill_table(first, last, key):
    for r in range(first, last + 1):
        name = su.cell(r, 1).value
        sel = [x for x in rows if key(x) == name]
        for d, col in colmap.items():
            su.cell(r, col).value = sum(1 for x in sel if x[8] == d)
        su.cell(r, 8).value = len(sel)


fill_table(14, 17, lambda x: {v: k for k, v in typemap.items()}.get(x[1]))
fill_table(20, 67, lambda x: x[7])
domsum = sum(su.cell(r, 8).value for r in range(20, 68))
assert domsum == total, (domsum, total)
assert sum(su.cell(r, 8).value for r in range(14, 18)) == total

# --- Changes v1.2 sheet ------------------------------------------------------
hdr_font = copy(ws['A1'].font)
hdr_fill = copy(ws['A1'].fill)
body_font = copy(ws.cell(2, 5).font)
wrap = Alignment(wrap_text=True, vertical='top')
ch = wb.create_sheet('Changes v1.2', 1)
ch['A1'] = 'NNWW RICEFW Disposition Register – version 1.2 changes'
ch['A1'].font = Font(bold=True, size=13)
ch['A3'] = 'Version history'
ch['A3'].font = Font(bold=True)
for col, v in enumerate(['Version', 'Change', 'Date'], start=1):
    c = ch.cell(4, col, v); c.font, c.fill, c.alignment = copy(hdr_font), copy(hdr_fill), wrap
hist = ['1.2',
        'Updated from client documents received 23-30 Dec 2026 and the aligned BPD / CDD versions '
        '(impact register IMP-58, IMP-66, IMP-73, IMP-75, IMP-78, IMP-80, IMP-82, IMP-91)', '30 December 2026']
for col, v in enumerate(hist, start=1):
    c = ch.cell(5, col, v); c.font, c.alignment = copy(body_font), wrap
ch['A7'] = 'Changes in this version'
ch['A7'].font = Font(bold=True)
changes = [
    ('ZAMI_STOP_DUNN added (row 507): Replace – AM-E07 run suspension + emergency-stop flag', 'IMP-58', 'Master List IS-U (Billing); AMI-BPD-03 v0.3, BPD 05 v0.7'),
    ('ZMOB_DB added (row 508): Replace – standard / Clevest completion; note on #393', 'IMP-58', 'Master List IS-U (Billing); BPD 05 v0.7'),
    ('ZBWC added (row 509): Replace – completion on AMI confirmation / Clevest completion, EC86, BPEM WDM1; notes on #98, #105, #396', 'IMP-66', 'Disconnections and Reconnections.pptx s.12, 17; ME-01 SWAP FSD s.4.1; BPD 06 v0.7, AMI-BPD-03 v0.3'),
    ('Z_CHILD_SERVICE_ORDER_CS added (row 510): Replace – output management, no print for ZSMA', 'IMP-73', 'ME-01 SWAP FSD s.4.3; BPD 06 v0.7'),
    ('#94: ZAMI_MME_SO is an alias; ZSMA orders; output fields recorded; Retain → Review', 'IMP-73, IMP-80', 'ME-01 SWAP FSD s.4.3, s.6; AMI-BPD-01 v0.3'),
    ('#93: Retain → Review; AM-I09 SWAP file inbound only if the SWAP file continues, else retire', 'IMP-80', 'ME-01 SWAP FSD s.3, 4.1; AMI-BPD-01 v0.3 A1.3 / A1.7'),
    ('#95: Retain → Replace – S/4 standard (aligned with AMI-BPD-01 A1.3)', 'IMP-80', 'AMI-BPD-01 v0.3 A1.3'),
    ('#254: Re-platform → Replace – S/4 maintenance plan (annual ZMTT test orders)', 'IMP-75', 'AMI-BPD-01 v0.3'),
    ('#40 / #444 nightly GIS sync: scope adds consumption per device, WQ flags, deletion indicator; #444 domain GIS (text says HRSD [confirm])', 'IMP-91', 'Excergy NNWW AMI to GIS Integration Review p.4; BPD 07 v0.7'),
    ('AMI network and alert data to GIS added (row 511, Interfaces sheet): Review – route A Sentryx direct or route B Integration Suite (AM-I10 proposed)', 'IMP-82', 'Excergy GIS review p.3, 6-11; AMI-BPD-05 v0.3 A5.7; AMI Development Design Register v1.1 (AM-I10)'),
    ('Consolidation move 2: residual adds AM-I09 (only if the SWAP file stays)', 'IMP-80', 'AMI-BPD-01 v0.3'),
    ('#2 Billing Response: ECC upload program ZCS_METERREAD_UPLOAD (ZDM10) named', 'IMP-78', 'MD-06 Billing Response FSD; AMI-BPD-02 v0.3'),
    ('Summary counts recalculated (511 objects)', '–', 'Register'),
]
for col, v in enumerate(['#', 'Change', 'IMP', 'Source'], start=1):
    c = ch.cell(8, col, v); c.font, c.fill, c.alignment = copy(hdr_font), copy(hdr_fill), wrap
for i, (a, b, s) in enumerate(changes, start=1):
    for col, v in enumerate([i, a, b, s], start=1):
        c = ch.cell(8 + i, col, v); c.font, c.alignment = copy(body_font), wrap
for k, w in {'A': 10, 'B': 70, 'C': 18, 'D': 50}.items():
    ch.column_dimensions[k].width = w

wb.save(OUT)
print('saved', OUT, 'rows', total, dict(disp))
