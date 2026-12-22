"""Workshop Plan v1.7 (xlsx) and the ops file for Workshop Plan by Sprint v1.7 (docx): decision C-D1 in WS-S12-01 and WS-S21-05.
Run from the repo root: python -P tools/workshop_plan_v1_7_c_d1_build.py "Solution Design/Service Cloud/Latest Docs". The docx agenda rows (T225) were added to the ops file afterwards."""
import json,sys,shutil,openpyxl
L=sys.argv[1]
OLDQ="Bulk history before go-live requires BPs in SCv2 PRD at T-4 weeks – confirm approach (early BP load with deltas, or move bulk history to T-0 and size the window)"
NEWQ=("Decision C-D1 (when the bulk history is imported): explain option A (customers replicated about T-5 weeks, bulk history imported at T-4 weeks) "
      "and option B (bulk and delta imported on cutover Saturday, current plan) – Cutover Plan v1.9, section 5; the decision is taken in WS-S21-05 from the mock 2 timings")
OBJ="Decide C-D1 (bulk history import timing) from the mock 2 import timings"
INP="Cutover Plan v1.9, section 5 (C-D1 options)"
DEC=("Decision C-D1: keep option B if bulk and delta history fit before checkpoint CP3 with time to spare; choose option A only if they do not fit and "
     "the S/4HANA programme confirms, by T-6 weeks, a production source with the final customer numbers")
OUT="C-D1 decision recorded in the decision log and the Cutover Plan"
PART="S/4HANA programme lead (C-D1)"; INT="cutover manager"
CH=("Decision C-D1 (when the bulk history is imported) added to WS-S21-05 Mock 2 reconciliation review: objective, agenda slot, Cutover Plan v1.9 section 5 as pre-read, "
    "decision rule from the mock 2 timings, S/4HANA programme lead and cutover manager invited. WS-S12-01 now explains the two options instead of the old wording. "
    "No workshop or question was added or removed.")
o=f"{L}/NNWW_SCv2_Workshop_Plan_v1.6.xlsx"; n=f"{L}/NNWW_SCv2_Workshop_Plan_v1.7.xlsx"; shutil.copyfile(o,n)
wb=openpyxl.load_workbook(n); st,sc,ct=wb["Start"],wb["Schedule"],wb["Content"]
def sub(ws,c,a,b):
    v=ws[c].value; assert isinstance(v,str) and v.count(a)==1,(ws.title,c,a); ws[c].value=v.replace(a,b)
def app(ws,c,add,sep="\n"):
    v=ws[c].value; assert isinstance(v,str),(ws.title,c); ws[c].value=v+sep+add
sub(st,"A1","Plan by Sprint v1.6","Plan by Sprint v1.7")
app(st,"A6","Version 1.7, 20 December 2026: "+CH)
sub(ct,"F75",OLDQ,NEWQ)
app(ct,"C101",OBJ); app(ct,"E101",INP); app(ct,"F101",DEC); app(ct,"G101",OUT)
assert ct["D101"].value=="45 min – Reconciliation\n20 min – Rejects\n25 min – UAT data sign-off"
ct["D101"].value="40 min – Reconciliation\n15 min – Rejects\n15 min – Decision C-D1 (bulk history timing)\n20 min – UAT data sign-off"
app(sc,"K101",PART,", "); app(sc,"L101",INT,", ")
wb.save(n); print("xlsx saved")
d=f"{L}/NNWW_SCv2_Workshop_Plan_by_Sprint_v1.7.docx"; shutil.copyfile(f"{L}/NNWW_SCv2_Workshop_Plan_by_Sprint_v1.6.docx",d)
R=lambda u,a,b:{"kind":"replace","unit_id":u,"old":a,"new":b}
ops=[R("T172R8C1P0",OLDQ,NEWQ),
 R("T224R3C1P0","NNWW data owner","NNWW data owner, "+PART), R("T224R4C1P0","Data migration lead","Data migration lead, "+INT),
 R("T224R5C1P0","Confirm mock 2 as UAT data","Confirm mock 2 as UAT data · "+OBJ), R("T224R6C1P0","Mock 2 reports","Mock 2 reports · "+INP),
 R("T224R7C1P0","UAT data accepted","UAT data accepted · "+DEC), R("T224R8C1P0","Signed reconciliation","Signed reconciliation · "+OUT),
 R("T20R5C5P0","NNWW data owner","NNWW data owner, "+PART),
 {"kind":"add_row","unit_id":"T0R7C0P0","cells":["1.7",CH,"20 December 2026","Nammiai"]}]
json.dump([{"path":d,"inplace":True,"ops":ops}],open("tools/workshop_plan_v1_7_c_d1_ops.json","w",encoding="utf-8"),ensure_ascii=False,indent=1)
