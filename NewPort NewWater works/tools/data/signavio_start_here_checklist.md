# NNWW SAP Signavio – Start-Here Checklist

Present first, get four decisions from NNWW, then configure the SVGBS workspace in ten steps. Tick each box as it is done.

## 1. Client presentations

Run these in order; meeting 1 must end on the "Decisions for NNWW" slide.

- [ ] **Meeting 1 – Sponsor, BPD owners, IT lead:** SAP Signavio Overview deck (66 slides) – why Signavio, value per team, the 89 processes, the 8-phase rollout
- [ ] **Meeting 2 – Process owners, process architect:** BPM Topic Guide – the 9 topics; agree who owns and approves each process
- [ ] **Meeting 3 – PMO, NNWW IT:** Implementation Guide, section 6 – agree the 8 phases, 31 steps and sprint timing
- [ ] **Each PI planning event – programme team:** SCv2 and AMI PI decks – the process detail and value slides for the BPDs built in that PI

## 2. Decisions from meeting 1

Configuration cannot start until these four are decided; licence, region and identity are needed in sprint 1.

- [ ] **Licence scope:** which Signavio components (Process Manager, Collaboration Hub, Process Governance; Process Intelligence later) and how many modeler and reader users
- [ ] **Tenant region:** US data centre and the City's data-residency rules
- [ ] **Identity:** single sign-on through SAP Cloud Identity Services, federated to the City directory
- [ ] **Ownership:** NNWW's long-term process architect and workspace admin

## 3. Signavio configuration

Build in this order: the roles must exist before the lanes link to them, and the navigation maps link to everything else. Click-by-click steps are in the Signavio Build Guide.

- [ ] **Tenant and access:** single sign-on, user groups, licences (Implementation Guide, phase 2)
- [ ] **Workspace setup:** folders, attributes, dictionary (roles, IT systems, SAP objects), modeling conventions (architecture workbook)
- [ ] **Organisation chart ORG-01:** all departments and roles – started: NNWW, Customer Service, Field Services, CSR, Field technician
- [ ] **BPMN models:** import the 89 models one BPD at a time; link the lanes to ORG-01 – started: 4.1 Move-in imported
- [ ] **Value chains:** VC-00 landscape, VC-01 Customer Service and Engagement, VC-02 Meter to Cash – AMI
- [ ] **Decision tables:** import D01–D07 and link them to the business rule tasks
- [ ] **Journey models:** JM-1 to JM-6, each stage linked to its processes
- [ ] **Navigation maps:** NAV-00, NAV-01, NAV-02; set NAV-00 as the Collaboration Hub entry page
- [ ] **Govern and publish:** BPD owners approve the models in the BPD workshops; publish to the Collaboration Hub
- [ ] **Later:** SAP Cloud ALM via the Business Process Model Connector; process mining from hypercare

Next action: finish ORG-01, then import the rest of BPD-02 beside 4.1 – one complete BPD to demo in meeting 2.

## 4. Where the files are

Everything sits in Solution Design \ Signavio; NNWW_Signavio_Package.zip is the same set in one file for sending.

| Use for | File or folder |
| --- | --- |
| Meeting 1 | NNWW_SAP_Signavio_Overview_v1.0.pptx |
| Meeting 2 | NNWW_SAP_Signavio_BPM_Topic_Guide_v1.0.docx |
| Meeting 3, phases and steps | NNWW_SAP_Signavio_Implementation_Guide_v1.0.docx |
| Workspace setup | NNWW_Signavio_Process_Architecture_v1.0.xlsx |
| Build steps per diagram type | 04 Build Kit \ NNWW_Signavio_Build_Guide_v1.0.docx |
| Org chart, value chains, journeys, navigation maps | 04 Build Kit \ NNWW_Signavio_Build_Kit_v1.0.xlsx |
| QuickModel paste sheets | 04 Build Kit \ NNWW_Signavio_QuickModel_Sheets_v1.0.xlsx |
| BPMN import (89 files) | 01 BPMN Models |
| Import check pictures | 02 Model Previews |
| Decision tables D01–D07 | 03 DMN Decisions |
