# -*- coding: utf-8 -*-
"""Derive the reduced-scope (Integration Suite only) to-be slide script from the full to-be script."""
import io
src = io.open('build_nnww_tobe_architecture_pptx.py', encoding='utf-8').read()
rep = [
 (r'"Solution Architecture Diagram – To-Be  |  Newport News Waterworks AMI ↔ SAP"',
  r'"Solution Architecture Diagram – To-Be (Reduced Scope: Integration Suite only)  |  Newport News Waterworks"'),
 (r'"SAP S/4HANA Utilities as commercial system of record · Mueller Sentryx as AMI operational platform · SAP BTP as the governed integration layer"',
  r'"SAP S/4HANA Utilities as commercial system of record · Mueller Sentryx as AMI operational platform · SAP Integration Suite as the only BTP component in scope; AI agent and analytics platform deferred"'),
 (r'btp = box(6.7, 1.75, 2.2, 2.65, "SAP BTP", "\n• API Management – Sentryx-facing APIs, policies\n• Cloud Integration – iFlows, canonical AMI model, retry, idempotency, audit\n• Event Mesh – command results, alerts, events", "future", 12, top=True)',
  r'btp = box(6.7, 1.75, 2.2, 2.65, "SAP Integration Suite", "\n• API Management – Sentryx-facing APIs, policies, emergency stop\n• Cloud Integration – 18 iFlows, canonical AMI model, JMS queues, retry, idempotency\n• Integration Advisor – canonical types\n• Event Mesh: optional capability (queues + polling otherwise)", "future", 11, top=True)'),
 (r'arrow(6.25, 3.5, 6.7, 3.5, "event", both=True)' + '\n' + r'label(6.0, 3.6, 0.95, "case events /\nCloud Connector", 6.5, RGBColor(0x7A, 0x3E, 0x9D))',
  r'arrow(6.25, 3.5, 6.7, 3.5, "api", both=True)' + '\n' + r'label(6.0, 3.6, 0.95, "OData / SOAP via\nCloud Connector", 6.5, RGBColor(0x1F, 0x6F, 0xD0))'),
 (r'arrow(8.9, 3.3, 9.4, 3.3, "event", both=False)' + '\n' + r'label(8.8, 3.4, 0.7, "webhooks /\nevents", 6.5, RGBColor(0x7A, 0x3E, 0x9D))',
  r'arrow(8.9, 3.3, 9.4, 3.3, "api", both=True)' + '\n' + r'label(8.8, 3.4, 0.7, "webhook or\npoll", 6.5, RGBColor(0x1F, 0x6F, 0xD0))'),
 (r'box(11.75, 4.4, 1.35, 0.8, "SAP Datasphere / BDC", "Interval history, DMA, KPIs", "future", 8.5)',
  r'box(11.75, 4.4, 1.35, 0.8, "Analytics platform", "Deferred – Sentryx reports + SAP CDS analytics meanwhile", "confirm", 8.5)'),
 (r'label(11.5, 3.35, 1.2, "nightly interval export", 6.5, RGBColor(0xB8, 0x86, 0x00))',
  r'label(11.5, 3.35, 1.2, "future export (deferred)", 6.5, RGBColor(0xB8, 0x86, 0x00))'),
 (r'label(6.0, 5.08, 3.4, "CDS delta extraction: reads, events, commands, cases (hourly)", 6.5, RGBColor(0xB8, 0x86, 0x00), align=PP_ALIGN.LEFT)',
  r'label(6.0, 5.08, 3.4, "future CDS extraction (deferred with the analytics platform)", 6.5, RGBColor(0xB8, 0x86, 0x00), align=PP_ALIGN.LEFT)'),
 (r'note(6.75, 4.45, 2.1, 0.32, "New – replaces files / point-to-point", 7)',
  r'note(6.75, 4.45, 2.1, 0.32, "New – replaces files / point-to-point", 7)' + '\n' + r'note(6.75, 1.25, 2.1, 0.42, "Out of scope: CAP AI agent, HANA Cloud,\nAI Core, Build Process Automation", 6.5)'),
 (r'arrow(11.3, 7.17, 12.0, 7.17, "event", both=True); label(12.1, 7.07, 1.0, "Event-driven (Event Mesh)", 7, align=PP_ALIGN.LEFT)',
  r'arrow(11.3, 7.17, 12.0, 7.17, "event", both=True); label(12.1, 7.07, 1.0, "Event Mesh (optional)", 7, align=PP_ALIGN.LEFT)'),
 ('NNWW_Solution_Architecture_ToBe.pptx', 'NNWW_Solution_Architecture_ToBe_ReducedScope.pptx'),
]
for a, b in rep:
    if a not in src:
        raise SystemExit('NOT FOUND: ' + a[:80])
    src = src.replace(a, b)
io.open('build_nnww_tobe_reduced_pptx.py', 'w', encoding='utf-8').write(src)
print('written')
