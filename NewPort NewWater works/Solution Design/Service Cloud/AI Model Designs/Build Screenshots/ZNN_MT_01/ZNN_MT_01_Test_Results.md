# ZNN_MT_01 Machine Translation – build and test record

Tenant: my1003358.de1.demo.crm.cloud.sap (demo) · Date: 8 Dec 2026 · User: John Smith-0019
Path: System Settings › All Settings › AI Configuration › Predictive AI › Machine Translation

## Build
| Step | Result | Screenshot |
|---|---|---|
| Create model, Save and Train (first attempt) | Name entered twice: "ZNN_MT_01ZNN_MT_01" | 06, 09 |
| Delete wrong-name model | Deleted (trash icon deletes immediately – no confirmation) | 12 |
| Recreate, name read back = ZNN_MT_01, Save and Train | Training Completed | 13, 14 |
| Activate | Active; Test tab appears only after activation | 15, 16 |

Note: screenshot 07 shows an earlier "Model deleted" message after a click in a shifted layout; no model existed after it.

## Tests (Test tab › Input › Language = target › Translate)
| Test | Input | Target | Result | Verdict |
|---|---|---|---|---|
| MT-01 | Mi factura de agua es muy alta este mes y creo que tengo una fuga. | English | My water bill is very high this month and I think I have a leak. | Pass |
| MT-02 | No puedo pagar el saldo completo. ¿Puedo hacer un plan de pagos? Recibí un aviso de corte del servicio. | English | I can"t pay the full balance. Can I make a payment plan? I received a service outage notice. | Pass with note: "aviso de corte" = disconnection (shut-off) notice, translated as "outage notice"; apostrophe garbled |
| MT-03 | We received your payment arrangement request. Your first installment of $120 is due on January 15. Your water service will not be disconnected while the plan is current. | Spanish | Hemos recibido su solicitud de acuerdo de pago. Su primera cuota de 120 dólares vence el 15 de enero. Su servicio de agua no se desconectará mientras el plan esté vigente. | Pass |

## Findings for the design
- The Test console exists only for an active model (not documented in the Solution Guide).
- Utility terms can shift meaning (corte = shut-off, not outage): agents must confirm with the customer before acting on translated collections or disconnection wording; no legal notices by machine translation (model design 07 risk).
- Target language is chosen explicitly; about 40 languages listed.
