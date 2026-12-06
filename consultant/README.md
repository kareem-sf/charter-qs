# CharterQS - Consultant Suite (`v0.0.1`)

Chartered PQS & Cost Consultant Suite: NRM1 Cost Plans, Pre-Tender BOQ Hygiene & PTE, Multi-Bidder Tender Evaluation Reports, Interim Payment Certificates, and Variation & Final Account settlement.

## Skills (6)

| Skill | Stage | Deliverable |
| :-- | :-- | :-- |
| `consultant-router` | Entry point | Routes the PQS to the right stage (Arabic / English) |
| `cost-plan-nrm` | RIBA 2 to 4 | NRM1 elemental cost plan, group subtotals, explicit add-on cascade, cost per m2 GIFA |
| `pte-and-boq-auditor` | Pre-tender | Sanitized unpriced BOQ, leaked PTE rate and hidden sheet removal |
| `tender-evaluation-report` | Tender | Arithmetic correction (rate or amount governs), percentage and fixed items, PTE or median-of-bidders unbalanced rates, ranking |
| `interim-valuation-certifier` | Post-contract | Interim Payment Certificate: measured and variation work, materials on site, retention rule and limit, advance recovery |
| `variation-and-final-account` | Post-contract | Variation valuation by method, remeasurement, provisional sums, Final Account and final balance |

Every script reads an agent-synthesized JSON (Two-Pass), stops with exit `3` on missing contractual facts, and writes a
workbook whose live formulas are re-calculated in LibreOffice and reconciled to the Decimal engine.

## Install (Claude Code)

```
/plugin install consultant --marketplace kareem-sf/charter-qs
```
