# CharterQS - Lender Suite (`v0.0.1`)

<img src="../brand/icons/role-lender.svg" width="24" height="24" alt="Lender / Funder role glyph"> **Lender / Funder · الممول** (role colour `#2E3FB5`, `--cq-role-lender` in `brand/tokens/tokens.json`)

Lender's Technical Advisor & Project Monitor Suite: drawdown request verification against certified IPCs, invoices, contingency and the in-balance test; cost to complete and contingency adequacy against the risk register; programme slippage between two updates (P6 / MS Project files or reported key dates).

## Skills (4)

| Skill | Stage | Deliverable |
| :-- | :-- | :-- |
| `lender-router` | Entry point | Routes the lender's technical advisor or project monitor to the right check (Arabic / English) |
| `drawdown-verification` | Each drawdown | Line-by-line support of a drawdown request: certificate arithmetic and chain, already-funded certificates, invoices, contingency, facility headroom, in-balance test |
| `cost-to-complete-and-contingency-adequacy` | Monthly monitoring | Budget vs committed vs incurred vs forecast per line, printed subtotal checks, cited remaining contingency vs one-basis risk exposure, required minimum, funding gap |
| `programme-slippage-monitor` | Monthly monitoring | Key-date slippage, float erosion, renamed / missing key activities, rewritten actuals, stale forecasts and variance to contract dates between two updates |

## Engineer-in-the-loop

Every engine reads values only as Facts (`{"value", "source"}` cited to a document, or an Engineer confirmation). A missing
fact, two documents that state different values (DOCUMENT_CONFLICT), or a printed figure that its own cited inputs do not
give, stops the engine with exit code 3 and a `NEEDS_ENGINEER` envelope whose `ask_now` is the single question to ask next.
Workbooks carry live formulas, a `Flags` sheet and a `Provenance` sheet, and are recalculated in LibreOffice and reconciled
with the Decimal engine before they are delivered.

## Install (Claude Code)

```
/plugin install lender --marketplace kareem-sf/charter-qs
```
