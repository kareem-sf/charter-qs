# CharterQS - Supplier Suite (`v0.0.1`)

<img src="../brand/icons/role-supplier.svg" width="24" height="24" alt="Supplier role glyph"> **Supplier · المورد** (role colour `#5F6A00`, `--cq-role-supplier` in `brand/tokens/tokens.json`)

Material Supplier & Manufacturer Suite: RFQ quotation pricing with definitional unit conversion, delivery-term responsibilities, validity, lead time and price basis as cited facts; index-linked price adjustment (FIDIC 13.8-style) reproduced penny-exact; required-on-site and latest order dates from a P6 / MS Project programme.

## Skills (4)

| Skill | Stage | Deliverable |
| :-- | :-- | :-- |
| `supplier-router` | Entry point | Routes the supplier or manufacturer to the right stage (Arabic / English) |
| `supplier-quote-builder` | Quotation | Priced quotation against the buyer's RFQ: definitional unit conversion, cited product-data factors, charges, taxes, FX, validity, lead time, delivery-term responsibilities, printed-total checks |
| `price-escalation-calculator` | Contract / payment | Index-linked price adjustment Pn = a + sum(b x Ln/Lo) with cited coefficients, indices, composite indices, late-completion rule, threshold and rounding facts; reproduces published worked examples |
| `delivery-schedule-from-programme` | Delivery | Required-on-site and latest order dates per material from the programme's own forecast dates minus cited buffer, transit, lead time and approval periods |

## Engineer-in-the-loop

Every engine reads values only as Facts (`{"value", "source"}` cited to a document, or an Engineer confirmation). A missing
fact, two documents that state different values (DOCUMENT_CONFLICT), or a printed figure that its own cited inputs do not
give, stops the engine with exit code 3 and a `NEEDS_ENGINEER` envelope whose `ask_now` is the single question to ask next.
Workbooks carry live formulas, a `Flags` sheet and a `Provenance` sheet, and are recalculated in LibreOffice and reconciled
with the Decimal engine before they are delivered.

## Install (Claude Code)

```
/plugin install supplier --marketplace kareem-sf/charter-qs
```
