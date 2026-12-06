# Supplier workflow (reference)

## 1. Read before asking

| Document | Facts it usually states |
|---|---|
| RFQ / schedule of materials | item refs, quantities, RFQ units, currency, required delivery term, required price validity, required-on-site dates |
| Price list / quotation | unit prices, price units, pack sizes, discounts, surcharges, taxes, quote date, expiry date, lead times, payment terms, price basis (firm or subject to change) |
| Datasheet / standard table | product-data conversion factors (mass per metre of bar, dosage per m3, coverage per litre) |
| Contract (supply or main contract) | escalation clause, table of adjustment data, base and current index rules, rounding, late-completion rule |
| Published index series | base and current index values, provisional or final status |
| Programme (`.xer`, `.xml`) | activity forecast start and finish dates, data date, total float |

## 2. Facts that are never assumed

- **Units.** Only definitional constants convert between units of the same dimension (NIST SP 811 Appendix B, NIST
  Handbook 44 Appendix C). `ton`, `oz` and `gal` name several units: the engine asks which. A conversion between
  dimensions is product data and needs a citation.
- **Delivery terms.** "FOB" alone is not a term: Incoterms 2020 FOB (a vessel at a named port) and US UCC F.O.B.
  (a named place, often the plant) allocate cost and risk differently. Record the rule set, the term, the named place,
  and who bears main carriage, insurance, export and import clearance and unloading.
- **Taxes and surcharges.** The tax base (lines only, or lines and surcharges) and the tax rounding are facts.
- **Validity and price basis.** A quotation whose prices are "subject to change without notice" is not firm.
- **Lead times.** Calendar days, weeks or working days, and the event they run from (order, approved submittal).

## 3. Outputs

Every engine writes a workbook with live formulas reconciled in LibreOffice (`formula_verification.status == "ok"`), a
`Flags` sheet and a `Provenance` sheet that lists each Fact and its citation. Present the flags to the Engineer; the
engines do not decide commercial positions.
