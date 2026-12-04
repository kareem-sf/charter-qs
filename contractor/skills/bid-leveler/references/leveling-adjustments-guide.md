# Apples-to-Apples Subcontractor & Supplier Bid Leveling Guide

Never rank bidders by raw printed bottom lines. Verify and normalize every quote across six axes:

1. **Arithmetic & Formula Check:** Recompute `Quantity * Unit Rate` and column totals using `Decimal` math to catch supplier calculation mistakes.
2. **Tax & Currency Basis:** Strip VAT (`15%` KSA, `14%` Egypt, `5%` UAE) so all quotes sit Net Exclusive of VAT, and convert foreign currencies (`USD`, `EUR`) using the Engineer's hedged tender exchange rate.
3. **Unit & Wastage Conversion:** Convert supplier packaging units (rolls, tons, drums, 6m bars, 12m pipes) to BOQ measurement units (`m2`, `m`, `kg`) including overlap, cutting waste, and accessories.
4. **Missing / Excluded BOQ Lines (Plug Rates):** Populate blank or excluded items using the Engineer's chosen plug strategy (`MAX_PEER` conservative tender protection, `AVG_PEER`, or explicit Engineer plug rate).
5. **Scope & Attendance Loadings:** Add monetary loadings for excluded scaffolding, cranage, delivery (`Ex-Works` vs. `DDP Site`), testing, spare parts, or BWIC.
6. **Payment Terms & AVL Risk:** Price cash-flow cost if a bidder demands `40%-50%` advance payment against a `0%-10%` client advance, and flag any Non-AVL brand proposal.
