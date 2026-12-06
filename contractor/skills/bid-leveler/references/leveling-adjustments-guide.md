# Apples-to-Apples Subcontractor & Supplier Bid Leveling Guide

Never rank bidders by raw printed bottom lines. Verify and normalize every quote across six axes. Every adjustment below is a Fact taken from the bidder's quotation, the tender, or an Engineer confirmation; none has a default value.

1. **Arithmetic & Formula Check:** recompute `Quantity * Unit Rate` with exact `Decimal` math and compare with the printed amount exactly. A difference is flagged with its delta; it is never absorbed by a tolerance.
2. **Tax & Currency Basis:** strip VAT only at the rate stated on the quotation or confirmed by the Engineer, so all quotes sit net of VAT. Convert foreign currencies at the exchange rate the Engineer confirms (for example the hedged tender rate). Same-currency quotes need no rate.
3. **Unit & Wastage Conversion:** when a supplier prices in another unit (rolls, tons, drums, bars, lengths), the conversion divisor to the BOQ unit, including any overlap or cutting waste, is confirmed per line.
4. **Missing / Excluded BOQ Lines (Plug Rates):** fill blank or excluded lines with the strategy the Engineer chose (`MAX_PEER`, `AVG_PEER`, or an explicit `CUSTOM` plug rate per line). Text entries such as "Incl." or "Excluded" are asked about line by line (`included_elsewhere` or `excluded_plug`).
5. **Scope & Attendance Loadings:** monetary loadings for excluded scaffolding, cranage, delivery (`Ex-Works` vs. `DDP Site`), testing, spare parts or BWIC are confirmed amounts, recorded per bidder.
6. **Payment Terms & AVL Risk:** the financing cost of a bidder's payment terms is a confirmed loading. A proposed brand outside the Approved Vendor List is flagged; the AVL status is `NOT_STATED` until the quote states it.
