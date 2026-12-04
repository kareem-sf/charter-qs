# Commercial RFI Triage Strategy for Main Contractors

Consultant responses to RFIs are circulated via Tender Addenda to **every competing bidder**. Never dump raw AI questions to the Consultant without commercial filtering.

## Three Disposition Buckets (Confirmed by Engineer via EITL)

1. **`SEND_RFI` (Formal External Query to Consultant)**
   - Use when: Lump-sum ambiguity exposes the Contractor to major unpriced risk, Spec Section or Approved Vendor List (AVL) is missing, or conflicting specs prevent obtaining supplier quotes.
   - Wording Rule: Strictly neutral, courteous, zero mention of rates/margins/costs. Where two conflicting specs exist and one is commercially advantageous, phrase neutrally: *"Please confirm that [preferred spec reference] governs."*

2. **`INTERNAL_NOTE` (Confidential Commercial Flag - Do NOT Send to Consultant)**
   - Use when: Under a Re-measured contract, a BOQ quantity is understated relative to drawings (potential variation upside), or raising a public RFI would alert competitors to a value-engineering or sequencing advantage.
   - Action: Store exclusively inside `Internal_RFI_Risk_Tracker.xlsx` and carry forward to `dry-cost-builder`.

3. **`DISMISS` (Resolved via Precedence / Site Knowledge)**
   - Use when: General Notes, BOQ Preambles, or Contract Order of Precedence already resolve the apparent discrepancy unambiguously.
