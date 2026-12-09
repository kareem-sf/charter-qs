# Apples-to-Apples Subcontractor & Supplier Bid Leveling Guide

1. **Stealth RFQ Tampering Audit:** Check `stealth_rfq_tampering_alerts` from `extract_returned_rfq_quotes.py` for altered units, altered quantities, altered descriptions, or omitted rows. Never compare a vendor's altered unit without an Engineer-confirmed `unit_conversion_divisor`.
2. **Tax Regime Adaptation (Recoverable VAT/GST vs. Non-Recoverable Tax):**
   - For recoverable input VAT/GST (`15%` KSA, `5%` UAE, `14%` Egypt, `20%` UK/EU), set `"prices_include_vat": true` + `"vat_rate_pct"` when a quote is tax-inclusive so all bids level Net Exclusive of recoverable tax.
   - For non-recoverable US state Sales Tax, Withholding Tax (WHT), or import Customs Duty, confirm with the Engineer whether the tax sits inside landed Dry Cost (`"prices_include_vat": false`, or explicit commercial loading).
3. **Zero-Assumption FX, Zero-Rate & Plug Gates:**
   - Foreign-currency bids require an explicit Engineer-confirmed `"fx_to_base"`.
   - Explicit `"0"` unit rates are recorded in `zero_rate_items_log` (and require `"confirmed_zero_rate": true` whenever `"require_zero_rate_confirmation": true` is enabled in config), whereas blank unquoted cells are omitted from `quoted_items` and plugged.
   - Unquoted items are plugged strictly via Engineer-confirmed `"plug_rate_strategy"` (`"MAX_PEER"`, `"AVG_PEER"`, or `"CUSTOM"` with `"custom_plug_rates"`).
