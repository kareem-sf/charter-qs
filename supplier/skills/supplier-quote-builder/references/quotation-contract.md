# SupplierQuotationContract (reference)

Every leaf marked *Fact* is `{"value": ..., "source": {...}}`, or `{"statements": [{"value", "source"}, ...], "ruling": {...}}`
when several documents state it (agreeing statements corroborate; different statements are a DOCUMENT_CONFLICT the
engine asks; the Engineer's answer is the `ruling`).

```json
{
  "language": "en",
  "quotation": {"currency": "Fact", "currency_decimals": "Fact int", "quote_date": "Fact YYYY-MM-DD",
                "expiry_date": "Fact YYYY-MM-DD (or validity_days: Fact int)"},
  "rfq": {"currency": "Fact", "required_price_validity_until": "Fact (optional)", "order_date": "Fact (optional)",
          "required_delivery_term": "Fact (optional)"},
  "lines": [{
    "ref": "item code", "description": "text", "source": {"type": "document", "file": "...", "locator": "..."},
    "rfq_quantity": "Fact, or {\"product_of\": [{\"label\": \"per month\", \"fact\": Fact}, ...]}",
    "rfq_unit": "Fact", "price_unit": "Fact", "unit_price": "Fact",
    "conversion": {"basis": "Fact DEFINITIONAL | PRODUCT_DATA", "factor": "Fact (price units per RFQ unit)"},
    "rfq_unit_meaning / price_unit_meaning": "Fact (only when the engine asks which unit an ambiguous symbol means)",
    "pack_size": "Fact (optional)", "discount_pct": "Fact (optional)",
    "rounding": "Fact {\"decimals\": n, \"mode\": ROUND_HALF_UP | ROUND_DOWN | ROUND_UP} or \"NONE\"",
    "expiry_date": "Fact (optional, overrides the quotation expiry)",
    "lead_time": {"value": "Fact int", "unit": "Fact CALENDAR_DAYS | WEEKS | WORKING_DAYS", "from": "Fact",
                  "calendar": "Fact (name of a calendar under 'calendars'; working days only)"},
    "taxable": "Fact bool (optional; per-line tax)", "printed_tax": {"Sales Tax": "Fact (optional per-line check)"},
    "required_on_site": "Fact (optional)", "printed_price_quantity": "Fact (optional printed check)"
  }],
  "charges": [{"name": "fuel surcharge", "amount": "Fact"}],
  "calendars": {"supplier": {"working_weekdays": "Fact [\"MON\", ...]",
                             "holidays": "Fact {\"from\", \"to\", \"dates\": [...]}",
                             "count_from": "Fact DAY_AFTER_EVENT | EVENT_DAY"}},
  "taxes": [{"name": "Sales Tax", "rate_pct": "Fact",
             "base": "Fact LINES | LINES_AND_CHARGES | EACH_LINE | EACH_LINE_AND_CHARGE | EACH_UNIT", "rounding": "Fact",
             "printed_amount": "Fact (optional)"}],
  "terms": {
    "delivery_term": {"rule_set": "Fact INCOTERMS_2020 | INCOTERMS_2010 | UCC | DELIVERED_TO_SITE | OTHER",
                      "term": "Fact", "named_place": "Fact",
                      "responsibilities": "ONE Fact: {main_carriage, insurance, export_clearance, import_clearance,
                                           unloading_at_destination: SELLER | BUYER | NO_OBLIGATION | NOT_APPLICABLE |
                                           BUYER_UNLESS_IN_SELLERS_CONTRACT_OF_CARRIAGE, risk_transfer_point: text}",
                      "quotation_wording": {"main_carriage": "Fact (optional: what the quotation itself says)"}},
    "payment_terms": "Fact", "price_basis": "Fact FIRM | SUBJECT_TO_ESCALATION_CLAUSE | SUBJECT_TO_CHANGE_WITHOUT_NOTICE"
  },
  "fx": {"rfq_per_quote": "Fact", "rate_date": "Fact", "rounding": "Fact"},
  "printed": {"lines": {"ref": "Fact"}, "lines_total": "Fact (checked and cross-footed)", "total": {"value": "...", "source": {}, "includes": ["LINES", "CHARGES", "TAXES"]}},
  "printed_resolution": {"total": "Fact INPUTS | PRINTED (only after the engine asks)"}
}
```

`printed.total.includes` records what the printed label says the total includes (e.g. a label "excluding tax and fuel
surcharge" is `["LINES"]`). The engine compares the label's sum with the printed figure, and when another combination
equals the figure it says so in the question.

Definitional constants used (exact): 1 in = 0.0254 m, 1 ft = 0.3048 m, 1 yd = 0.9144 m, 1 lb = 0.45359237 kg,
1 oz (avoirdupois) = 0.028349523125 kg, 1 short ton = 907.18474 kg, 1 long ton = 1016.0469088 kg, 1 t = 1000 kg,
1 US gal = 0.003785411784 m3, 1 US fl oz = 0.0000295735295625 m3, 1 L = 0.001 m3, 1 ha = 10000 m2.
