# Price adjustment formula patterns (patterns only, never values)

## PriceAdjustmentContract

```json
{
  "currency": "Fact", "currency_decimals": "Fact int",
  "formula_source": "Fact (clause stating the formula)",
  "coefficient_basis": "Fact FRACTION | PERCENT",
  "fixed_coefficient": "Fact (a)",
  "index_dates": {"base_date_rule": "Fact", "current_date_rule": "Fact"},
  "rounding": {"element_term": "Fact", "factor": "Fact", "adjustment": "Fact"},
  "late_completion": {"after_time_for_completion": "Fact bool", "rule": "Fact LOWER_OF_EACH_INDEX | NOT_IN_CONTRACT"},
  "dead_band": {"applies": "Fact bool", "threshold_pct": "Fact", "mode": "Fact FULL_IF_EXCEEDED | EXCESS_ONLY"},
  "elements": [{"name": "Labour", "coefficient": "Fact", "index_source": "Fact",
                "base_index": "Fact or {\"components\": [{\"label\", \"weight\": Fact, \"index\": Fact}]}",
                "current_index": "Fact or components", "index_at_time_for_completion": "Fact (late rule only)"}],
  "index_conversion_rule": "Fact (clause; only when an element's index_currency differs from currency)",
  "elements[].index_currency": "Fact (optional)",
  "elements[].fx": {"base_index": {"rate": "Fact", "direction": "Fact PAYMENT_PER_INDEX_UNIT | INDEX_PER_PAYMENT_UNIT",
                                   "rate_date": "Fact"}, "current_index": "same"},
  "period": {"value_of_work": "Fact, or {\"product_of\": [{\"label\", \"fact\": Fact}, ...]} (e.g. tons x binder % x base price)"},
  "dead_band (extra)": {"excess_over_pct": "Fact (when the clause triggers at one % and pays the excess over another)",
                        "trigger_inclusive": "Fact bool (asked only when the change equals the threshold exactly)"},
  "printed": {"terms": {"Labour": "Fact"}, "fixed_term": "Fact (optional)", "factor": "Fact", "value_of_work": "Fact",
              "adjusted_value": "Fact", "adjustment": "Fact"}
}
```

`period` may instead give `cumulative_value` and `previous_value` (both Facts) when the certificate prints them.
A rounding Fact is `{"decimals": n, "mode": "ROUND_HALF_UP" | "ROUND_DOWN" | "ROUND_UP"}` or `"NONE"`.
An index may carry `"provisional": true`.

## Patterns

| Source | Shape | Notes |
|---|---|---|
| FIDIC 1999 / 2017 Red Book 13.8 (13.7), MDB harmonised 2010 GCC 13.8 | `Pn = a + b Ln/Lo + c En/Eo + d Mn/Mo` | Lo at the base date (28 days before tender), Ln 49 days before the end of the period; late rule: lower of each index |
| ADB / World Bank small works | `Pc = Ac + Bc Imc/Ioc` | One consolidated index: one element with coefficient Bc |
| Percentage weights (local bulletins) | `P = a% + sum(w% x In/Io)` | `coefficient_basis` PERCENT; factor in percent |
| Composite fuel index | `F = 1 x petrol + 5 x diesel` | Use `components` with cited weights |
| US DOT binder index, difference form (e.g. MoDOT `A = B x C x (D - E)`) | `a = 0`, `b = 1`, `V = B x C x E` | `value_of_work.product_of`; exact identity B C (D - E) = B C E (D/E - 1) |
| Trigger and excess thresholds differ (e.g. INDOT: adjust at >= 10.1 %, pay over 10.0 %) | `EXCESS_ONLY` | `threshold_pct` (trigger) + `excess_over_pct` |
| Index in another currency (FIDIC 13.8; ADB Guidance Note App. 2 E) | `In' = In x rate(date of In)` | `index_currency` + `fx` per index; rate, direction, date and the conversion clause are Facts |

Printed terms are cross-footed against the printed factor exactly (`printed_parts_check`): a difference smaller than half
a unit of the factor's print precision is still reported when the printed terms do not add up to it.

A worked example's displayed rounding (terms shown to 5 or 2 decimals) is not proof the contract rounds the terms:
in the ADB Guidance Note on Price Adjustment (2023), Appendix 2 C reproduces with terms rounded to 5 decimals while
Appendix 2 D reproduces only with unrounded terms although they are displayed to 2 decimals. Ask.
