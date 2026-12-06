# Quantum Recipes

Each recipe is a step pattern for the `QuantumContract`. Input names are suggestions; every input is a Fact with its own source. "round N" below marks where the CMAA worked example ("Calculation and Recovery of Home Office Overhead") prints a rounded figure. It is not a default: each step's `round` is a Fact (decimals and mode, or `"NONE"`) cited to the source you rely on, or confirmed by the Engineer.

## Head office overhead (time based)

**Eichleay (original)**
1. `ratio = div(contract_billings, total_company_billings_actual_period)` round 6 in the CMAA example
2. `allocable_overhead = mul(ratio, total_company_overhead_actual_period)` round 0
3. `daily_rate = div(allocable_overhead, actual_days_of_performance)` round 0
4. `hooh = mul(daily_rate, delay_days)` round 0

**Modified Eichleay variation 1**: as Eichleay, with billings and overhead of the original contract period and the original days of performance.

**Modified Eichleay variation 2**: as variation 1, with `denominator = add(total_billings_original_period, contract_billings_extended_period)`.

**Hudson**
1. `annual_allocation = mul(tendered_hooh_pct, contract_sum)`
2. `daily_rate = div(annual_allocation, contract_period_days)` round 0
3. `hooh = mul(daily_rate, delay_days)` round 0

**Emden**: as Hudson with `ratio = div(company_overhead, company_turnover)` in place of the tendered percentage.

## Head office overhead (cost based)

**Ernstrom**: `ratio = div(total_overhead, total_labour)` round 4, then `hooh = mul(ratio, labour_cost_during_delay)` round 0.

**Manshul**: `cost_factor = div(100, 100 + markup)`, `direct_cost = mul(cost_of_work_during_delay, cost_factor)` round 0, `hooh = mul(direct_cost, hooh_pct)` round 0.

**Carteret**: `excess_rate = sub(actual_rate_during_delay, normal_rate)`, `hooh = mul(excess_rate, cost_of_work_during_delay)` round 0.

**Allegheny**: `excess_rate = sub(rate_with_delay, rate_without_delay)`, `hooh = mul(excess_rate, contract_base_cost)` round 0.

## Site prolongation

One method per cost head, or one method with an `add` step: `staff = mul(monthly_staff_cost, delay_months)` round 2, `plant = mul(daily_plant_cost, delay_days)` round 2, `total = add(staff, plant, ...)`. Use the time-related preliminaries actually incurred in the delay period, not the tendered rates, unless the contract says otherwise.

## Measured mile (productivity loss)

1. `unimpacted_rate = div(unimpacted_hours, unimpacted_units)`
2. `expected_hours = mul(impacted_units, unimpacted_rate)` round 2
3. `lost_hours = sub(impacted_actual_hours, expected_hours)` round 2
4. `loss = mul(lost_hours, labour_rate)` round 2

Choose the unimpacted period from the same activity, crew and conditions; cite the timesheets for both periods.
