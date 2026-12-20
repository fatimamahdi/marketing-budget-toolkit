---
name: marketing-forecast-builder
description: Build a target-first marketing forecast from a CMO brief - the revenue gap, customers and leads required, two-stage spend, monthly seasonality and low, base and high scenarios - and reconcile it with what a budget can buy. Use when someone asks "how much marketing budget do I need to hit this target", "forecast leads and customers for next year", "is this revenue target realistic", "model seasonality", or "what does this budget buy".
---

# Marketing forecast builder

Turn a brief into a forecast a CFO can check line by line. Work top-down first, then bottom-up, and present the gap.

## Inputs

`brief.json` from the `cmo-annual-brief` skill. If it does not exist, run that skill first, or ask for the eight numbers below.

Revenue last year · revenue target · baseline revenue · net revenue per new customer · lead to customer rate (base, with a spread for low and high) · organic share of leads · cost per paid lead · conversion cost per new customer.

Where the brief holds last year's actuals (stage 1 spend, stage 2 spend, leads, paid leads, new customers), calculate last year's CAC, cost per paid lead, conversion cost, conversion rate and organic share from them, and use them as this year's starting numbers unless the brief overrides one. Show this year's CAC next to last year's. For a startup with no history, use the benchmark table in the workbook's Lists tab and the target CAC rule, and say which numbers are benchmarks.

## Method

### 1. Top-down: what the target requires

```
incremental revenue = max(0, target − baseline)
new customers       = incremental revenue ÷ net revenue per new customer
leads               = new customers ÷ lead to customer rate
paid leads          = leads × (1 − organic share)
stage 1 spend       = paid leads × cost per paid lead        (awareness + consideration)
stage 2 spend       = new customers × conversion cost        (conversion)
working media       = stage 1 + stage 2
```

### 2. Seasonality

Build a monthly index that averages 1.00. See `references/seasonality.md` for the three methods and the driver formula. Monthly target = annual target × index ÷ 12.

### 3. Bottom-up: what a budget buys

Given planned stage 1 spend for the year:

```
paid leads       = planned stage 1 spend ÷ cost per paid lead
total leads      = paid leads ÷ (1 − organic share)
new customers    = total leads × lead to customer rate
forecast revenue = baseline + new customers × net revenue per new customer
blended CAC      = working media ÷ new customers
breakeven CAC    = net revenue per new customer × gross margin
```

Leads are timed by the seasonality index: the year's stage 1 budget sets the volume, demand sets the month.

### 4. Scenarios

Run the bottom-up at low, base and high conversion with the same budget. Report new customers, revenue, percentage of target and blended CAC for each.

### 5. The gap

State, in one sentence each:
- Forecast revenue against target, as a percentage and an amount.
- Stage 1 planned against required.
- Stage 2 planned against required.
- Blended CAC against breakeven.
- Any month above operating capacity.

Then give the four ways to close a gap: add budget, move money into stage 1, improve conversion (with evidence), or reset the target.

## Rules

- Customers are always an output. Never type a customer number or a CAC.
- Use one cost per paid lead and one conversion rate, both from the brief. If the user has several, ask which one Finance accepts.
- Show the formula next to every number you report.
- Round only in the presentation, never in the chain.
- All revenue net of VAT.
- If conversion or cost per lead is a benchmark, say that the forecast is provisional until four weeks of real data replace it.

## Output

A short forecast note in chat: the growth needed, the chain of numbers, the three scenarios, the gap and the recommendation. For the full monthly model, run `marketing-budget-builder`, which writes the Excel workbook with the Forecast tab already linked.
