---
name: cmo-annual-brief
description: Interview a CMO or marketing lead about next year and turn the answers into a structured annual brief (targets, KPIs, funnel assumptions, seasonality, priorities, constraints) saved as brief.json. Use when someone says "plan next year's marketing", "build my marketing budget", "what do I need for the annual plan", "set marketing KPIs and targets", or before running marketing-forecast-builder or marketing-budget-builder.
---

# CMO annual brief

Run a short, structured interview with a CMO and produce one file: `brief.json`. Every later skill in this toolkit reads that file. The brief is the only place where assumptions are typed.

## What you produce

1. `brief.json` in the working folder, following `assets/brief.example.json`.
2. A one-screen recap in chat: growth needed, incremental revenue, customers and leads required, and every assumption that is still a guess.

## How to run the interview

Ask in five rounds. Keep each round to four questions or fewer. Use the question tool if you have one; otherwise ask in plain text. Accept "I don't know": record the fallback from `references/question-bank.md` and mark it as an assumption. Never invent a number without saying so.

**Round 1. The business ask**
- Company, department, name of the CMO or marketing lead, market, currency, plan year, business model.
- Company stage: established (has last year's numbers) or startup (no history).
- Net revenue last year. Revenue target for the plan year. Both net of VAT.
- Baseline: revenue that arrives without new acquisition (renewals, repeat orders, signed contracts).

**Round 2. Last year and the funnel**
- What counts as a lead (registration, enquiry, demo request, quote, order).
- Net revenue per new customer in year one. Gross margin.
- Established company: last year's stage 1 spend (awareness and consideration), stage 2 spend (conversion), leads, paid leads and new customers. From these, calculate last year's CAC, cost per paid lead, conversion cost, lead to customer rate and organic share. They are this year's starting numbers.
- Ask which of those numbers the CMO expects to change this year, and why. Record only those as overrides (`conv_base`, `organic_share`, `cost_per_lead`, `conversion_cost`). Leave the rest as `null` so the workbook links them to last year.
- Startup: skip last year. Leave the four funnel numbers as `null`: the workbook fills them from the benchmark table in its Lists tab and from the target CAC rule. If the business model has no published benchmark, ask for the CMO's own starting conversion rate. Tell the CMO which numbers are benchmarks.
- Scenario spread around the base conversion rate (default 25%).

**Round 3. KPIs**
- One north-star KPI.
- Two or three KPIs per funnel stage: awareness, consideration, conversion, retention, advocacy.
- For each: baseline, target, unit, source of truth, owner, review cadence.

**Round 4. Seasonality**
- Is there clean monthly revenue for the last two years? If yes, method is "From history": ask for the twelve numbers.
- If not, method is "Driver-based": for each month ask selling days, demand intensity (0.5 to 2.0), share of the month in a slow period, campaign or event lift, and the main factor in a few words.
- Check the moving calendar for the plan year: Ramadan, Eid al-Fitr, Eid al-Adha, school terms, national days, the category's own peaks. Confirm dates with the user; do not assume them.

**Round 5. Priorities and limits**
- Top three priorities in the user's own words.
- Segments or regions to grow. Fixed launches and dates.
- What must not be cut. The biggest constraint.
- Budget ceiling as a percentage of revenue. Contingency percentage. Monthly capacity for new customers, if any.
- Promo code limit: the most that promo codes and discounts may cost in any month, as a share of that month's forecast revenue.
- Top three risks, each with impact (High, Medium, Low) and a mitigation.

## Rules

- Start from the target, never from last year's spend.
- CAC is never an input. Do not ask for a target CAC to plug into the model. Ask for spend, leads and customers; CAC is calculated, for last year and for this year, the same way.
- Link, do not retype. In `kpis`, a baseline or target can point at the brief with `"@key"` (for example `"@cac_ly"`, `"@revenue_target"`) or at a Forecast year total with `"@fc:row"` (for example `"@fc:leads_need"`).
- Benchmarks are labelled as benchmarks. Never present one as the company's own result.
- Percentages are stored as fractions: 8% is `0.08`.
- If a number comes from a benchmark or a guess, add it to an `assumptions` list in the recap, with what would replace it and when.
- Do not copy client names or confidential figures into any file that will be shared.

## After the interview

Calculate and show:

```
CAC last year       = (stage 1 + stage 2 spend last year) ÷ new customers last year
growth needed       = target ÷ last year − 1
incremental revenue = max(0, target − baseline)
new customers       = incremental revenue ÷ revenue per new customer
leads               = new customers ÷ base conversion
paid leads          = leads × (1 − organic share)
stage 1 spend       = paid leads × cost per paid lead
stage 2 spend       = new customers × conversion cost
```

Show this year's CAC, (stage 1 + stage 2 spend) ÷ new customers, next to last year's, with the change in percent.

If stage 1 plus stage 2 is above the budget ceiling, say so now. That is the first conversation with the CEO, and it is better had before the budget is built.

Then hand off: `marketing-forecast-builder` to test the numbers, `marketing-budget-builder` to produce the workbook.
