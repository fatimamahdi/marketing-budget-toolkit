# Question bank and fallbacks

Use the wording below. Each question lists the brief field it fills and what to do when the CMO does not know.

## Round 1. The business ask

| Question | Field | If unknown |
| --- | --- | --- |
| What is the company, the main market and the currency? | `company`, `market`, `currency` | Ask. Required |
| Which department owns this budget, and who is the CMO or marketing lead? | `department`, `cmo_name` | "Marketing"; leave the name blank |
| Is there a full year of history, or is this a startup? | `company_stage` ("Established" or "Startup") | "Startup" if there is no reliable data for last year |
| Which year are we planning? | `year` | Next calendar year |
| Which best describes the business? | `business_model` | Offer the list in the workbook's Lists tab |
| What was net revenue last year, excluding VAT? | `revenue_last_year` | Required. Ask Finance |
| What revenue has the CEO or board asked for? | `revenue_target` | Required. Do not assume |
| How much of that arrives without new acquisition? | `baseline_revenue` | Last year's revenue × retention rate. Flag it |

## Round 2. Last year and the funnel

| Question | Field | If unknown |
| --- | --- | --- |
| What did you spend last year on media that creates leads (awareness and consideration)? | `s1_spend_ly` | Ask Finance. Startup: leave blank |
| What did you spend last year on conversion (remarketing, CRM, offers, sales support)? | `s2_spend_ly` | Ask Finance. Startup: leave blank |
| How many leads last year, and how many of them were paid? | `leads_ly`, `paid_leads_ly` | CRM export. Startup: leave blank |
| How many new customers last year? | `customers_ly` | CRM or billing. Startup: leave blank |
| What do you count as a lead? | `lead_definition` | The first action that gives you a contact |
| What is a new customer worth in net revenue in year one? | `revenue_per_customer` | Average order value × orders per year |
| What is the gross margin? | `gross_margin` | Ask Finance. Used for breakeven CAC only |
| Do you expect the lead to customer rate to change from last year? To what? | `conv_base` | `null`: the workbook uses last year, or the benchmark for a startup |
| How far could conversion swing in a bad or a good year? | `scenario_spread` | 0.25 |
| Do you expect the organic share of leads to change? To what? | `organic_share` | `null`: last year's share; 0 for a startup |
| Do you expect the cost of a paid lead to change? To what, and why? | `cost_per_lead` | `null`: last year's cost; the target CAC rule for a startup |
| Do you expect the cost of converting a lead to change? To what? | `conversion_cost` | `null`: last year's cost; the target CAC rule for a startup |

Startup benchmarks live in the workbook's Lists tab. Two have a published source: subscription apps (lead = free trial start, 25.5%, RevenueCat 2026) and e-commerce (lead = add to cart, 29.8%, Baymard). The other business models are blank: ask the CMO for a starting rate and record it in `conv_base`.

## Round 3. KPIs

Ask for one north star, then per stage. Offer these as a starting menu.

| Stage | KPIs to offer |
| --- | --- |
| North star | Revenue, new customers, active subscribers, qualified pipeline |
| Awareness | Aided awareness, share of voice, branded search volume, reach |
| Consideration | Leads, cost per paid lead, engaged sessions, qualified leads |
| Conversion | New customers, lead to customer rate, blended CAC, win rate |
| Retention | Renewal or retention rate, repeat purchase rate, churn |
| Advocacy | Referral share of new customers, reviews and rating, NPS |
| Efficiency | Marketing as % of revenue, payback period |

For each KPI capture: baseline, target, unit, source of truth, owner, cadence. A KPI without a source is not ready.

## Round 4. Seasonality

| Question | Field |
| --- | --- |
| Do you have monthly revenue for the last two years? | `seasonality.method` ("From history" or "Driver-based") |
| How many selling days in each month? | `months[].days` |
| How strong is demand, where 1.0 is a normal month? | `months[].intensity` (0.5 to 2.0) |
| What share of the month falls in a slow period? | `months[].slow` |
| Is there a campaign or event that lifts demand? | `months[].lift` |
| In a few words, what drives this month? | `months[].factor` |

Prompts for GCC planners: Ramadan and the two Eids (they move about eleven days earlier each year; confirm the dates), summer travel, back to school, national days, White Friday and year-end offers, exhibition season, fiscal year end for B2B buyers.

## Round 5. Priorities and limits

| Question | Field | If unknown |
| --- | --- | --- |
| What are the three things marketing must deliver this year? | `priorities` | Ask. Required |
| Which segments or regions should grow first? | `segments` | "Current markets" |
| Which launches or dates are fixed? | `launches` | "None fixed" |
| What must not be cut, whatever happens? | `protected` | "None stated" |
| What is the biggest constraint? | `constraint` | Ask |
| Is there a ceiling on marketing as a share of revenue? | `budget_ceiling` | Leave blank and flag |
| What contingency should we hold? | `contingency` | 0.05 |
| How many new customers can operations serve per month? | `capacity_per_month` | Leave blank |
| What is the most that promo codes and discounts may cost in a month, as a share of that month's revenue? | `promo_limit` | Leave blank and flag |
| What are the top three risks, their impact and the mitigation? | `risks` | Offer: cost per lead rises, conversion stays low, a launch slips |
