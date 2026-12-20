# How to build next year's marketing forecast and budget

A working guide for CMOs and marketing leads. By Fatima Mahdi · fatimamahdi.com

Use it with the workbook `marketing-budget-forecast-toolkit.xlsx`. The workbook holds a worked example for a fictional company; every number in this guide comes from that example.

## The short version

A marketing budget is the price of a revenue gap. Start from the revenue the business needs, subtract what will arrive anyway, and work out how many customers, then how many leads, close the gap. Price those leads. Spread the money across the funnel and across the year. Then compare what the target requires with what your plan can buy. The difference is what you take to the CEO.

Most budgets are built the other way round: last year's spend plus a percentage, split by channel, with a CAC typed into a cell. That budget cannot answer the first question Finance will ask, which is "what do we get for it?"

## What you need before you start

| Input | Where it comes from | If you do not have it |
| --- | --- | --- |
| Last year's net revenue | Finance | Do not start without it |
| Next year's revenue target | CEO or board | Ask. Do not assume |
| Revenue from renewals, repeat orders and signed contracts | Finance, CRM | Estimate from last year's retention, and flag it |
| Net revenue per new customer in year one | Finance, CRM | Average order value × orders per year |
| Last year's media spend, split into lead generation (stage 1) and conversion (stage 2) | Finance, ad platforms | Leave blank and set Company stage to Startup |
| Leads, paid leads and new customers last year | CRM | Leave blank and set Company stage to Startup |
| Lead to customer rate | CRM | Calculated from last year. Type your own only if you expect a change |
| Cost per paid lead | Ad platforms and CRM | Calculated from last year. A startup uses the target CAC rule, then replaces it after four weeks of spend |
| Share of leads that are organic | Analytics, attribution | Start at zero; it is the safe assumption |
| Monthly revenue for the last two years | Finance | Use the driver-based seasonality method |

Keep every revenue figure net of VAT, and say so on any page you present.

## Step 1. Write the brief

Tab: `1 CMO Brief`.

Start with the company, the department and the name of the CMO. They appear on the Summary and in the sign-off.

Enter last year's revenue, the target, and the baseline: the revenue that arrives even if acquisition stops. The workbook then shows the growth the company needs.

In the example, revenue was SAR 10,000,000 and the target is SAR 14,000,000. That is 40% growth. SAR 8,000,000 is expected from existing customers, so marketing must create SAR 6,000,000 of incremental revenue.

Then enter last year: stage 1 spend, stage 2 spend, leads, paid leads and new customers. The workbook calculates last year's CAC, cost per paid lead, conversion cost, lead to customer rate and organic share. Those become this year's starting numbers, so nothing is typed twice. In the example, last year's CAC was SAR 410.

Then enter the funnel: what counts as a lead, net revenue per new customer and gross margin. Type your own conversion rate, organic share, cost per paid lead or conversion cost only where you expect a change from last year. The example plans a cost per paid lead of SAR 30 against SAR 33 last year, and the brief shows which numbers were typed. The low and high conversion rates are the base rate minus and plus a spread you set.

If the company is a startup with no history, set Company stage to Startup. The funnel then starts from the benchmark table in the Lists tab and from a target CAC rule: one third of the year-one gross margin a customer brings, split between buying the lead and converting it. Two benchmarks have a published source: subscription apps and e-commerce. For the other business models the table is blank on purpose, so type your own starting rate. Every benchmark is labelled as one, and all of them should be replaced after four weeks of real data.

Set the guardrails: the budget ceiling, the contingency, monthly capacity and a promo code limit. The limit is the most that promo codes and discounts may cost in any month, as a share of that month's forecast revenue. The Forecast flags the months above it and shows revenue after promo codes, so an offer cannot quietly eat the sales forecast.

Record what the business asked for in its own words: three priorities, the segments to grow, fixed launch dates, what must not be cut, and the biggest constraint. A budget that ignores these gets rewritten in the first review.

## Step 2. Set the KPIs

Tab: `2 KPIs`.

Choose one north-star KPI. Then two or three per funnel stage. Each one needs a baseline, a target, a source of truth and an owner. If you cannot name the system the number comes from, you do not have a KPI yet.

Baselines and targets that already exist in the model are linked, not retyped: revenue, leads, new customers, cost per lead, conversion and last year's CAC. They move when the brief moves.

Two KPIs are outputs of the model, not inputs: blended CAC and marketing as a percentage of revenue. Set a target for them, then read the result on the Summary.

## Step 3. Model seasonality

Tab: `3 Seasonality`.

Demand is not flat, so neither the target nor the budget should be. The workbook builds a monthly index that averages 1.00. A month at 1.20 carries 20% more demand than the average month.

There are three methods:

- **From history.** Paste last year's monthly revenue. Use this when you have two or more clean years.
- **Driver-based.** Build the index from four factors: selling days, demand intensity, slow periods, and campaign or event lift.
- **Flat.** Every month equal. Use it only when demand truly does not move.

The driver formula:

```
Activity factor = floor + (1 − floor) × min(1, selling days ÷ selling days in a full month)
Raw demand     = activity × demand intensity × (1 − share of month in slow period × drag) × (1 + lift)
Index          = raw demand ÷ average raw demand
```

Write the main factor behind each month in plain words: "Ramadan starts", "Back to school", "White Friday offers". It appears on the Summary, so the CEO sees why February is low and November is high.

In Saudi Arabia and the GCC, the calendar moves. Ramadan, the two Eids and the school year shift every year, so last year's curve is never quite right. Start from history, then adjust the months that moved. Note that Ramadan lifts demand in food and retail and slows it in B2B and education: model it as a lift or as a slow period, depending on your category.

## Step 4. Read the funnel map

Tab: `4 Funnel Map`.

Every channel has a main job. The map lists which placements build awareness, which create consideration, which convert, which retain and which earn advocacy, with digital and offline shown separately and the tools each stage needs.

| Stage | Job | Typical placements |
| --- | --- | --- |
| Awareness | Make the right people know the brand | Short video on Snapchat, TikTok, Meta and YouTube; out of home; TV and radio; sponsorships; PR |
| Consideration | Turn attention into leads | Feed and carousel ads; LinkedIn sponsored content; SEO and content; micro-influencers; exhibitions |
| Conversion | Turn leads into customers | Search; retargeting; lead forms; promotions; field sales and demos |
| Retention | Keep and grow customers | Email, WhatsApp and push; loyalty; customer events |
| Advocacy | Earn referrals and proof | Referral programme; reviews; case studies; ambassadors |

The map also gives a starting share of working media per stage. Treat it as a first sketch. As a reference point, Binet and Field's long-run analysis for the IPA found brand building near 60% and activation near 40% for many consumer categories, and their B2B work with the LinkedIn B2B Institute put it nearer 46% and 54%. A new brand needs more awareness. A brand with strong demand and a leaking funnel needs more conversion and retention.

## Step 5. Build the budget plan

Tab: `5 Budget Plan`.

The plan has nine blocks. Five are funnel stages (working media). Four are enablers: tools and platforms, people and agencies, content and production, research and measurement. A contingency line is added from the percentage in the brief.

For each line:

1. Pick the placement from the dropdown. Each funnel block only offers placements that fit that stage.
2. Channel, group, type, buying model and the metric to watch fill in automatically.
3. Write the campaign or the outcome you expect.
4. Enter the annual budget.
5. Choose phasing. "Follow seasonality" spreads the money by the index. "Even" spreads it equally.
6. Set start and end months for a flight. Leave them blank for an always-on line.

Retention has its own placements for existing customers: customer list retargeting on Meta, Google, Snapchat and TikTok, app re-engagement, in-app messages, CRM flows and loyalty. The tools block lists the platforms behind them, such as a customer engagement platform (CleverTap, MoEngage, Braze), a mobile measurement partner (Adjust, AppsFlyer), app marketing tools and the team's subscriptions.

Do not forget the enablers. In the example they are 35% of the total. A budget that only counts media is short by a third before the year starts.

## Step 6. Reconcile the forecast

Tab: `6 Forecast`.

The forecast runs the year twice.

**Top-down: what the target requires**

```
Incremental revenue = max(0, target − baseline)
New customers       = incremental revenue ÷ net revenue per new customer
Leads               = new customers ÷ lead to customer rate
Paid leads          = leads × (1 − organic share)
Stage 1 spend       = paid leads × cost per paid lead
Stage 2 spend       = new customers × conversion cost per customer
```

**Bottom-up: what the plan buys**

```
Paid leads          = planned stage 1 spend ÷ cost per paid lead
Total leads         = paid leads ÷ (1 − organic share)
New customers       = total leads × lead to customer rate
Forecast revenue    = baseline + new customers × net revenue per new customer
Blended CAC         = working media ÷ new customers
```

The year's stage 1 budget sets how many leads you buy. The seasonality index sets when they arrive, because leads follow demand, not the day the media runs.

Two ideas matter here.

**Spend has two stages.** You cannot buy a customer. You buy a lead, and some leads convert. Stage 1 (awareness and consideration) is committed up front. Stage 2 (conversion) scales with success.

**CAC is an output.** The moment someone types a CAC into the model, the budget becomes "customers × a number we chose". Blended CAC must be calculated from spend and customers, then compared with breakeven CAC, which is year-one gross margin per new customer.

In the example the target needs 3,333 new customers and 41,667 leads. That requires SAR 937,500 of stage 1 spend; the plan has SAR 850,000. So the plan buys 3,022 customers and SAR 13,440,000 of revenue: 96% of target, SAR 560,000 short, at a blended CAC of SAR 381 against a breakeven of SAR 1,080.

That gap is the conversation. There are four honest ways to close it: add budget, move money from enablers or later stages into stage 1, improve conversion (and show the evidence that it will improve), or reset the target.

## Step 7. Read the Summary

Tab: `Summary`.

One page for the CEO and CFO:

1. The growth the company needs, and how many customers and leads that means.
2. What it costs and what it buys: budget against the ceiling, stage 1 and stage 2 against need, forecast against target, CAC against breakeven and against last year, promo codes against their limit.
3. Month by month: the seasonality index, the factor behind each month, target and forecast revenue, spend by funnel stage, and revenue after promo codes.
4. Where the money goes: by funnel stage, by type (digital, offline, tools, people, content, research) and by channel group.
5. Three scenarios with the same budget: low, base and high conversion.

Present the range, not a single number. In the example the same budget returns 86%, 96% or 106% of target depending on conversion. Showing that range is what makes the budget defensible.

As a sense check on the total: Gartner's CMO Spend Survey reported average marketing budgets at 7.7% of company revenue in 2024. Growth-stage and consumer subscription businesses often sit well above that. Your ceiling is a decision for your CEO and CFO, not a benchmark.

## Step 8. Close the loop every month

Tab: `7 Plan vs Actual`.

Enter actual spend, leads, customers and revenue each month. The sheet calculates actual cost per paid lead and actual conversion, and tells you when either has drifted more than 15% from the brief. When it has, update the brief and read the Summary again.

After four weeks of data, your own numbers replace every assumption. A plan that still runs on benchmarks in the second quarter is a guess with formatting.

## Ten rules

1. Start from the target, not from last year's spend.
2. Leads are the volume input. Customers are always an output.
3. Spend has two stages: buying leads, and converting them.
4. CAC is calculated, never typed.
5. Split paid and organic leads. Organic share is the cheapest lever you have.
6. Every revenue figure is net of VAT, and says so.
7. No typed number outside the input cells.
8. Reconcile top-down and bottom-up. Present the gap.
9. Replace assumptions with actuals within four weeks.
10. One file, one owner per input, and a change log.

## Common mistakes

| Mistake | What it causes | Fix |
| --- | --- | --- |
| A single typed CAC | The budget is circular: spend ÷ CAC = the customers you hoped for | Derive CAC from spend and customers |
| Several cost-per-lead numbers in different files | A budget nobody can defend | One number, one owner, in the brief |
| Media only, no enablers | The plan is short by 25% to 40% | Fill the four enabler blocks |
| Flat monthly phasing | Overspend in slow months, underspend in peaks | Follow the seasonality index |
| First purchase only | Retention revenue ignored, CAC looks worse than it is | Put renewals in the baseline |
| No actuals | A wrong assumption is found at year end | Monthly plan vs actual |
| Vendor names as categories | Nobody can see the funnel | Tag every line with a stage |
| Promo codes with no limit | Discounts eat a month's revenue and nobody sees it | Budget the discount as a line and cap it per month |
| No comparison with last year | Nobody can tell if the plan is more or less efficient | Calculate last year's CAC the same way and show both |

## Before you present: a ten-minute check

- Does the Seasonality tab say "Check passed"?
- Does every budget line show "OK" in the Check column?
- Is the total within the ceiling?
- Is blended CAC below breakeven?
- Is this year's CAC above or below last year's, and can you say why?
- Is any month over the promo code limit?
- Does stage 1 cover the leads the target needs? If not, is the gap stated?
- Are any months over capacity?
- Have you shown three scenarios?
- Can you name the source of every blue cell in the brief?

## Sources

- Les Binet and Peter Field, *The Long and the Short of It*, IPA, 2013.
- Les Binet and Peter Field, *The 5 Principles of Growth in B2B Marketing*, LinkedIn B2B Institute, 2019.
- Gartner, *CMO Spend Survey*, 2024.
- RevenueCat, *State of Subscription Apps 2026*: median trial to paid conversion by trial length.
- Baymard Institute, cart abandonment rate statistics: average of 50 studies, updated September 2025.
- David Skok, *SaaS Metrics 2.0*: the 3 to 1 rule of thumb for customer value to CAC, used here as a planning rule for startups.

## Licence

Free to use with credit, including in your own business or job. No resale. CC BY-NC 4.0 with own-use permission. Fatima Mahdi, fatimamahdi.com.
