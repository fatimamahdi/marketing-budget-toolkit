---
name: marketing-budget-audit
description: Audit an existing marketing budget or forecast spreadsheet against target-first best practice - typed CAC, missing baseline, no funnel tagging, flat phasing, media-only budgets, no plan vs actual - and return a ranked fix list. Use when someone says "review my marketing budget", "is this budget defensible", "check my forecast", "what is wrong with this plan", or shares a budget file before a board or CFO review.
---

# Marketing budget audit

Read a budget or forecast file and say, in order of importance, what would not survive a CFO's questions, and how to fix each point.

## Steps

1. **Read the file.** List the tabs, find the inputs, the totals and the monthly view. Read formulas as well as values: a number that looks calculated may be typed.
2. **Run the twelve checks** below. For each, record Pass, Fail or Not applicable, with the cell or tab as evidence.
3. **Rank the failures.** Structural first (the budget cannot be explained), then accuracy (the numbers disagree), then hygiene.
4. **Report.** One line per finding: what is wrong, where, why it matters, the fix. Then a short verdict: can this budget be defended today, yes or no.
5. **Offer the rebuild.** If three or more structural checks fail, recommend running `cmo-annual-brief` and `marketing-budget-builder` rather than patching.

## The twelve checks

| # | Check | Fails when |
| --- | --- | --- |
| 1 | Starts from a revenue target | The budget is last year's spend plus a percentage |
| 2 | Baseline is separated | Renewals and repeat revenue are not removed before sizing acquisition |
| 3 | Customers are an output | A customer number or CAC is typed and multiplied |
| 4 | One cost per lead, one conversion rate | Several values exist across tabs or files |
| 5 | Two-stage spend | Lead generation and conversion costs are merged into one CAC |
| 6 | Paid and organic split | All leads are assumed to be paid |
| 7 | Funnel tagging | Lines are grouped by vendor or team, not by stage |
| 8 | Enablers included | Tools, people, content and research are missing or in another file |
| 9 | Seasonality modelled | Monthly phasing is flat, or seasonality is only described in text |
| 10 | Scenarios | One forecast number, no low and high case |
| 11 | Totals reconcile | The summary, the lines and the monthly view disagree |
| 12 | Plan vs actual | No place to enter actuals, or no review date |

Also note: revenue shown with VAT, typed numbers inside formula ranges, hidden tabs that feed totals, currencies mixed in one column, no comparison with last year's CAC, and promo codes or discounts with no monthly limit.

## Rules

- Quote the cell or range for every finding. No finding without evidence.
- Do not change the user's file unless asked. Report first.
- Be direct and brief. The reader has a review meeting to prepare for.
- If the file holds confidential figures, keep them out of anything you write outside the user's own workspace.

## Output format

```
Verdict: [Defensible / Defensible with fixes / Not defensible yet]

Structural
1. [Finding]. Where: [tab!range]. Why it matters: [one sentence]. Fix: [one sentence].

Accuracy
...

Hygiene
...

Next step: [one action]
```
