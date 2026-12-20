---
name: marketing-budget-builder
description: Build the annual marketing budget and forecast workbook (Excel, also opens in Google Sheets) from a CMO brief - a funnel-tagged budget plan with placement dropdowns, digital and offline channels, tools, people, content and research, phased by seasonality, with a one-page summary. Use when someone asks for "a marketing budget template", "next year's marketing budget", "a budget by funnel stage", "which channels and placements for awareness", or "the budget in Excel".
---

# Marketing budget builder

Produce one workbook: `marketing-budget-forecast-toolkit.xlsx`. It opens in Excel and Google Sheets, and every number on the Summary is a live formula.

## What the workbook contains

| Tab | Purpose |
| --- | --- |
| Summary | One page: growth needed, cost and what it buys, month-by-month demand, factors and spend, where the money goes, three scenarios |
| How to use | Eight steps, colour legend, rules |
| 1 CMO Brief | Every input assumption, typed once |
| 2 KPIs | KPI, baseline, target, source, owner, cadence |
| 3 Seasonality | Monthly index from history or from drivers, with the factor behind each month |
| 4 Funnel Map | Placements and tools per funnel stage, digital and offline, with starting shares |
| 5 Budget Plan | Line-by-line budget with placement dropdowns, phased across twelve months |
| 6 Forecast | Top-down requirement, bottom-up forecast, the gap, efficiency |
| 7 Plan vs Actual | Monthly actuals and drift alerts |
| Lists | Dropdown sources. Add your own placements here |

## Steps

1. **Get the brief.** Use `brief.json` from `cmo-annual-brief`. If there is none, run that skill, or build the blank template with `--blank`.

2. **Draft the budget lines.** For each funnel stage choose placements from `references/channel-map.md`. Use the exact labels: the workbook looks up channel, group, type, buying model and metric from the label. Each line is:

   ```json
   ["Awareness", "Snapchat · Story and Spotlight video", "Always-on reach, 18-34", "Paid media", 90000, "Follow seasonality", "", ""]
   ```

   Stage or block · placement · campaign or outcome · owner · annual budget · phasing ("Follow seasonality" or "Even") · start month · end month (blank for the full year).

   Blocks: Awareness, Consideration, Conversion, Retention, Advocacy, Tools and platforms, People and agencies, Content and production, Research and measurement.

3. **Size the stages from the forecast.** Stage 1 (awareness + consideration) should cover `paid leads needed × cost per paid lead`. Stage 2 (conversion) should cover `new customers needed × conversion cost`. If the ceiling does not allow it, build what the ceiling allows and let the Summary show the gap. Do not hide the gap by changing an assumption.

4. **Add the enablers.** Tools, people and agencies, content and production, research. Expect 25% to 40% of the total. A budget with media only is incomplete.

5. **Build.**

   ```bash
   python scripts/build_workbook.py --brief brief.json --out marketing-budget-forecast-toolkit.xlsx
   ```

   Needs Python 3.9+ and `openpyxl`. Other options: `--blank` for an empty template, `--dump-example file.json` for the worked example brief, `--export-map file.md` to regenerate the channel map.

6. **Check before handing over.** Open the file, or recalculate it, and confirm:
   - Seasonality tab says "Check passed".
   - Every budget line shows "OK" in the Check column. "Custom: add to Lists" means the label did not match.
   - No `#DIV/0!`, `#N/A` or `#REF!` anywhere.
   - Summary totals equal the sum of the lines.

7. **Explain the Summary in five sentences:** the growth asked for, what the plan costs against the ceiling, what it buys against the target, the largest month and why, and the one decision the CEO needs to make.

## Rules

- Tag every media line with one funnel stage: the placement's main job.
- Offline and digital sit in the same funnel. Do not split them into separate budgets.
- No typed totals. Budgets are entered per line; everything else is a formula.
- Phasing follows the seasonality index unless a line has a fixed flight.
- Contingency comes from the brief, as a percentage of everything else.
- Keep the example fictional. Never put a client's name or real figures in a file that will be shared.

## Adding your own placements

Add a row to the master table in `scripts/taxonomy.py` (label, channel, group, type, main stage, other stages, buying model, metric) and rebuild. In the workbook itself, a user can type a new placement at the bottom of the stage list in the Lists tab.
