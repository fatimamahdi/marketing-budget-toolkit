# Seasonality methods

The index is a number per month that averages 1.00 across the year. A month at 1.20 carries 20% more demand than the average month. Monthly target = annual target × index ÷ 12.

## Choosing a method

| Method | Use when | Input |
| --- | --- | --- |
| From history | Two or more clean years of monthly revenue | Twelve revenue numbers |
| Driver-based | New business, a changed model, or a calendar that moved | Four factors per month |
| Flat | Demand truly does not move | None |

## From history

```
index(month) = revenue(month) ÷ average monthly revenue
```

Remove one-off events first (a stock-out, a single large contract). If the calendar moved, for example Ramadan fell in a different month, adjust those months by hand and write down why.

## Driver-based

Four factors per month:

- **Selling days.** Working days when customers can buy or sales can sell.
- **Demand intensity.** 0.5 to 2.0, where 1.0 is a normal month.
- **Share of the month in a slow period.** 0 to 1. Holidays, summer travel, exam weeks.
- **Campaign or event lift.** 0 to 1. A launch, a national day, an offer period.

Three settings for the whole year:

- **Selling days in a full month** (`base_days`), usually 22.
- **Activity floor** (`floor`), the share of demand that remains even with no selling days. 0.35 is a reasonable start.
- **Slow-period drag** (`drag`), how much a slow period reduces demand. 0.35 is a reasonable start.

```
activity = floor + (1 − floor) × min(1, selling days ÷ base_days)
raw      = activity × intensity × (1 − slow share × drag) × (1 + lift)
index    = raw ÷ average(raw over twelve months)
```

## Checks

- The twelve index values average 1.00.
- No month is below 0.3 or above 2.0 unless the business is highly seasonal and the user confirms it.
- Every month has a plain-language factor. If you cannot name what drives a month, the number is a guess.

## GCC calendar notes

- Ramadan, Eid al-Fitr and Eid al-Adha move about eleven days earlier each Gregorian year. Confirm the dates for the plan year.
- Ramadan lifts demand in food, retail, entertainment and giving, and slows B2B, education and many services. Model it as a lift or a slow period depending on the category.
- Summer travel lowers demand in most categories from late June to August.
- Back to school, national days, White Friday and year-end offers are the usual lifts in the second half.
