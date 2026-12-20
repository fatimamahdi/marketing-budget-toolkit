# Marketing Budget and Forecast Toolkit

A free toolkit for CMOs and marketing leads who have to turn a revenue target into a budget they can defend. Built by [Fatima Mahdi](https://fatimamahdi.com), growth and go-to-market advisor for Saudi Arabia and the GCC.

It contains three things:

1. **An Excel workbook** that opens in Excel and Google Sheets.
2. **A guide** on how to build next year's forecast and budget.
3. **Four AI skills** that interview you, build the forecast and the workbook, and audit a budget you already have.

Landing page and walkthrough: <https://fatimamahdi.com/marketing-budget-toolkit>

## The idea

A marketing budget is the price of a revenue gap.

```
target − baseline  →  new customers  →  leads  →  paid leads  →  spend
```

Start from the revenue the business needs. Remove what arrives anyway. Work out the customers, then the leads, that close the gap. Price the leads. Spread the money across the funnel and across the year. Then compare what the target requires with what the plan can buy. The difference is the conversation with the CEO.

## What is in the workbook

| Tab | What it gives you |
| --- | --- |
| Summary | One page: the growth the company needs, what it costs, what it buys, seasonality by month with the factor behind it, spend by funnel stage, three scenarios |
| 1 CMO Brief | Company, department and CMO; last year's actuals and CAC, calculated; every assumption typed once; startup benchmarks when there is no history |
| 2 KPIs | KPI, baseline, target, source, owner |
| 3 Seasonality | A monthly index from your history or from four drivers |
| 4 Funnel Map | Which channels and placements serve awareness, consideration, conversion, retention and advocacy: digital, offline and tools |
| 5 Budget Plan | Line-by-line budget with placement dropdowns per stage, phased over twelve months |
| 6 Forecast | Top-down requirement against bottom-up forecast, the gap, and a monthly promo code check |
| 7 Plan vs Actual | Monthly actuals and drift alerts |

Download:

- [`templates/marketing-budget-forecast-toolkit.xlsx`](templates/marketing-budget-forecast-toolkit.xlsx): worked example for a fictional company.
- [`templates/marketing-budget-forecast-toolkit-blank.xlsx`](templates/marketing-budget-forecast-toolkit-blank.xlsx): blank template.

Guide: [`docs/how-to-build-your-marketing-budget-and-forecast.md`](docs/how-to-build-your-marketing-budget-and-forecast.md) (also as Word).

## The skills

| Skill | What it does |
| --- | --- |
| [`cmo-annual-brief`](skills/cmo-annual-brief) | Interviews you in five short rounds: the business ask, the funnel, KPIs, seasonality, priorities. Saves `brief.json` |
| [`marketing-forecast-builder`](skills/marketing-forecast-builder) | Turns the brief into a target-first forecast with scenarios, and names the gap |
| [`marketing-budget-builder`](skills/marketing-budget-builder) | Builds the workbook from the brief, with funnel-tagged lines and seasonality phasing |
| [`marketing-budget-audit`](skills/marketing-budget-audit) | Reviews a budget you already have against twelve checks |

### Install

[طريقة استخدام الأداة بالعربي](#طريقة-استخدام-الأداة-بالعربي)

The skills follow the open Agent Skills format (`SKILL.md`). They work in Claude Code, Claude and other tools that read that format.

Claude Code, for one project:

```bash
git clone https://github.com/fatimamahdi/marketing-budget-toolkit.git
```

```bash
mkdir -p .claude/skills && cp -R marketing-budget-toolkit/skills/* .claude/skills/
```

For all your projects, copy to `~/.claude/skills/` instead. In Claude (web or desktop), zip one skill folder and upload it under Settings, Capabilities, Skills.

### Use

Ask in plain language:

- "Run the CMO annual brief for 2027."
- "How much budget do I need to reach SAR 14 million?"
- "Build the marketing budget workbook from my brief."
- "Audit this budget before my CFO review."

To build the workbook without an AI assistant:

```bash
pip install openpyxl
```

```bash
python skills/marketing-budget-builder/scripts/build_workbook.py --brief skills/cmo-annual-brief/assets/brief.example.json --out my-budget.xlsx
```

### طريقة استخدام الأداة بالعربي

ابدأ من هدف الإيرادات، مو من ميزانية السنة الماضية. احسب كم تتوقع أن تحقق من دون إنفاق تسويقي إضافي، ثم استخدم الفرق لتقدير عدد العملاء الجدد والعملاء المحتملين الذين تحتاجهم، وتكلفة الوصول إليهم.

#### ١. استخدم القالب بدون ذكاء اصطناعي

1. نزّل [القالب الفارغ](templates/marketing-budget-forecast-toolkit-blank.xlsx) وافتحه في Excel أو استورده في Google Sheets. إذا تبغى تشوف النتيجة قبل ما تبدأ، افتح [المثال المعبأ](templates/marketing-budget-forecast-toolkit.xlsx). أرقامه افتراضية وليست معياراً للسوق.
2. في `1 CMO Brief`، أدخل هدف الإيرادات، نتائج السنة الماضية، وافتراضات التحويل والتكلفة في خلايا الإدخال فقط. استخدم الإيرادات بدون ضريبة القيمة المضافة، وافصل العملاء المحتملين من الإعلانات عن القنوات غير المدفوعة.
3. حدّد مؤشرات الأداء في `2 KPIs`، واضبط المواسم في `3 Seasonality`. اربط كل قناة بمرحلتها في `4 Funnel Map`، ثم وزّع الإنفاق على الأشهر في `5 Budget Plan`.
4. افتح `6 Forecast` وقارن بين **ما يتطلبه الهدف** و**ما تتوقع أن تحققه الميزانية الحالية**. إذا بقيت فجوة، راجع افتراضات التحويل أو التكلفة قبل زيادة الإنفاق. تابع الفرق بين المخطط والفعلي شهرياً في `7 Plan vs Actual`.

#### ٢. استخدم مهارات الذكاء الاصطناعي (اختياري)

في **Claude Code**، نفّذ الأمرين في قسم [التثبيت](#install) من مجلد مشروعك. إذا تبي المهارات متاحة لكل مشاريعك، انسخها إلى `~/.claude/skills/` بدل مجلد المشروع. في **Claude على الويب أو تطبيق سطح المكتب**، اضغط مجلد كل مهارة تحتاجها بصيغة ZIP وارفعه من **Settings → Capabilities → Skills**.

| متى تستخدمها؟ | المهارة | مثال على الطلب |
| --- | --- | --- |
| تبدأ من الصفر | [`cmo-annual-brief`](skills/cmo-annual-brief) | «اسألني عن هدف الإيرادات ونتائج السنة الماضية وافتراضات التحويل، واحفظ الإجابات في `brief.json`.» |
| تبي تعرف هل الخطة توصل للهدف | [`marketing-forecast-builder`](skills/marketing-forecast-builder) | «ابنِ التوقع من ملف `brief.json` بثلاثة سيناريوهات، ووضّح الفجوة لكل سيناريو.» |
| تبي تحوّل التوقع إلى ميزانية | [`marketing-budget-builder`](skills/marketing-budget-builder) | «ابنِ ملف Excel من بيانات الخطة، ووزّع الإنفاق حسب مراحل رحلة العميل ومواسم السنة.» |
| عندك ميزانية جاهزة | [`marketing-budget-audit`](skills/marketing-budget-audit) | «راجع الميزانية قبل عرضها على المالية، وبيّن الافتراضات غير المدعومة والفجوة بين الخطة والهدف.» |

راجع الافتراضات مع فريق المالية قبل اعتماد الميزانية. [صفحة الأداة بالعربي](https://fatimamahdi.com/ar/marketing-budget-toolkit/)

## Ten rules

1. Start from the target, not from last year's spend.
2. Leads are the volume input. Customers are always an output.
3. Spend has two stages: buying leads, and converting them.
4. CAC is calculated, never typed.
5. Split paid and organic leads.
6. Every revenue figure is net of VAT, and says so.
7. No typed number outside the input cells.
8. Reconcile top-down and bottom-up. Present the gap.
9. Replace assumptions with actuals within four weeks.
10. One file, one owner per input, and a change log.

## Notes

- The worked example is fictional. Dates for Ramadan, Eid and other moving events are approximate: confirm them for your plan year.
- The starting shares per funnel stage are a first sketch, not a benchmark for your category.
- This is a planning tool. It does not replace your finance team's review.

## Licence

Free to use with credit, including in your own business or job. No resale or repackaging for sale. [CC BY-NC 4.0](https://creativecommons.org/licenses/by-nc/4.0/) with own-use permission. See [LICENSE.md](LICENSE.md).

Questions or a budget you would like reviewed: <https://fatimamahdi.com>
