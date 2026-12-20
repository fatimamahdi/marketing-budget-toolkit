# Marketing Budget and Forecast Toolkit

A free toolkit for CMOs and marketing leads who have to turn a revenue target into a budget they can defend. Built by [Fatima Mahdi](https://fatimamahdi.com), growth and go-to-market advisor for Saudi Arabia and the GCC.

It contains three things:

1. **An Excel workbook** that opens in Excel and Google Sheets.
2. **A guide** on how to build next year's forecast and budget.
3. **Four AI skills** that interview you, build the forecast and the workbook, and audit a budget you already have.

**Quick start:** [Set up ChatGPT or Claude](#install) and follow the [workflow and copy-ready prompts](#workflow-and-copy-ready-prompts). [سير العمل والأوامر باللغة العربية](#سير-العمل-وأوامر-جاهزة-للنسخ).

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

[طريقة استخدام الأداة باللغة العربية](#طريقة-استخدام-الأداة-باللغة-العربية)

These skills use the open Agent Skills format (`SKILL.md`).

- **ChatGPT:** In a [chat with file uploads](https://help.openai.com/en/articles/8555545-uploading-files-audio-and-videos-to-chatgpt), attach the relevant `SKILL.md`, any supporting files it references, and your inputs (for example, `brief.json` or a workbook). Paste a prompt below. This lets ChatGPT follow the skill in that chat without installing it. If you already have the skill available in ChatGPT desktop, select it with `@`.
- **Claude (web or desktop):** Enable code execution and file creation if required. ZIP each complete skill folder, upload it under [Customize → Skills](https://claude.ai/customize/skills), and enable it. Attach your inputs and paste a prompt below. See [Claude's official guide](https://support.claude.com/en/articles/12512180-use-skills-in-claude).

For **Claude Code** or **Codex**, first clone the toolkit from your project folder:

```bash
git clone https://github.com/fatimamahdi/marketing-budget-toolkit.git
```

**Claude Code:**

```bash
mkdir -p .claude/skills && cp -R marketing-budget-toolkit/skills/* .claude/skills/
```

For all your Claude Code projects, use `~/.claude/skills/` instead.

**OpenAI Codex:** From the same project folder, copy the skills to the location in the [Codex skills guide](https://learn.chatgpt.com/docs/build-skills):

```bash
mkdir -p .agents/skills && cp -R marketing-budget-toolkit/skills/* .agents/skills/
```

Use `~/.agents/skills/` for all your Codex projects. Select the skill with `$` in Codex.

### Use

#### Workflow and copy-ready prompts

**New budget:** brief → forecast → workbook → audit. **Existing budget:** start with the audit. Keep each output in the same chat or project for the next step.

| Step | What to provide | Prompt to paste in ChatGPT or Claude |
| --- | --- | --- |
| 1. Brief | Target, baseline, actuals and constraints | Use `cmo-annual-brief` to interview me about next year's marketing plan, one round at a time. Save the answers in `brief.json`, ask for missing figures and label any assumptions. |
| 2. Forecast | `brief.json` and planned spend, if available | Use `marketing-forecast-builder` with `brief.json`. Show how many new customers and leads the target requires and the cost of lead generation and conversion. Compare low, base and high conversion scenarios, and show the gap between the target and what the budget can buy. |
| 3. Workbook | `brief.json` and the forecast findings | Use `marketing-budget-builder` to create the Excel workbook. Allocate spend by funnel stage and month using seasonality. Check that the Summary matches the budget lines, and show any shortfall without changing my assumptions. |
| 4. Audit | A new or existing budget workbook | Use `marketing-budget-audit` to review the attached budget. Rank the fixes, cite the sheet and cell range for each finding, and leave my workbook unchanged. |

**One prompt for the full workflow:**

> Help me build next year's marketing budget. Start with `cmo-annual-brief` and ask the first round of questions. Once I confirm `brief.json`, run `marketing-forecast-builder`, then `marketing-budget-builder`, and finally `marketing-budget-audit`. Use revenue excluding VAT, flag assumptions, and tell me if a required file or tool is unavailable.

To build the workbook without an AI assistant:

```bash
pip install openpyxl
```

```bash
python skills/marketing-budget-builder/scripts/build_workbook.py --brief skills/cmo-annual-brief/assets/brief.example.json --out my-budget.xlsx
```

### طريقة استخدام الأداة باللغة العربية

ابدأ بهدف الإيرادات، لا بميزانية العام الماضي. اطرح من الهدف الإيرادات التي تتوقع تحقيقها من دون إنفاق تسويقي إضافي. استخدم الفجوة الناتجة لتقدير عدد العملاء الجدد والعملاء المحتملين اللازمين لبلوغ الهدف، وتكلفة الوصول إليهم.

#### ١. استخدام القالب من دون ذكاء اصطناعي

1. نزّل [القالب الفارغ](templates/marketing-budget-forecast-toolkit-blank.xlsx) وافتحه في Excel أو استورده في Google Sheets. للاطّلاع على نتيجة مكتملة قبل البدء، افتح [المثال المعبأ](templates/marketing-budget-forecast-toolkit.xlsx). أرقام المثال افتراضية ولا تمثّل معيارًا للسوق.
2. في `1 CMO Brief`، أدخل هدف الإيرادات، نتائج العام الماضي، وافتراضات معدّلات التحويل والتكاليف في خلايا الإدخال فقط. أدخل الإيرادات من دون ضريبة القيمة المضافة، وافصل بين العملاء المحتملين القادمين من الإعلانات المدفوعة والقادمين من القنوات غير المدفوعة.
3. حدّد مؤشرات الأداء في `2 KPIs`، وحدّد أثر الموسمية في الطلب في `3 Seasonality`. اربط كل قناة بمرحلتها في `4 Funnel Map`، ثم وزّع الإنفاق على أشهر السنة في `5 Budget Plan`.
4. افتح `6 Forecast` وقارن بين **ما يتطلبه الهدف** و**ما تتوقع أن تحققه الميزانية الحالية**. إذا بقيت فجوة، راجع افتراضات التحويل أو التكلفة قبل زيادة الإنفاق. تابع الفرق بين الخطة والنتائج الفعلية شهريًا في `7 Plan vs Actual`.

#### ٢. استخدام مهارات الذكاء الاصطناعي (اختياري)

- **ChatGPT:** في [محادثة تدعم رفع الملفات](https://help.openai.com/en/articles/8555545-uploading-files-audio-and-videos-to-chatgpt)، أرفق ملف `SKILL.md` للمهارة المطلوبة والملفات المساندة التي تشير إليها التعليمات، ثم أرفق مدخلاتك، مثل `brief.json` أو ملف الميزانية. انسخ الأمر المناسب أدناه. تتيح هذه الطريقة استخدام المهارة في المحادثة دون تثبيتها. إذا كانت المهارة متاحة بالفعل في تطبيق ChatGPT لسطح المكتب، فاخترها باستخدام `@`.
- **Claude على الويب أو تطبيق سطح المكتب:** فعّل تنفيذ التعليمات البرمجية وإنشاء الملفات عند الحاجة، واضغط مجلّد كل مهارة بالكامل في ملف ZIP، ثم ارفعه وفعّله من [Customize → Skills](https://claude.ai/customize/skills). أرفق مدخلاتك وانسخ الأمر المناسب. راجع [دليل Claude الرسمي](https://support.claude.com/en/articles/12512180-use-skills-in-claude).
- **Claude Code وCodex:** اتبع [أوامر التثبيت](#install) لنسخ مجلّدات المهارات كاملةً إلى المسار الخاص بكل أداة.

#### سير العمل وأوامر جاهزة للنسخ

**لبناء ميزانية جديدة:** ابدأ بالموجز السنوي، ثم أعدّ التوقّعات، وأنشئ ملف الميزانية، ودقّقه. **لمراجعة ميزانية قائمة:** ابدأ بالتدقيق مباشرةً. احتفظ بكل مخرج في المحادثة أو المشروع نفسه لاستخدامه في الخطوة التالية.

| الخطوة | ما تحتاج إلى تقديمه | الأمر الجاهز للنسخ في ChatGPT أو Claude |
| --- | --- | --- |
| ١. الموجز السنوي | الهدف والإيرادات الأساسية والنتائج الفعلية والقيود | استخدم مهارة `cmo-annual-brief` لطرح أسئلة خطة التسويق للعام المقبل، جولةً واحدة في كل مرة. احفظ الإجابات في `brief.json`، واسألني عن الأرقام الناقصة، وميّز الافتراضات عن الحقائق. |
| ٢. التوقّعات | `brief.json` والإنفاق المخطّط إن وُجد | استخدم مهارة `marketing-forecast-builder` مع ملف `brief.json`. احسب عدد العملاء الجدد والعملاء المحتملين اللازمين، وتكلفة استقطاب العملاء المحتملين وتحويلهم. قارن سيناريوهات التحويل المنخفض والأساسي والمرتفع، وبيّن الفجوة بين الهدف وما تتيحه الميزانية. |
| ٣. ملف الميزانية | `brief.json` ونتائج التوقّعات | استخدم مهارة `marketing-budget-builder` لإنشاء ملف Excel. وزّع الإنفاق على مراحل رحلة العميل وعلى الأشهر وفق الموسمية. تحقّق من تطابق الملخّص مع بنود الميزانية، وأظهر أي عجز من دون تغيير افتراضاتي. |
| ٤. التدقيق | ملف الميزانية الجديد أو القائم | استخدم مهارة `marketing-budget-audit` لتدقيق الميزانية المرفقة. رتّب التصحيحات حسب الأولوية، واذكر ورقة العمل ونطاق الخلايا لكل ملاحظة، واترك الملف دون تعديل. |

**أمر واحد لبدء سير العمل كاملاً:**

> ساعدني في بناء ميزانية التسويق للعام المقبل. ابدأ بمهارة `cmo-annual-brief` واطرح عليّ أسئلة الجولة الأولى. بعد أن أعتمد `brief.json`، استخدم `marketing-forecast-builder` لإعداد التوقّعات، ثم `marketing-budget-builder` لإنشاء الملف، ثم `marketing-budget-audit` لتدقيقه. استخدم الإيرادات دون ضريبة القيمة المضافة، وميّز الافتراضات، وأبلغني إذا لم يتوافر ملف أو أداة لازمة لأي خطوة.

راجع الافتراضات مع فريق المالية قبل اعتماد الميزانية. [صفحة الأداة باللغة العربية](https://fatimamahdi.com/ar/marketing-budget-toolkit/)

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
