#!/usr/bin/env python3
"""Build the marketing budget and forecast workbook.

Usage:
    python build_workbook.py --out toolkit.xlsx                  # worked example (fictional company)
    python build_workbook.py --blank --out blank.xlsx            # empty template
    python build_workbook.py --brief brief.json --out plan.xlsx  # filled from a CMO brief
    python build_workbook.py --export-map channel-map.md         # write the channel map as markdown

Requires: openpyxl (pip install openpyxl). Every number in the workbook is a live formula;
only the blue cells are inputs. All figures in the worked example are fictional.
"""
import argparse
import copy
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

sys.path.insert(0, str(Path(__file__).parent))
import taxonomy as T  # noqa: E402

# ---------------------------------------------------------------- sheet names
S_SUM, S_HOW, S_BRIEF, S_KPI = "Summary", "How to use", "1 CMO Brief", "2 KPIs"
S_SEAS, S_MAP, S_PLAN, S_FC = "3 Seasonality", "4 Funnel Map", "5 Budget Plan", "6 Forecast"
S_PVA, S_LISTS = "7 Plan vs Actual", "Lists"


def q(sheet):
    return f"'{sheet}'!" if " " in sheet else f"{sheet}!"


# ---------------------------------------------------------------- style
BUR, DARK, ROSE, PINK, CREAM = "6F1632", "3C0B1D", "C92F4E", "F8D7DF", "FFFBF5"
INPUT_FILL, GREY, MID, WHITE = "FFF7D6", "F2F2F2", "D9D9D9", "FFFFFF"
BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
MONEY = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
IDX = "0.00"
thin = Side(style="thin", color=MID)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def font(bold=False, size=10, color=BLACK, italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)


def fill(hexcolor):
    return PatternFill("solid", start_color=hexcolor, end_color=hexcolor)


def put(ws, ref, value, bold=False, size=10, color=BLACK, bg=None, fmt=None, wrap=False,
        align=None, valign="center", italic=False, border=False):
    c = ws[ref]
    c.value = value
    c.font = font(bold, size, color, italic)
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical=valign)
    if border:
        c.border = BOX
    return c


def inp(ws, ref, value, fmt=None, wrap=False, align=None):
    """Input cell: blue text on a pale yellow fill."""
    return put(ws, ref, value, color=BLUE, bg=INPUT_FILL, fmt=fmt, wrap=wrap, align=align, border=True)


def calc(ws, ref, formula, fmt=None, bold=False, bg=None, wrap=False, align=None, color=BLACK):
    return put(ws, ref, formula, bold=bold, fmt=fmt, bg=bg, wrap=wrap, align=align, color=color, border=True)


def head(ws, row, col, labels, bg=BUR, color=WHITE, height=None, wrap=True):
    for i, label in enumerate(labels):
        put(ws, f"{L(col + i)}{row}", label, bold=True, color=color, bg=bg, wrap=wrap, align="center", border=True)
    if height:
        ws.row_dimensions[row].height = height


def title(ws, text, sub=None, width_cols=8):
    put(ws, "B1", text, bold=True, size=16, color=BUR)
    ws.row_dimensions[1].height = 28
    if sub:
        put(ws, "B2", sub, size=10, color="555555", italic=True)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2


def section(ws, row, text, last_col=8):
    for col in range(2, last_col + 1):
        ws[f"{L(col)}{row}"].fill = fill(DARK)
    put(ws, f"B{row}", text, bold=True, size=11, color=WHITE, bg=DARK)
    ws.row_dimensions[row].height = 20


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def add_list(ws, cells, formula, prompt=None):
    dv = DataValidation(type="list", formula1=formula.lstrip("="), allow_blank=True, showDropDown=False)
    dv.error, dv.errorTitle, dv.showErrorMessage = "Choose a value from the list, or add your own in the Lists tab.", "Not in the list", False
    if prompt:
        dv.prompt, dv.promptTitle, dv.showInputMessage = prompt, "Choose from the list", True
    ws.add_data_validation(dv)
    dv.add(cells)


# ---------------------------------------------------------------- default brief (fictional example)
EXAMPLE = {
    "company": "Example Co", "department": "Marketing", "cmo_name": "Example CMO", "year": 2027, "currency": "SAR",
    "business_model": "B2C subscription or app", "market": "Saudi Arabia", "company_stage": "Established",
    "s1_spend_ly": 744_000, "s2_spend_ly": 240_000, "leads_ly": 30_000, "paid_leads_ly": 22_500, "customers_ly": 2_400,
    "revenue_last_year": 10_000_000, "revenue_target": 14_000_000, "baseline_revenue": 8_000_000,
    "lead_definition": "Registration", "revenue_per_customer": 1_800, "gross_margin": 0.60,
    "conv_base": None, "scenario_spread": 0.25, "scenario": "Base",
    "organic_share": None, "cost_per_lead": 30, "conversion_cost": 90,
    "budget_ceiling": 0.15, "contingency": 0.05, "capacity_per_month": 350, "promo_limit": 0.03,
    "priorities": ["Grow revenue 40% without raising CAC", "Launch the premium tier in September",
                   "Lift renewal rate from 72% to 78%"],
    "segments": "Riyadh and Jeddah first; test the Eastern Province in H2",
    "launches": "Premium tier, September. Mobile app redesign, April.",
    "protected": "Brand tracking study and CRM platform",
    "constraint": "Two-person performance team; attribution data only reliable from March",
    "risks": [
        ("Cost per lead rises in Q4 auction pressure", "High", "Shift 15% of Q4 spend to owned and CRM; lock influencer rates early"),
        ("Conversion stays at the low scenario", "High", "Review weekly; hold 5% contingency; fix onboarding before scaling spend"),
        ("Premium launch slips past September", "Medium", "Keep launch budget flexible; move flight by month in the Budget Plan"),
    ],
    "seasonality": {
        "method": "Driver-based", "base_days": 22, "floor": 0.35, "drag": 0.35,
        "months": [
            {"days": 22, "intensity": 1.0, "slow": 0.00, "lift": 0.00, "factor": "Normal trading", "notes": "New-year planning; budgets reset"},
            {"days": 20, "intensity": 0.9, "slow": 0.70, "lift": 0.00, "factor": "Ramadan starts (about 8 Feb)", "notes": "Founding Day 22 Feb. Shorter working hours"},
            {"days": 18, "intensity": 1.0, "slow": 0.30, "lift": 0.10, "factor": "Eid al-Fitr (about 10 Mar)", "notes": "Slow first third, then post-Eid recovery"},
            {"days": 22, "intensity": 1.1, "slow": 0.00, "lift": 0.00, "factor": "Spring peak", "notes": "Full month of trading after Eid"},
            {"days": 20, "intensity": 1.0, "slow": 0.15, "lift": 0.00, "factor": "Eid al-Adha (about 16 May)", "notes": "Hajj season; one slow week"},
            {"days": 22, "intensity": 0.9, "slow": 0.20, "lift": 0.00, "factor": "Summer begins", "notes": "School holidays start late June"},
            {"days": 22, "intensity": 0.7, "slow": 0.60, "lift": 0.00, "factor": "Summer travel: lowest month", "notes": "Use for testing creative and fixing the funnel"},
            {"days": 22, "intensity": 0.8, "slow": 0.40, "lift": 0.10, "factor": "Back to school (late Aug)", "notes": "Demand returns in the last ten days"},
            {"days": 21, "intensity": 1.1, "slow": 0.00, "lift": 0.10, "factor": "National Day (23 Sep)", "notes": "Premium tier launch"},
            {"days": 22, "intensity": 1.2, "slow": 0.00, "lift": 0.00, "factor": "Autumn peak", "notes": "Main events and exhibitions season"},
            {"days": 21, "intensity": 1.2, "slow": 0.00, "lift": 0.20, "factor": "White Friday offers", "notes": "Highest paid-media prices of the year"},
            {"days": 22, "intensity": 1.0, "slow": 0.10, "lift": 0.05, "factor": "Year-end offers", "notes": "Late-December slowdown"},
        ],
    },
    "kpis": [
        ("North star", "Revenue (net of VAT)", "@revenue_last_year", "@revenue_target", "SAR", "Finance system", "CEO", "Monthly"),
        ("Awareness", "Aided brand awareness", 0.18, 0.25, "%", "Brand tracking study", "Brand lead", "Quarterly"),
        ("Awareness", "Branded search volume", 9_000, 14_000, "searches / month", "Search console", "Brand lead", "Monthly"),
        ("Consideration", "Leads (total)", "@leads_ly", "@fc:leads_need", "leads / year", "CRM", "Growth lead", "Weekly"),
        ("Consideration", "Cost per lead", "@cpl_ly", "@cost_per_lead", "SAR", "Ad platforms + CRM", "Growth lead", "Weekly"),
        ("Conversion", "New customers", "@customers_ly", "@fc:cust_need", "customers / year", "CRM", "Growth lead", "Weekly"),
        ("Conversion", "Lead to customer rate", "@conv_ly", "@conv_base", "%", "CRM", "Growth lead", "Monthly"),
        ("Conversion", "Blended CAC", "@cac_ly", 370, "SAR", "This workbook", "CMO", "Monthly"),
        ("Retention", "Retention or renewal rate", 0.72, 0.78, "%", "Billing system", "CRM lead", "Monthly"),
        ("Retention", "Revenue from existing customers", 7_200_000, "@baseline_revenue", "SAR", "Finance system", "CRM lead", "Monthly"),
        ("Advocacy", "Referral share of new customers", 0.06, 0.10, "%", "CRM", "CRM lead", "Quarterly"),
        ("Efficiency", "Marketing spend as % of revenue", 0.16, "@budget_ceiling", "%", "This workbook", "CMO", "Monthly"),
    ],
    # block, item, campaign or expected outcome, owner, annual budget, phasing, start, end
    "lines": [
        ("Awareness", "Snapchat · Story and Spotlight video", "Always-on reach, 18-34", "Paid media", 90_000, "Follow seasonality", "", ""),
        ("Awareness", "TikTok · In-feed video", "Always-on reach", "Paid media", 80_000, "Follow seasonality", "", ""),
        ("Awareness", "YouTube · In-stream skippable video", "Brand film", "Paid media", 70_000, "Follow seasonality", "", ""),
        ("Awareness", "Influencers · Macro and celebrity", "Premium tier launch", "Brand", 60_000, "Even", "Sep", "Nov"),
        ("Awareness", "OOH · Billboards and road signs", "Riyadh and Jeddah, launch burst", "Brand", 100_000, "Even", "Oct", "Nov"),
        ("Consideration", "Meta · Feed image and carousel", "Drive registrations", "Paid media", 110_000, "Follow seasonality", "", ""),
        ("Consideration", "LinkedIn · Sponsored content", "Decision-maker audience", "Paid media", 60_000, "Follow seasonality", "", ""),
        ("Consideration", "SEO · Content and technical SEO", "Category and comparison pages", "Content", 80_000, "Even", "", ""),
        ("Consideration", "Content · Blog, guides and reports", "One flagship guide per quarter", "Content", 50_000, "Even", "", ""),
        ("Consideration", "Influencers · Micro and niche creators", "Reviews and how-to content", "Brand", 70_000, "Follow seasonality", "", ""),
        ("Consideration", "Events · Trade shows and exhibitions", "One main exhibition", "Brand", 80_000, "Even", "Oct", "Oct"),
        ("Conversion", "Google Search · Brand keywords", "Protect brand demand", "Paid media", 40_000, "Follow seasonality", "", ""),
        ("Conversion", "Google Search · Non-brand keywords", "High-intent category terms", "Paid media", 120_000, "Follow seasonality", "", ""),
        ("Conversion", "Meta · Retargeting", "Registered, not yet paying", "Paid media", 60_000, "Follow seasonality", "", ""),
        ("Conversion", "Meta · Lead forms", "Demo and callback requests", "Paid media", 50_000, "Follow seasonality", "", ""),
        ("Conversion", "Promotions · Promo codes, discounts and bundles", "White Friday offer", "CRM", 30_000, "Even", "Nov", "Nov"),
        ("Retention", "Email · Nurture and onboarding flows", "First 30 days", "CRM", 30_000, "Even", "", ""),
        ("Retention", "WhatsApp · Broadcast and automation", "Renewal reminders", "CRM", 40_000, "Follow seasonality", "", ""),
        ("Retention", "Loyalty · Points and rewards programme", "Renewal incentive", "CRM", 30_000, "Even", "", ""),
        ("Retention", "Meta · Customer list retargeting (existing customers)", "Renewal audience, 30 days before expiry", "Paid media", 20_000, "Even", "", ""),
        ("Retention", "Events · Customer events and roundtables", "Annual customer day", "Brand", 30_000, "Even", "May", "May"),
        ("Advocacy", "Referral · Refer-a-friend programme", "Reward per referred customer", "CRM", 40_000, "Follow seasonality", "", ""),
        ("Advocacy", "Reviews · Ratings and review generation", "App store and Google reviews", "CRM", 20_000, "Even", "", ""),
        ("Tools and platforms", "Tools · Web and app analytics", "", "Marketing ops", 20_000, "Even", "", ""),
        ("Tools and platforms", "Tools · CRM", "", "Marketing ops", 60_000, "Even", "", ""),
        ("Tools and platforms", "Tools · Customer engagement platform (e.g. CleverTap, MoEngage, Braze)", "Push, in-app, email and WhatsApp journeys", "Marketing ops", 40_000, "Even", "", ""),
        ("Tools and platforms", "Tools · Mobile measurement partner and attribution (e.g. Adjust, AppsFlyer)", "Install and event attribution", "Marketing ops", 15_000, "Even", "", ""),
        ("Tools and platforms", "Tools · SEO and AI-visibility tools", "", "Content", 20_000, "Even", "", ""),
        ("Tools and platforms", "Tools · Design, video and stock libraries", "", "Brand", 15_000, "Even", "", ""),
        ("Tools and platforms", "Tools · Team subscriptions and seats (per user licences)", "Seats for the marketing team", "CMO", 10_000, "Even", "", ""),
        ("People and agencies", "Agency · Brand and creative", "Retainer", "CMO", 120_000, "Even", "", ""),
        ("People and agencies", "Agency · Media buying", "Retainer", "CMO", 90_000, "Even", "", ""),
        ("People and agencies", "People · Freelancers and contractors", "Design and copy overflow", "CMO", 50_000, "Even", "", ""),
        ("Content and production", "Production · Brand films and ad filming", "Launch film", "Brand", 80_000, "Even", "Jul", "Aug"),
        ("Content and production", "Production · Photography and studio shoots", "", "Brand", 20_000, "Even", "Apr", "Apr"),
        ("Content and production", "Production · Copywriting and translation (Arabic and English)", "", "Content", 30_000, "Even", "", ""),
        ("Content and production", "Production · Short-form social video", "", "Content", 20_000, "Even", "", ""),
        ("Research and measurement", "Research · Brand tracking study", "Two waves", "CMO", 25_000, "Even", "", ""),
        ("Research and measurement", "Research · Market and customer research", "Premium tier pricing", "CMO", 15_000, "Even", "Mar", "Apr"),
    ],
}

BLANK = {
    "company": "", "department": "", "cmo_name": "", "year": 2027, "currency": "SAR", "business_model": "", "market": "",
    "company_stage": "Established", "s1_spend_ly": None, "s2_spend_ly": None, "leads_ly": None, "paid_leads_ly": None,
    "customers_ly": None, "scenario_spread": None, "promo_limit": None,
    "revenue_last_year": None, "revenue_target": None, "baseline_revenue": None,
    "lead_definition": "", "revenue_per_customer": None, "gross_margin": None,
    "conv_low": None, "conv_base": None, "conv_high": None, "scenario": "Base",
    "organic_share": None, "cost_per_lead": None, "conversion_cost": None,
    "budget_ceiling": None, "contingency": None, "capacity_per_month": None,
    "priorities": ["", "", ""], "segments": "", "launches": "", "protected": "", "constraint": "",
    "risks": [("", "", ""), ("", "", ""), ("", "", "")],
    "seasonality": {"method": "Driver-based", "base_days": 22, "floor": 0.35, "drag": 0.35,
                    "months": [{"days": 22, "intensity": 1.0, "slow": 0.0, "lift": 0.0, "factor": "", "notes": ""} for _ in range(12)]},
    "kpis": [], "lines": [],
}

BLOCKS = [  # (name, rows, kind)
    ("Awareness", 10, "stage"), ("Consideration", 10, "stage"), ("Conversion", 10, "stage"),
    ("Retention", 8, "stage"), ("Advocacy", 5, "stage"),
    ("Tools and platforms", 8, "enabler"), ("People and agencies", 6, "enabler"),
    ("Content and production", 6, "enabler"), ("Research and measurement", 4, "enabler"),
]

# Lists tab geometry
LIST_TOP, MASTER_END, STAGE_END, ENABLER_END, KPI_END = 4, 260, 90, 45, 70
BM_RULES = LIST_TOP + 9  # first row of the startup planning rules in Lists
BM = {"model": f"Lists!$AO${LIST_TOP}:$AO${LIST_TOP + 5}", "rate": f"Lists!$AQ${LIST_TOP}:$AQ${LIST_TOP + 5}",
      "organic": f"Lists!$AQ${BM_RULES}", "cac_share": f"Lists!$AQ${BM_RULES + 1}", "s1_share": f"Lists!$AQ${BM_RULES + 2}"}
STAGE_COL = {s: L(16 + i) for i, s in enumerate(T.STAGES)}          # P..T
ENABLER_COL = {b[0]: L(22 + i) for i, b in enumerate(T.ENABLER_BLOCKS)}  # V..Y
M_LABEL = f"Lists!$G${LIST_TOP}:$G${MASTER_END}"


def master_lookup(col_letter, cell):
    return (f'=IF({cell}="","",IFERROR(INDEX(Lists!${col_letter}${LIST_TOP}:${col_letter}${MASTER_END},'
            f'MATCH({cell},{M_LABEL},0)),"Custom: add to Lists"))')


# ================================================================ Lists
def build_lists(wb):
    ws = wb[S_LISTS]
    title(ws, "Lists", "Every dropdown in this workbook reads from here. Add your own rows at the bottom of any list; keep labels identical between the master table and the stage lists.")
    r = LIST_TOP - 1
    head(ws, r, 1, ["Funnel stage", "Job of the stage", "Question the buyer asks", "Range low", "Range high"])
    for i, s in enumerate(T.STAGES):
        info = T.STAGE_INFO[s]
        row = LIST_TOP + i
        put(ws, f"A{row}", s, bold=True)
        put(ws, f"B{row}", info["job"]); put(ws, f"C{row}", info["question"])
        inp(ws, f"D{row}", info["low"], PCT); inp(ws, f"E{row}", info["high"], PCT)
    put(ws, f"A{LIST_TOP + 6}", "Ranges are starting points for the share of working media, not rules. Change them for your category.", italic=True, color="555555")

    head(ws, r, 7, ["Placement or item (master table)", "Channel or category", "Group", "Type", "Primary stage", "Also used for", "Buying or cost model", "Metric to watch"])
    row = LIST_TOP
    for p in T.PLACEMENTS:
        also = ", ".join(T.STAGE_CODE[c] for c in p[5])
        for j, v in enumerate([p[0], p[1], p[2], p[3], T.STAGE_CODE[p[4]], also, p[6], p[7]]):
            put(ws, f"{L(7 + j)}{row}", v)
        row += 1
    for block, typ, items, model, watch in T.ENABLER_BLOCKS:
        for label, cat in items:
            for j, v in enumerate([label, cat, block, typ, "Enabler", "", model, watch]):
                put(ws, f"{L(7 + j)}{row}", v)
            row += 1
    assert row < MASTER_END - 20, "master table too long"

    lists = T.stage_lists()
    for s in T.STAGES:
        col = STAGE_COL[s]
        head(ws, r, ws[f"{col}1"].column, [f"{s}: placements"])
        assert len(lists[s]) < STAGE_END - LIST_TOP - 8, s
        for i, label in enumerate(lists[s]):
            put(ws, f"{col}{LIST_TOP + i}", label)
    for block, typ, items, model, watch in T.ENABLER_BLOCKS:
        col = ENABLER_COL[block]
        head(ws, r, ws[f"{col}1"].column, [block])
        for i, (label, cat) in enumerate(items):
            put(ws, f"{col}{LIST_TOP + i}", label)

    head(ws, r, 27, ["KPI", "Stage", "Definition"])
    for i, (name, stage, definition) in enumerate(T.KPIS):
        put(ws, f"AA{LIST_TOP + i}", name); put(ws, f"AB{LIST_TOP + i}", stage); put(ws, f"AC{LIST_TOP + i}", definition)

    small = [("AE", "Phasing", T.PHASING), ("AF", "Months", T.MONTHS), ("AG", "Scenario", T.SCENARIOS),
             ("AH", "Business model", T.BUSINESS_MODELS), ("AI", "Review cadence", T.CADENCE),
             ("AJ", "Seasonality method", T.SEASON_METHODS), ("AK", "Impact", ["High", "Medium", "Low"]),
             ("AL", "KPI stage", T.KPI_STAGES), ("AM", "Company stage", T.COMPANY_STAGES)]
    for col, name, values in small:
        head(ws, r, ws[f"{col}1"].column, [name])
        for i, v in enumerate(values):
            put(ws, f"{col}{LIST_TOP + i}", v)

    widths(ws, {"A": 16, "B": 50, "C": 34, "D": 11, "E": 11, "F": 2, "G": 54, "H": 28, "I": 26, "J": 18, "K": 15,
                "L": 26, "M": 22, "N": 34, "O": 2, "P": 50, "Q": 50, "R": 50, "S": 50, "T": 50, "U": 2,
                "V": 52, "W": 50, "X": 54, "Y": 54, "Z": 2, "AA": 36, "AB": 15, "AC": 70, "AD": 2,
                "AE": 18, "AF": 9, "AG": 10, "AH": 26, "AI": 14, "AJ": 18, "AK": 10, "AL": 15})
    # startup benchmarks and planning rules
    head(ws, r, 41, ["Startup benchmark: business model", "A lead means", "Lead to customer rate", "Basis and source"])
    assert len(T.BENCHMARKS) == 6 and [b[0] for b in T.BENCHMARKS] == T.BUSINESS_MODELS
    for i, (model, lead, rate, basis) in enumerate(T.BENCHMARKS):
        rr = LIST_TOP + i
        put(ws, f"AO{rr}", model, bold=True); put(ws, f"AP{rr}", lead)
        inp(ws, f"AQ{rr}", rate, PCT); put(ws, f"AR{rr}", basis)
    head(ws, BM_RULES - 1, 41, ["Startup planning rule", "", "Value", "Basis"])
    for i, (label, value, basis) in enumerate(T.STARTUP_RULES):
        rr = BM_RULES + i
        put(ws, f"AO{rr}", label, bold=True); inp(ws, f"AQ{rr}", value, PCT); put(ws, f"AR{rr}", basis)
    put(ws, f"AO{BM_RULES + 4}", "Benchmarks are a starting point for a company with no history. Replace them with your own numbers after four weeks of data. A blank rate means no published benchmark was found.", italic=True, color="555555")
    for col, w in {"AM": 16, "AN": 2, "AO": 52, "AP": 30, "AQ": 14, "AR": 120}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f"A{LIST_TOP}"
    return ws


# ================================================================ 1 CMO Brief
def build_brief(wb, cfg):
    ws = wb[S_BRIEF]
    title(ws, "1 · CMO brief", "What the business needs this year. Fill the blue cells; everything else in the workbook reads from here.")
    widths(ws, {"B": 62, "C": 22, "D": 78})
    A = {}  # key -> row
    row = 4
    bm_rate = f"IFERROR(INDEX({BM['rate']},MATCH({{business_model}},{BM['model']},0)),0)"

    def src(key):  # tells the reader where an "in use" number comes from
        return ('=IF({' + key + '}<>"","Your number.",IF({company_stage}="Startup",'
                '"Startup benchmark or rule from the Lists tab. Replace it after four weeks of data.","From last year: calculated in section C."))')

    spec = [
        ("sec", "A. Company"),
        ("in", "company", "Company or brand", cfg["company"], None, "Shown in the Summary title."),
        ("in", "department", "Department", cfg["department"], None, "The team that owns this budget. Shown in the Summary title."),
        ("in", "cmo_name", "CMO or marketing lead", cfg["cmo_name"], None, "The person accountable for the plan. Shown in the Summary title and the sign-off."),
        ("in", "year", "Planning year", cfg["year"], "0", "Calendar year, January to December."),
        ("in", "currency", "Currency", cfg["currency"], None, "All money in this workbook is in this currency."),
        ("in", "business_model", "Business model", cfg["business_model"], None, "Choose the closest. A startup also gets its benchmark from this choice."),
        ("in", "market", "Main market", cfg["market"], None, "Country or region the plan covers."),
        ("in", "company_stage", "Company stage", cfg["company_stage"], None, "Established: the funnel numbers start from last year. Startup: no history, so they start from the benchmarks in the Lists tab."),
        ("sec", "B. Growth the company needs"),
        ("in", "revenue_last_year", "Revenue last year (net of VAT)", cfg["revenue_last_year"], MONEY, "Actual net revenue for the year just ended. Keep every revenue figure net of VAT."),
        ("in", "revenue_target", "Revenue target for the planning year", cfg["revenue_target"], MONEY, "The number the CEO or board has set. Start here, not from last year's budget."),
        ("calc", "growth_abs", "Growth needed (amount)", "={revenue_target}-{revenue_last_year}", MONEY, "Target minus last year."),
        ("calc", "growth_pct", "Growth needed (%)", "=IF({revenue_last_year}>0,{revenue_target}/{revenue_last_year}-1,0)", PCT, "Growth rate the company is asking for."),
        ("in", "baseline_revenue", "Revenue expected without new acquisition", cfg["baseline_revenue"], MONEY, "Renewals, repeat orders and signed contracts: what arrives even if acquisition stops."),
        ("calc", "incremental", "Incremental revenue marketing must create", "=MAX(0,{revenue_target}-{baseline_revenue})", MONEY, "Target minus baseline. This is the gap the budget has to buy."),
        ("sec", "C. Last year (leave blank if you are a startup)"),
        ("in", "s1_spend_ly", "Stage 1 spend last year: awareness + consideration", cfg["s1_spend_ly"], MONEY, "Media and activity that created leads. Leave out salaries, tools and agency fees."),
        ("in", "s2_spend_ly", "Stage 2 spend last year: conversion", cfg["s2_spend_ly"], MONEY, "Remarketing, CRM, offers and sales support that turned leads into customers."),
        ("in", "leads_ly", "Leads last year (paid + organic)", cfg["leads_ly"], MONEY, "Use the same lead definition as section D."),
        ("in", "paid_leads_ly", "Paid leads last year", cfg["paid_leads_ly"], MONEY, "Leads that came from paid media."),
        ("in", "customers_ly", "New customers last year", cfg["customers_ly"], MONEY, "New paying customers, not renewals."),
        ("calc", "wm_ly", "Working media last year", "={s1_spend_ly}+{s2_spend_ly}", MONEY, "Stage 1 + stage 2."),
        ("calc", "cac_ly", "CAC last year (customer acquisition cost)", "=IF({customers_ly}=0,0,{wm_ly}/{customers_ly})", MONEY, "Working media ÷ new customers. Calculated, never typed. The Summary compares this year with it."),
        ("calc", "cpl_ly", "Cost per paid lead last year", "=IF({paid_leads_ly}=0,0,{s1_spend_ly}/{paid_leads_ly})", MONEY, "Stage 1 spend ÷ paid leads."),
        ("calc", "convcost_ly", "Conversion cost per new customer last year", "=IF({customers_ly}=0,0,{s2_spend_ly}/{customers_ly})", MONEY, "Stage 2 spend ÷ new customers."),
        ("calc", "conv_ly", "Lead to customer rate last year", "=IF({leads_ly}=0,0,{customers_ly}/{leads_ly})", PCT, "New customers ÷ leads."),
        ("calc", "organic_ly", "Organic share of leads last year", "=IF({leads_ly}=0,0,MAX(0,1-{paid_leads_ly}/{leads_ly}))", PCT, "1 − paid leads ÷ leads."),
        ("sec", "D. Funnel and unit economics (a blank blue cell is filled automatically)"),
        ("in", "lead_definition", "What counts as a lead", cfg["lead_definition"], None, "The first identified action: registration, enquiry, trial, demo request, add to cart."),
        ("in", "revenue_per_customer", "Net revenue per new customer in year one", cfg["revenue_per_customer"], MONEY, "Average net revenue a new customer brings in the planning year."),
        ("in", "gross_margin", "Gross margin", cfg["gross_margin"], PCT, "Used for breakeven CAC."),
        ("calc", "breakeven_cac", "Breakeven CAC", "={revenue_per_customer}*{gross_margin}", MONEY, "Year-one gross margin per new customer. A blended CAC above this loses money in year one."),
        ("calc", "source", "Funnel numbers come from", '=IF({company_stage}="Startup","Startup benchmarks","Last year")&IF(COUNT({conv_base_in},{organic_in},{cpl_in},{cc_in})>0," + "&COUNT({conv_base_in},{organic_in},{cpl_in},{cc_in})&" typed","")', None, "Each number below uses your own entry when you type one. A blank cell uses this source."),
        ("calc", "bm_conv", "Startup benchmark: lead to customer rate", "=" + bm_rate, PCT, "From the benchmark table in the Lists tab, for the business model above. Zero means no published benchmark: type your own rate below."),
        ("calc", "target_cac", "Startup target CAC", f"={{breakeven_cac}}*{BM['cac_share']}", MONEY, "Breakeven CAC × the share set in the Lists tab. A startup's cost per lead and conversion cost are sized to fit inside it."),
        ("in", "conv_base_in", "Lead to customer rate: your number (optional)", cfg["conv_base"], PCT, "What you would bet on. Leave blank to use the source above."),
        ("calc", "conv_base", "Lead to customer rate: base, in use", '=IF({conv_base_in}<>"",{conv_base_in},IF({company_stage}="Startup",{bm_conv},{conv_ly}))', PCT, src("conv_base_in")),
        ("in", "scenario_spread", "Scenario spread around the base rate", cfg["scenario_spread"], PCT, "Low = base × (1 − spread). High = base × (1 + spread)."),
        ("calc", "conv_low", "Lead to customer rate: low", "={conv_base}*(1-{scenario_spread})", PCT, "A bad year."),
        ("calc", "conv_high", "Lead to customer rate: high", "={conv_base}*(1+{scenario_spread})", PCT, "A good year."),
        ("in", "scenario", "Scenario in use", cfg["scenario"], None, "Low, Base or High. Drives the Forecast and the Summary."),
        ("calc", "conv", "Conversion rate in use", '=IF({scenario}="Low",{conv_low},IF({scenario}="High",{conv_high},{conv_base}))', PCT, "Picked from the three rates above."),
        ("in", "organic_in", "Organic share of leads: your number (optional)", cfg["organic_share"], PCT, "Leads that arrive without paid media: search, referral, direct, word of mouth."),
        ("calc", "organic_share", "Organic share of leads: in use", f'=IF({{organic_in}}<>"",{{organic_in}},IF({{company_stage}}="Startup",{BM["organic"]},{{organic_ly}}))', PCT, src("organic_in")),
        ("in", "cpl_in", "Cost per paid lead, stage 1: your number (optional)", cfg["cost_per_lead"], MONEY, "Awareness and consideration spend ÷ paid leads. Type a number when you expect a change from last year."),
        ("calc", "cost_per_lead", "Cost per paid lead, stage 1: in use", f'=IF({{cpl_in}}<>"",{{cpl_in}},IF({{company_stage}}="Startup",IF({{organic_share}}>=1,0,{{target_cac}}*{BM["s1_share"]}*{{conv_base}}/(1-{{organic_share}})),{{cpl_ly}}))', MONEY, src("cpl_in")),
        ("in", "cc_in", "Conversion cost per new customer, stage 2: your number (optional)", cfg["conversion_cost"], MONEY, "Remarketing, CRM, offers and sales support needed to turn a lead into a customer."),
        ("calc", "conversion_cost", "Conversion cost per new customer, stage 2: in use", f'=IF({{cc_in}}<>"",{{cc_in}},IF({{company_stage}}="Startup",{{target_cac}}*(1-{BM["s1_share"]}),{{convcost_ly}}))', MONEY, src("cc_in")),
        ("sec", "E. Guardrails"),
        ("in", "budget_ceiling", "Budget ceiling (% of target revenue)", cfg["budget_ceiling"], PCT, "The most Finance will accept. The Summary flags the plan if it goes over."),
        ("in", "contingency", "Contingency reserve (% of budget lines)", cfg["contingency"], PCT, "Held back for price rises and opportunities. Added as its own line in the Budget Plan."),
        ("in", "capacity_per_month", "Capacity: new customers the business can serve per month", cfg["capacity_per_month"], MONEY, "Optional. Leave blank if there is no limit. The Forecast flags months above it."),
        ("in", "promo_limit", "Promo code limit (% of each month's forecast revenue)", cfg["promo_limit"], PCT, "The most that promo codes and discounts may cost in any month, so offers cannot quietly eat the sales forecast. The Forecast flags months above it."),
        ("sec", "F. What the business asked for"),
        ("in", "priority1", "Business priority 1", cfg["priorities"][0], None, "In the CEO's words."),
        ("in", "priority2", "Business priority 2", cfg["priorities"][1], None, ""),
        ("in", "priority3", "Business priority 3", cfg["priorities"][2], None, ""),
        ("in", "segments", "Markets or segments to grow", cfg["segments"], None, ""),
        ("in", "launches", "Launches and fixed dates", cfg["launches"], None, "Products, campaigns and events with a date that cannot move."),
        ("in", "protected", "What must not be cut", cfg["protected"], None, ""),
        ("in", "constraint", "Biggest constraint", cfg["constraint"], None, "Team, data, product, budget or time."),
    ]
    for item in spec:
        if item[0] == "sec":
            row += 1
            section(ws, row, item[1], last_col=4)
            row += 1
            continue
        A[item[1]] = row
        row += 1
    # second pass: write
    rel = {k: f"C{v}" for k, v in A.items()}
    for item in spec:
        if item[0] == "sec":
            continue
        kind, key, label, value, fmt, helptext = item
        r = A[key]
        put(ws, f"B{r}", label, border=True)
        if kind == "in":
            c = inp(ws, f"C{r}", value, fmt, wrap=isinstance(value, str) and len(str(value)) > 24, align="left" if isinstance(value, str) else "right")
        else:
            calc(ws, f"C{r}", value.format(**rel), fmt, bg=GREY)
        put(ws, f"D{r}", helptext.format(**rel) if helptext.startswith("=") else helptext, color="555555", italic=True, wrap=True)
        if isinstance(value, str) and len(value) > 24:
            ws.row_dimensions[r].height = 30
    add_list(ws, f"C{A['business_model']}", f"=Lists!$AH${LIST_TOP}:$AH${LIST_TOP + 12}")
    add_list(ws, f"C{A['scenario']}", f"=Lists!$AG${LIST_TOP}:$AG${LIST_TOP + 2}")
    add_list(ws, f"C{A['company_stage']}", f"=Lists!$AM${LIST_TOP}:$AM${LIST_TOP + 1}", "Startup = no history: the funnel numbers start from the benchmarks in the Lists tab.")

    # risks
    row += 1
    section(ws, row, "G. Risks and mitigation", last_col=4)
    row += 1
    head(ws, row, 2, ["Risk", "Impact", "Mitigation"])
    first_risk = row + 1
    for i, (risk, impact, mit) in enumerate(cfg["risks"]):
        r = first_risk + i
        inp(ws, f"B{r}", risk, wrap=True, align="left"); inp(ws, f"C{r}", impact, align="center"); inp(ws, f"D{r}", mit, wrap=True, align="left")
        ws.row_dimensions[r].height = 30
    add_list(ws, f"C{first_risk}:C{first_risk + 2}", f"=Lists!$AK${LIST_TOP}:$AK${LIST_TOP + 2}")
    row = first_risk + 4
    section(ws, row, "H. Sign-off", last_col=4)
    head(ws, row + 1, 2, ["Role", "Name", "Date and note"])
    for i, role in enumerate(["Prepared by (marketing)", "Reviewed by (finance)", "Approved by (CEO)"]):
        put(ws, f"B{row + 2 + i}", role, border=True); inp(ws, f"D{row + 2 + i}", "")
        if i == 0:
            calc(ws, f"C{row + 2 + i}", f'=IF(C{A["cmo_name"]}="","",C{A["cmo_name"]})')
        else:
            inp(ws, f"C{row + 2 + i}", "")
    ws.freeze_panes = "A4"
    return ws, {k: f"{q(S_BRIEF)}$C${v}" for k, v in A.items()}


# ================================================================ 2 KPIs
def build_kpis(wb, cfg, B, FR):
    ws = wb[S_KPI]
    title(ws, "2 · KPIs and targets", "One north star, then two or three KPIs per funnel stage. A KPI without a baseline, a source and an owner is a wish.")
    widths(ws, {"B": 16, "C": 34, "D": 58, "E": 14, "F": 14, "G": 11, "H": 18, "I": 24, "J": 16, "K": 14})
    head(ws, 4, 2, ["Stage", "KPI", "Definition (from Lists)", "Baseline (last year)", "Target (this year)", "Change", "Unit", "Source of truth", "Owner", "Review"], height=30)
    first, n = 5, 18
    for i in range(n):
        r = first + i
        k = cfg["kpis"][i] if i < len(cfg["kpis"]) else ("", "", None, None, "", "", "", "")
        nums = [v for v in (k[2], k[3]) if isinstance(v, (int, float))]
        numfmt = PCT if (k[4] == "%" or any(isinstance(v, float) and v < 1 for v in nums)) else ('#,##0' if (nums or k[2] is not None) else 'General')
        inp(ws, f"B{r}", k[0], align="left"); inp(ws, f"C{r}", k[1], align="left")
        calc(ws, f"D{r}", f'=IF(C{r}="","",IFERROR(INDEX(Lists!$AC${LIST_TOP}:$AC${KPI_END},MATCH(C{r},Lists!$AA${LIST_TOP}:$AA${KPI_END},0)),"Custom KPI: write the definition in Lists"))', wrap=True, bg=GREY)
        for col, v in (("E", k[2]), ("F", k[3])):
            if isinstance(v, str) and v.startswith("@"):  # linked to the CMO Brief (@key) or the Forecast year total (@fc:row)
                try:
                    f = f"={q(S_FC)}$O${FR[v[4:]]}" if v.startswith("@fc:") else f"={B[v[1:]]}"
                except KeyError:
                    raise SystemExit(f"Unknown KPI link '{v}'.")
                calc(ws, f"{col}{r}", f, PCT if k[4] == "%" else '#,##0')
            else:
                inp(ws, f"{col}{r}", v, numfmt)
        calc(ws, f"G{r}", f'=IF(OR(E{r}="",F{r}="",E{r}=0),"",F{r}/E{r}-1)', '+0.0%;-0.0%;0.0%', bg=GREY)
        inp(ws, f"H{r}", k[4], align="left"); inp(ws, f"I{r}", k[5], align="left"); inp(ws, f"J{r}", k[6], align="left"); inp(ws, f"K{r}", k[7], align="left")
        ws.row_dimensions[r].height = 28
    add_list(ws, f"B{first}:B{first + n - 1}", f"=Lists!$AL${LIST_TOP}:$AL${LIST_TOP + 8}")
    add_list(ws, f"C{first}:C{first + n - 1}", f"=Lists!$AA${LIST_TOP}:$AA${KPI_END}", "Pick a KPI. Add your own at the bottom of the KPI list in the Lists tab.")
    add_list(ws, f"K{first}:K{first + n - 1}", f"=Lists!$AI${LIST_TOP}:$AI${LIST_TOP + 2}")
    put(ws, f"B{first + n + 2}", "Black numbers in Baseline and Target are linked to the CMO Brief or the Forecast, so they move with the plan. Blue numbers are typed.", italic=True, color="555555")
    put(ws, f"B{first + n + 1}", "Rule: CAC and marketing % of revenue are outputs of this workbook. Set a target for them here, then read the result on the Summary. Never type them into the model.", italic=True, color="555555")
    ws.freeze_panes = "D5"
    return ws


# ================================================================ 3 Seasonality
SEAS_FIRST = 10


def build_seasonality(wb, cfg):
    ws = wb[S_SEAS]
    s = cfg["seasonality"]
    title(ws, "3 · Seasonality", "How demand moves through the year, and why. The index spreads the revenue target and any budget line set to \"Follow seasonality\".")
    widths(ws, {"B": 30, "C": 13, "D": 12, "E": 13, "F": 14, "G": 13, "H": 12, "I": 16, "J": 13, "K": 13, "L": 34, "M": 46})
    put(ws, "B4", "Method", border=True); inp(ws, "C4", s["method"], align="left")
    put(ws, "D4", "Driver-based = built from the factors below. From history = last year's monthly revenue. Flat = every month equal.", italic=True, color="555555")
    put(ws, "B5", "Selling days in a full month", border=True); inp(ws, "C5", s["base_days"], "0")
    put(ws, "D5", "Working or trading days in a normal month.", italic=True, color="555555")
    put(ws, "B6", "Activity floor", border=True); inp(ws, "C6", s["floor"], PCT)
    put(ws, "D6", "Share of demand that remains even with no selling days (online orders, renewals).", italic=True, color="555555")
    put(ws, "B7", "Slow-period drag", border=True); inp(ws, "C7", s["drag"], PCT)
    put(ws, "D7", "How far demand falls during a slow period. For food and retail, Ramadan is a lift: leave drag out and use the lift column.", italic=True, color="555555")
    add_list(ws, "C4", f"=Lists!$AJ${LIST_TOP}:$AJ${LIST_TOP + 2}")
    head(ws, 9, 2, ["Month", "Selling days", "Activity factor", "Demand intensity (0.5 to 2.0)", "Share of month in slow period", "Campaign or event lift", "Raw demand",
                    "Last year revenue (for From history)", "Seasonality index", "Share of year's demand", "Main factor (shown on Summary)", "Other factors and notes"], height=44)
    f, l = SEAS_FIRST, SEAS_FIRST + 11
    for i, m in enumerate(T.MONTHS):
        r = f + i
        d = s["months"][i]
        put(ws, f"B{r}", m, bold=True, border=True)
        inp(ws, f"C{r}", d["days"], "0"); inp(ws, f"E{r}", d["intensity"], IDX); inp(ws, f"F{r}", d["slow"], PCT); inp(ws, f"G{r}", d["lift"], PCT)
        calc(ws, f"D{r}", f"=$C$6+(1-$C$6)*MIN(1,IF($C$5=0,1,C{r}/$C$5))", IDX, bg=GREY)
        calc(ws, f"H{r}", f"=D{r}*E{r}*(1-F{r}*$C$7)*(1+G{r})", IDX, bg=GREY)
        inp(ws, f"I{r}", d.get("history"), MONEY)
        calc(ws, f"J{r}", f'=IF($C$4="Flat",1,IF($C$4="From history",IF(SUM($I${f}:$I${l})=0,1,I{r}/(SUM($I${f}:$I${l})/12)),IF(SUM($H${f}:$H${l})=0,1,H{r}/(SUM($H${f}:$H${l})/12))))', IDX, bold=True, bg=PINK)
        calc(ws, f"K{r}", f"=J{r}/12", PCT, bg=GREY)
        inp(ws, f"L{r}", d["factor"], wrap=True, align="left"); inp(ws, f"M{r}", d["notes"], wrap=True, align="left")
        ws.row_dimensions[r].height = 28
    put(ws, f"B{l + 1}", "Average / total", bold=True, border=True)
    calc(ws, f"J{l + 1}", f"=AVERAGE(J{f}:J{l})", IDX, bold=True)
    calc(ws, f"K{l + 1}", f"=SUM(K{f}:K{l})", PCT, bold=True)
    calc(ws, f"L{l + 1}", f'=IF(ABS(J{l + 1}-1)<0.001,"Check passed: the index averages 1.00","Check the inputs: the index must average 1.00")', bold=True)
    notes = [
        "How the driver-based index works",
        "Activity factor = floor + (1 − floor) × min(1, selling days ÷ selling days in a full month)",
        "Raw demand = activity × demand intensity × (1 − share of month in slow period × drag) × (1 + lift)",
        "Seasonality index = raw demand ÷ average raw demand, so the twelve months always average 1.00",
        "Best practice: with two or more years of clean history, start with \"From history\", then use the driver method to adjust for moving dates (Ramadan, Eid, school calendar).",
        "Dates in the worked example are approximate for 2027. Confirm the official calendar before you plan.",
    ]
    for i, t in enumerate(notes):
        put(ws, f"B{l + 3 + i}", t, bold=(i == 0), italic=(i > 0), color=BUR if i == 0 else "555555")
    ws.freeze_panes = f"C{SEAS_FIRST}"
    return ws


def season_ref(m):  # m = 1..12
    return f"{q(S_SEAS)}$J${SEAS_FIRST + m - 1}"


# ================================================================ 5 Budget Plan
P_FIRST = 7
PM = 15  # first month column (O)


def build_plan(wb, cfg, B):
    ws = wb[S_PLAN]
    title(ws, "5 · Budget plan", "One line per placement or cost. Pick the item from the dropdown in its funnel block, enter the annual budget, then choose phasing and flight months.")
    put(ws, "B3", "Blue cells are inputs. Channel, group, type, buying model and metric fill in by themselves. Leave start and end blank for a full-year line.", italic=True, color="555555")
    widths(ws, {"A": 22, "B": 50, "C": 26, "D": 24, "E": 17, "F": 20, "G": 30, "H": 32, "I": 14, "J": 14, "K": 18, "L": 9, "M": 9, "N": 17,
                "AA": 13, "AB": 9, "AC": 7, "AD": 7, "AE": 9})
    for m in range(12):
        ws.column_dimensions[L(PM + m)].width = 11
    put(ws, "N4", "Seasonality index", bold=True, align="right", color="555555")
    put(ws, "N5", "Month number", align="right", color="999999", size=8)
    for m in range(1, 13):
        col = L(PM + m - 1)
        calc(ws, f"{col}4", f"={season_ref(m)}", IDX, bg=PINK, align="center")
        put(ws, f"{col}5", m, color="999999", size=8, align="center")
    head(ws, 6, 1, ["Funnel stage or block", "Placement or item (dropdown)", "Channel or category", "Group", "Type", "Buying or cost model", "Metric to watch",
                    "Campaign or expected outcome", "Owner", "Annual budget", "Phasing", "Start", "End", "Check"] + T.MONTHS +
         ["Total", "Share", "From", "To", "Weight"], height=32)
    lines_by_block = {}
    for ln in cfg["lines"]:
        lines_by_block.setdefault(ln[0], []).append(ln)
    row = P_FIRST
    PB = {}
    mcols = [L(PM + m) for m in range(12)]

    def item_row(r, block, kind, ln=None, contingency=False):
        put(ws, f"A{r}", block, color="555555", border=True)
        if contingency:
            put(ws, f"B{r}", "Contingency reserve", border=True)
            put(ws, f"C{r}", "Reserve", border=True); put(ws, f"D{r}", "Contingency", border=True); put(ws, f"E{r}", "Contingency", border=True)
            put(ws, f"F{r}", "% of budget lines", border=True); put(ws, f"G{r}", "Reserve used", border=True)
            put(ws, f"H{r}", "Set the % in the CMO Brief", border=True, italic=True, color="555555"); put(ws, f"I{r}", "", border=True)
            put(ws, f"K{r}", "Even", border=True); put(ws, f"L{r}", "", border=True); put(ws, f"M{r}", "", border=True)
        else:
            inp(ws, f"B{r}", ln[1] if ln else "", align="left")
            calc(ws, f"C{r}", master_lookup("H", f"$B{r}")); calc(ws, f"D{r}", master_lookup("I", f"$B{r}"))
            calc(ws, f"E{r}", master_lookup("J", f"$B{r}")); calc(ws, f"F{r}", master_lookup("M", f"$B{r}")); calc(ws, f"G{r}", master_lookup("N", f"$B{r}"))
            inp(ws, f"H{r}", ln[2] if ln else "", align="left"); inp(ws, f"I{r}", ln[3] if ln else "", align="left")
            inp(ws, f"J{r}", ln[4] if ln else None, MONEY)
            inp(ws, f"K{r}", ln[5] if ln else "", align="left"); inp(ws, f"L{r}", ln[6] if ln else "", align="center"); inp(ws, f"M{r}", ln[7] if ln else "", align="center")
        calc(ws, f"N{r}", f'=IF(OR($J{r}="",$J{r}=0),"",IF($B{r}="","Pick an item",IF($AE{r}=0,"Check months","OK")))', align="center")
        for m in range(12):
            c = mcols[m]
            calc(ws, f"{c}{r}", f'=IF(OR($J{r}="",$J{r}=0,$AE{r}=0),0,$J{r}*({c}$5>=$AC{r})*({c}$5<=$AD{r})*IF($K{r}="Even",1,{c}$4)/$AE{r})', MONEY)
        calc(ws, f"AA{r}", f"=SUM({mcols[0]}{r}:{mcols[-1]}{r})", MONEY, bg=GREY)
        put(ws, f"AC{r}", f'=IF($L{r}="",1,IFERROR(MATCH($L{r},Lists!$AF${LIST_TOP}:$AF${LIST_TOP + 11},0),1))', color="999999", size=8, align="center")
        put(ws, f"AD{r}", f'=IF($M{r}="",12,IFERROR(MATCH($M{r},Lists!$AF${LIST_TOP}:$AF${LIST_TOP + 11},0),12))', color="999999", size=8, align="center")
        put(ws, f"AE{r}", f'=IF($AD{r}<$AC{r},0,IF($K{r}="Even",$AD{r}-$AC{r}+1,SUMPRODUCT(($O$5:$Z$5>=$AC{r})*($O$5:$Z$5<=$AD{r})*$O$4:$Z$4)))', color="999999", size=8, align="center", fmt=IDX)

    def band(r, label, bg, color=BLACK):
        for col in range(1, 29):
            c = ws[f"{L(col)}{r}"]
            c.fill = fill(bg); c.border = BOX
        put(ws, f"A{r}", label, bold=True, bg=bg, color=color, border=True)
        ws.row_dimensions[r].height = 20

    def sum_row(r, rows_or_range, bg, color=BLACK):
        for c in ["J"] + mcols + ["AA"]:
            if isinstance(rows_or_range, tuple):
                f = f"=SUM({c}{rows_or_range[0]}:{c}{rows_or_range[1]})"
            else:
                f = "=" + "+".join(f"{c}{x}" for x in rows_or_range)
            put(ws, f"{c}{r}", f, bold=True, fmt=MONEY, bg=bg, color=color, border=True)

    for name, n, kind in BLOCKS:
        if name == "Tools and platforms":
            wm_row = row
            row += 2
        band(row, name.upper() + ("" if kind == "stage" else "  (enabler)"), PINK)
        headr = row
        sum_row(headr, (row + 1, row + n), PINK)
        lst = lines_by_block.get(name, [])
        if len(lst) > n:
            raise SystemExit(f"Too many lines for block '{name}': {len(lst)} given, {n} rows available.")
        for i in range(n):
            item_row(row + 1 + i, name, kind, lst[i] if i < len(lst) else None)
        colref = STAGE_COL[name] if kind == "stage" else ENABLER_COL[name]
        end = STAGE_END if kind == "stage" else ENABLER_END
        add_list(ws, f"B{row + 1}:B{row + n}", f"=Lists!${colref}${LIST_TOP}:${colref}${end}",
                 f"{name}: pick from the list. To add your own, type it at the bottom of this list in the Lists tab.")
        PB[name] = {"head": headr, "first": row + 1, "last": row + n}
        row += n + 1
    # contingency
    cont = row
    item_row(cont, "Contingency", "enabler", contingency=True)
    put(ws, f"J{cont}", f"={B['contingency']}*({'+'.join('J' + str(PB[b[0]]['head']) for b in BLOCKS)})", fmt=MONEY, border=True)
    row += 2
    # totals
    stage_heads = [PB[s]["head"] for s in T.STAGES]
    enabler_heads = [PB[b[0]]["head"] for b in BLOCKS if b[2] == "enabler"] + [cont]
    band(wm_row, "WORKING MEDIA: funnel stages", DARK, WHITE); sum_row(wm_row, stage_heads, DARK, WHITE)
    en_row = row
    band(en_row, "ENABLERS: tools, people, content, research, contingency", DARK, WHITE); sum_row(en_row, enabler_heads, DARK, WHITE)
    tot = row + 1
    band(tot, "TOTAL MARKETING BUDGET", BUR, WHITE); sum_row(tot, [wm_row, en_row], BUR, WHITE)
    last_item = cont
    for r in range(P_FIRST, tot + 1):
        if r in (wm_row + 1, en_row - 1):
            continue
        is_band = r in [PB[b[0]]["head"] for b in BLOCKS] + [wm_row, en_row, tot]
        c = ws[f"AB{r}"]
        c.value = f"=IF($J${tot}=0,0,J{r}/$J${tot})"
        c.number_format = PCT
        c.font = font(bold=is_band, color=WHITE if r in (wm_row, en_row, tot) else BLACK)
        c.border = BOX
    add_list(ws, f"K{P_FIRST}:K{last_item - 1}", f"=Lists!$AE${LIST_TOP}:$AE${LIST_TOP + 1}", "Follow seasonality spreads the budget by the index. Even spreads it equally across the flight months.")
    add_list(ws, f"L{P_FIRST}:M{last_item - 1}", f"=Lists!$AF${LIST_TOP}:$AF${LIST_TOP + 11}", "Leave blank for the full year.")
    put(ws, f"A{tot + 2}", "Columns AC to AE are helpers for the phasing formulas. Do not edit them.", italic=True, color="999999", size=8)
    ws.freeze_panes = f"C{P_FIRST}"
    ws.sheet_view.showGridLines = False
    info = {"PB": PB, "wm": wm_row, "en": en_row, "tot": tot, "cont": cont, "first": P_FIRST, "last": last_item}
    return ws, info


def plan_cell(m, row):  # month 1..12 on the plan sheet
    return f"{q(S_PLAN)}{L(PM + m - 1)}{row}"


# ================================================================ 6 Forecast
def build_forecast(wb, B, P):
    ws = wb[S_FC]
    title(ws, "6 · Forecast", "Two views of the same year. Top-down: what the target requires. Bottom-up: what the Budget Plan can buy. The gap between them is the conversation with the CEO.")
    widths(ws, {"B": 54, "O": 14, "P": 64})
    for m in range(12):
        ws.column_dimensions[L(3 + m)].width = 11.5
    head(ws, 4, 2, ["Line"] + T.MONTHS + ["Year", "How it is calculated"])
    PB = P["PB"]
    R = {}
    mc = [L(3 + m) for m in range(12)]
    rows = [
        ("sec", "A. Demand"),
        ("index", "Seasonality index", lambda m, c: f"={season_ref(m)}", IDX, "avg", "From 3 Seasonality."),
        ("target", "Target revenue", lambda m, c: f"={B['revenue_target']}*{c}{{index}}/12", MONEY, "sum", "Annual target × index ÷ 12."),
        ("baseline", "Baseline revenue (without new acquisition)", lambda m, c: f"={B['baseline_revenue']}*{c}{{index}}/12", MONEY, "sum", "Annual baseline × index ÷ 12."),
        ("incr", "Incremental revenue needed", lambda m, c: f"=MAX(0,{c}{{target}}-{c}{{baseline}})", MONEY, "sum", "Target − baseline."),
        ("sec", "B. Top-down: what the target requires"),
        ("cust_need", "New customers needed", lambda m, c: f"=IF({B['revenue_per_customer']}=0,0,{c}{{incr}}/{B['revenue_per_customer']})", MONEY, "sum", "Incremental revenue ÷ net revenue per new customer."),
        ("leads_need", "Leads needed", lambda m, c: f"=IF({B['conv']}=0,0,{c}{{cust_need}}/{B['conv']})", MONEY, "sum", "Customers ÷ conversion rate in use."),
        ("paid_need", "Paid leads needed", lambda m, c: f"={c}{{leads_need}}*(1-{B['organic_share']})", MONEY, "sum", "Leads × (1 − organic share)."),
        ("s1_need", "Stage 1 spend required (awareness + consideration)", lambda m, c: f"={c}{{paid_need}}*{B['cost_per_lead']}", MONEY, "sum", "Paid leads × cost per paid lead."),
        ("s2_need", "Stage 2 spend required (conversion)", lambda m, c: f"={c}{{cust_need}}*{B['conversion_cost']}", MONEY, "sum", "New customers × conversion cost per customer."),
        ("wm_need", "Working media required", lambda m, c: f"={c}{{s1_need}}+{c}{{s2_need}}", MONEY, "sum", "Stage 1 + stage 2."),
        ("sec", "C. Bottom-up: what the Budget Plan buys"),
        ("s1_plan", "Planned stage 1 spend (awareness + consideration)", lambda m, c: f"={plan_cell(m, PB['Awareness']['head'])}+{plan_cell(m, PB['Consideration']['head'])}", MONEY, "sum", "From 5 Budget Plan."),
        ("s2_plan", "Planned stage 2 spend (conversion)", lambda m, c: f"={plan_cell(m, PB['Conversion']['head'])}", MONEY, "sum", "From 5 Budget Plan."),
        ("paid_buy", "Paid leads the plan buys", lambda m, c: f"=IF({B['cost_per_lead']}=0,0,$O{{s1_plan}}/{B['cost_per_lead']}*{c}{{index}}/12)", MONEY, "sum", "Year's planned stage 1 spend ÷ cost per paid lead, timed by the seasonality index: leads arrive with demand, not on the day the media runs."),
        ("leads_buy", "Total leads (paid + organic)", lambda m, c: f"=IF({B['organic_share']}>=1,0,{c}{{paid_buy}}/(1-{B['organic_share']}))", MONEY, "sum", "Paid leads ÷ (1 − organic share)."),
        ("cust_low", "New customers at low conversion", lambda m, c: f"={c}{{leads_buy}}*{B['conv_low']}", MONEY, "sum", "Total leads × low conversion rate."),
        ("cust_base", "New customers at base conversion", lambda m, c: f"={c}{{leads_buy}}*{B['conv_base']}", MONEY, "sum", "Total leads × base conversion rate."),
        ("cust_high", "New customers at high conversion", lambda m, c: f"={c}{{leads_buy}}*{B['conv_high']}", MONEY, "sum", "Total leads × high conversion rate."),
        ("cust", "New customers forecast (scenario in use)", lambda m, c: f'=IF({B["scenario"]}="Low",{c}{{cust_low}},IF({B["scenario"]}="High",{c}{{cust_high}},{c}{{cust_base}}))', MONEY, "sum", "The row above that matches the scenario in the CMO Brief."),
        ("rev_new", "Revenue from new customers", lambda m, c: f"={c}{{cust}}*{B['revenue_per_customer']}", MONEY, "sum", "New customers × net revenue per new customer."),
        ("rev", "Forecast revenue", lambda m, c: f"={c}{{baseline}}+{c}{{rev_new}}", MONEY, "sum", "Baseline + revenue from new customers."),
        ("sec", "D. The gap"),
        ("gap_rev", "Forecast revenue minus target", lambda m, c: f"=ROUND({c}{{rev}}-{c}{{target}},0)", MONEY, "sum", "Negative = the plan does not reach the target."),
        ("gap_s1", "Stage 1 spend: planned minus required", lambda m, c: f"=ROUND({c}{{s1_plan}}-{c}{{s1_need}},0)", MONEY, "sum", "Negative = not enough demand spend to hit the lead number."),
        ("gap_s2", "Stage 2 spend: planned minus required by the target", lambda m, c: f"=ROUND({c}{{s2_plan}}-{c}{{s2_need}},0)", MONEY, "sum", "Negative = not enough conversion budget for the customers the target needs."),
        ("gap_s2f", "Stage 2 spend: planned minus needed for forecast customers", lambda m, c: f"=ROUND({c}{{s2_plan}}-{c}{{cust}}*{B['conversion_cost']},0)", MONEY, "sum", "Negative = the plan buys more leads than its conversion budget can convert."),
        ("pct_target", "Forecast as % of target", lambda m, c: f"=IF({c}{{target}}=0,0,{c}{{rev}}/{c}{{target}})", PCT, "ratio:rev/target", "Forecast revenue ÷ target revenue."),
        ("capacity", "Capacity check", lambda m, c: f'=IF(OR({B["capacity_per_month"]}="",{B["capacity_per_month"]}=0),"No limit set",IF({c}{{cust}}>{B["capacity_per_month"]},"Over capacity","OK"))', None, "none", "Compares forecast new customers with the monthly capacity in the CMO Brief."),
        ("sec", "E. Spend and efficiency"),
        ("spend", "Total planned marketing spend", lambda m, c: f"={plan_cell(m, P['tot'])}", MONEY, "sum", "All blocks in 5 Budget Plan, including enablers and contingency."),
        ("pct_rev", "Marketing as % of forecast revenue", lambda m, c: f"=IF({c}{{rev}}=0,0,{c}{{spend}}/{c}{{rev}})", PCT, "ratio:spend/rev", "Total spend ÷ forecast revenue."),
        ("cac", "Blended CAC", lambda m, c: f"=IF({c}{{cust}}=0,0,({c}{{s1_plan}}+{c}{{s2_plan}})/{c}{{cust}})", MONEY, "cac", "Working media (stage 1 + stage 2) ÷ new customers. An output, never an input."),
        ("sec", "F. Promo codes and discounts"),
        ("promo", "Promo codes and discounts (from the Budget Plan)", lambda m, c: f'=SUMIF({q(S_PLAN)}$C${P["first"]}:$C${P["last"]},"Promotions",{q(S_PLAN)}${L(PM + m - 1)}${P["first"]}:${L(PM + m - 1)}${P["last"]})', MONEY, "sum", "Every Budget Plan line whose channel is Promotions."),
        ("promo_limit", "Promo limit for the month", lambda m, c: f"={c}{{rev}}*{B['promo_limit']}", MONEY, "sum", "Forecast revenue × the promo code limit in the CMO Brief."),
        ("promo_check", "Promo check", lambda m, c: f'=IF({B["promo_limit"]}=0,"No limit set",IF({c}{{promo}}>{c}{{promo_limit}},"Over limit","OK"))', None, "flag:Over limit", "Over limit = move the offer, shrink it, or raise the limit on purpose."),
        ("promo_pct", "Promo codes as % of forecast revenue", lambda m, c: f"=IF({c}{{rev}}=0,0,{c}{{promo}}/{c}{{rev}})", PCT, "ratio:promo/rev", "Promo cost ÷ forecast revenue."),
        ("rev_net", "Forecast revenue after promo codes", lambda m, c: f"={c}{{rev}}-{c}{{promo}}", MONEY, "sum", "Net sales if Finance books discounts against revenue. The discount is already a Budget Plan line: count it once."),
    ]
    row = 5
    for it in rows:
        if it[0] == "sec":
            row += 1
            R["sec_" + it[1][:1]] = row
            row += 1
        else:
            R[it[0]] = row
            row += 1
    for it in rows:
        if it[0] == "sec":
            section(ws, R["sec_" + it[1][:1]], it[1], last_col=16)
            continue
        key, label, fn, fmt, agg, note = it
        r = R[key]
        bold = key in ("target", "rev", "wm_need", "spend", "cust", "gap_rev")
        put(ws, f"B{r}", label, bold=bold, border=True)
        for m in range(1, 13):
            c = mc[m - 1]
            calc(ws, f"{c}{r}", fn(m, c).format(**R), fmt, bold=bold, align="center" if key in ("capacity", "promo_check") else None)
        if agg == "sum":
            calc(ws, f"O{r}", f"=SUM(C{r}:N{r})", fmt, bold=True, bg=GREY)
        elif agg == "avg":
            calc(ws, f"O{r}", f"=AVERAGE(C{r}:N{r})", fmt, bold=True, bg=GREY)
        elif agg.startswith("ratio:"):
            a, b = agg[6:].split("/")
            calc(ws, f"O{r}", f"=IF(O{R[b]}=0,0,O{R[a]}/O{R[b]})", fmt, bold=True, bg=GREY)
        elif agg == "cac":
            calc(ws, f"O{r}", f"=IF(O{R['cust']}=0,0,(O{R['s1_plan']}+O{R['s2_plan']})/O{R['cust']})", fmt, bold=True, bg=GREY)
        elif agg.startswith("flag:"):
            calc(ws, f"O{r}", f'=IF(COUNTIF(C{r}:N{r},"{agg[5:]}")>0,COUNTIF(C{r}:N{r},"{agg[5:]}")&" month(s) over","OK")', None, bold=True, bg=GREY, align="center")
        else:
            calc(ws, f"O{r}", f'=IF(COUNTIF(C{r}:N{r},"Over capacity")>0,COUNTIF(C{r}:N{r},"Over capacity")&" month(s) over","OK")', None, bold=True, bg=GREY, align="center")
        put(ws, f"P{r}", note, italic=True, color="555555")
    put(ws, f"B{row + 1}", "Timing note: this model books a customer in the month the lead is bought. If your sales cycle is longer than a month, read the monthly rows one cycle later; the yearly totals still hold.", italic=True, color="555555")
    ws.freeze_panes = "C5"
    return ws, R


# ================================================================ 7 Plan vs Actual
def build_pva(wb, B, FR):
    ws = wb[S_PVA]
    title(ws, "7 · Plan vs actual", "Enter actuals each month in the blue cells. When actual cost per lead or conversion drifts more than 15% from the brief, update the brief and re-read the Summary.")
    widths(ws, {"B": 50, "O": 15, "P": 40})
    for m in range(12):
        ws.column_dimensions[L(3 + m)].width = 11.5
    head(ws, 4, 2, ["Line"] + T.MONTHS + ["Year to date", "Reading"])
    fc = q(S_FC)
    mc = [L(3 + m) for m in range(12)]
    spec = [  # key, label, kind, formula(c), fmt
        ("spend_p", "Total spend: plan", "plan", lambda c: f"={fc}{c}{FR['spend']}", MONEY),
        ("spend_a", "Total spend: actual", "in", None, MONEY),
        ("spend_v", "Spend variance (actual − plan)", "var", ("spend_a", "spend_p"), MONEY),
        ("s1_p", "Stage 1 media (awareness + consideration): plan", "plan", lambda c: f"={fc}{c}{FR['s1_plan']}", MONEY),
        ("s1_a", "Stage 1 media: actual", "in", None, MONEY),
        ("leads_p", "Total leads: plan", "plan", lambda c: f"={fc}{c}{FR['leads_buy']}", MONEY),
        ("leads_a", "Total leads: actual", "in", None, MONEY),
        ("paid_a", "Paid leads: actual", "in", None, MONEY),
        ("cust_p", "New customers: plan", "plan", lambda c: f"={fc}{c}{FR['cust']}", MONEY),
        ("cust_a", "New customers: actual", "in", None, MONEY),
        ("rev_p", "Revenue: plan", "plan", lambda c: f"={fc}{c}{FR['rev']}", MONEY),
        ("rev_a", "Revenue: actual", "in", None, MONEY),
        ("rev_v", "Revenue variance (actual − plan)", "var", ("rev_a", "rev_p"), MONEY),
        ("gap", None, None, None, None),
        ("cpl_a", "Actual cost per paid lead", "ratio", ("s1_a", "paid_a"), MONEY),
        ("conv_a", "Actual lead to customer rate", "ratio", ("cust_a", "leads_a"), PCT),
        ("cps_a", "Actual total spend per new customer", "ratio", ("spend_a", "cust_a"), MONEY),
    ]
    R, row = {}, 5
    for s in spec:
        R[s[0]] = row
        row += 1
    for key, label, kind, f, fmt in spec:
        if kind is None:
            continue
        r = R[key]
        put(ws, f"B{r}", label, bold=kind in ("var", "ratio"), border=True)
        for c in mc:
            if kind == "plan":
                calc(ws, f"{c}{r}", f(c), fmt, bg=GREY)
            elif kind == "in":
                inp(ws, f"{c}{r}", None, fmt)
            elif kind == "var":
                a, p = R[f[0]], R[f[1]]
                calc(ws, f"{c}{r}", f'=IF({c}{a}="","",{c}{a}-{c}{p})', fmt)
            else:
                a, b = R[f[0]], R[f[1]]
                calc(ws, f"{c}{r}", f'=IF(OR({c}{a}="",{c}{b}="",{c}{b}=0),"",{c}{a}/{c}{b})', fmt)
        if kind == "plan":
            act = R[key[:-1] + "a"]
            calc(ws, f"O{r}", f'=SUMPRODUCT((C{act}:N{act}<>"")*C{r}:N{r})', fmt, bold=True, bg=GREY)
        elif kind == "in":
            calc(ws, f"O{r}", f"=SUM(C{r}:N{r})", fmt, bold=True, bg=GREY)
        elif kind == "var":
            calc(ws, f"O{r}", f"=O{R[f[0]]}-O{R[f[1]]}", fmt, bold=True, bg=GREY)
        else:
            calc(ws, f"O{r}", f'=IF(O{R[f[1]]}=0,"",O{R[f[0]]}/O{R[f[1]]})', fmt, bold=True, bg=GREY)
    put(ws, f"P{R['spend_p']}", "Year to date = plan for the months that have actuals.", italic=True, color="555555")
    calc(ws, f"P{R['cpl_a']}", f'=IF(O{R["cpl_a"]}="","Enter actuals",IF({B["cost_per_lead"]}=0,"Set cost per lead in the brief",IF(ABS(O{R["cpl_a"]}/{B["cost_per_lead"]}-1)>0.15,"Update cost per lead in the brief","Within 15% of the brief")))')
    calc(ws, f"P{R['conv_a']}", f'=IF(O{R["conv_a"]}="","Enter actuals",IF({B["conv"]}=0,"Set conversion in the brief",IF(ABS(O{R["conv_a"]}/{B["conv"]}-1)>0.15,"Update conversion in the brief","Within 15% of the brief")))')
    calc(ws, f"P{R['spend_v']}", f'=IF(O{R["spend_a"]}=0,"Enter actuals",IF(O{R["spend_p"]}=0,"",IF(ABS(O{R["spend_v"]}/O{R["spend_p"]})>0.1,"Pacing is off by more than 10%","Pacing within 10%")))')
    ws.freeze_panes = "C5"
    return ws


# ================================================================ 4 Funnel Map
def build_map(wb, P):
    ws = wb[S_MAP]
    title(ws, "4 · Funnel map", "Which channels and placements do which job. Read across the funnel, then pick the placements for each block in 5 Budget Plan.")
    ws.column_dimensions["B"].width = 22
    for i in range(5):
        ws.column_dimensions[L(3 + i)].width = 44
    head(ws, 4, 2, ["", *[f"{i + 1}. {s}" for i, s in enumerate(T.STAGES)]], height=24)

    def joined(code, typ):
        return "\n".join(p[0] for p in T.PLACEMENTS if p[4] == code and (p[3] == typ or (typ == T.DIG and p[3] == T.BOTH)))
    code_of = {v: k for k, v in T.STAGE_CODE.items()}
    rows = [
        ("Job of the stage", lambda s: T.STAGE_INFO[s]["job"], 44),
        ("Question the buyer asks", lambda s: T.STAGE_INFO[s]["question"], 30),
        ("KPIs to track", lambda s: T.STAGE_INFO[s]["kpis"], 58),
        ("Digital placements (main job)", lambda s: joined(code_of[s], T.DIG), None),
        ("Offline placements (main job)", lambda s: joined(code_of[s], T.OFF) or "None as a main job. See the dropdown for supporting placements.", None),
        ("Also useful here", lambda s: "\n".join(p[0] for p in T.PLACEMENTS if code_of[s] in p[5]), None),
        ("Tools that support it", lambda s: T.STAGE_INFO[s]["tools"], 44),
    ]
    r = 5
    for label, fn, height in rows:
        put(ws, f"B{r}", label, bold=True, bg=PINK, wrap=True, valign="top", border=True)
        mx = 1
        for i, s in enumerate(T.STAGES):
            text = fn(s)
            mx = max(mx, text.count("\n") + 1)
            put(ws, f"{L(3 + i)}{r}", text, wrap=True, valign="top", border=True)
        ws.row_dimensions[r].height = height or min(409, max(30, mx * 13.5))
        r += 1
    put(ws, f"B{r}", "Starting share of working media", bold=True, bg=PINK, wrap=True, border=True)
    put(ws, f"B{r + 1}", "Your planned share", bold=True, bg=PINK, wrap=True, border=True)
    put(ws, f"B{r + 2}", "Reading", bold=True, bg=PINK, wrap=True, border=True)
    for i, s in enumerate(T.STAGES):
        c = L(3 + i)
        lr = LIST_TOP + i
        calc(ws, f"{c}{r}", f'=TEXT(Lists!$D${lr},"0%")&" to "&TEXT(Lists!$E${lr},"0%")', align="center")
        calc(ws, f"{c}{r + 1}", f"=IF({q(S_PLAN)}$J${P['wm']}=0,0,{q(S_PLAN)}$J${P['PB'][s]['head']}/{q(S_PLAN)}$J${P['wm']})", PCT, bold=True, align="center")
        calc(ws, f"{c}{r + 2}", f'=IF({q(S_PLAN)}$J${P["wm"]}=0,"",IF({c}{r + 1}<Lists!$D${lr},"Below the starting range",IF({c}{r + 1}>Lists!$E${lr},"Above the starting range","In the starting range")))', align="center")
    for k in range(3):
        ws.row_dimensions[r + k].height = 22
    put(ws, f"B{r + 4}", "The starting ranges are a first sketch, not a rule. A new brand needs more awareness; a brand with strong demand and a leaky funnel needs more conversion and retention. Change the ranges in the Lists tab.", italic=True, color="555555")
    ws.freeze_panes = "C5"
    return ws, {"share_row": r + 1}


# ================================================================ Summary
def build_summary(wb, cfg, B, P, FR):
    ws = wb[S_SUM]
    title(ws, "Marketing budget and forecast")
    put(ws, "B2", f'=IF({B["company"]}="","Your company",{B["company"]})&IF({B["department"]}="",""," · "&{B["department"]})&IF({B["cmo_name"]}="",""," · "&{B["cmo_name"]})', bold=True, size=12, color=BUR)
    put(ws, "B3", f'={B["year"]}&" · "&{B["currency"]}&" · Scenario: "&{B["scenario"]}&" · Funnel numbers from: "&{B["source"]}', size=10, color="555555")
    put(ws, "B4", "Every figure on this page is calculated from the other tabs. New here? Open \"How to use\".", italic=True, color="999999", size=9)
    widths(ws, {"B": 46, "O": 14})
    for m in range(12):
        ws.column_dimensions[L(3 + m)].width = 12.5
    fc, pl = q(S_FC), q(S_PLAN)
    PB = P["PB"]

    def merge_note(r, formula_or_text):
        ws.merge_cells(f"F{r}:O{r}")
        put(ws, f"F{r}", formula_or_text, color="555555", italic=True, wrap=True)

    # ---- 1 growth
    r = 5
    section(ws, r, "1. Growth the company needs", last_col=15)
    head(ws, r + 1, 2, ["Measure", "Value"])
    ws.merge_cells(f"F{r + 1}:O{r + 1}"); put(ws, f"F{r + 1}", "How to read it", bold=True, color=WHITE, bg=BUR)
    g = [
        ("Revenue last year", f"={B['revenue_last_year']}", MONEY, "Net of VAT."),
        ("Revenue target", f"={B['revenue_target']}", MONEY, f'="The business is asking for "&TEXT({B["growth_pct"]},"0%")&" growth: "&TEXT({B["growth_abs"]},"#,##0")&" "&{B["currency"]}&" more than last year."'),
        ("Growth needed (%)", f"={B['growth_pct']}", PCT, "Target ÷ last year − 1."),
        ("Growth needed (amount)", f"={B['growth_abs']}", MONEY, "Target − last year."),
        ("Revenue expected without new acquisition", f"={B['baseline_revenue']}", MONEY, "Renewals, repeat orders and signed contracts."),
        ("Incremental revenue marketing must create", f"={B['incremental']}", MONEY, f'=TEXT(IF({B["revenue_target"]}=0,0,{B["incremental"]}/{B["revenue_target"]}),"0%")&" of the target has to come from new customers."'),
        ("New customers needed", f"={fc}O{FR['cust_need']}", MONEY, f'="At "&TEXT({B["revenue_per_customer"]},"#,##0")&" "&{B["currency"]}&" net revenue per new customer."'),
        ("Leads needed", f"={fc}O{FR['leads_need']}", MONEY, f'="At "&TEXT({B["conv"]},"0.0%")&" lead to customer conversion ("&{B["scenario"]}&" scenario)."'),
    ]
    S = {}
    for i, (label, f, fmt, note) in enumerate(g):
        rr = r + 2 + i
        put(ws, f"B{rr}", label, border=True)
        calc(ws, f"C{rr}", f, fmt, bold=True)
        merge_note(rr, note)
    # ---- 2 cost and result
    r = r + 2 + len(g) + 1
    section(ws, r, "2. What it costs and what it buys", last_col=15)
    head(ws, r + 1, 2, ["Measure", "Plan", "Limit or need", "Status"])
    ws.merge_cells(f"F{r + 1}:O{r + 1}"); put(ws, f"F{r + 1}", "How to read it", bold=True, color=WHITE, bg=BUR)
    tot, wm, en = f"{pl}$J${P['tot']}", f"{pl}$J${P['wm']}", f"{pl}$J${P['en']}"
    c0 = r + 2
    rows = [
        ("Total marketing budget", f"={tot}", MONEY, None, None, None, "Working media + enablers + contingency."),
        ("  of which working media (funnel stages)", f"={wm}", MONEY, f"=IF({tot}=0,0,{wm}/{tot})", PCT, None, "Share of the total that reaches an audience."),
        ("  of which enablers (tools, people, content, research)", f"={en}", MONEY, f"=IF({tot}=0,0,{en}/{tot})", PCT, None, "Share of the total that makes the media work."),
        ("Marketing as % of target revenue", f"=IF({B['revenue_target']}=0,0,{tot}/{B['revenue_target']})", PCT, f"={B['budget_ceiling']}", PCT,
         '=IF(D{r}=0,"No ceiling set",IF(C{r}>D{r},"Over ceiling","Within ceiling"))', "Limit = budget ceiling from the CMO Brief."),
        ("Stage 1 spend: awareness + consideration", f"={fc}O{FR['s1_plan']}", MONEY, f"={fc}O{FR['s1_need']}", MONEY,
         '=IF(D{r}=0,"",IF(C{r}>=D{r},"Covered","Short by "&TEXT(D{r}-C{r},"#,##0")))', "Need = paid leads needed × cost per paid lead."),
        ("Stage 2 spend: conversion", f"={fc}O{FR['s2_plan']}", MONEY, f"={fc}O{FR['s2_need']}", MONEY,
         '=IF(D{r}=0,"",IF(C{r}>=D{r},"Covered","Short by "&TEXT(D{r}-C{r},"#,##0")))', "Need = new customers needed × conversion cost per customer."),
        ("New customers", f"={fc}O{FR['cust']}", MONEY, f"={fc}O{FR['cust_need']}", MONEY,
         '=IF(D{r}=0,"",TEXT(C{r}/D{r},"0%")&" of need")', "Plan = what the budget buys. Need = what the target requires."),
        ("Forecast revenue", f"={fc}O{FR['rev']}", MONEY, f"={B['revenue_target']}", MONEY,
         '=IF(D{r}=0,"",IF(C{r}>=D{r},"Target covered",TEXT(C{r}/D{r},"0%")&" of target"))', '=IF(D{r}=0,"Fill the CMO Brief to see the forecast.",IF(C{r}>=D{r},"The plan reaches the target.","The plan is "&TEXT(D{r}-C{r},"#,##0")&" short. Add budget, improve conversion, or reset the target."))'),
        ("Blended CAC", f"={fc}O{FR['cac']}", MONEY, f"={B['breakeven_cac']}", MONEY,
         '=IF(OR(C{r}=0,D{r}=0),"",IF(C{r}>D{r},"Above breakeven","Below breakeven"))', "Working media ÷ new customers. Limit = breakeven CAC (year-one gross margin per customer)."),
        ("Blended CAC: this year vs last year", f"={fc}O{FR['cac']}", MONEY, f"={B['cac_ly']}", MONEY,
         '=IF(OR(C{r}=0,D{r}=0),"No history",TEXT(C{r}/D{r}-1,"+0%;-0%;0%")&" vs last year")', "Plan = this year's blended CAC. Second number = last year's CAC from the CMO Brief (working media ÷ new customers)."),
        ("Working media: plan vs cost at last year's CAC", f"={wm}", MONEY, f"={fc}O{FR['cust_need']}*{B['cac_ly']}", MONEY,
         '=IF(D{r}=0,"No history",IF(C{r}>=D{r},"Covered","Short by "&TEXT(D{r}-C{r},"#,##0")))', "Need = new customers needed × last year's CAC: what the growth costs if nothing gets more efficient."),
        ("Promo codes and discounts", f"={fc}O{FR['promo']}", MONEY, f"={fc}O{FR['promo_limit']}", MONEY,
         f'=IF({B["promo_limit"]}=0,"No limit set",{fc}O{FR["promo_check"]})', "Limit = promo code limit × forecast revenue, checked month by month in 6 Forecast."),
        ("Capacity", f"={fc}O{FR['capacity']}", None, None, None, None, "Months where forecast new customers exceed what the business can serve."),
    ]
    for i, (label, f, fmt, lim, lfmt, status, note) in enumerate(rows):
        rr = c0 + i
        S[label.strip()] = rr
        put(ws, f"B{rr}", label, border=True)
        calc(ws, f"C{rr}", f, fmt, bold=True, align="right")
        calc(ws, f"D{rr}", lim if lim else "", lfmt)
        calc(ws, f"E{rr}", status.format(r=rr) if status else "", bold=True, align="center")
        merge_note(rr, note.format(r=rr) if note.startswith("=") else note)
    ws.column_dimensions["E"].width = 16
    # ---- 3 month by month
    r = c0 + len(rows) + 1
    section(ws, r, "3. Month by month: demand, factors and spend", last_col=15)
    head(ws, r + 1, 2, ["", *T.MONTHS, "Year"])
    mrows = [
        ("Seasonality index", lambda m: f"={season_ref(m)}", IDX, "avg"),
        ("Share of year's demand", lambda m: f"={season_ref(m)}/12", PCT, "sum"),
        ("Main factor", lambda m: f'=IF({q(S_SEAS)}$L${SEAS_FIRST + m - 1}="","",{q(S_SEAS)}$L${SEAS_FIRST + m - 1})', None, "text"),
        ("Target revenue", lambda m: f"={fc}{L(2 + m)}{FR['target']}", MONEY, "sum"),
        ("Forecast revenue", lambda m: f"={fc}{L(2 + m)}{FR['rev']}", MONEY, "sum"),
        ("Spend: awareness", lambda m: f"={plan_cell(m, PB['Awareness']['head'])}", MONEY, "sum"),
        ("Spend: consideration", lambda m: f"={plan_cell(m, PB['Consideration']['head'])}", MONEY, "sum"),
        ("Spend: conversion", lambda m: f"={plan_cell(m, PB['Conversion']['head'])}", MONEY, "sum"),
        ("Spend: retention", lambda m: f"={plan_cell(m, PB['Retention']['head'])}", MONEY, "sum"),
        ("Spend: advocacy", lambda m: f"={plan_cell(m, PB['Advocacy']['head'])}", MONEY, "sum"),
        ("Spend: enablers", lambda m: f"={plan_cell(m, P['en'])}", MONEY, "sum"),
        ("Total spend", lambda m: f"={plan_cell(m, P['tot'])}", MONEY, "sum"),
        ("Share of year's spend", None, PCT, "sum"),
        ("New customers forecast", lambda m: f"={fc}{L(2 + m)}{FR['cust']}", MONEY, "sum"),
        ("Promo codes and discounts", lambda m: f"={fc}{L(2 + m)}{FR['promo']}", MONEY, "sum"),
        ("Promo limit", lambda m: f"={fc}{L(2 + m)}{FR['promo_limit']}", MONEY, "sum"),
        ("Forecast revenue after promo codes", lambda m: f"={fc}{L(2 + m)}{FR['rev_net']}", MONEY, "sum"),
    ]
    M = {}
    for i, (label, fn, fmt, agg) in enumerate(mrows):
        rr = r + 2 + i
        M[label] = rr
        strong = label in ("Seasonality index", "Total spend", "Forecast revenue")
        put(ws, f"B{rr}", label, bold=strong, border=True, bg=PINK if strong else None)
        for m in range(1, 13):
            c = L(2 + m)
            if label == "Share of year's spend":
                f = f"=IF($O${M['Total spend']}=0,0,{c}{M['Total spend']}/$O${M['Total spend']})"
            else:
                f = fn(m)
            cell = calc(ws, f"{c}{rr}", f, fmt, bold=strong, bg=PINK if strong else None, wrap=(agg == "text"), align="center" if agg == "text" else None)
            if agg == "text":
                cell.font = font(size=8)
        if agg == "sum":
            calc(ws, f"O{rr}", f"=SUM(C{rr}:N{rr})", fmt, bold=True, bg=GREY)
        elif agg == "avg":
            calc(ws, f"O{rr}", f"=AVERAGE(C{rr}:N{rr})", fmt, bold=True, bg=GREY)
        else:
            calc(ws, f"O{rr}", "", bg=GREY)
    ws.row_dimensions[M["Main factor"]].height = 50
    # ---- 4 where the money goes
    r = r + 2 + len(mrows) + 1
    section(ws, r, "4. Where the money goes", last_col=15)
    head(ws, r + 1, 2, ["By funnel stage", "Budget", "Share of working media", "Starting range", "Reading"], height=30)
    stage_first = r + 2
    for i, s in enumerate(T.STAGES):
        rr = stage_first + i
        lr = LIST_TOP + i
        put(ws, f"B{rr}", s, border=True)
        calc(ws, f"C{rr}", f"={pl}$J${PB[s]['head']}", MONEY, bold=True)
        calc(ws, f"D{rr}", f"=IF({wm}=0,0,C{rr}/{wm})", PCT)
        calc(ws, f"E{rr}", f'=TEXT(Lists!$D${lr},"0%")&" to "&TEXT(Lists!$E${lr},"0%")', align="center")
        calc(ws, f"F{rr}", f'=IF(C{rr}=0,"",IF(D{rr}<Lists!$D${lr},"Below range",IF(D{rr}>Lists!$E${lr},"Above range","In range")))', align="center")
    ws.column_dimensions["F"].width = 14
    r = stage_first + 6
    head(ws, r, 2, ["By type", "Budget", "Share of total"], height=20)
    type_first = r + 1
    types = [T.DIG, T.OFF, T.BOTH, "Tools", "People", "Content", "Research", "Contingency"]
    rng_t = f"{pl}$E${P['first']}:$E${P['last']}"
    rng_b = f"{pl}$J${P['first']}:$J${P['last']}"
    for i, t in enumerate(types):
        rr = type_first + i
        put(ws, f"B{rr}", {"Tools": "Tools and platforms", "People": "People and agencies", "Content": "Content and production", "Research": "Research and measurement"}.get(t, t + (" media" if t in (T.DIG, T.OFF, T.BOTH) else "")), border=True)
        calc(ws, f"C{rr}", f'=SUMIF({rng_t},"{t}",{rng_b})', MONEY, bold=True)
        calc(ws, f"D{rr}", f"=IF({tot}=0,0,C{rr}/{tot})", PCT)
    r = type_first + len(types) + 1
    head(ws, r, 2, ["By channel group (working media)", "Budget", "Share of working media"], height=30)
    grp_first = r + 1
    rng_g = f"{pl}$D${P['first']}:$D${P['last']}"
    groups = T.channel_groups()
    for i, gname in enumerate(groups):
        rr = grp_first + i
        put(ws, f"B{rr}", gname, border=True)
        calc(ws, f"C{rr}", f'=SUMIF({rng_g},"{gname}",{rng_b})', MONEY, bold=True)
        calc(ws, f"D{rr}", f"=IF({wm}=0,0,C{rr}/{wm})", PCT)
    # ---- 5 scenarios
    r = grp_first + len(groups) + 1
    section(ws, r, "5. Scenarios: same budget, three conversion rates", last_col=15)
    head(ws, r + 1, 2, ["Scenario", "Conversion rate", "New customers", "Forecast revenue", "% of target", "Blended CAC"], height=30)
    for i, (name, key, ck) in enumerate([("Low", "conv_low", "cust_low"), ("Base", "conv_base", "cust_base"), ("High", "conv_high", "cust_high")]):
        rr = r + 2 + i
        put(ws, f"B{rr}", name, bold=True, border=True)
        calc(ws, f"C{rr}", f"={B[key]}", PCT)
        calc(ws, f"D{rr}", f"={fc}O{FR[ck]}", MONEY)
        calc(ws, f"E{rr}", f"={fc}O{FR['baseline']}+D{rr}*{B['revenue_per_customer']}", MONEY, bold=True)
        calc(ws, f"F{rr}", f"=IF({B['revenue_target']}=0,0,E{rr}/{B['revenue_target']})", PCT)
        calc(ws, f"G{rr}", f"=IF(D{rr}=0,0,({fc}O{FR['s1_plan']}+{fc}O{FR['s2_plan']})/D{rr})", MONEY)
    ws.column_dimensions["G"].width = 13
    # ---- charts
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = "Planned spend by month and funnel stage"
    data = Reference(ws, min_col=2, max_col=14, min_row=M["Spend: awareness"], max_row=M["Spend: enablers"])
    ch.add_data(data, from_rows=True, titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=3, max_col=14, min_row=M["Seasonality index"] - 1))
    ch.height, ch.width = 7.5, 20
    ch.roundedCorners = False
    ch.legend.overlay = False
    ch.legend.position = "b"
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.number_format = "#,##0"
    for s, colour in zip(ch.series, ["3C0B1D", "6F1632", "C92F4E", "F3A7BC", "5C6B4A", "BFBFBF"]):
        s.graphicalProperties.solidFill = colour
        s.graphicalProperties.line.solidFill = colour
    ws.add_chart(ch, f"H{stage_first - 1}")
    lc = LineChart()
    lc.title = "Demand share vs spend share by month"
    for key, colour in (("Share of year's demand", "6F1632"), ("Share of year's spend", "5C6B4A")):
        lc.add_data(Reference(ws, min_col=2, max_col=14, min_row=M[key], max_row=M[key]), from_rows=True, titles_from_data=True)
        lc.series[-1].graphicalProperties.line.solidFill = colour
        lc.series[-1].graphicalProperties.line.width = 28000
    lc.set_categories(Reference(ws, min_col=3, max_col=14, min_row=M["Seasonality index"] - 1))
    lc.height, lc.width = 7.5, 20
    lc.roundedCorners = False
    lc.legend.overlay = False
    lc.legend.position = "b"
    lc.x_axis.delete = False; lc.y_axis.delete = False
    lc.y_axis.number_format = "0%"
    ws.add_chart(lc, f"H{stage_first + 15}")
    ws.freeze_panes = "C5"
    ws.sheet_properties.tabColor = BUR
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return ws


# ================================================================ How to use
def build_how(wb, example):
    ws = wb[S_HOW]
    title(ws, "How to use this workbook", "A target-first marketing budget and forecast. Start from the revenue the business needs, not from last year's spend.")
    widths(ws, {"B": 8, "C": 30, "D": 96})
    r = 4
    if example:
        ws.merge_cells(f"B{r}:D{r}")
        put(ws, f"B{r}", "This copy holds a worked example for a fictional company. Overwrite the blue cells with your own numbers, or clear them and start from zero.", bold=True, color=BUR, bg=PINK, wrap=True)
        ws.row_dimensions[r].height = 30
        r += 2
    section(ws, r, "The steps", last_col=4); r += 1
    head(ws, r, 2, ["Step", "Tab", "What to do"]); r += 1
    steps = [
        ("1", "1 CMO Brief", "Enter the company, department and CMO, then last year's revenue, the target and the baseline. Enter last year's spend, leads and customers: last year's CAC, cost per lead and conversion are calculated and become this year's starting numbers. No history? Set Company stage to Startup and the benchmarks in the Lists tab fill the funnel."),
        ("2", "2 KPIs", "Choose one north-star KPI and two or three per funnel stage. Give each a baseline, a target, a source of truth and an owner."),
        ("3", "3 Seasonality", "Choose a method. Enter selling days, demand intensity, slow periods and campaign lifts for each month, and write the main factor behind each month."),
        ("4", "4 Funnel Map", "Read which channels and placements do which job: awareness, consideration, conversion, retention, advocacy. Digital and offline are listed separately."),
        ("5", "5 Budget Plan", "In each funnel block, pick a placement from the dropdown and enter its annual budget. Choose phasing (follow seasonality or even) and the flight months. Then fill the enabler blocks: tools, people, content, research."),
        ("6", "6 Forecast", "Compare what the target requires (top-down) with what the plan buys (bottom-up). Close the gap by changing budget, mix or conversion, or by taking the gap back to the CEO."),
        ("7", "Summary", "Check the front page: growth needed, budget against the ceiling, month-by-month demand and spend, where the money goes, and three scenarios. This is the page to present."),
        ("8", "7 Plan vs Actual", "Each month, enter actual spend, leads, customers and revenue. When cost per lead or conversion drifts more than 15%, update the brief."),
    ]
    for s in steps:
        put(ws, f"B{r}", s[0], bold=True, align="center", border=True); put(ws, f"C{r}", s[1], bold=True, border=True); put(ws, f"D{r}", s[2], wrap=True, border=True)
        ws.row_dimensions[r].height = 42
        r += 1
    r += 1
    section(ws, r, "Colour legend", last_col=4); r += 1
    inp(ws, f"C{r}", "Blue text on yellow"); put(ws, f"D{r}", "Input. Type here.", border=True); r += 1
    calc(ws, f"C{r}", "Black text"); put(ws, f"D{r}", "Formula. Do not type over it.", border=True); r += 1
    calc(ws, f"C{r}", "Pink band", bg=PINK, bold=True); put(ws, f"D{r}", "Block header or key result.", border=True); r += 1
    calc(ws, f"C{r}", "Grey fill", bg=GREY); put(ws, f"D{r}", "Calculated total or check.", border=True); r += 2
    section(ws, r, "The rules behind the model", last_col=4); r += 1
    rules = [
        "Start from the target. Incremental revenue = target − baseline. The budget exists to buy that gap.",
        "Leads are the volume input. Customers are always an output: you cannot buy a customer, you buy a lead and some convert.",
        "Spend has two stages. Stage 1 (awareness + consideration) buys leads. Stage 2 (conversion) turns them into customers.",
        "CAC is calculated, never typed. Blended CAC = working media ÷ new customers.",
        "Split paid and organic leads. Raising the organic share is the cheapest way to lower blended cost per lead.",
        "Every revenue figure is net of VAT. Say so on any page you present.",
        "No typed number outside the blue cells. A hardcoded number inside the model is a defect.",
        "Reconcile top-down and bottom-up. The gap between them is the conversation with the CEO.",
        "Replace assumptions with actuals. After four weeks of data, cost per lead and conversion come from your own numbers.",
        "One file, one owner per input. Log every change below.",
    ]
    for i, t in enumerate(rules):
        put(ws, f"B{r}", str(i + 1), align="center", border=True); ws.merge_cells(f"C{r}:D{r}"); put(ws, f"C{r}", t, wrap=True, border=True)
        ws.row_dimensions[r].height = 20
        r += 1
    r += 1
    section(ws, r, "Words used", last_col=4); r += 1
    words = [
        ("Baseline", "Revenue that arrives without new acquisition: renewals, repeat orders, signed contracts."),
        ("Lead", "The first identified action. A registration, enquiry, trial, demo request or add to cart. Define it once in the brief."),
        ("Working media", "Money that reaches an audience: the five funnel blocks."),
        ("Enablers", "Money that makes the media work: tools, people, agencies, content, research, contingency."),
        ("Placement", "Where an ad or activity appears inside a channel. Meta is a channel; Reels is a placement."),
        ("Seasonality index", "A month's demand relative to the average month. 1.20 means 20% above average. The twelve months average 1.00."),
        ("Flight", "The months a line is live. Set with Start and End in the Budget Plan."),
    ]
    for w, d in words:
        put(ws, f"C{r}", w, bold=True, border=True); put(ws, f"D{r}", d, wrap=True, border=True)
        ws.row_dimensions[r].height = 28
        r += 1
    r += 1
    section(ws, r, "Change log", last_col=4); r += 1
    head(ws, r, 2, ["#", "Date and owner", "What changed and why"]); r += 1
    for i in range(6):
        put(ws, f"B{r}", str(i + 1), align="center", border=True); inp(ws, f"C{r}", ""); inp(ws, f"D{r}", "")
        r += 1
    r += 1
    put(ws, f"B{r}", "Built by Fatima Mahdi · fatimamahdi.com · Free to use with credit (CC BY-NC 4.0, own-business use permitted).", italic=True, color="555555")
    return ws


# ================================================================ build
def merge(base, over):
    out = copy.deepcopy(base)
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = merge(out[k], v)
        else:
            out[k] = v
    return out


def normalise(cfg):
    cfg["kpis"] = [tuple(k) for k in cfg.get("kpis", [])]
    lines = []
    for ln in cfg.get("lines", []):
        if isinstance(ln, dict):
            ln = (ln["block"], ln["item"], ln.get("outcome", ""), ln.get("owner", ""), ln.get("budget"),
                  ln.get("phasing", "Follow seasonality"), ln.get("start", ""), ln.get("end", ""))
        lines.append(tuple(ln))
    cfg["lines"] = lines
    cfg["risks"] = [tuple(x) for x in cfg.get("risks", [])][:3]
    while len(cfg["risks"]) < 3:
        cfg["risks"].append(("", "", ""))
    pr = list(cfg.get("priorities", []))[:3]
    cfg["priorities"] = pr + [""] * (3 - len(pr))
    if cfg.get("scenario_spread") is None:  # older briefs gave low and base rates instead of a spread
        lo, ba = cfg.get("conv_low"), cfg.get("conv_base")
        cfg["scenario_spread"] = round(1 - lo / ba, 4) if (lo and ba) else 0.25
    if cfg.get("company_stage") not in T.COMPANY_STAGES:
        cfg["company_stage"] = "Established"
    known = {b[0] for b in BLOCKS}
    for ln in cfg["lines"]:
        if ln[0] not in known:
            raise SystemExit(f"Unknown block '{ln[0]}'. Use one of: {', '.join(sorted(known))}")
    return cfg


def build(cfg, out, example=True):
    cfg = normalise(cfg)
    wb = Workbook()
    wb.active.title = S_SUM
    for name in (S_HOW, S_BRIEF, S_KPI, S_SEAS, S_MAP, S_PLAN, S_FC, S_PVA, S_LISTS):
        wb.create_sheet(name)
    build_how(wb, example)
    _, B = build_brief(wb, cfg)
    build_seasonality(wb, cfg)
    _, P = build_plan(wb, cfg, B)
    _, FR = build_forecast(wb, B, P)
    build_kpis(wb, cfg, B, FR)
    build_pva(wb, B, FR)
    build_lists(wb)
    build_map(wb, P)
    build_summary(wb, cfg, B, P, FR)
    colours = {S_HOW: "5C6B4A", S_BRIEF: ROSE, S_KPI: ROSE, S_SEAS: ROSE, S_MAP: "F3A7BC", S_PLAN: ROSE, S_FC: DARK, S_PVA: DARK, S_LISTS: "999999"}
    for name, col in colours.items():
        wb[name].sheet_properties.tabColor = col
    wb.active = 0
    wb.save(out)
    return out


def export_map(path):
    code_of = {v: k for k, v in T.STAGE_CODE.items()}
    lines = ["# Channel and placement map", "",
             "Which placements do which job in the funnel. Generated from `scripts/taxonomy.py`; the workbook dropdowns use the same list.", ""]
    for s in T.STAGES:
        info = T.STAGE_INFO[s]
        lines += [f"## {s}", "", f"**Job:** {info['job']}  ", f"**Buyer asks:** {info['question']}  ", f"**KPIs:** {info['kpis']}  ",
                  f"**Starting share of working media:** {int(info['low'] * 100)}% to {int(info['high'] * 100)}%", "",
                  "| Placement | Channel | Type | Buying model | Metric to watch |", "| --- | --- | --- | --- | --- |"]
        for p in T.PLACEMENTS:
            if p[4] == code_of[s]:
                lines.append(f"| {p[0]} | {p[1]} | {p[3]} | {p[6]} | {p[7]} |")
        also = [p[0] for p in T.PLACEMENTS if code_of[s] in p[5]]
        lines += ["", "Also useful here: " + "; ".join(also) + ".", ""]
    lines += ["## Enablers", ""]
    for block, typ, items, model, watch in T.ENABLER_BLOCKS:
        lines += [f"### {block}", ""] + [f"- {label}" for label, _ in items] + [""]
    Path(path).write_text("\n".join(lines), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", default="marketing-budget-forecast-toolkit.xlsx")
    ap.add_argument("--brief", help="JSON file with the CMO brief (see assets/brief.example.json)")
    ap.add_argument("--blank", action="store_true", help="empty template, no example data")
    ap.add_argument("--export-map", help="write the channel map as markdown and exit")
    ap.add_argument("--dump-example", help="write the worked example brief as JSON and exit")
    a = ap.parse_args()
    if a.export_map:
        export_map(a.export_map); print("wrote", a.export_map); return
    if a.dump_example:
        Path(a.dump_example).write_text(json.dumps(EXAMPLE, indent=2, ensure_ascii=False), encoding="utf-8"); print("wrote", a.dump_example); return
    if a.brief:
        cfg = merge(BLANK, json.loads(Path(a.brief).read_text(encoding="utf-8")))
        example = False
    elif a.blank:
        cfg, example = copy.deepcopy(BLANK), False
    else:
        cfg, example = copy.deepcopy(EXAMPLE), True
    print("wrote", build(cfg, a.out, example))


if __name__ == "__main__":
    main()
