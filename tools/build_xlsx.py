"""Build ai-value-model.xlsx from data/inputs.yaml with live Excel formulas.
Run: python3 tools/build_xlsx.py  (then tools/recalc.sh to store computed values)."""
import pathlib, yaml
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName

ROOT = pathlib.Path(__file__).resolve().parent.parent
D = yaml.safe_load(open(ROOT / "data" / "inputs.yaml"))
H = D["meta"]["horizon_months"]
SC = D["meta"]["scenarios"]                       # p, b, o
SCN = {"p": "Pessimistic", "b": "Base", "o": "Optimistic"}
SCCOL = {"p": "F", "b": "G", "o": "H"}            # scenario columns on Inputs
R0 = 6                                            # first month row on monthly sheets
RL = R0 + H - 1                                   # last month row

BOLD = Font(bold=True); TITLE = Font(bold=True, size=14); WARN = Font(bold=True, color="9C3D00")
FILL_IN = PatternFill("solid", fgColor="FFF4C2"); FILL_H = PatternFill("solid", fgColor="DDE7F0")
FILL_W = PatternFill("solid", fgColor="FBE3D6"); FILL_K = PatternFill("solid", fgColor="E2F0D9")
MONEY = '#,##0;[Red]-#,##0'; PCT = '0.0%'; NUM2 = '0.00'
BANNER = ("EXAMPLE DATA. Fictional company mess.systems (a software company that sells x, a SaaS product). "
          "All numbers are invented. Replace yellow cells with your own estimates and measurements.")

wb = Workbook()
def sheet(name, title, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = BANNER; ws["A2"].font = WARN; ws["A2"].fill = FILL_W
    ws.freeze_panes = "B6" if name not in ("README", "Inputs", "Results", "Sensitivity", "Measurement log") else None
    return ws

def hdr(ws, row, col, text, width=None):
    c = ws.cell(row=row, column=col, value=text); c.font = BOLD; c.fill = FILL_H
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if width: ws.column_dimensions[L(col)].width = width
    return c

# ---------------- README sheet ----------------
ws = sheet("README", "mess.systems AI value model: NPV and ROI of an AI initiative (" + D["meta"]["version"] + ")", first=True)
lines = [
 "What it is: a spreadsheet to estimate NPV, ROI and payback of an AI initiative (AI agents and assistants in software development and business processes) against the alternative 'without AI'.",
 "Methodology: see README.ru.md in the repository (https://github.com/mess-systems/ai-value-model). Formulas are live: change yellow cells on 'Inputs', everything else recalculates.",
 "Scenarios: Pessimistic, Base (best guess), Optimistic are computed side by side. Period: month. Horizon: %d months. Currency: %s." % (H, D["meta"]["currency"]),
 "Cash flow convention: end of month, discounted with a monthly rate derived from the annual rate (Excel NPV convention).",
 "",
 "Sheets:",
 "  Inputs - assumptions by scenario, units and sources (only place to type numbers).",
 "  Drivers - adoption ramp, token price index and AI ticket share by month.",
 "  Costs - AI costs by line item and month.",
 "  Benefits - freed capacity, support savings, extra margin by month.",
 "  Side effects - maintenance tax, incidents, attrition by month.",
 "  Cash flow - net cash flow, discounting, cumulative, payback flags; quarterly roll-up on the right.",
 "  Results - NPV, ROI, IRR, payback and break-even token price by scenario.",
 "  Sensitivity - NPV (Base) by token price and speed-up; by discount rate; by value conversion and maintenance tax.",
 "  Measurement log - what was measured, how, versus the model, and what changed in the model.",
 "",
 "Rules: measure the approach, not people. Do not use lines of code, PR counts or velocity as benefit. Do not trust self-reported speed-ups.",
 "License: CC BY 4.0 for text, workbook and data; Apache-2.0 for tools/. Attribution: mess.systems AI value model (https://github.com/mess-systems/ai-value-model), CC BY 4.0",
]
for i, t in enumerate(lines):
    ws.cell(row=4 + i, column=1, value=t)
ws.column_dimensions["A"].width = 140

# ---------------- Inputs ----------------
ws = sheet("Inputs", "Inputs: assumptions by scenario")
for col, (t, w) in enumerate([("ID", 22), ("Group", 12), ("Parameter", 52), ("Параметр (RU)", 52), ("Unit", 20),
                              ("Pessimistic", 13), ("Base", 13), ("Optimistic", 13), ("Source / note", 70)], 1):
    hdr(ws, 5, col, t, w)
ws["A3"] = "Yellow cells are inputs. Pessimistic/Optimistic are a range, not a promise: aim for about 90% confidence that reality falls inside."
ROW = {}
r = 6
for g in D["groups"]:
    ws.cell(row=r, column=1, value=g["label_en"] + " / " + g["label_ru"]).font = BOLD
    r += 1
    for it in [i for i in D["inputs"] if i["group"] == g["id"]]:
        ROW[it["id"]] = r
        vals = [it["id"], g["id"], it["en"], it["ru"], it["unit"], it["p"], it["b"], it["o"], it.get("note", "")]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            if 6 <= c <= 8:
                cell.fill = FILL_IN
                cell.number_format = (PCT if it["unit"] in ("share", "%/year") else NUM2 if it["unit"] in ("x", "FTE", "people/year")
                                      else ('#,##0.00' if abs(v) < 10 else '#,##0') if "USD" in it["unit"] else 'General')
        r += 1
    r += 1
ws.cell(row=r, column=1, value="Derived (formulas)").font = BOLD; r += 1
derived = [
 ("discount_rate_monthly", "Monthly discount rate", "Месячная ставка дисконтирования", "%/month",
  lambda s: "=(1+{0}{1})^(1/12)-1".format(SCCOL[s], ROW["discount_rate_annual"]), PCT),
 ("maint_fte_per_day", "FTE per maintenance day per year", "FTE на день сопровождения в год", "FTE",
  lambda s: "=1/12/{0}{1}".format(SCCOL[s], ROW["workdays_per_month"]), '0.00000'),
 ("freed_share_peak", "Freed share of engineering time at peak", "Доля высвобождённого времени на пике", "share",
  lambda s: "={c}{a}*{c}{s_}*(1-1/{c}{u})".format(c=SCCOL[s], a=ROW["adoption_max"], s_=ROW["affected_share"], u=ROW["speedup"]), PCT),
 ("team_speedup_peak", "Whole-team throughput multiplier at peak", "Множитель пропускной способности команды на пике", "x",
  lambda s: "=1/(1-{c}{f})".format(c=SCCOL[s], f=ROW["freed_share_peak"]), NUM2),
]
for i, (id_, en, ru, unit, f, fmt) in enumerate(derived):
    ROW[id_] = r
    for c, v in enumerate([id_, "derived", en, ru, unit], 1):
        ws.cell(row=r, column=c, value=v)
    for s in SC:
        cell = ws[SCCOL[s] + str(r)]; cell.value = f(s); cell.number_format = fmt
    r += 1
ws.cell(row=r + 1, column=1, value="Currency: " + D["meta"]["currency"] + ". Horizon: " + str(H) + " months (structure of the monthly sheets).")

def I(id_, s):
    return "Inputs!$%s$%d" % (SCCOL[s], ROW[id_])

def month_col(ws, title):
    hdr(ws, 5, 1, "Month", 8)
    hdr(ws, 5, 2, "Quarter", 8)
    for t in range(1, H + 1):
        ws.cell(row=R0 + t - 1, column=1, value=t)
        ws.cell(row=R0 + t - 1, column=2, value='="Q"&ROUNDUP(A%d/3,0)' % (R0 + t - 1))

def block(ws, start_col, s, names, formulas, fmts):
    """Write a scenario block. formulas: list of callables(row) -> formula string."""
    ws.cell(row=4, column=start_col, value=SCN[s]).font = BOLD
    cols = {}
    for k, (n, f, fmt) in enumerate(zip(names, formulas, fmts)):
        c = start_col + k
        hdr(ws, 5, c, n, 14)
        cols[n] = L(c)
    for t in range(1, H + 1):
        rr = R0 + t - 1
        for k, (n, f, fmt) in enumerate(zip(names, formulas, fmts)):
            cell = ws.cell(row=rr, column=start_col + k, value=f(rr, t, cols))
            cell.number_format = fmt
    return cols

# ---------------- Drivers ----------------
ws = sheet("Drivers", "Drivers by month")
month_col(ws, "Drivers")
DRV = {}
for k, s in enumerate(SC):
    names = ["Ramp", "Adoption", "Token price index", "AI ticket share"]
    f = [
        lambda rr, t, c, s=s: "=MIN(1,A%d/%s)" % (rr, I("ramp_months", s)),
        lambda rr, t, c, s=s: "=%s*%s%d" % (I("adoption_max", s), c["Ramp"], rr),
        lambda rr, t, c, s=s: "=(1+%s)^((A%d-1)/12)" % (I("token_price_trend", s), rr),
        lambda rr, t, c, s=s: "=%s*%s%d" % (I("deflection", s), c["Ramp"], rr),
    ]
    DRV[s] = block(ws, 3 + k * 5, s, names, f, [PCT, PCT, NUM2, PCT])

def DR(s, n, rr): return "Drivers!%s%d" % (DRV[s][n], rr)

# ---------------- Costs ----------------
ws = sheet("Costs", "Costs of the AI initiative by month (positive = money out)")
month_col(ws, "Costs")
COST = {}
cost_lines = [
 ("Tokens: dev agents", lambda rr, t, c, s: "=%s*%s*%s*%s" % (I("engineers", s), DR(s, "Adoption", rr), I("tokens_per_user", s), DR(s, "Token price index", rr))),
 ("Seats / licenses", lambda rr, t, c, s: "=%s*%s*%s" % (I("engineers", s), DR(s, "Adoption", rr), I("seat_price", s))),
 ("Tokens: support assistant", lambda rr, t, c, s: "=%s*%s*%s*%s" % (I("tickets", s), DR(s, "AI ticket share", rr), I("ai_cost_per_ticket", s), DR(s, "Token price index", rr))),
 ("Infrastructure", lambda rr, t, c, s: "=%s+IF(A%d=1,%s,0)" % (I("infra_monthly", s), rr, I("infra_one_time", s))),
 ("Implementation", lambda rr, t, c, s: "=IF(A%d<=3,%s/3,0)" % (rr, I("implementation", s))),
 ("Training", lambda rr, t, c, s: "=IF(A%d<=2,%s*%s/2,0)" % (rr, I("engineers", s), I("training_per_engineer", s))),
 ("Evals & observability", lambda rr, t, c, s: "=%s" % I("evals_observability", s)),
 ("Security & compliance", lambda rr, t, c, s: "=%s+IF(A%d=1,%s,0)" % (I("security_monthly", s), rr, I("security_one_time", s))),
 ("Platform operation (people)", lambda rr, t, c, s: "=%s*%s" % (I("ops_fte", s), I("cost_per_engineer", s))),
 ("Rollout productivity dip", lambda rr, t, c, s: "=IF(A%d<=%s,%s*%s*%s,0)" % (rr, I("dip_months", s), I("engineers", s), I("dip_share", s), I("cost_per_engineer", s))),
]
for k, s in enumerate(SC):
    names = [n for n, _ in cost_lines] + ["Total costs"]
    f = [lambda rr, t, c, fn=fn, s=s: fn(rr, t, c, s) for _, fn in cost_lines]
    f.append(lambda rr, t, c: "=SUM(%s%d:%s%d)" % (c[names[0]], rr, c[names[-2]], rr))
    COST[s] = block(ws, 3 + k * 12, s, names, f, [MONEY] * len(names))

# ---------------- Benefits ----------------
ws = sheet("Benefits", "Benefits by month (positive = money in or cost avoided)")
month_col(ws, "Benefits")
BEN = {}
for k, s in enumerate(SC):
    names = ["Freed capacity, FTE", "Freed capacity value", "Support: tickets resolved by AI", "Extra margin (proxy-checked)", "Total benefits"]
    f = [
        lambda rr, t, c, s=s: "=%s*%s*%s*(1-1/%s)" % (I("engineers", s), DR(s, "Adoption", rr), I("affected_share", s), I("speedup", s)),
        lambda rr, t, c, s=s: "=%s%d*%s*%s" % (c["Freed capacity, FTE"], rr, I("cost_per_engineer", s), I("value_conversion", s)),
        lambda rr, t, c, s=s: "=%s*%s*%s" % (I("tickets", s), DR(s, "AI ticket share", rr), I("cost_per_ticket", s)),
        lambda rr, t, c, s=s: "=IF(A%d>%s,%s,0)" % (rr, I("extra_margin_lag", s), I("extra_margin", s)),
        lambda rr, t, c: "=%s%d+%s%d+%s%d" % (c["Freed capacity value"], rr, c["Support: tickets resolved by AI"], rr, c["Extra margin (proxy-checked)"], rr),
    ]
    BEN[s] = block(ws, 3 + k * 6, s, names, f, [NUM2] + [MONEY] * 4)

# ---------------- Side effects ----------------
ws = sheet("Side effects", "Side effects by month (positive = extra cost)")
month_col(ws, "Side effects")
SIDE = {}
for k, s in enumerate(SC):
    names = ["AI-assisted output, dev-months", "Output stock, last 12 months", "Output stock, older",
             "Maintenance before tax, FTE", "Extra maintenance, FTE", "Maintenance tax cost",
             "Incidents & rework", "Attrition (burnout)", "Total side effects"]
    def recent(rr, t, c):
        if t == 1: return "=0"
        lo = max(R0, rr - 12)
        return "=SUM(%s%d:%s%d)" % (c[names[0]], lo, c[names[0]], rr - 1)
    def older(rr, t, c):
        if t <= 13: return "=0"
        return "=SUM(%s%d:%s%d)" % (c[names[0]], R0, c[names[0]], rr - 13)
    f = [
        lambda rr, t, c, s=s: "=%s*%s*%s*%s" % (I("engineers", s), DR(s, "Adoption", rr), I("affected_share", s), I("speedup", s)),
        recent, older,
        lambda rr, t, c, s=s: "=%s*(%s*%s%d+%s*%s%d)" % (I("maint_fte_per_day", s), I("maint_days_y1", s), c[names[1]], rr, I("maint_days_later", s), c[names[2]], rr),
        lambda rr, t, c, s=s: "=%s*%s%d" % (I("maint_tax", s), c[names[3]], rr),
        lambda rr, t, c, s=s: "=%s%d*%s" % (c[names[4]], rr, I("cost_per_engineer", s)),
        lambda rr, t, c, s=s: "=%s*%s/%s" % (I("incident_cost_delta", s), DR(s, "Adoption", rr), I("adoption_max", s)),
        lambda rr, t, c, s=s: "=%s/12*%s" % (I("extra_leavers", s), I("replacement_cost", s)),
        lambda rr, t, c: "=%s%d+%s%d+%s%d" % (c[names[5]], rr, c[names[6]], rr, c[names[7]], rr),
    ]
    SIDE[s] = block(ws, 3 + k * 10, s, names, f, [NUM2] * 5 + [MONEY] * 4)

# ---------------- Cash flow ----------------
ws = sheet("Cash flow", "Cash flow by month and quarter")
month_col(ws, "Cash flow")
CF = {}
for k, s in enumerate(SC):
    names = ["Costs", "Benefits", "Side effects", "Net cash flow", "Discount factor", "Discounted CF",
             "Cumulative CF", "Cumulative DCF", "Payback flag", "Disc. payback flag"]
    f = [
        lambda rr, t, c, s=s: "=Costs!%s%d" % (COST[s]["Total costs"], rr),
        lambda rr, t, c, s=s: "=Benefits!%s%d" % (BEN[s]["Total benefits"], rr),
        lambda rr, t, c, s=s: "='Side effects'!%s%d" % (SIDE[s]["Total side effects"], rr),
        lambda rr, t, c: "=%s%d-%s%d-%s%d" % (c["Benefits"], rr, c["Costs"], rr, c["Side effects"], rr),
        lambda rr, t, c, s=s: "=1/(1+%s)^A%d" % (I("discount_rate_monthly", s), rr),
        lambda rr, t, c: "=%s%d*%s%d" % (c["Net cash flow"], rr, c["Discount factor"], rr),
        lambda rr, t, c: ("=%s%d" % (c["Net cash flow"], rr)) if t == 1 else "=%s%d+%s%d" % (c["Cumulative CF"], rr - 1, c["Net cash flow"], rr),
        lambda rr, t, c: ("=%s%d" % (c["Discounted CF"], rr)) if t == 1 else "=%s%d+%s%d" % (c["Cumulative DCF"], rr - 1, c["Discounted CF"], rr),
        lambda rr, t, c: ('=IF(%s%d>=0,A%d,"")' % (c["Cumulative CF"], rr, rr)) if t == 1 else '=IF(AND(%s%d>=0,%s%d<0),A%d,"")' % (c["Cumulative CF"], rr, c["Cumulative CF"], rr - 1, rr),
        lambda rr, t, c: ('=IF(%s%d>=0,A%d,"")' % (c["Cumulative DCF"], rr, rr)) if t == 1 else '=IF(AND(%s%d>=0,%s%d<0),A%d,"")' % (c["Cumulative DCF"], rr, c["Cumulative DCF"], rr - 1, rr),
    ]
    CF[s] = block(ws, 3 + k * 11, s, names, f, [MONEY] * 4 + ['0.0000'] + [MONEY] * 3 + ['0', '0'])
qc = 3 + 3 * 11 + 1
ws.cell(row=4, column=qc, value="Quarterly roll-up").font = BOLD
hdr(ws, 5, qc, "Quarter", 9)
QCOL = {}
for k, s in enumerate(SC):
    hdr(ws, 5, qc + 1 + 2 * k, SCN[s] + ": net CF", 14); hdr(ws, 5, qc + 2 + 2 * k, SCN[s] + ": discounted", 14)
    QCOL[s] = (L(qc + 1 + 2 * k), L(qc + 2 + 2 * k))
for q in range(1, H // 3 + 1):
    rr = R0 + q - 1
    ws.cell(row=rr, column=qc, value="Q%d" % q)
    for s in SC:
        for j, n in enumerate(["Net cash flow", "Discounted CF"]):
            cell = ws["%s%d" % (QCOL[s][j], rr)]
            cell.value = "=SUMIF($B$%d:$B$%d,%s%d,%s$%d:%s$%d)" % (R0, RL, L(qc), rr, CF[s][n], R0, CF[s][n], RL)
            cell.number_format = MONEY
def CFR(s, n): return "'Cash flow'!%s%d:%s%d" % (CF[s][n], R0, CF[s][n], RL)

# ---------------- Results ----------------
ws = sheet("Results", "Results by scenario")
hdr(ws, 5, 1, "Metric", 46); hdr(ws, 5, 2, "Метрика (RU)", 46)
for k, s in enumerate(SC): hdr(ws, 5, 3 + k, SCN[s], 16)
hdr(ws, 5, 6, "Formula / note", 70)
RES = {}
def rng(sheetname, cols, s, n): return "'%s'!%s%d:%s%d" % (sheetname, cols[s][n], R0, cols[s][n], RL)
metrics = [
 ("npv", "NPV", "Чистая приведённая стоимость (NPV)", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), CFR(s, "Net cash flow")), MONEY, "NPV(monthly rate, net cash flow months 1..N); end-of-month convention"),
 ("npv_check", "NPV check (sum of discounted CF)", "Проверка NPV (сумма дисконтированных потоков)", lambda s: "=SUM(%s)" % CFR(s, "Discounted CF"), MONEY, "Must equal NPV"),
 ("pv_costs", "PV of costs", "Приведённые затраты", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), CFR(s, "Costs")), MONEY, ""),
 ("pv_benefits", "PV of benefits", "Приведённые выгоды", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), CFR(s, "Benefits")), MONEY, ""),
 ("pv_side", "PV of side effects", "Приведённые побочные эффекты", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), CFR(s, "Side effects")), MONEY, "Negative = AI reduces maintenance cost"),
 ("npv_no_side", "NPV if side effects are ignored", "NPV без учёта побочных эффектов", lambda s: "={c}{n}+{c}{p}".format(c=L(3 + SC.index(s)), n="%d", p="%d"), MONEY, "Shows how much the side effects change the answer"),
 ("roi", "ROI = NPV / PV of costs", "ROI = NPV / приведённые затраты", lambda s: "={c}{n}/{c}{p}", PCT, "Return per dollar of AI costs, after side effects, in present value"),
 ("irr", "IRR, annualized", "IRR, годовая", lambda s: '=IFERROR((1+IRR(%s,0.01))^12-1,"n/a")' % CFR(s, "Net cash flow"), PCT, "n/a when cash flow never turns positive"),
 ("payback", "Payback month (undiscounted)", "Месяц окупаемости (без дисконта)", lambda s: '=IF(COUNT(%s)=0,"not in horizon",MIN(%s))' % (CFR(s, "Payback flag"), CFR(s, "Payback flag")), '0', "First month when cumulative cash flow becomes >= 0"),
 ("disc_payback", "Discounted payback month", "Месяц окупаемости (с дисконтом)", lambda s: '=IF(COUNT(%s)=0,"not in horizon",MIN(%s))' % (CFR(s, "Disc. payback flag"), CFR(s, "Disc. payback flag")), '0', ""),
 ("cum_end", "Cumulative cash flow at horizon end", "Накопленный поток на конец горизонта", lambda s: "='Cash flow'!%s%d" % (CF[s]["Cumulative CF"], RL), MONEY, "If payback exists but this is negative, the maintenance tax overtook the gain"),
 ("pv_tokens", "PV of token spend (dev + support)", "Приведённые расходы на токены", lambda s: "=NPV(%s,%s)+NPV(%s,%s)" % (I("discount_rate_monthly", s), rng("Costs", COST, s, "Tokens: dev agents"), I("discount_rate_monthly", s), rng("Costs", COST, s, "Tokens: support assistant")), MONEY, ""),
 ("breakeven_token", "Break-even token price multiplier", "Множитель цены токенов, при котором NPV = 0", lambda s: '=IF({c}{t}=0,"n/a",1+{c}{n}/{c}{t})', NUM2, "Token prices can rise this many times before NPV hits zero (below 1: prices must fall; below 0: NPV stays negative even with free tokens)"),
 ("pv_capacity", "PV of freed capacity value", "Приведённая ценность высвобождённой ёмкости", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), rng("Benefits", BEN, s, "Freed capacity value")), MONEY, "Used by Sensitivity"),
 ("pv_maint", "PV of maintenance tax", "Приведённый налог на сопровождение", lambda s: "=NPV(%s,%s)" % (I("discount_rate_monthly", s), rng("Side effects", SIDE, s, "Maintenance tax cost")), MONEY, "Used by Sensitivity"),
 ("pv_maint_unit", "PV of maintenance before tax (cost of all maintenance of AI-assisted output)", "Приведённая стоимость сопровождения результата с AI до налога", lambda s: "=NPV(%s,%s)*%s" % (I("discount_rate_monthly", s), rng("Side effects", SIDE, s, "Maintenance before tax, FTE"), I("cost_per_engineer", s)), MONEY, "PV of maintenance tax = maintenance tax x this"),
 ("tokens_total", "Total token spend, undiscounted", "Расходы на токены за горизонт, без дисконта", lambda s: "=SUM(%s)+SUM(%s)" % (rng("Costs", COST, s, "Tokens: dev agents"), rng("Costs", COST, s, "Tokens: support assistant")), MONEY, ""),
 ("freed_fte_peak", "Freed capacity at peak, FTE", "Высвобождённая ёмкость на пике, FTE", lambda s: "=MAX(%s)" % rng("Benefits", BEN, s, "Freed capacity, FTE"), NUM2, ""),
 ("maint_fte_end", "Extra maintenance at horizon end, FTE", "Доп. сопровождение на конец горизонта, FTE", lambda s: "='Side effects'!%s%d" % (SIDE[s]["Extra maintenance, FTE"], RL), NUM2, "Compare with freed capacity"),
]
r = 6
for key, *_ in metrics: RES[key] = r; r += 1
for key, en, ru, f, fmt, note in metrics:
    rr = RES[key]
    ws.cell(row=rr, column=1, value=en); ws.cell(row=rr, column=2, value=ru); ws.cell(row=rr, column=6, value=note)
    for k, s in enumerate(SC):
        c = L(3 + k)
        v = f(s)
        if key == "npv_no_side": v = "=%s%d+%s%d" % (c, RES["npv"], c, RES["pv_side"])
        if key == "roi": v = "=%s%d/%s%d" % (c, RES["npv"], c, RES["pv_costs"])
        if key == "breakeven_token": v = '=IF(%s%d=0,"n/a",1+%s%d/%s%d)' % (c, RES["pv_tokens"], c, RES["npv"], c, RES["pv_tokens"])
        cell = ws.cell(row=rr, column=3 + k, value=v); cell.number_format = fmt
        if key in ("npv", "roi", "payback"): cell.fill = FILL_K; cell.font = BOLD
def RS(key, s): return "Results!$%s$%d" % (L(3 + SC.index(s)), RES[key])

# ---------------- Sensitivity ----------------
ws = sheet("Sensitivity", "Sensitivity (exact for this model, derived from linear components)")
ws.column_dimensions["A"].width = 34
for c in range(2, 10): ws.column_dimensions[L(c)].width = 14
ws["A4"] = "Table 1. NPV, Base scenario: token price multiplier (rows) x measured speed multiplier on affected work (columns)."; ws["A4"].font = BOLD
hdr(ws, 5, 1, "Token price x / speed-up x")
speeds = [1.0, 1.1, 1.2, 1.4, 1.6, 2.0]
prices = [0.5, 0.75, 1.0, 1.5, 2.0, 3.0]
b = "b"
for j, u in enumerate(speeds):
    c = ws.cell(row=5, column=2 + j, value=u); c.font = BOLD; c.fill = FILL_IN; c.number_format = NUM2
for i, p in enumerate(prices):
    rr = 6 + i
    c = ws.cell(row=rr, column=1, value=p); c.font = BOLD; c.fill = FILL_IN; c.number_format = NUM2
    for j in range(len(speeds)):
        col = L(2 + j)
        f = ("={npv}-($A{r}-1)*{tok}+IFERROR({cap}*((1-1/{col}$5)/(1-1/{u})-1),0)-{mt}*({col}$5/{u}-1)").format(
            npv=RS("npv", b), r=rr, tok=RS("pv_tokens", b), cap=RS("pv_capacity", b), col=col, u=I("speedup", b), mt=RS("pv_maint", b))
        cell = ws.cell(row=rr, column=2 + j, value=f); cell.number_format = MONEY
ws["A13"] = "Capacity value scales with (1 - 1/speed-up); maintenance of AI-assisted output scales with speed-up; token spend scales with price. If Base speed-up is 1.0 the capacity term is set to 0."
t2 = 15
ws["A%d" % t2] = "Table 2. NPV by annual discount rate, all scenarios."; ws["A%d" % t2].font = BOLD
hdr(ws, t2 + 1, 1, "Annual discount rate")
for k, s in enumerate(SC): hdr(ws, t2 + 1, 2 + k, SCN[s])
for i, rate in enumerate([0.08, 0.10, 0.12, 0.15, 0.20, 0.25]):
    rr = t2 + 2 + i
    c = ws.cell(row=rr, column=1, value=rate); c.number_format = PCT; c.fill = FILL_IN
    for k, s in enumerate(SC):
        cell = ws.cell(row=rr, column=2 + k, value="=NPV((1+$A%d)^(1/12)-1,%s)" % (rr, CFR(s, "Net cash flow"))); cell.number_format = MONEY
t3 = t2 + 10
ws["A%d" % t3] = "Table 3. NPV, Base scenario: value conversion share (how much freed capacity becomes valuable work)."; ws["A%d" % t3].font = BOLD
hdr(ws, t3 + 1, 1, "Value conversion"); hdr(ws, t3 + 1, 2, "NPV (Base)")
for i, v in enumerate([0.2, 0.3, 0.4, 0.5, 0.6, 0.8, 1.0]):
    rr = t3 + 2 + i
    c = ws.cell(row=rr, column=1, value=v); c.number_format = PCT; c.fill = FILL_IN
    cell = ws.cell(row=rr, column=2, value="=%s+%s*($A%d/%s-1)" % (RS("npv", b), RS("pv_capacity", b), rr, I("value_conversion", b))); cell.number_format = MONEY
t4 = t3 + 11
ws["A%d" % t4] = "Table 4. NPV, Base scenario: maintenance tax (extra maintenance of AI-assisted output vs usual)."; ws["A%d" % t4].font = BOLD
hdr(ws, t4 + 1, 1, "Maintenance tax"); hdr(ws, t4 + 1, 2, "NPV (Base)")
for i, x in enumerate([-0.2, -0.1, 0.0, 0.05, 0.1, 0.2, 0.3, 0.5, 1.0]):
    rr = t4 + 2 + i
    c = ws.cell(row=rr, column=1, value=x); c.number_format = PCT; c.fill = FILL_IN
    cell = ws.cell(row=rr, column=2, value="=%s-($A%d-%s)*%s" % (RS("npv", b), rr, I("maint_tax", b), RS("pv_maint_unit", b))); cell.number_format = MONEY
SENS = dict(t1=(6, 2, len(prices), len(speeds)), t2=t2 + 2, t3=t3 + 2, t4=t4 + 2)

# ---------------- Measurement log ----------------
ws = sheet("Measurement log", "Measurement log: what we measured and how the model changed")
cols = [("Date", 12), ("Metric", 34), ("Input ID", 20), ("Method", 46), ("Model value (Base)", 14), ("Measured", 12),
        ("Measured / model - 1", 14), ("Source", 30), ("Decision / model update", 50)]
for c, (t, w) in enumerate(cols, 1): hdr(ws, 5, c, t, w)
ws["A3"] = "Example rows below are invented. Measure the approach, never rate teams or people. Stop measuring once the decision is made."
log = [
 ("2027-04-30", "Speed multiplier on affected work", "speedup", "Randomized within-subject trial: estimate first, then random AI / no-AI assignment, 8 weeks, 120 tasks, analysed with a statistician", 1.18, "Trial report (internal)", "Lower than Base 1.4: move Base to 1.2, keep range; re-run Sensitivity"),
 ("2027-04-30", "Token spend per active engineer, USD/month", "tokens_per_user", "AI gateway usage export divided by active users; look at the top 10% separately", 640, "Gateway billing export", "Above Base: check top users and agent loops before changing the model"),
 ("2027-04-30", "Tickets resolved by AI without a human", "deflection", "Support system: tickets closed by assistant and not reopened within 7 days", 0.11, "Support system report", "Below Base: keep Base, review in 3 months"),
 ("2027-04-30", "Peak adoption", "adoption_max", "Share of engineers with at least 8 active days in the month", 0.72, "Gateway usage export", "Close to Base, no change"),
 ("2027-04-30", "Extra incident and rework cost, USD/month", "incident_cost_delta", "Change failure rate and incident hours vs 6 months before rollout, valued at cost per engineer", 3500, "Incident log, DORA metrics", "Above Base: raise Base to 3500"),
 ("2027-06-30", "Maintenance tax", "maint_tax", "Value-add percentage tracked twice a week by managers, plus churn on value-add vs maintenance commits", 0.12, "Monthly value-add review", "Trend needs 3-6 months; do not change the model yet"),
]
for i, (d, m, id_, meth, meas, src, dec) in enumerate(log):
    rr = 6 + i
    vals = [d, m, id_, meth, "=INDEX(Inputs!$G:$G,MATCH(C%d,Inputs!$A:$A,0))" % rr, meas, "=IFERROR(F%d/E%d-1,\"\")" % (rr, rr), src, dec]
    for c, v in enumerate(vals, 1):
        cell = ws.cell(row=rr, column=c, value=v); cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws["G%d" % rr].number_format = PCT
    ws["F%d" % rr].fill = FILL_IN

wb.calculation.fullCalcOnLoad = True
out = ROOT / "ai-value-model.xlsx"
wb.save(out)
import json
json.dump(dict(ROW=ROW, RES=RES, R0=R0, RL=RL, CF={s: CF[s] for s in SC}, COST={s: COST[s] for s in SC},
               BEN={s: BEN[s] for s in SC}, SIDE={s: SIDE[s] for s in SC}, QCOL=QCOL, qc=qc, SENS=SENS,
               speeds=speeds, prices=prices), open(ROOT / "tools" / "layout.json", "w"), indent=1)
print("written", out)
