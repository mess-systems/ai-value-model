"""Live schedules in the same p/b/o layout and colours as the main workbook."""
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

from economics import LEVERS, MONTHS, OPTIONS, SCENARIOS, TASKS

NAVY = "183750"
BLUE = "DDE7F0"
GREEN = "E2F0D9"
YELLOW = "FFF4C2"
COUNT = '#,##0;[Red](#,##0);0'
MONEY = '"$"#,##0;[Red]("$"#,##0);"-"'
CENTS = '"$"#,##0.00;[Red]("$"#,##0.00);"-"'
UNIT = '"$"0.0000;[Red]("$"0.0000);"-"'
PCT = '0.0%;[Red](0.0%);0.0%'
DEC = '0.0000'
BOUND = '#,##0.00'
SC_COL = dict(zip(SCENARIOS, "CDE"))
WORK = {"p": 7, "b": 29, "o": 51}
CASH = {s: 8 + i * (MONTHS + 3) for i, s in enumerate(SCENARIOS)}
RESULT = {"b": 7, "p": 24, "o": 41}
FIRST = {"API": 13, "GPU": 17, "Hybrid": 21}
SENS = [(key, factor) for key in LEVERS for factor in (0.8, 1.2)]


def put(ws, r, c, value, fmt=None, fill=None, bold=False, colour=None, align=None):
    cell = ws.cell(r, c, value)
    if not colour:
        link = cell.data_type == "f" and "!" in value and ws.title != "Results"
        colour = "08734D" if link else "101820"
    cell.font = Font(name="Calibri", size=10, bold=bold, color=colour)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal=align or ("right" if fmt else "left"), vertical="center")
    return cell


def header(ws, r, labels, start=2):
    for i, label in enumerate(labels, start):
        cell = put(ws, r, i, label, fill=BLUE, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[r].height = 32


def band(ws, r, text, end):
    put(ws, r, 1, "x", colour="B4C5D2")
    for i in range(2, end + 1):
        put(ws, r, i, text if i == 2 else None, fill=NAVY, colour="FFFFFF", bold=True)
    ws.row_dimensions[r].height = 19


def sheet(wb, name, title, widths, freeze=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = freeze
    ws.sheet_format.defaultRowHeight = 16
    for i, width in enumerate([2, *widths], 1):
        ws.column_dimensions[col(i)].width = width
    ws.row_dimensions[1].height = ws.row_dimensions[4].height = 6
    ws.row_dimensions[2].height = 24
    put(ws, 2, 2, title).font = Font(name="Calibri", bold=True, size=14, color=NAVY)
    for i in range(2, len(widths) + 2):
        ws.cell(2, i).border = Border(bottom=Side(style="thin", color="A7BECE"))
    put(ws, 3, 2, name, colour=NAVY)
    put(ws, 3, 3, wb.properties.description, colour="914400", bold=True)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if name in ("Results", "Fleet", "Work") else 0
    if name in ("Results", "Work"):
        ws.page_setup.orientation = "portrait"
    if freeze:
        ws.print_title_rows = f"1:{int(freeze[1:]) - 1}"
    return ws


def inputs(wb, groups):
    ws = sheet(wb, "Inputs", "Workload, assumptions and price sources",
               [40, 19, 15, 15, 15, 18, 49, 22, 15, 13], "D7")
    put(ws, 5, 2, "Single values apply to all scenarios. Replace yellow cells. Use 0 for work hours or 1 for 24/7.")
    header(ws, 6, ["Driver", "Unit", *SCENARIOS.values(), "Origin", "Basis or pilot measurement",
                   "Source", "Checked", "Input"])
    # Build the address map first so a reordered private YAML works too.
    refs = {s: {} for s in SCENARIOS}
    r = 7
    for group in groups.values():
        r += 1
        for key, spec in group.items():
            for i, s in enumerate(SCENARIOS, 4):
                refs[s][key] = f"Inputs!${'E' if 'value' in spec else col(i)}${r}"
            r += 1
    r = 7
    for name, group in groups.items():
        band(ws, r, name, 11)
        r += 1
        for key, spec in group.items():
            unit = spec["unit"]
            put(ws, r, 2, spec["label"])
            put(ws, r, 3, unit)
            put(ws, r, 7, spec["origin"])
            note = put(ws, r, 8, spec.get("note"))
            note.alignment = Alignment(wrap_text=True, vertical="center")
            ws.row_dimensions[r].height = 34 if note.value else 17
            if "source" in spec:
                source = put(ws, r, 9, "A100 test" if spec["origin"] == "measured" else "Price list")
                source.hyperlink = spec["source"]
                source.font = Font(name="Calibri", size=10, color="1155CC", underline="single")
            if "checked" in spec:
                put(ws, r, 10, spec["checked"], "yyyy-mm-dd")
            fmt = PCT if unit in ("share", "reserve") else CENTS if unit.startswith("USD") else COUNT
            shared = "value" in spec
            cells = f"E{r}" if shared else f"D{r}:F{r}"
            for i, s in enumerate(SCENARIOS, 4):
                if not shared or i == 5:
                    put(ws, r, i, spec["value" if shared else s], fmt, YELLOW, colour="174DB6")
            if key == "always":
                dv = DataValidation(type="list", formula1='"0,1"')
                ws.add_data_validation(dv)
                dv.add(cells)
            tests = [f"COUNT({cells})={1 if shared else 3}", f"MIN({cells})>=0"]
            if unit in ("share", "switch"):
                tests.append(f"MAX({cells})<=1")
            if unit == "reserve":
                tests.append(f"MAX({cells})<1")
            if unit in ("input tokens", "output tokens", "output tokens/s", "months", "hours", "days", "GPUs"):
                tests.append(f"MIN({cells})>0")
            if key in ("copies", "always"):
                tests.extend(f"{a}=INT({a})" for a in sorted({refs[s][key].split("!")[1] for s in SCENARIOS}))
            limit = {"input tokens": 16000, "hours": 24, "days": 31}.get(unit)
            if limit:
                tests.append(f"MAX({cells})<={limit}")
            if key.endswith("_peak"):
                for i, s in enumerate(SCENARIOS, 4):
                    hours = refs[s]["hours"].split("!")[1]
                    tests.append(f"{'E' if shared else col(i)}{r}*{hours}>=1")
            put(ws, r, 11, f'=IF(AND({",".join(tests)}),"OK","Check")', align="right")
            r += 1
    ws.conditional_formatting.add(f"K7:K{r}", CellIsRule(operator="equal", formula=['"Check"'],
                                  fill=PatternFill("solid", fgColor="FFC8C2")))
    put(ws, 5, 11, f'=IF(COUNTIF(K7:K{r},"OK")={len(refs["b"])},"OK","Check")', bold=True, align="right")
    return refs


def work(wb, refs):
    ws = sheet(wb, "Work", "One month at full adoption", [39, 17, 17, 17, 18], "C6")
    header(ws, 5, ["Workload", *TASKS.values(), "Total"])
    for s, first in WORK.items():
        band(ws, first - 1, SCENARIOS[s], 6)
        p = refs[s]
        for i, task in enumerate(TASKS, 3):
            t = {k.removeprefix(task + "_"): v for k, v in p.items() if k.startswith(task + "_")}
            # Local row offsets below start at 0 in each scenario block.
            v, prompt, out, peak, speed, raw, usable, _, _, auto, manual = [
                f"{col(i)}{first + j}" for j in range(11)]
            rows = [
                ("Tasks", COUNT, t["volume"]),
                ("Input tokens per task", COUNT, t["in"]),
                ("Output tokens per task", COUNT, t["out"]),
                ("Peak requests/s", DEC, f"{v}*{t['peak']}/{p['days']}/3600"),
                ("Measured output tokens/s", COUNT, f"IF({prompt}<=2000,{p['short']},{p['long']})"),
                ("Requests/s per GPU", DEC, f"{speed}/{out}"),
                ("Usable requests/s per GPU", DEC, f"{raw}*(1-{p['headroom']})"),
                ("Peak GPU equivalents", DEC, f"{peak}/{usable}"),
                ("Busy GPU-hours", DEC, f"{v}/{raw}/3600"),
                ("Completed without a person", PCT, t["auto"]),
                ("Manual baseline", CENTS, f"{v}*{t['manual']}"),
                ("Realised value of freed time", CENTS, f"{manual}*{auto}*{p['conversion']}"),
                ("Extra checks", CENTS, f"{v}*(1-{auto})*{t['check']}"),
                ("Expected remediation", CENTS, f"{v}*{auto}*{t['error']}*{t['loss']}"),
                ("API for all tasks", CENTS, f"{v}*({prompt}*{p['api_in']}+{out}*{p['api_out']})/1000000"),
            ]
            if s == "b":
                for factor in (0.8, 1.2):
                    row = 8 + SENS.index(("auto", factor))
                    delta = f"(MIN(1,{auto}*Sensitivity!C{row})-{auto})"
                    net = f"({t['manual']}*{p['conversion']}+{t['check']}-{t['error']}*{t['loss']})"
                    rows.append((f"Monthly change at {factor:.0%} of share", CENTS, f"{v}*{delta}*{net}"))
                rows.append(("Reviews with no unattended tasks", CENTS, f"{v}*{t['check']}"))
            for offset, (label, fmt, formula) in enumerate(rows):
                r = first + offset
                if i == 3:
                    put(ws, r, 2, label)
                    if offset in (0, 3, 7, 8) or offset >= 10:
                        put(ws, r, 6, f"=SUM(C{r}:E{r})", fmt, GREEN, True)
                put(ws, r, i, "=" + formula, fmt)
    put(ws, 68, 2, "Prompts up to 2K use the short test. Longer prompts through 16K use the long test.")
    put(ws, 69, 2, "Adding peak GPU fractions assumes coincident peaks and linear sharing. Mixed load was untested.")


def fleet(wb, refs):
    ws = sheet(wb, "Fleet", "Peak capacity and first cheaper volume", [48, 20, 20, 20], "C6")
    header(ws, 5, ["Monthly measures", *SCENARIOS.values()])
    for r, name in [(6, "Provision the final peak from month 1"), (19, "Discounted months and spending"),
                    (25, "Monthly task thresholds at the same mix")]:
        band(ws, r, name, 5)
    for i, (s, c) in enumerate(SC_COL.items(), 3):
        p = refs[s]
        w = WORK[s]
        first = CASH[s]
        last = first + MONTHS - 1
        rows = {
            7: ("Work hours", COUNT, f"{p['days']}*{p['hours']}"),
            8: ("Always on, average month", COUNT, "365*24/12"),
            9: ("Selected hours per GPU", COUNT, f"IF({p['always']}=1,{c}8,{c}7)"),
            10: ("Rent per GPU, work hours", CENTS, f"{c}7*{p['gpu']}"),
            11: ("Rent per GPU, always on", CENTS, f"{c}8*{p['gpu']}"),
            12: ("Rent per GPU, selected hours", CENTS, f"{c}9*{p['gpu']}"),
            13: ("Peak GPU equivalents, all local", DEC, f"Work!F{w+7}"),
            14: ("GPUs for all local tasks", COUNT, f"MAX({p['copies']},ROUNDUP({c}13,0))"),
            15: ("Local share in hybrid", PCT, f"1-{p['route']}"),
            16: ("GPUs for hybrid", COUNT, f"IF({c}15=0,0,MAX({p['copies']},ROUNDUP({c}13*{c}15,0)))"),
            17: ("Monthly overhead for each AI option", CENTS, "+".join(p[k] for k in
                                                                    ("gateway", "evals", "security", "people"))),
            18: ("Value less checks and error losses", CENTS, f"Work!F{w+11}-Work!F{w+12}-Work!F{w+13}"),
            20: ("PV factor for fixed monthly costs", DEC, f"SUM('Cash flow'!D{first}:D{last})"),
            21: ("PV factor for costs that ramp up", DEC, f"SUM('Cash flow'!E{first}:E{last})"),
            22: ("PV of launch and overhead", CENTS, f"{p['setup']}*'Cash flow'!D{first}+{c}17*{c}20"),
            23: ("PV of API-only contribution before fixed costs", CENTS, f"({c}18-Work!F{w+14})*{c}21"),
            24: ("API spend adjusted for ramp per paid month", CENTS, f"Work!F{w+14}*{c}21/{c}20"),
            26: ("API beats manual above", BOUND, f'IF({c}23>0,Work!F{w}*{c}22/{c}23,"None")'),
            27: ("Initial fleet serves up to", BOUND,
                 f'IF({c}13>0,Work!F{w}*{p["copies"]}/{c}13,"n.a.")'),
        }
        for r, schedule, price in [(28, "work hours", 10), (29, "always on", 11), (30, "selected", 12)]:
            for shift, basis, spend in [(0, "Monthly", f"Work!F{w+14}"), (3, "36-month PV", f"{c}24")]:
                rows[r + shift] = (f"{basis}, GPU beats API above ({schedule})", BOUND,
                                   f'IF({spend}>{c}{price}*{c}13,Work!F{w}*{p["copies"]}*{c}{price}/{spend},"None")')
        for r, (label, fmt, formula) in rows.items():
            fill = GREEN if r in (26, 27, 30, 33) else None
            if i == 3:
                put(ws, r, 2, label, fill=fill)
            put(ws, r, i, "=" + formula, fmt, fill, bool(fill))
    put(ws, 35, 2, "Each GPU adds the same capacity and rent. An unreachable NPV threshold stays out of reach at any size.")
    put(ws, 36, 2, "None means no win at this mix. With no tasks the mix is undefined.")

    # Scale before rounding. A fleet larger than the minimum starts only
    # after the previous fleet fills, even when the GPU price is very low.
    band(ws, 38, "Base case at selected hours, whole tasks per month", 5)
    header(ws, 39, ["GPUs in service", "Maximum tasks", "First lower bill", "First higher NPV"])
    copies = refs["b"]["copies"]
    for r in range(40, 43):
        put(ws, r, 2, f"={copies}" if r == 40 else f"=B{r-1}+1", COUNT)
        put(ws, r, 3, f'=IF(COUNT(D$27),INT(D$27*B{r}/{copies}),"n.a.")', COUNT)
        first = "1" if r == 40 else f"C{r-1}+1"
        for i, lower in [(4, "D$30"), (5, "D$33")]:
            # The lower bound is exclusive. Reject an empty integer interval.
            start = f"MAX({first},INT({lower}*B{r}/{copies})+1)"
            put(ws, r, i, f'=IF(COUNT({lower},C{r})=2,IF({start}<=C{r},{start},"None"),"None")', COUNT)
    put(ws, 44, 2, "Compare GPU with API through the maximum in each row. Monthly bills assume full adoption.")
    put(ws, 45, 2, "NPV includes the adoption ramp. The fleet is paid from month one.")


def cash_flow(wb, refs):
    ws = sheet(wb, "Cash flow", "Monthly cash flow against manual work, USD", [12] + [15] * 22, "C7")
    labels = ["Month", "Adoption", "Discount factor", "Adoption × factor", "Launch", "Overhead",
              "Time used", "Reviews", "Error loss", "Full API bill", "No AI net"]
    for name in FIRST:
        labels.extend([name + " costs", name + " net", name + " cumulative", name + " recovered"])
    header(ws, 6, labels)
    put(ws, 5, 2, "Costs include reviews. Net also deducts remediation. Recovery uses undiscounted cumulative cash flow.")
    for s, first in CASH.items():
        p, w, c = refs[s], WORK[s], SC_COL[s]
        band(ws, first - 1, SCENARIOS[s], 24)
        for month in range(1, MONTHS + 1):
            r = first + month - 1
            put(ws, r, 2, month, COUNT)
            for i, (formula, fmt) in enumerate([
                (f"MIN(1,B{r}/{p['ramp']})", PCT), (f"(1+{p['discount']})^(-B{r}/12)", DEC),
                (f"C{r}*D{r}", DEC), (f"IF(B{r}=1,{p['setup']},0)", MONEY),
                (f"Fleet!{c}17", MONEY), (f"C{r}*Work!F{w+11}", CENTS),
                (f"C{r}*Work!F{w+12}", CENTS), (f"C{r}*Work!F{w+13}", CENTS),
                (f"C{r}*Work!F{w+14}", CENTS), ("0", MONEY)
            ], 3):
                put(ws, r, i, "=" + formula, fmt)
            bills = [f"K{r}", f"Fleet!{c}14*Fleet!{c}12",
                     f"Fleet!{c}16*Fleet!{c}12+K{r}*{p['route']}"]
            for start, bill in zip(FIRST.values(), bills):
                cost, net, cum = [f"{col(start + j)}{r}" for j in range(3)]
                put(ws, r, start, f"=F{r}+G{r}+I{r}+{bill}", CENTS)
                put(ws, r, start + 1, f"=H{r}-{cost}-J{r}", CENTS, GREEN, True)
                put(ws, r, start + 2, f"=SUM({col(start+1)}${first}:{net})", CENTS)
                put(ws, r, start + 3, f"=IF({cum}>=0,1,0)", COUNT)


METRICS = [
    ("Net present value, 36 months", "npv", MONEY), ("Return on investment", "roi", PCT),
    ("Payback month", "payback", COUNT), ("Cost per completed task", "unit", UNIT),
    ("GPUs reserved", "gpus", COUNT), ("Average GPU utilisation", "utilisation", PCT),
    ("Peak share of usable capacity", "peak", PCT), ("GPU bill per month", "rent", CENTS),
    ("API bill per month", "api", CENTS), ("Present value of AI costs", "pv_costs", MONEY),
]


def results(ws, refs):
    header(ws, 5, ["Compared with manual work", *OPTIONS])
    for s, first in RESULT.items():
        c, w, p = SC_COL[s], WORK[s], refs[s]
        band(ws, first - 1, SCENARIOS[s], 6)

        def flow(letter):
            return f"'Cash flow'!{letter}{CASH[s]}:{letter}{CASH[s]+MONTHS-1}"

        for i, option in enumerate(OPTIONS, 3):
            a = col(i)
            npv, count, rent, api, pv = [f"{a}{first+j}" for j in (0, 4, 7, 8, 9)]
            if option == "No AI":
                formulas = [f"SUM({flow('L')})", '"n.a."', '"n.a."',
                            f'IF(Work!F{w}>0,Work!F{w+10}/Work!F{w},"n.a.")',
                            "0", '"n.a."', '"n.a."', "0", "0", "0"]
            else:
                start = FIRST[option]
                flag = flow(col(start + 3))
                local = f"Fleet!{c}15" if option == "Hybrid" else "1"
                gpus = {"API": "0", "GPU": f"Fleet!{c}14", "Hybrid": f"Fleet!{c}16"}[option]
                bill = {"API": f"Work!F{w+14}", "GPU": "0", "Hybrid": f"Work!F{w+14}*{p['route']}"}[option]
                formulas = [
                    f"SUMPRODUCT({flow(col(start+1))},{flow('D')})",
                    f'IF({pv}>0,{npv}/{pv},"n.a.")',
                    f'IF(SUM({flag})>0,MATCH(1,{flag},0),"None")',
                    f'IF(Work!F{w}>0,(Work!F{w+10}-Fleet!{c}18+Fleet!{c}17+{rent}+{api})/Work!F{w},"n.a.")',
                    gpus, f'IF({count}>0,Work!F{w+8}*{local}/({count}*Fleet!{c}9),"n.a.")',
                    f'IF({count}>0,Fleet!{c}13*{local}/{count},"n.a.")',
                    f"{count}*Fleet!{c}12", bill, f"SUMPRODUCT({flow(col(start))},{flow('D')})"]
            for offset, ((label, _, fmt), formula) in enumerate(zip(METRICS, formulas)):
                r = first + offset
                fill = GREEN if offset == 0 else None
                if i == 3:
                    put(ws, r, 2, label, fill=fill, bold=bool(fill))
                put(ws, r, i, f'=IF(Inputs!$K$5="OK",{formula},"Check inputs")', fmt, fill, bool(fill))
        for j, (label, formula, fmt) in enumerate([
            ("Highest NPV", f"INDEX(C$5:F$5,1,MATCH(MAX(C{first}:F{first}),C{first}:F{first},0))", "@"),
            ("Tasks per month", f"Work!F{w}", COUNT),
            ("API beats manual above", f"Fleet!{c}26", BOUND),
            ("GPU cheaper per month above", f"Fleet!{c}30", BOUND),
            ("GPU wins on NPV vs API above", f"Fleet!{c}33", BOUND),
            ("Initial fleet limit, tasks/month", f"Fleet!{c}27", BOUND),
        ], first + 10):
            put(ws, j, 2, label, bold=j == first + 10)
            put(ws, j, 3, f'=IF(Inputs!$K$5="OK",{formula},"Check inputs")', fmt, bold=j == first + 10)
    put(ws, 58, 2, "Per-task cost includes residual manual work, checks and error losses at full adoption. Launch is in NPV.")
    put(ws, 59, 2, "See Fleet for both schedules and limits. None means no win for the comparison shown at this mix.")
    band(ws, 61, "Base API pilot at zero NPV", 6)
    header(ws, 62, ["Unattended completion", *TASKS.values(), "Scale factor"])
    put(ws, 63, 2, "Current base rates")
    put(ws, 64, 2, "Rates at zero API NPV", fill=GREEN, bold=True)
    put(ws, 64, 6, "=Sensitivity!C26", "0.00%", GREEN, True)
    for i, a in enumerate("CDE", 3):
        put(ws, 63, i, f"=Work!{a}{WORK['b']+9}", "0.00%")
        put(ws, 64, i, f'=IF(COUNT($F64),{a}63*$F64,$F64)', "0.00%", GREEN, True)
    put(ws, 65, 2, "These rates move together. If the mix or relative rates change, enter actuals on Inputs and compare NPV.")
    put(ws, 66, 2, "None means no feasible common break-even rate within 0–100%.")


def sensitivity(wb, p):
    ws = sheet(wb, "Sensitivity", "Base NPV after changing one driver, USD",
               [26, 17, 14, 16, 16, 16, 14, 14, 16, 16, 16, 16], "D7")
    put(ws, 5, 2, "Multipliers apply to all three tasks. Shares stop at 100%. Fleet size adjusts to the new peak.")
    header(ws, 6, ["Driver", "Factor", *OPTIONS, "Local GPUs", "Hybrid GPUs",
                   "Net value before AI bills", "API for all", "Rent per GPU", "Peak GPU units"])
    put(ws, 7, 2, "Current settings", fill=GREEN, bold=True)
    for i, a in enumerate("CDEF", 4):
        put(ws, 7, i, f"=Results!{a}7", MONEY, GREEN, True)
    w = WORK["b"]
    for r, (key, factor) in enumerate(SENS, 8):
        put(ws, r, 2, LEVERS[key])
        put(ws, r, 3, factor, PCT)
        x = f"C{r}"
        delta = {"volume": f"*{x}", "gpu": "", "api": "",
                 "auto": f"+Work!F{w + (15 if factor < 1 else 16)}",
                 "check": f"-Work!F{w+12}*({x}-1)",
                 "conversion": f"+IF({p['conversion']}>0,Work!F{w+11}*(MIN({x},1/{p['conversion']})-1),0)"}
        put(ws, r, 10, "=Fleet!D18" + delta[key], CENTS)
        put(ws, r, 11, f"=Work!F{w+14}" + (f"*{x}" if key in ("api", "volume") else ""), CENTS)
        put(ws, r, 12, "=Fleet!D12" + (f"*{x}" if key == "gpu" else ""), CENTS)
        put(ws, r, 13, "=Fleet!D13" + (f"*{x}" if key == "volume" else ""), DEC)
        put(ws, r, 8, f"=MAX({p['copies']},ROUNDUP(M{r},0))", COUNT)
        put(ws, r, 9, f"=IF(Fleet!D15=0,0,MAX({p['copies']},ROUNDUP(M{r}*Fleet!D15,0)))", COUNT)
        put(ws, r, 4, "=Results!C7", MONEY)
        for i, (api, rent) in enumerate([(f"K{r}", "0"), ("0", f"H{r}*L{r}"),
                                         (f"K{r}*{p['route']}", f"I{r}*L{r}")], 5):
            formula = f"(J{r}-{api})*Fleet!D21-Fleet!D22-{rent}*Fleet!D20"
            put(ws, r, i, f'=IF(Inputs!$K$5="OK",{formula},"Check inputs")', MONEY)
    put(ws, 21, 2, "Net value deducts reviews and expected error losses from realised time savings, before overhead and inference.")

    band(ws, 23, "Base API pilot at the current volume and mix", 7)
    put(ws, 24, 2, "NPV at 0% unattended")
    put(ws, 24, 3, f"=-Fleet!D22-(Work!F{w+17}+Work!F{w+14})*Fleet!D21", MONEY)
    put(ws, 25, 2, "Gain at base rates")
    put(ws, 25, 3, '=IF(Inputs!$K$5="OK",E7-C24,"Check inputs")', MONEY)
    put(ws, 26, 2, "Break-even factor", fill=GREEN, bold=True)
    feasible = f"AND(C25>0,-C24*MAX(Work!C{w+9}:E{w+9})<=C25)"
    put(ws, 26, 3, f'=IF(Inputs!$K$5<>"OK","Check inputs",IF({feasible},-C24/C25,"None"))',
        "0.00%", GREEN, True)
    put(ws, 27, 2, "At zero unattended tasks every task requires review. Each rate scales by the same factor until one reaches 100%.")


def create(groups, path, private):
    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.creator = "mess.systems"
    wb.properties.description = "Private inputs" if private else "Example data for fictional mess.systems"
    summary = sheet(wb, "Results", "OCC-4B or an API for office work? 36 months, USD", [39, 19, 17, 17, 17], "C6")
    refs = inputs(wb, groups)
    work(wb, refs)
    fleet(wb, refs)
    cash_flow(wb, refs)
    results(summary, refs)
    sensitivity(wb, refs["b"])
    wb.save(path)
