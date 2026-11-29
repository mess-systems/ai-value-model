"""Cross-check the recalculated workbook against tools/model.py. Exit 1 on mismatch."""
import json, sys, pathlib
from openpyxl import load_workbook
sys.path.insert(0, str(pathlib.Path(__file__).parent))
from model import load, run
ROOT = pathlib.Path(__file__).resolve().parent.parent
LY = json.load(open(ROOT / "tools" / "layout.json"))
wb = load_workbook(ROOT / "ai-value-model.xlsx", data_only=True)
d, S = load()
SC = d["meta"]["scenarios"]; fails = 0; checks = 0
def chk(name, got, exp, tol=0.01):
    global fails, checks
    checks += 1
    if isinstance(exp, str) or exp is None or isinstance(got, str) or got is None:
        ok = (got == exp) or (exp is None and isinstance(got, str))
    else:
        ok = abs(got - exp) <= tol * max(1, abs(exp)) * 1e-6 + 0.01
    if not ok:
        fails += 1; print("MISMATCH", name, got, exp)
# formula errors anywhere
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith(("#", "Err:")):
                fails += 1; print("ERROR CELL", ws.title, c.coordinate, c.value)
R = wb["Results"]
for k, s in enumerate(SC):
    rows, net, res = run(S[s])
    col = 3 + k
    g = lambda key: R.cell(row=LY["RES"][key], column=col).value
    for key in ["npv", "npv_check", "pv_costs", "pv_benefits", "pv_side", "npv_no_side", "roi", "cum_end", "pv_tokens", "pv_capacity", "pv_maint"]:
        exp = res["npv"] if key == "npv_check" else res[key]
        chk(f"{s}.{key}", g(key), exp)
    chk(f"{s}.payback", g("payback"), res["payback"] if res["payback"] else None)
    chk(f"{s}.breakeven", g("breakeven_token"), res["breakeven_price_mult"])
    cf = wb["Cash flow"]
    for i, r in enumerate(rows):
        chk(f"{s}.net[{i+1}]", cf[f'{LY["CF"][s]["Net cash flow"]}{LY["R0"]+i}'].value, net[i])
    print(s, "NPV workbook=%.2f python=%.2f ROI=%.4f payback=%s" % (g("npv"), res["npv"], g("roi"), g("payback")))
# sensitivity table 1 against full re-runs of the model
Sn = wb["Sensitivity"]; r0, c0, nr, nc = LY["SENS"]["t1"]
for i, p in enumerate(LY["prices"]):
    for j, u in enumerate(LY["speeds"]):
        _, _, rr = run(S["b"], price_mult=p, speedup=u)
        chk(f"sens p={p} u={u}", Sn.cell(row=r0 + i, column=c0 + j).value, rr["npv"])
# table 3 and 4 via full re-runs
for i, v in enumerate([0.2, 0.3, 0.4, 0.5, 0.6, 0.8, 1.0]):
    P = dict(S["b"], value_conversion=v); chk(f"sens v={v}", Sn.cell(row=LY["SENS"]["t3"] + i, column=2).value, run(P)[2]["npv"])
for i, x in enumerate([-0.2, -0.1, 0.0, 0.05, 0.1, 0.2, 0.3, 0.5, 1.0]):
    P = dict(S["b"], maint_tax=x); chk(f"sens x={x}", Sn.cell(row=LY["SENS"]["t4"] + i, column=2).value, run(P)[2]["npv"])
for i, rate in enumerate([0.08, 0.10, 0.12, 0.15, 0.20, 0.25]):
    for k, s in enumerate(SC):
        P = dict(S[s], discount_rate_annual=rate); chk(f"sens r={rate} {s}", Sn.cell(row=LY["SENS"]["t2"] + i, column=2 + k).value, run(P)[2]["npv"])
print(f"{checks} checks, {fails} failures")
sys.exit(1 if fails else 0)
