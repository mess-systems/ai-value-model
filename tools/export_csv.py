"""Export computed values of the recalculated workbook to CSV for git diffs."""
import csv, pathlib
from openpyxl import load_workbook
ROOT = pathlib.Path(__file__).resolve().parent.parent
wb = load_workbook(ROOT / "ai-value-model.xlsx", data_only=True)
def val(v):
    return round(v, 6) if isinstance(v, float) else ("" if v is None else v)
def monthly(name, fname):
    ws = wb[name]; out = []
    hdr4 = [ws.cell(row=4, column=c).value for c in range(1, ws.max_column + 1)]
    scen = None; header = []
    for c in range(1, ws.max_column + 1):
        if hdr4[c - 1]: scen = hdr4[c - 1]
        h = ws.cell(row=5, column=c).value
        header.append(h if c <= 2 or h is None else f"{scen}: {h}")
    keep = [i for i, h in enumerate(header) if h]
    rows = [[header[i] for i in keep]]
    for r in range(6, 42):
        rows.append([val(ws.cell(row=r, column=i + 1).value) for i in keep])
    return rows
def table(name, r0, c_last, r_last=None):
    ws = wb[name]; r_last = r_last or ws.max_row
    return [[val(ws.cell(row=r, column=c).value) for c in range(1, c_last + 1)] for r in range(r0, r_last + 1)
            if any(ws.cell(row=r, column=c).value is not None for c in range(1, c_last + 1))]
def write(fname, rows):
    with open(ROOT / "data" / fname, "w", newline="") as f: csv.writer(f).writerows(rows)
write("drivers.csv", monthly("Drivers", "drivers"))
write("costs.csv", monthly("Costs", "costs"))
write("benefits.csv", monthly("Benefits", "benefits"))
write("side-effects.csv", monthly("Side effects", "side"))
cf = monthly("Cash flow", "cf")
qstart = next(i for i, h in enumerate(cf[0]) if h and h.endswith("Quarter") and i > 1)
write("cashflow-monthly.csv", [r[:qstart] for r in cf])
write("cashflow-quarterly.csv", [[str(x).replace("Quarterly roll-up: ", "") for x in r[qstart:]] for r in cf[:13]])
write("results.csv", table("Results", 5, 6))
write("sensitivity.csv", table("Sensitivity", 4, 7))
write("measurement-log.csv", table("Measurement log", 5, 9))
print("exported")
