"""Generate and verify the case, including fully out-of-tree private runs."""
import argparse
import math
from pathlib import Path
import subprocess
import tempfile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as col

from economics import MONTHS, OPTIONS, TASKS, crossover, load, pilot_threshold, run, vary, workload
from workbook import CASH, FIRST, METRICS, RESULT, SC_COL, SENS, WORK, create

HERE = Path(__file__).resolve().parent
NAME = "self-hosted-model.xlsx"


def recalculate(path, destination, profile):
    subprocess.run(["soffice", f"-env:UserInstallation={profile.as_uri()}", "--headless",
                    "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", destination, path],
                   check=True, stdout=subprocess.DEVNULL, timeout=120)
    if not (destination / path.name).exists():
        raise RuntimeError("LibreOffice did not produce the recalculated workbook")


def verify(path, scenarios):
    book = load_workbook(path, data_only=True)
    formulas = load_workbook(path)
    checks, failures = 0, []

    def check(sheet, address, expected):
        nonlocal checks
        checks += 1
        actual = book[sheet][address].value
        if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
            ok = math.isclose(actual, expected, rel_tol=1e-9, abs_tol=1e-7)
        else:
            ok = expected == actual
        if not ok or formulas[sheet][address].data_type != "f":
            failures.append(f"{sheet}!{address}: expected {expected}, got {actual}")

    for ws in book:
        for row in ws:
            for cell in row:
                if formulas[ws.title][cell.coordinate].data_type == "f" and cell.value is None:
                    failures.append(f"{ws.title}!{cell.coordinate}: formula not recalculated")
                if cell.data_type == "e" or str(cell.value).startswith("Err:"):
                    failures.append(f"{ws.title}!{cell.coordinate}: {cell.value}")
    check("Inputs", "K5", "OK")
    for s, p in scenarios.items():
        w = workload(p)
        c = SC_COL[s]
        work_rows = {"volume": 0, "manual": 10, "saved": 11, "review": 12, "loss": 13,
                     "api": 14, "demand": 7, "busy": 8}
        for key, offset in work_rows.items():
            check("Work", f"F{WORK[s]+offset}", w[key])
        npvs = []
        for i, option in enumerate(OPTIONS, 3):
            result = run(p, option)
            npvs.append(result["npv"])
            for j, (_, key, _) in enumerate(METRICS):
                value = result[key]
                if value is None:
                    value = "None" if key == "payback" and option != "No AI" else "n.a."
                check("Results", f"{col(i)}{RESULT[s]+j}", value)
            letter = col(FIRST[option] + 1) if option in FIRST else "L"
            for offset, net in enumerate(result["flows"]):
                check("Cash flow", f"{letter}{CASH[s]+offset}", net)
        check("Results", f"C{RESULT[s]+10}", OPTIONS[npvs.index(max(npvs))])
        check("Results", f"C{RESULT[s]+11}", w["volume"])
        discount = [(1+p["discount"]) ** (-m/12) for m in range(1, MONTHS+1)]
        ramped = sum(d * min(1, m/p["ramp"]) for m, d in enumerate(discount, 1))
        overhead = sum(p[k] for k in ("gateway", "evals", "security", "people"))
        fixed = p["setup"] * discount[0] + overhead * sum(discount)
        margin = w["saved"] - w["review"] - w["loss"] - w["api"]
        threshold = fixed*w["volume"]/(margin*ramped) if margin > 0 else "None"
        limit = w["volume"]*p["copies"]/w["demand"] if w["demand"] else "n.a."
        check("Fleet", c+"26", threshold)
        check("Results", f"C{RESULT[s]+12}", threshold)
        check("Results", f"C{RESULT[s]+15}", limit)
        hours = [p["days"]*p["hours"], 730]
        for j, h in enumerate([*hours, hours[int(p["always"])]]):
            for k, ratio in enumerate((1, ramped/sum(discount))):
                bound = crossover(w["volume"], w["api"]*ratio, w["demand"], h*p["gpu"], p["copies"])
                value = "None" if bound is None else bound
                check("Fleet", f"{c}{28+j+3*k}", value)
                if j == 2:
                    check("Results", f"C{RESULT[s]+13+k}", value)
        if s == "b":
            rent = hours[int(p["always"])] * p["gpu"]
            # Independently compute whole-task intervals for successive fleets.
            previous = 0
            for r in range(40, 43):
                size = p["copies"] + r - 40
                maximum = math.floor(size*w["volume"]/w["demand"]) if w["demand"] else None
                check("Fleet", f"B{r}", size)
                check("Fleet", f"C{r}", maximum if maximum is not None else "n.a.")
                for letter, spend in [("D", w["api"]), ("E", w["api"]*ramped/sum(discount))]:
                    start = None
                    if maximum and spend:
                        start = max(previous + 1, math.floor(size*rent*w["volume"]/spend) + 1)
                    check("Fleet", f"{letter}{r}", start if start and start <= maximum else "None")
                previous = maximum
        print(s, "NPV:", *(f"{value:.2f}" for value in npvs))
    base = scenarios["b"]
    zero = run(vary(base, "auto", 0), "API")["npv"]
    factor = pilot_threshold(base)
    check("Sensitivity", "C24", zero)
    check("Sensitivity", "C25", run(base, "API")["npv"] - zero)
    check("Sensitivity", "C26", factor if factor is not None else "None")
    check("Results", "F64", factor if factor is not None else "None")
    for letter, task in zip("CDE", TASKS):
        rate = base[task + "_auto"]
        check("Results", letter+"63", rate)
        check("Results", letter+"64", rate*factor if factor is not None else "None")
    for r, (lever, factor) in enumerate(SENS, 8):
        for i, option in enumerate(OPTIONS, 4):
            expected = run(vary(scenarios["b"], lever, factor), option)["npv"]
            check("Sensitivity", f"{col(i)}{r}", expected)
    for failure in failures[:15]:
        print(failure)
    print(f"Case: {checks} checks, {len(failures)} failures")
    if failures:
        raise SystemExit(1)


def build(source=None, output=None):
    private = source is not None
    if private != (output is not None):
        raise ValueError("Pass --inputs and --output-dir together")
    source = source.resolve() if private else HERE / "inputs.yaml"
    output = output.resolve() if private else HERE
    if private and any(path.is_relative_to(HERE.parents[1]) for path in (source, output)):
        raise ValueError("Private inputs and output must be outside the repository")
    groups, scenarios = load(source)
    output.mkdir(exist_ok=True, parents=True)
    with tempfile.TemporaryDirectory(dir=output) as tmp:
        directory = Path(tmp)
        raw = directory / "raw"
        raw.mkdir()
        create(groups, raw / NAME, private)
        recalculate(raw / NAME, directory, directory / "profile")
        verify(directory / NAME, scenarios)
        (directory / NAME).replace(output / NAME)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--inputs", type=Path)
    parser.add_argument("--output-dir", type=Path)
    args = parser.parse_args()
    build(args.inputs, args.output_dir)
