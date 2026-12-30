"""Independent reference for the case. All flows are incremental to manual work."""
from math import ceil, isfinite

import yaml

MONTHS = 36
SCENARIOS = {"p": "Pessimistic", "b": "Base", "o": "Optimistic"}
TASKS = {"support": "Support", "docs": "Documents", "staff": "Employees"}
OPTIONS = ("No AI", "API", "GPU", "Hybrid")
LEVERS = {"volume": "Task volume", "gpu": "GPU price", "api": "API rates",
          "auto": "Unattended share", "check": "Review cost", "conversion": "Time put to use"}


def load(path):
    groups = yaml.safe_load(path.read_text(encoding="utf-8"))["inputs"]
    scenarios = {s: {} for s in SCENARIOS}
    for group in groups.values():
        for key, spec in group.items():
            origin = spec["origin"]
            if origin not in ("example", "measured", "public_price", "assumption"):
                raise ValueError(f"{key}: unknown origin")
            if origin in ("public_price", "measured") and not spec.get("source", "").startswith("https://"):
                raise ValueError(f"{key}: missing source")
            if origin == "public_price" and not spec.get("checked"):
                raise ValueError(f"{key}: missing price check date")
            if origin == "assumption" and not spec.get("note"):
                raise ValueError(f"{key}: explain how to measure this")
            for scenario, params in scenarios.items():
                value = spec["value"] if "value" in spec else spec[scenario]
                if key in params or not isfinite(value) or value < 0:
                    raise ValueError(f"{key}: invalid or repeated input")
                if spec["unit"] == "share" and value > 1:
                    raise ValueError(f"{key}: expected a share")
                params[key] = value
    for p in scenarios.values():
        if p["always"] not in (0, 1) or p["headroom"] >= 1:
            raise ValueError("Check the schedule and reserve")
        if p["copies"] < 1 or not float(p["copies"]).is_integer():
            raise ValueError("Minimum copies must be a positive integer")
        if not (0 < p["days"] <= 31 and 0 < p["hours"] <= 24):
            raise ValueError("Invalid working schedule")
        if min(p["short"], p["long"], p["ramp"]) <= 0:
            raise ValueError("Rates and ramp must be positive")
        for task in TASKS:
            if not 0 < p[task + "_in"] <= 16000 or p[task + "_out"] <= 0:
                raise ValueError(f"{task}: expected a prompt up to 16K and positive output")
            if p[task + "_peak"] < 1 / p["hours"]:
                raise ValueError(f"{task}: peak hour cannot be below the working-hour average")
    return groups, scenarios


def capacity(tokens_per_second, answer_tokens, headroom):
    return tokens_per_second / answer_tokens * (1 - headroom)


def gpu_count(peak_equivalents, copies):
    return max(copies, ceil(peak_equivalents))


def crossover(volume, api, demand, rent, copies):
    """Exclusive lower bound in tasks/month at fixed mix, or no cheaper interval.

    With n GPUs the interval is (n * rent / unit_price, n * capacity].
    Both endpoints scale with n, so an empty first interval stays empty.
    """
    if api <= rent * demand:
        return None
    return volume * copies * rent / api


def workload(p):
    total = dict.fromkeys(("volume", "manual", "saved", "review", "loss", "api", "demand", "busy"), 0)
    for task in TASKS:
        t = {k.removeprefix(task + "_"): v for k, v in p.items() if k.startswith(task + "_")}
        n, auto = t["volume"], t["auto"]
        speed = p["short"] if t["in"] <= 2000 else p["long"]
        usable = capacity(speed, t["out"], p["headroom"])
        total["volume"] += n
        total["manual"] += n * t["manual"]
        total["saved"] += n * auto * t["manual"] * p["conversion"]
        total["review"] += n * (1 - auto) * t["check"]
        total["loss"] += n * auto * t["error"] * t["loss"]
        total["api"] += n * (t["in"] * p["api_in"] + t["out"] * p["api_out"]) / 1e6
        total["demand"] += n * t["peak"] / p["days"] / 3600 / usable
        total["busy"] += n * t["out"] / speed / 3600
    return total


def run(p, option):
    w = workload(p)
    ai = option != "No AI"
    fraction = {"No AI": 0, "API": 1, "GPU": 0, "Hybrid": p["route"]}[option]
    local = int(ai) - fraction
    gpus = gpu_count(w["demand"] * local, p["copies"]) if local else 0
    hours = 365 * 24 / 12 if p["always"] else p["hours"] * p["days"]
    rent = gpus * hours * p["gpu"]
    overhead = sum(p[k] for k in ("gateway", "evals", "security", "people")) if ai else 0
    fixed = overhead + rent
    api = fraction * w["api"]
    variable = w["review"] + api if ai else 0
    benefit = w["saved"] - w["loss"] if ai else 0
    # Same conventions as tools/model.py: end-of-month PV, undiscounted payback,
    # remediation as a side effect outside the ROI cost denominator.
    monthly_rate = (1 + p["discount"]) ** (1 / 12) - 1
    flows, payback = [], None
    cumulative = npv = pv_costs = 0
    for month in range(1, MONTHS + 1):
        ramp = min(month / p["ramp"], 1)
        cost = fixed + variable * ramp + (p["setup"] if ai and month == 1 else 0)
        net = benefit * ramp - cost
        df = (1 + monthly_rate) ** -month
        flows.append(net)
        pv_costs += cost * df
        npv += net * df
        cumulative += net
        if ai and payback is None and cumulative >= 0:
            payback = month
    return dict(npv=npv, roi=npv / pv_costs if pv_costs else None, payback=payback,
                unit=(w["manual"] + fixed + variable - benefit) / w["volume"] if w["volume"] else None,
                gpus=gpus, utilisation=w["busy"] * local / (hours * gpus) if gpus else None,
                peak=w["demand"] * local / gpus if gpus else None,
                rent=rent, api=api, flows=flows, pv_costs=pv_costs)


def vary(p, lever, factor):
    changed = p.copy()
    for key, value in p.items():
        if key == lever or key.endswith("_" + lever) or (lever == "api" and key.startswith("api_")):
            changed[key] = min(1, value * factor) if lever in ("auto", "conversion") else value * factor
    return changed


def pilot_threshold(p):
    """Common multiplier of unattended rates at zero API NPV, if feasible.

    At a fixed mix NPV is linear in the multiplier until one of the rates
    reaches 100%. Beyond that, the three rates cannot scale proportionally.
    """
    zero = run(vary(p, "auto", 0), "API")["npv"]
    slope = run(p, "API")["npv"] - zero
    largest = max(p[task + "_auto"] for task in TASKS)
    if slope <= 0 or -zero * largest > slope:
        return None
    return -zero / slope
