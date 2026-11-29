"""Reference implementation of the mess.systems AI NPV/ROI model.
Used to cross-check the spreadsheet formulas. Pure Python, no dependencies besides PyYAML."""
import yaml, pathlib
ROOT = pathlib.Path(__file__).resolve().parent.parent

def load(path=ROOT / "data" / "inputs.yaml"):
    d = yaml.safe_load(open(path))
    return d, {s: {i["id"]: i[s] for i in d["inputs"]} for s in d["meta"]["scenarios"]}

def run(P, H=36, price_mult=1.0, speedup=None):
    u = P["speedup"] if speedup is None else speedup
    rm = (1 + P["discount_rate_annual"]) ** (1 / 12) - 1
    N, C = P["engineers"], P["cost_per_engineer"]
    rows, outputs = [], []
    for t in range(1, H + 1):
        ramp = min(1, t / P["ramp_months"])
        a = P["adoption_max"] * ramp
        idx = (1 + P["token_price_trend"]) ** ((t - 1) / 12) * price_mult
        defl = P["deflection"] * ramp
        c = {
            "tokens": N * a * P["tokens_per_user"] * idx,
            "seats": N * a * P["seat_price"],
            "ops_tokens": P["tickets"] * defl * P["ai_cost_per_ticket"] * idx,
            "infra": P["infra_monthly"] + (P["infra_one_time"] if t == 1 else 0),
            "implementation": P["implementation"] / 3 if t <= 3 else 0,
            "training": N * P["training_per_engineer"] / 2 if t <= 2 else 0,
            "evals": P["evals_observability"],
            "security": P["security_monthly"] + (P["security_one_time"] if t == 1 else 0),
            "platform_ops": P["ops_fte"] * C,
            "dip": N * P["dip_share"] * C if t <= P["dip_months"] else 0,
        }
        freed = N * a * P["affected_share"] * (1 - 1 / u)
        b = {
            "capacity": freed * C * P["value_conversion"],
            "support": P["tickets"] * defl * P["cost_per_ticket"],
            "margin": P["extra_margin"] if t > P["extra_margin_lag"] else 0,
        }
        out = N * a * P["affected_share"] * u
        recent = sum(outputs[max(0, t - 13):t - 1])
        older = sum(outputs[:max(0, t - 13)])
        k = 1 / 12 / P["workdays_per_month"]
        mfte = P["maint_tax"] * (P["maint_days_y1"] * k * recent + P["maint_days_later"] * k * older)
        outputs.append(out)
        s = {
            "maintenance": mfte * C,
            "incidents": P["incident_cost_delta"] * a / P["adoption_max"],
            "attrition": P["extra_leavers"] / 12 * P["replacement_cost"],
        }
        rows.append(dict(t=t, a=a, idx=idx, freed=freed, out=out, mfte=mfte,
                         costs=sum(c.values()), benefits=sum(b.values()), side=sum(s.values()), **c, **b, **s))
    df = [(1 + rm) ** -r["t"] for r in rows]
    pv = lambda k: sum(r[k] * f for r, f in zip(rows, df))
    net = [r["benefits"] - r["costs"] - r["side"] for r in rows]
    npv = sum(n * f for n, f in zip(net, df))
    cum, payback = 0, None
    for r, n in zip(rows, net):
        cum += n
        if payback is None and cum >= 0:
            payback = r["t"]
    res = dict(npv=npv, pv_costs=pv("costs"), pv_benefits=pv("benefits"), pv_side=pv("side"),
               roi=npv / pv("costs"), payback=payback, cum_end=cum,
               pv_tokens=pv("tokens") + pv("ops_tokens"), pv_capacity=pv("capacity"), pv_maint=pv("maintenance"),
               npv_no_side=npv + pv("side"))
    res["breakeven_price_mult"] = 1 + npv / res["pv_tokens"] * price_mult if res["pv_tokens"] else None
    return rows, net, res

if __name__ == "__main__":
    d, S = load()
    for s, P in S.items():
        _, _, r = run(P)
        print(s, {k: (round(v, 3) if isinstance(v, float) else v) for k, v in r.items()})
