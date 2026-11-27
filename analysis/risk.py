"""Анализ рисков: чувствительность (торнадо, паук, двухфакторные таблицы), точки безубыточности,
сценарии и симуляция Монте-Карло. Всё считается в Python над независимым FCF, без пересчёта Excel."""
import numpy as np
from .valuation import model_based_fcf, npv, irr

DRIVERS = {            # ключ -> (подпись, аргумент build_fcf)
    "price":  ("Цена / тариф", "price"),
    "volume": ("Объём продаж", "volume"),
    "opex":   ("OPEX", "opex_m"),
    "capex":  ("CAPEX", "capex_m"),
    "wacc":   ("WACC", None),
}


def _npv_for(inp, wacc_m=1.0, **kw):
    f = model_based_fcf(inp, **kw)
    return float(npv(inp.wacc * wacc_m, f, inp.t))


def one_way(inp, steps=(-0.2, -0.1, 0.1, 0.2)):
    base = _npv_for(inp)
    rows = []
    for k, (lab, arg) in DRIVERS.items():
        r = {"Драйвер": lab, "key": k}
        for s in steps:
            r[f"{s:+.0%}"] = _npv_for(inp, wacc_m=1 + s) if arg is None else _npv_for(inp, **{arg: 1 + s})
        r["Размах"] = abs(r[f"{steps[-1]:+.0%}"] - r[f"{steps[0]:+.0%}"])
        rows.append(r)
    rows.sort(key=lambda r: -r["Размах"])
    return base, rows


def delay_test(inp, years=(1, 2, 3)):
    return [{"Задержка, лет": d, "NPV": _npv_for(inp, delay=d)} for d in years]


def two_way(inp, a="price", b="wacc", grid=(-0.2, -0.1, 0.0, 0.1, 0.2)):
    out = np.zeros((len(grid), len(grid)))
    for i, x in enumerate(grid):
        for j, y in enumerate(grid):
            kw = {}; wm = 1.0
            for key, val in ((a, x), (b, y)):
                if key == "wacc": wm = 1 + val
                else: kw[DRIVERS[key][1]] = 1 + val
            out[i, j] = _npv_for(inp, wacc_m=wm, **kw)
    return out


def breakeven(inp):
    """Насколько может ухудшиться драйвер, прежде чем NPV станет 0 (запас прочности)."""
    res = {}
    for k, (lab, arg) in DRIVERS.items():
        if arg is None:
            f = model_based_fcf(inp); r = irr(f, inp.t)
            res[k] = (lab, None if r is None or np.isnan(r) else r / inp.wacc - 1); continue
        worse = -1 if k in ("price", "volume") else 1
        g = lambda m: _npv_for(inp, **{arg: m})
        base = g(1.0)
        lo, hi = 1.0, 1.0 + worse * 3.0
        if base <= 0 or g(hi) > 0:
            res[k] = (lab, None if base <= 0 else float("inf")); continue
        for _ in range(60):
            mid = (lo + hi) / 2
            if g(mid) > 0: lo = mid
            else: hi = mid
        res[k] = (lab, (lo + hi) / 2 - 1)
    return res


SCENARIOS = {
    "Пессимистичный": dict(price=0.85, volume=0.90, opex_m=1.15, capex_m=1.15, wacc_m=1.15, delay=1),
    "Базовый":        dict(price=1.0, volume=1.0, opex_m=1.0, capex_m=1.0, wacc_m=1.0, delay=0),
    "Оптимистичный":  dict(price=1.10, volume=1.05, opex_m=0.95, capex_m=0.95, wacc_m=0.90, delay=0),
}


def scenarios(inp, presets=None):
    from .valuation import metrics
    rows = []
    for name, p in (presets or SCENARIOS).items():
        p = dict(p); wm = p.pop("wacc_m", 1.0)
        f = model_based_fcf(inp, **p)
        m = metrics(inp, f, inp.wacc * wm)
        rows.append({"Сценарий": name, "Цена": p.get("price", 1), "Объём": p.get("volume", 1), "OPEX": p.get("opex_m", 1),
                     "CAPEX": p.get("capex_m", 1), "WACC": inp.wacc * wm, "Задержка": p.get("delay", 0),
                     "NPV": m["NPV"], "IRR": m["IRR"], "PI": m["PI"], "Окупаемость": m["Payback"], "Дисконт. окупаемость": m["DPayback"],
                     "fcf": f})
    return rows


def monte_carlo(inp, n=10000, seed=42, price_sd=0.15, volume_sd=0.10, opex_rng=(0.9, 1.0, 1.25), capex_rng=(0.9, 1.0, 1.4), wacc_pp=0.02):
    """Цена ~ логнормаль, объём ~ нормаль, OPEX/CAPEX ~ треугольное (перерасход вероятнее экономии), WACC ~ равномерное ±pp."""
    rng = np.random.default_rng(seed)
    price = rng.lognormal(-price_sd ** 2 / 2, price_sd, n)
    volume = np.clip(rng.normal(1, volume_sd, n), 0.3, 1.7)
    opex = rng.triangular(*opex_rng, n)
    capex = rng.triangular(*capex_rng, n)
    wacc = np.clip(inp.wacc + rng.uniform(-wacc_pp, wacc_pp, n), 0.01, None)
    f = model_based_fcf(inp, price=price[:, None], volume=volume[:, None], opex_m=opex[:, None], capex_m=capex[:, None])
    npvs = npv(wacc, f, inp.t)
    irrs = irr(f[: min(n, 3000)], inp.t)
    def rank(x):
        return np.argsort(np.argsort(x)).astype(float)
    rn = rank(npvs)
    imp = {lab: float(np.corrcoef(rank(x), rn)[0, 1]) for lab, x in
           (("Цена", price), ("Объём", volume), ("OPEX", opex), ("CAPEX", capex), ("WACC", wacc))}
    q = np.percentile(npvs, [5, 25, 50, 75, 95])
    return {
        "npv": npvs, "irr": irrs[~np.isnan(irrs)],
        "mean": float(npvs.mean()), "std": float(npvs.std()),
        "p5": float(q[0]), "p25": float(q[1]), "p50": float(q[2]), "p75": float(q[3]), "p95": float(q[4]),
        "prob_loss": float((npvs < 0).mean()),
        "cvar5": float(npvs[npvs <= q[0]].mean()),
        "importance": dict(sorted(imp.items(), key=lambda kv: -abs(kv[1]))),
        "n": n,
        "params": {"Цена, σ": price_sd, "Объём, σ": volume_sd, "OPEX (мин, мода, макс)": opex_rng,
                   "CAPEX (мин, мода, макс)": capex_rng, "WACC, ± п.п.": wacc_pp},
    }
