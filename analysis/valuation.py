"""Независимая DCF-оценка: сборка FCF из компонентов модели и инвестиционные метрики.

Все функции векторизованы (numpy): одна и та же функция считает и базовый случай,
и 10 000 прогонов Монте-Карло (массив формы [N, T]).
"""
from dataclasses import dataclass, field
from typing import Dict, List, Optional
import numpy as np


def _cost(x):
    """Затраты приводим к положительным числам независимо от конвенции знаков модели."""
    if x is None:
        return None
    a = np.asarray(x, float)
    return -a if a.sum() < 0 else a


@dataclass
class Inputs:
    years: List[int]
    revenue: Optional[np.ndarray] = None
    opex: Optional[np.ndarray] = None
    fiscal: Optional[np.ndarray] = None
    capex: Optional[np.ndarray] = None
    wc: Optional[np.ndarray] = None
    dep: Optional[np.ndarray] = None
    tax: Optional[np.ndarray] = None          # налог из модели (если есть данные)
    fcf_model: Optional[np.ndarray] = None    # FCF из модели (если есть данные)
    production: Optional[np.ndarray] = None
    wacc: float = 0.12
    cit_rate: float = 0.20
    val_year: Optional[int] = None
    notes: List[str] = field(default_factory=list)

    @property
    def T(self):
        return len(self.years)

    def z(self):
        return np.zeros(self.T)

    @property
    def t(self):
        """Период дисконтирования (конвенция конца года)."""
        vy = self.val_year if self.val_year is not None else self.years[0] - 1
        return np.array([y - vy for y in self.years], float)

    @property
    def can_rebuild(self):
        return self.revenue is not None and self.capex is not None


def corporate_tax(ebit, rate):
    """Налог на прибыль с переносом убытков (NOL). ebit: [..., T]."""
    ebit = np.asarray(ebit, float)
    nol = np.zeros(ebit.shape[:-1]); out = np.zeros_like(ebit)
    for i in range(ebit.shape[-1]):
        e = ebit[..., i]
        used = np.minimum(nol, np.maximum(e, 0))
        base = np.maximum(e, 0) - used
        nol = nol - used + np.maximum(-e, 0)
        out[..., i] = base * rate
    return out


def build_fcf(inp: Inputs, price=1.0, volume=1.0, opex_m=1.0, capex_m=1.0, delay=0, cit_rate=None):
    """FCF = Выручка − OPEX − фискальные платежи − налог на прибыль − ΔNWC − CAPEX.
    Множители могут быть скалярами или массивами формы [N, 1] (Монте-Карло)."""
    rate = inp.cit_rate if cit_rate is None else cit_rate
    z = inp.z()
    rev0 = np.asarray(inp.revenue, float)
    opx0 = _cost(inp.opex) if inp.opex is not None else z
    fis0 = _cost(inp.fiscal) if inp.fiscal is not None else z
    dep0 = _cost(inp.dep) if inp.dep is not None else z
    wc0 = np.asarray(inp.wc, float) if inp.wc is not None else z
    cpx0 = _cost(inp.capex)

    def shift(a):
        if not delay:
            return a
        a = np.asarray(a, float)
        return np.concatenate([np.zeros(a.shape[:-1] + (delay,)), a[..., :-delay]], axis=-1)

    # фискальные платежи в простейшем виде пропорциональны выручке; OPEX — частично переменный (50% от объёма)
    p = np.asarray(price, float); v = np.asarray(volume, float); o = np.asarray(opex_m, float); c = np.asarray(capex_m, float)
    rev = shift(rev0) * p * v
    opx = shift(opx0) * o * (0.5 + 0.5 * v)
    fis = shift(fis0) * p * v
    wc = shift(wc0) * p * v
    cpx = cpx0 * c + 0 * p                   # CAPEX не сдвигается задержкой (стройка идёт, нефть позже)
    dep = dep0 * c + 0 * p
    ebit = rev - opx - fis - dep
    tax_est = corporate_tax(ebit, rate)
    if inp.tax is not None:
        # налог модели + приращение расчётного налога относительно базы (база воспроизводится точно)
        base_tax = corporate_tax(rev0 - opx0 - fis0 - dep0, rate)
        tax = _cost(inp.tax) + (tax_est - base_tax)
    else:
        tax = tax_est
    fcf = rev - opx - fis - tax - wc - cpx
    return {"Выручка": rev, "OPEX": -opx, "Фискальные платежи": -fis, "Налог на прибыль": -tax,
            "ΔNWC": -wc, "CAPEX": -cpx, "EBITDA": rev - opx - fis, "EBIT": ebit, "FCF": fcf}


def model_based_fcf(inp: Inputs, **kw):
    """Если в модели есть собственный FCF — берём его за базу и добавляем приращение от изменения драйверов."""
    if inp.fcf_model is not None and inp.can_rebuild:
        base = build_fcf(inp)["FCF"]; flex = build_fcf(inp, **kw)["FCF"]
        return np.asarray(inp.fcf_model, float) + (flex - base)
    if inp.fcf_model is not None:
        return np.asarray(inp.fcf_model, float)
    return build_fcf(inp, **kw)["FCF"]


# ---------------- метрики ----------------
def npv(rate, fcf, t):
    rate = np.asarray(rate, float)
    if rate.ndim == 1:
        rate = rate[:, None]
    return (np.asarray(fcf) / (1 + rate) ** t).sum(-1)


def irr(fcf, t, lo=-0.9, hi=3.0, it=60):
    """IRR = ставка, при которой NPV переходит из «+» в «−».
    Сначала сетка ставок ищет первый такой переход (это корректно и при оттоке в конце проекта —
    затратах на ликвидацию, — когда у потока несколько смен знака), затем бисекция уточняет корень.
    Векторизовано по строкам; NaN, если перехода нет."""
    f = np.atleast_2d(np.asarray(fcf, float))
    g = np.concatenate([np.linspace(lo, -0.05, 18), np.linspace(-0.04, 0.6, 129), np.linspace(0.62, hi, 60)])
    V = np.stack([npv(np.full(f.shape[0], r), f, t) for r in g], axis=1)          # [N, G]
    cross = (V[:, :-1] > 0) & (V[:, 1:] <= 0)
    ok = cross.any(1)
    k = np.argmax(cross, axis=1)
    lo = g[k]; hi = g[k + 1]
    flo = npv(lo, f, t)
    for _ in range(it):
        mid = (lo + hi) / 2; fm = npv(mid, f, t)
        left = flo * fm < 0
        hi = np.where(left, mid, hi); lo = np.where(left, lo, mid); flo = np.where(left, flo, fm)
    r = np.where(ok, (lo + hi) / 2, np.nan)
    return r if np.ndim(fcf) > 1 else float(r[0])


def mirr(fcf, t, finance, reinvest):
    f = np.asarray(fcf, float); n = t[-1]
    pos = (np.where(f > 0, f, 0) * (1 + reinvest) ** (n - t)).sum()
    neg = (np.where(f < 0, f, 0) / (1 + finance) ** t).sum()
    if neg >= 0 or pos <= 0:
        return None
    return (pos / -neg) ** (1 / n) - 1


def payback(flows, t):
    """Срок окупаемости (лет от даты оценки) с интерполяцией внутри года; None — не окупается."""
    cum = 0.0
    for i, f in enumerate(flows):
        prev = cum; cum += f
        if prev < 0 <= cum and f != 0:
            return float(t[i] - 1 + (-prev / f))
    return None


def metrics(inp: Inputs, fcf, wacc=None):
    w = inp.wacc if wacc is None else wacc
    t = inp.t; f = np.asarray(fcf, float)
    df = 1 / (1 + w) ** t
    pv = f * df
    cum = np.cumsum(f)
    capex = _cost(inp.capex) if inp.capex is not None else np.where(f < 0, -f, 0)
    pv_inv = float((capex * df).sum()) or float(-(np.where(f < 0, f, 0) * df).sum())
    n = float(pv.sum())
    r = irr(f, t)
    pb = payback(f, t); dpb = payback(pv, t)
    vy = (inp.val_year if inp.val_year is not None else inp.years[0] - 1)
    return {
        "NPV": n,
        "IRR": None if r is None or np.isnan(r) else float(r),
        "MIRR": mirr(f, t, w, w),
        "PI": (1 + n / pv_inv) if pv_inv else None,
        "Payback": pb, "Payback year": (vy + int(np.ceil(pb))) if pb is not None else None,
        "DPayback": dpb, "DPayback year": (vy + int(np.ceil(dpb))) if dpb is not None else None,
        "Peak funding": float(max(0.0, -cum.min())),
        "Total CAPEX": float(capex.sum()),
        "Σ FCF": float(f.sum()),
        "WACC": w,
        "PV": pv, "Cumulative": cum, "Cumulative PV": np.cumsum(pv), "DF": df,
    }
