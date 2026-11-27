"""Независимый пересчёт показателей инвестиционной оценки (не использует формулы модели)."""
from typing import List, Optional


def npv(rate, flows, t0=1):
    return sum(f / (1 + rate) ** (i + t0) for i, f in enumerate(flows))


def irr(flows, t0=1, lo=-0.99, hi=10.0):
    f = lambda r: npv(r, flows, t0)
    a, b = f(lo), f(hi)
    if a * b > 0:
        return None
    for _ in range(200):
        mid = (lo + hi) / 2
        fm = f(mid)
        if abs(fm) < 1e-12:
            return mid
        if a * fm < 0:
            hi = mid
        else:
            lo, a = mid, fm
    return (lo + hi) / 2


def payback(flows) -> Optional[float]:
    """Срок окупаемости в годах от даты оценки; None, если не окупается."""
    cum = 0.0
    for i, f in enumerate(flows):
        prev = cum
        cum += f
        if prev < 0 <= cum and f != 0:
            return i + (-prev / f)
    return None


def cumulative(xs):
    out, s = [], 0.0
    for x in xs:
        s += x; out.append(s)
    return out
