"""Финансовый анализ: коэффициенты рентабельности, долговой нагрузки, ликвидности и удельные показатели.
Считается только то, для чего в модели есть данные; остальное помечается как «нет данных»."""
import numpy as np


def _arr(m, k):
    l = m.get(k)
    return None if l is None or not l.nonzero else np.array(l.values, float)


def _div(a, b):
    with np.errstate(divide="ignore", invalid="ignore"):
        r = np.where(np.abs(b) > 1e-12, a / b, np.nan)
    return r


def _avg(x):
    """Средний остаток: (начало + конец) / 2; для первого года — конец."""
    prev = np.concatenate([[x[0]], x[:-1]])
    return (prev + x) / 2


def compute(mapping, flows):
    """mapping: item -> Line; flows: результат valuation.build_fcf (может быть None).
    Возвращает список (группа, показатель, формула, массив значений по годам, единица)."""
    rev = _arr(mapping, "revenue")
    ebitda = _arr(mapping, "ebitda")
    if ebitda is None and flows is not None:
        ebitda = np.asarray(flows["EBITDA"], float)
    ebit = np.asarray(flows["EBIT"], float) if flows is not None else None
    ni = _arr(mapping, "net_income")
    if ni is None and flows is not None:
        ni = np.asarray(flows["EBIT"] + flows["Налог на прибыль"], float)   # без учёта процентов (проектный уровень)
    ta, te, debt = _arr(mapping, "total_assets"), _arr(mapping, "total_equity"), _arr(mapping, "debt")
    ca, cl, intr = _arr(mapping, "cur_assets"), _arr(mapping, "cur_liab"), _arr(mapping, "interest")
    prod, capex = _arr(mapping, "production"), (np.abs(_arr(mapping, "capex")) if _arr(mapping, "capex") is not None else None)
    opex = np.abs(_arr(mapping, "opex")) if _arr(mapping, "opex") is not None else None
    fcf = np.asarray(flows["FCF"], float) if flows is not None else None

    out = []
    def add(g, name, formula, v, unit="%"):
        if v is not None:
            out.append((g, name, formula, np.asarray(v, float), unit))

    if rev is not None:
        add("Рентабельность", "Маржа EBITDA", "EBITDA / Выручка", _div(ebitda, rev) if ebitda is not None else None)
        add("Рентабельность", "Маржа EBIT", "EBIT / Выручка", _div(ebit, rev) if ebit is not None else None)
        add("Рентабельность", "Чистая маржа", "Чистая прибыль / Выручка", _div(ni, rev) if ni is not None else None)
        add("Рентабельность", "FCF-маржа", "FCF / Выручка", _div(fcf, rev) if fcf is not None else None)
        if opex is not None:
            add("Рентабельность", "Доля OPEX в выручке", "OPEX / Выручка", _div(opex, rev))
        if capex is not None:
            add("Инвестиции", "CAPEX / Выручка", "CAPEX / Выручка", _div(capex, rev))
    if ta is not None and ni is not None:
        add("Рентабельность", "ROA", "Чистая прибыль / средние активы", _div(ni, _avg(ta)))
    if te is not None and ni is not None:
        add("Рентабельность", "ROE", "Чистая прибыль / средний капитал", _div(ni, _avg(te)))
    if te is not None and debt is not None and ebit is not None:
        add("Рентабельность", "ROCE", "EBIT / (капитал + долг)", _div(ebit, _avg(te + debt)))
    if debt is not None and ebitda is not None:
        add("Долговая нагрузка", "Долг / EBITDA", "Долг / EBITDA", _div(debt, ebitda), "x")
    if debt is not None and te is not None:
        add("Долговая нагрузка", "Долг / Капитал", "Долг / (Долг + Капитал)", _div(debt, debt + te))
    if intr is not None and ebit is not None:
        add("Долговая нагрузка", "ISCR (покрытие процентов)", "EBIT / Проценты", _div(ebit, np.abs(intr)), "x")
    if ca is not None and cl is not None:
        add("Ликвидность", "Текущая ликвидность", "Оборотные активы / Краткосрочные обязательства", _div(ca, cl), "x")
    if prod is not None:
        if opex is not None:
            add("Удельные показатели", "OPEX на единицу объёма", "OPEX / объём", _div(opex, prod), "ден./ед.")
        if rev is not None:
            add("Удельные показатели", "Выручка на единицу объёма", "Выручка / объём", _div(rev, prod), "ден./ед.")
    return out


def summary(ratios):
    """Средние за период по годам с ненулевой деятельностью."""
    rows = []
    for g, n, f, v, u in ratios:
        vv = v[np.isfinite(v) & (v != 0)]
        rows.append({"Группа": g, "Показатель": n, "Формула": f, "Среднее": float(vv.mean()) if vv.size else None,
                     "Мин": float(vv.min()) if vv.size else None, "Макс": float(vv.max()) if vv.size else None, "Ед.": u})
    return rows
