"""A-01…A-10: арифметика и логика расчёта DCF."""
import math
from .registry import check
from .core import addr, split_cell
from . import calc


def _tol(m):
    return m.cfg["tolerance"]


def _res(m, key):
    v = m.scalar(key, m.cfg["results_sheet"])
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _need(m, c, *keys):
    s = {}
    for k in keys:
        x = m.series(k, m.cfg["dcf_sheet"])
        if x is None:
            c.na(f"Строка «{m.cfg['labels'][k]}» на листе {m.cfg['dcf_sheet']} не найдена или пуста — блок DCF не заполнен")
            return None
        s[k] = x
    return s


def _rate(w):
    return w[0]


@check("A-01", "Арифметика", "Накопленный недисконтированный FCF = нарастающая сумма FCF")
def a01(m, c):
    s = _need(m, c, "fcf", "cum_fcf")
    if not s: return
    exp = calc.cumulative(s["fcf"]); d = max(abs(a - b) for a, b in zip(exp, s["cum_fcf"]))
    c.note(f"Макс. расхождение {d:.6f} (допуск {_tol(m)})")
    if d > _tol(m):
        i = max(range(len(exp)), key=lambda k: abs(exp[k] - s["cum_fcf"][k]))
        c.fail("High", addr(m.cfg["dcf_sheet"], m.first_col + i, 15), f"Расхождение {d:.4f} в {m.years()[i]} г.", "Искажает срок окупаемости и пиковое финансирование")


@check("A-02", "Арифметика", "Накопленная приведённая стоимость = нарастающая сумма PV")
def a02(m, c):
    s = _need(m, c, "pv", "cum_pv")
    if not s: return
    exp = calc.cumulative(s["pv"]); d = max(abs(a - b) for a, b in zip(exp, s["cum_pv"]))
    c.note(f"Макс. расхождение {d:.6f}")
    if d > _tol(m):
        c.fail("High", m.cfg["dcf_sheet"], f"Расхождение накопленного PV {d:.4f}")


@check("A-03", "Арифметика", "NPV = Σ FCF / (1+WACC)^t; сумма PV-строки равна NPV модели")
def a03(m, c):
    s = _need(m, c, "fcf", "pv", "wacc_row")
    n = _res(m, "res_npv")
    if not s: return
    if n is None:
        return c.na("Показатель «Project NPV» на 16_Result не рассчитан")
    r = _rate(s["wacc_row"]); mine = calc.npv(r, s["fcf"]); pvsum = sum(s["pv"])
    c.note(f"NPV модели {n:.4f}; независимый {mine:.4f}; сумма PV {pvsum:.4f} (WACC {r:.2%})")
    if abs(mine - n) > _tol(m) or abs(pvsum - n) > _tol(m):
        c.fail("Critical", m.cfg["results_sheet"], f"NPV модели {n:.4f} ≠ независимый {mine:.4f}", "Неверная ключевая метрика инвестиционного решения", "Проверить период дисконтирования и ставку")


@check("A-04", "Арифметика", "IRR: NPV при ставке IRR равен нулю")
def a04(m, c):
    s = _need(m, c, "fcf")
    i = _res(m, "res_irr")
    if not s: return
    if i is None:
        return c.na("Показатель «Project IRR» не рассчитан")
    mine = calc.irr(s["fcf"]); z = calc.npv(i, s["fcf"])
    c.note(f"IRR модели {i:.4%}; независимый {mine if mine is None else format(mine, '.4%')}; NPV(IRR)={z:.5f}")
    if abs(z) > max(_tol(m), 1e-2) or (mine is not None and abs(mine - i) > 1e-4):
        c.fail("Critical", m.cfg["results_sheet"], "IRR модели не обнуляет NPV", "Неверная ставка доходности проекта")


@check("A-05", "Арифметика", "Окупаемость: дисконтированный срок не короче простого; значения согласованы с накопленными потоками")
def a05(m, c):
    s = _need(m, c, "fcf", "pv")
    pb, dpb = _res(m, "res_payback"), _res(m, "res_dpayback")
    if not s: return
    mine, dmine = calc.payback(s["fcf"]), calc.payback(s["pv"])
    c.note(f"Простой: модель {pb}, расчёт {mine}; дисконтированный: модель {dmine if dpb is None else dpb}, расчёт {dmine}")
    if dmine is not None and mine is not None and dmine < mine - 1e-9:
        c.fail("High", m.cfg["results_sheet"], "Дисконтированная окупаемость короче простой — логическая ошибка")
    for name, a, b in (("простая", pb, mine), ("дисконтированная", dpb, dmine)):
        if a is not None and b is not None and abs(a - b) > 0.01:
            c.fail("High", m.cfg["results_sheet"], f"{name} окупаемость: модель {a:.2f} vs расчёт {b:.2f}")


@check("A-06", "Арифметика", "Независимый пересчёт NPV, IRR, CAPEX, пикового финансирования")
def a06(m, c):
    s = _need(m, c, "fcf", "capex_cash", "wacc_row")
    if not s: return
    rows = {"NPV": (_res(m, "res_npv"), calc.npv(_rate(s["wacc_row"]), s["fcf"])),
            "CAPEX": (_res(m, "res_capex"), abs(sum(s["capex_cash"]))),
            "Peak funding": (_res(m, "res_peak"), -min(calc.cumulative(s["fcf"])))}
    ok, bad = [], []
    for k, (a, b) in rows.items():
        if a is None: continue
        (ok if abs(abs(a) - abs(b)) <= _tol(m) else bad).append(f"{k}: модель {a:.4f} / расчёт {b:.4f}")
    c.note("Сверено: " + "; ".join(ok + bad) if ok or bad else "Результаты не рассчитаны")
    for b in bad:
        c.fail("Critical", m.cfg["results_sheet"], "Расхождение независимого пересчёта: " + b)
    if not ok and not bad:
        c.na("Ни один итоговый показатель на 16_Result не рассчитан")


@check("A-07", "Арифметика", "Единицы измерения: проценты хранятся долями, подписи единиц присутствуют")
def a07(m, c):
    bad, nolabel = [], []
    for s in m.sheets:
        if s in ("00_Cover", "01_Lists"): continue
        ws = m.wf[s]
        for r in range(5, ws.max_row + 1):
            u, lab = ws.cell(r, 2).value, ws.cell(r, 1).value
            nums = [v for v in m.row_vals(s, r) if isinstance(v, (int, float)) and not isinstance(v, bool)]
            if not nums: continue
            if lab and u is None and len(nums) > 3:
                nolabel.append(f"{s}!A{r}")
            if isinstance(u, str) and u.strip() == "%" and max(abs(x) for x in nums) > 1.5:
                bad.append(f"{s}!A{r} («{str(lab)[:40]}», макс {max(abs(x) for x in nums):g})")
    c.note(f"Процентных строк со значениями >150%: {len(bad)}; числовых строк без единицы: {len(nolabel)}")
    if bad:
        c.fail("High", "; ".join(bad[:5]), "Процент записан не долей (ошибка в 100 раз)")
    if nolabel:
        c.fail("Low", ", ".join(nolabel[:8]), f"{len(nolabel)} числовых строк без единицы измерения в колонке B")


@check("A-08", "Арифметика", "Знаки: FCF = Выручка − затраты − налоги − ΔNWC − CAPEX (одна конвенция)")
def a08(m, c):
    s = _need(m, c, "fcf", "revenue", "total_cost", "fiscal", "cit", "wc", "capex_cash")
    if not s: return
    n = len(s["fcf"])
    def conv(sg):
        return max(abs(s["fcf"][i] - (s["revenue"][i] + sg * (s["total_cost"][i] + s["fiscal"][i] + s["cit"][i] + s["wc"][i] + s["capex_cash"][i]))) for i in range(n))
    d = {sg: conv(sg) for sg in (-1, 1)}
    best = min(d.values())
    c.note(f"Расхождение при расходах положительных: {d[-1]:.4f}, при отрицательных: {d[1]:.4f}")
    if best > _tol(m):
        c.fail("High", m.cfg["dcf_sheet"], "FCF не сходится с компонентами ни при одной конвенции знаков", "Знак одной из статей, вероятно, перепутан")


@check("A-09", "Арифметика", "Дисконтирование на конец года: период = год − год оценки, фактор = 1/(1+r)^t")
def a09(m, c):
    s = _need(m, c, "disc_period", "disc_factor", "wacc_row")
    if not s: return
    vd = m.val(m.cfg["cover"]["sheet"], *split_cell(m.cfg["cover"]["valuation_date_cell"]))
    y0 = vd.year if hasattr(vd, "year") else m.years()[0] - 1
    bad = []
    for i, y in enumerate(m.years()):
        if abs(s["disc_period"][i] - (y - y0)) > 1e-9 or abs(s["disc_factor"][i] - 1 / (1 + s["wacc_row"][i]) ** (y - y0)) > 1e-6:
            bad.append(str(y))
    c.note(f"Год оценки {y0}; периодов с расхождением: {len(bad)}")
    if bad:
        c.fail("High", m.cfg["dcf_sheet"], "Период/фактор дисконтирования не соответствует конвенции конца года в " + ", ".join(bad[:5]))


@check("A-10", "Арифметика", "Ключевой результат прослеживается до вводных (цепочка без разрывов)")
def a10(m, c):
    hit = m.find_row(m.cfg["labels"]["res_npv"], [m.cfg["results_sheet"]])
    if not hit: return c.na("Ячейка Project NPV не найдена")
    node = (hit[0], 2, hit[1])
    if not m.ftext(m.raw(*node)):
        return c.na("Project NPV на 16_Result — не формула (пусто): трассировка невозможна, блок результатов не построен")
    anc = m.ancestors(node)
    inputs = [x for x in anc if m.raw(*x) is not None and not m.ftext(m.raw(*x)) and not m.is_array_member(*x)]
    sheets = sorted({x[0] for x in anc})
    c.note(f"Предков: {len(anc)}; вводных константами: {len(inputs)}; листов в цепочке: {len(sheets)}")
    if len(inputs) == 0:
        c.fail("Critical", m.cfg["results_sheet"], "NPV не зависит ни от одной вводной ячейки")
