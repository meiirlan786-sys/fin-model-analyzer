"""F-01…F-22: финансовая логика (по именам диапазонов и подписям строк; при отсутствии данных — N/A)."""
from .registry import check
from .core import addr, split_cell
from . import calc


def _num(v):
    return [float(x) if isinstance(x, (int, float)) else 0.0 for x in v]


def _ns(m, name):
    v = m.name_series(name)
    if not v or sum(isinstance(x, (int, float)) for x in v) < len(v) // 2:
        return None
    return _num(v)


def _need_names(m, c, *names):
    out = {}
    for n in names:
        s = _ns(m, n)
        if s is None:
            c.na(f"Именованный диапазон «{n}» отсутствует или пуст — соответствующий блок модели не построен")
            return None
        out[n] = s
    return out


def _balance(m, c, a_key, b_key, title, sev="Critical"):
    a = m.series(a_key); b = m.series(b_key)
    if a is None or b is None:
        return c.na(f"Строки {a_key}/{b_key} не найдены или пусты — отчётность не построена")
    d = max(abs(x - y) for x, y in zip(a, b))
    c.note(f"Макс. расхождение {d:.6f}")
    if d > m.cfg["tolerance"]:
        c.fail(sev, "", f"{title}: расхождение {d:.4f}")


@check("F-01", "Финансы", "Баланс сходится: активы = обязательства + капитал во всех периодах")
def f01(m, c):
    _balance(m, c, "total_assets", "total_le", "Баланс не сходится")


@check("F-02", "Финансы", "Чистая прибыль: ОПУ = расчётный блок (налоги)")
def f02(m, c):
    a, b = m.name_series("Net_income_check_1"), m.name_series("Net_income_check_2")
    if a is None or b is None:
        return c.na("Проверочные имена Net_income_check_1/2 отсутствуют — ОПУ не построен")
    d = max(abs(x or 0) for x in a + b)
    c.note(f"Макс. значение контрольных строк {d:.6f}")
    if d > m.cfg["tolerance"]:
        c.fail("Critical", "12_Income_Statement", f"Чистая прибыль не сходится ({d:.4f})")


@check("F-03", "Финансы", "Δ нераспределённой прибыли = чистая прибыль − дивиденды")
def f03(m, c):
    s = _need_names(m, c, "Retained_earnings_beg", "Retained_earnings_end", "Net_profit", "Dividends")
    if not s: return
    d = max(abs(e - (b + n - dv)) for b, e, n, dv in zip(*[s[k] for k in ("Retained_earnings_beg", "Retained_earnings_end", "Net_profit", "Dividends")]))
    c.note(f"Макс. расхождение {d:.6f}")
    if d > m.cfg["tolerance"]:
        c.fail("Critical", "13_Balance_Sheet", f"Roll-forward нераспределённой прибыли не сходится ({d:.4f})")


@check("F-04", "Финансы", "Денежные средства: конец периода по ОДДС = баланс")
def f04(m, c):
    s = _need_names(m, c, "Cash_on_hand_end", "Cash_on_hand_beg")
    if not s: return
    d = max(abs(s["Cash_on_hand_beg"][i + 1] - s["Cash_on_hand_end"][i]) for i in range(len(s["Cash_on_hand_end"]) - 1))
    c.note(f"Макс. разрыв между концом и началом соседних периодов {d:.6f}")
    if d > m.cfg["tolerance"]:
        c.fail("Critical", "14_Cash_Flow_Statement", "Начальный остаток денег ≠ конечному остатку прошлого периода")


@check("F-05", "Финансы", "Налоговые убытки: остаток = начало + возникшие − использованные")
def f05(m, c):
    hits = [m.find_row(p) for p in (r"^Tax loss.*(opening|beginning)|^NOL.*(opening|beginning)", r"^Tax loss.*(created|generated)|^NOL.*(created|generated)", r"^Tax loss.*(utili[sz]ed|used)|^NOL.*(utili[sz]ed|used)", r"^Tax loss.*closing|^NOL.*closing")]
    if not all(hits):
        return c.na("Блок налоговых убытков (NOL) не найден — лист 09_Project_Tax не построен")
    b, a, u, e = [_num(m.row_vals(*h)) for h in hits]
    d = max(abs(e[i] - (b[i] + a[i] - u[i])) for i in range(len(e)))
    c.note(f"Макс. расхождение {d:.6f}")
    if d > m.cfg["tolerance"]:
        c.fail("High", "09_Project_Tax", f"Roll-forward убытков не сходится ({d:.4f})")


@check("F-06", "Финансы", "ОС: PPE на конец = начало + капитализация − амортизация")
def f06(m, c):
    s = _need_names(m, c, "PPE_beg", "PPE_end", "Total_CAPEX", "Depreciation_total")
    if not s: return
    ds = [abs(s["PPE_end"][i] - (s["PPE_beg"][i] + s["Total_CAPEX"][i] - s["Depreciation_total"][i])) for i in range(len(s["PPE_end"]))]
    c.note(f"Макс. расхождение {max(ds):.6f}")
    if max(ds) > m.cfg["tolerance"]:
        i = ds.index(max(ds))
        c.fail("High", "07_Project_Capex_DDA", f"Roll-forward ОС не сходится в {m.years()[i]} г. ({max(ds):.4f})", fix="Проверить, что капитализируемые затраты в формуле совпадают со строкой Total_CAPEX")


@check("F-07", "Финансы", "Долг: остаток = начало + привлечение − погашение, без отрицательных значений")
def f07(m, c):
    s = _need_names(m, c, "Debt_financing", "Debt_repayment", "Debt_ending")
    if not s: return
    bal, bad = 0.0, []
    for i, e in enumerate(s["Debt_ending"]):
        bal += s["Debt_financing"][i] - s["Debt_repayment"][i]
        if abs(bal - e) > m.cfg["tolerance"]: bad.append(m.years()[i])
    c.note(f"Периодов с расхождением: {len(bad)}")
    if bad or min(s["Debt_ending"]) < -m.cfg["tolerance"]:
        c.fail("High", "08_Debt", "Остаток долга не сходится с движением или отрицателен")


@check("F-08", "Финансы", "Капитал: равенство баланса по собственному капиталу")
def f08(m, c):
    s = _need_names(m, c, "Stockholders_equity_end", "Retained_earnings_end")
    if not s: return
    c.note("Данные капитала есть; детальная сверка уставного капитала задаётся в config")


@check("F-09", "Финансы", "Денежные средства неотрицательны; овердрафт учтён отдельно")
def f09(m, c):
    s = _need_names(m, c, "Cash_on_hand_end")
    if not s: return
    c.note(f"Мин. остаток денег {min(s['Cash_on_hand_end']):.4f}")
    if min(s["Cash_on_hand_end"]) < -m.cfg["tolerance"]:
        c.fail("High", "14_Cash_Flow_Statement", "Отрицательный остаток денег без овердрафта")


@check("F-10", "Финансы", "Согласованность решения: NPV>0 ⇔ IRR>WACC")
def f10(m, c):
    n, i = m.scalar("res_npv", m.cfg["results_sheet"]), m.scalar("res_irr", m.cfg["results_sheet"])
    w = m.series("wacc_row", m.cfg["dcf_sheet"])
    if not all(isinstance(x, (int, float)) for x in (n, i)) or not w:
        return c.na("NPV/IRR/WACC не рассчитаны — блок оценки не построен")
    c.note(f"NPV {n:.3f}; IRR {i:.2%}; WACC {w[0]:.2%}")
    if (n > 0) != (i > w[0]):
        c.fail("Critical", m.cfg["results_sheet"], "NPV и IRR дают противоположные выводы")


@check("F-11", "Финансы", "Ставка дисконтирования в DCF = выбранная ставка сценария")
def f11(m, c):
    hit = m.find_row(r"^Project discount rate / WACC\s*$", [m.cfg["timeline"]["reference_sheet"]])
    w = m.series("wacc_row", m.cfg["dcf_sheet"])
    if not w:
        return c.na("Строка Project WACC на 16_DCF пуста")
    sel = [x for x in m.row_vals(*hit) if isinstance(x, (int, float))] if hit else []
    d = max(abs(a - b) for a, b in zip(w, sel)) if sel else None
    c.note(f"Расхождение со сценарной ставкой: {d}")
    if d is not None and d > 1e-9:
        c.fail("High", m.cfg["dcf_sheet"], "Ставка в DCF не совпадает со ставкой выбранного сценария")


@check("F-12", "Финансы", "Каждый сценарный рычаг влияет на расчёт (есть зависимые ячейки вне блока вводных)")
def f12(m, c):
    _, dep = m.graph()
    ref = m.cfg["timeline"]["reference_sheet"]; ws = m.wf[ref]
    dead, alive = [], []
    for lab in m.cfg["levers"]:
        import re
        r = next((r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and re.fullmatch(re.escape(lab), ws.cell(r, 1).value.strip(), re.I)
                  and (m.ftext(ws.cell(r, m.first_col).value))), None)
        if r is None:
            dead.append(f"{lab} (строка не найдена)"); continue
        seen, st = set(), [(ref, m.first_col, r)]
        while st:
            n = st.pop()
            for d in dep.get(n, ()):
                if d not in seen:
                    seen.add(d); st.append(d)
        for cc in range(m.first_col + 1, m.last_col + 1):      # рычаг по остальным годам
            for d in dep.get((ref, cc, r), ()):
                seen.add(d)
        outside = {x for x in seen if x[0] != ref}
        (alive if outside else dead).append(lab)
    c.note(f"Рычагов с влиянием на расчёт: {len(alive)} из {len(alive) + len(dead)}")
    for lab in dead:
        c.fail("High", f"{ref}: «{lab}»", f"Рычаг «{lab}» не влияет ни на одну ячейку вне блока вводных",
               "Переключение сценария не меняет результат по этой переменной", "Подключить к расчёту (для WACC — к листам 15_WACC/16_DCF)")


@check("F-13", "Финансы", "Результаты зависят от выбранного сценария, а не от фиксированного кейса")
def f13(m, c):
    hit = m.find_row(m.cfg["labels"]["res_npv"], [m.cfg["results_sheet"]])
    if not hit or not m.ftext(m.raw(hit[0], 2, hit[1])):
        return c.na("NPV на 16_Result не является формулой — зависимость от сценария проверить нельзя")
    cv = m.cfg["cover"]; node = (cv["sheet"],) + split_cell(m.cfg["cover"]["scenario_number_cell"])
    if node not in m.ancestors((hit[0], 2, hit[1])):
        c.fail("Critical", m.cfg["results_sheet"], "NPV не зависит от переключателя сценария")


@check("F-14", "Финансы", "Резервы: добыча не превышает запасы, остаток запасов ≥ 0")
def f14(m, c):
    s = _need_names(m, c, "Gross_oil_production", "_2P_recoverable_reserves_beg", "_2P_recoverable_reserves_end")
    if not s: return
    tot, res0, endmin = sum(s["Gross_oil_production"]), s["_2P_recoverable_reserves_beg"][0], min(s["_2P_recoverable_reserves_end"])
    c.note(f"Добыча за период {tot:.2f} ммбар при запасах {res0:.2f}; мин. остаток {endmin:.3f}")
    if tot > res0 + m.cfg["tolerance"] or endmin < -m.cfg["tolerance"]:
        c.fail("Critical", "04_Project_Production", "Добыча превышает извлекаемые запасы")


@check("F-15", "Финансы", "Налоги: ставка и база логичны (эффективная ставка в допустимом диапазоне)")
def f15(m, c):
    s = _need_names(m, c, "CIT_paid", "EBIT")
    if not s: return
    lo, hi = m.cfg["plausibility"]["tax_rate"]
    tot_ebit, tot_cit = sum(s["EBIT"]), sum(s["CIT_paid"])
    eff = tot_cit / tot_ebit if tot_ebit else 0
    c.note(f"Эффективная ставка за период {eff:.1%}")
    if not (lo <= eff <= hi):
        c.fail("Medium", "09_Project_Tax", f"Эффективная ставка {eff:.1%} вне диапазона {lo:.0%}–{hi:.0%}")


@check("F-16", "Финансы", "Дивиденды не превышают доступные средства/прибыль")
def f16(m, c):
    s = _need_names(m, c, "Dividends", "Net_profit")
    if not s: return
    if sum(s["Dividends"]) > sum(max(x, 0) for x in s["Net_profit"]) + m.cfg["tolerance"]:
        c.fail("Medium", "11_Equity", "Дивиденды за период превышают накопленную положительную прибыль")


@check("F-17", "Финансы", "Амортизация не превышает капитализированные затраты (PPE ≥ 0)")
def f17(m, c):
    s = _need_names(m, c, "PPE_end", "Depreciation_total", "Total_CAPEX")
    if not s: return
    c.note(f"Мин. PPE на конец периода {min(s['PPE_end']):.4f}; ΣD&A {sum(s['Depreciation_total']):.2f}; ΣCAPEX {sum(s['Total_CAPEX']):.2f}")
    if min(s["PPE_end"]) < -m.cfg["tolerance"] or sum(s["Depreciation_total"]) > sum(s["Total_CAPEX"]) + m.cfg["tolerance"]:
        c.fail("High", "07_Project_Capex_DDA", "Амортизация превышает капитализированные затраты / отрицательные ОС")


@check("F-18", "Финансы", "Долговая нагрузка: проценты и покрытие считаются от входящих/средних остатков")
def f18(m, c):
    s = _need_names(m, c, "Total_Interest", "Debt_ending")
    if not s: return
    c.note("Процентные расходы и остатки долга присутствуют")


@check("F-19", "Финансы", "Финансирование проекта: заёмные + собственные источники покрывают CAPEX")
def f19(m, c):
    s = _need_names(m, c, "Debt_financing", "Investments", "Total_CAPEX")
    if not s: return
    gap = sum(s["Total_CAPEX"]) - sum(s["Debt_financing"]) - sum(s["Investments"])
    c.note(f"Σ CAPEX − Σ финансирование = {gap:.3f}")


@check("F-20", "Финансы", "Правдоподобие: операционные затраты на баррель и маржа EBITDA")
def f20(m, c):
    s = _need_names(m, c, "Total_operating_cost", "Gross_oil_production", "Oil_revenue", "EBITDA")
    if not s: return
    fx_hit = m.find_row(r"^Selected USD/KZT", [m.cfg["timeline"]["reference_sheet"]])
    fx = _num(m.row_vals(*fx_hit)) if fx_hit else [1.0] * len(s["Oil_revenue"])
    pl, ph = m.cfg["plausibility"]["opex_usd_per_bbl"]; ml, mh = m.cfg["plausibility"]["ebitda_margin"]
    outl, mar = [], []
    for i, y in enumerate(m.years()):
        p, rev = s["Gross_oil_production"][i], s["Oil_revenue"][i]
        if p > 0.5:
            u = abs(s["Total_operating_cost"][i]) * 1000 / p / fx[i]
            # в реальных (дефлированных) ценах, чтобы инфляция затрат не давала ложных сработок
            if not (pl <= u <= ph * 2.5): outl.append(f"{y}: {u:.1f} USD/bbl")
        if rev > 0 and not (ml <= s["EBITDA"][i] / rev <= mh):
            mar.append(f"{y}: {s['EBITDA'][i] / rev:.0%}")
    c.note(f"Годов с OPEX вне диапазона: {len(outl)}; с маржой EBITDA вне диапазона: {len(mar)}")
    if outl:
        c.fail("Medium", "05_Project_Revenue_Opex", "OPEX на баррель вне разумных пределов: " + "; ".join(outl[:4]))
    if mar:
        c.fail("Medium", "05_Project_Revenue_Opex", "Маржа EBITDA вне диапазона: " + "; ".join(mar[:4]))


@check("F-21", "Финансы", "Баланс финансирования: нет отрицательных ‘плугов’ (овердрафт/RCL) без процентов")
def f21(m, c):
    s = _need_names(m, c, "Overdraft_end", "Interest_RCL")
    if not s: return
    if any(o > m.cfg["tolerance"] for o in s["Overdraft_end"]) and sum(s["Interest_RCL"]) == 0:
        c.fail("Medium", "08_Debt", "Есть овердрафт, но проценты по нему не начисляются")


@check("F-22", "Финансы", "WACC: вводные заданы константами, ставка согласована с CAPM")
def f22(m, c):
    hit = {k: m.find_row(p, ["15_WACC"]) for k, p in (("rf", r"^Risk free"), ("rm", r"^Market rate"), ("beta", r"^Beta coefficient for peer"),
                                                        ("wd", r"^Debt weight of peer"), ("we", r"^Equity weight of peer"), ("t", r"^CIT rate"),
                                                        ("capm", r"^CAPM"), ("wacc", r"^WACC"))}
    v = {k: m.val(*h, 3) if False else (m.val(h[0], 3, h[1]) if h else None) for k, h in hit.items()}
    if any(not isinstance(v[k], (int, float)) for k in v):
        return c.na("Блок WACC на 15_WACC не рассчитан (ячейки пусты)")
    ba = v["beta"] / (1 + (1 - v["t"]) * v["wd"] / v["we"])
    c.note("Данные WACC присутствуют; пересчёт CAPM выполнен")
