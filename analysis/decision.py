"""Инвестиционное решение: сводим аудит, оценку и риски в один вывод с обоснованием."""


def decide(audit_status, met, mc, be, scen, currency=""):
    reasons, conditions, score = [], [], 0
    cur = f" {currency}" if currency else ""
    if met is None:
        return {"verdict": "НЕДОСТАТОЧНО ДАННЫХ", "color": "N/A", "score": None,
                "reasons": ["В модели не найдены выручка и CAPEX (или FCF) — оценить проект нельзя. Укажите строки вручную во вкладке «Структура»."],
                "conditions": []}

    n, i, w, pi = met["NPV"], met["IRR"], met["WACC"], met["PI"]
    if n > 0:
        score += 2; reasons.append(f"NPV положительный: {n:,.2f}{cur} при WACC {w:.1%} — проект создаёт стоимость.")
    else:
        score -= 3; reasons.append(f"NPV отрицательный: {n:,.2f}{cur} при WACC {w:.1%} — проект разрушает стоимость.")
    if i is not None:
        sp = i - w
        if sp > 0.03: score += 1; reasons.append(f"IRR {i:.1%} выше WACC на {sp*100:.1f} п.п. — есть запас доходности.")
        elif sp > 0: reasons.append(f"IRR {i:.1%} лишь немного выше WACC ({sp*100:.1f} п.п.) — запас доходности мал.")
        else: score -= 1; reasons.append(f"IRR {i:.1%} ниже WACC {w:.1%}.")
    if pi is not None:
        reasons.append(f"Индекс доходности PI = {pi:.2f}: каждая вложенная (дисконтированная) единица капзатрат возвращает {pi:.2f}.")
    if met["DPayback"] is not None:
        reasons.append(f"Дисконтированная окупаемость {met['DPayback']:.1f} лет ({met['DPayback year']} г.); пиковая потребность в финансировании {met['Peak funding']:,.1f}{cur}.")
    else:
        score -= 1; reasons.append("Проект не окупается в дисконтированных деньгах за горизонт модели.")

    if mc:
        p = mc["prob_loss"]
        if p < 0.10: score += 1; reasons.append(f"Монте-Карло: вероятность NPV<0 всего {p:.0%} (P5 = {mc['p5']:,.1f}{cur}).")
        elif p < 0.30: reasons.append(f"Монте-Карло: вероятность NPV<0 {p:.0%} — умеренный риск.")
        else: score -= 2; reasons.append(f"Монте-Карло: вероятность NPV<0 {p:.0%} — высокий риск.")
        top = next(iter(mc["importance"]))
        conditions.append(f"Главный драйвер риска — «{top}»: зафиксировать его (хеджирование, контракты, резерв).")

    for k, (lab, m) in (be or {}).items():
        if m is None or m == float("inf"):
            continue
        if k in ("price", "volume") and m > -0.10:
            conditions.append(f"Запас прочности по «{lab}» всего {abs(m):.0%}: падение больше обнуляет NPV.")
        if k in ("capex", "opex") and m < 0.15:
            conditions.append(f"Перерасход «{lab}» более {m:.0%} обнуляет NPV — нужен контроль бюджета.")

    if scen:
        d = next((s for s in scen if s["Сценарий"].startswith("Песс")), None)
        if d and d["NPV"] < 0 < n:
            conditions.append(f"В пессимистичном сценарии NPV = {d['NPV']:,.1f}{cur} — решение чувствительно к сочетанию рисков.")

    if audit_status == "ERROR":
        conditions.insert(0, "Аудит нашёл критические ошибки модели: цифры нужно подтвердить после их исправления.")
        score -= 1

    if n > 0 and score >= 3 and audit_status != "ERROR":
        v, c = "ИНВЕСТИРОВАТЬ", "OK"
    elif n > 0:
        v, c = "ИНВЕСТИРОВАТЬ С УСЛОВИЯМИ", "WARNING"
    else:
        v, c = "НЕ ИНВЕСТИРОВАТЬ", "ERROR"
    return {"verdict": v, "color": c, "score": score, "reasons": reasons, "conditions": conditions}
