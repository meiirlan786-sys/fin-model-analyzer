"""Полный отчёт в Excel: решение + аудит (листы auditor.report) + оценка, фин. анализ, риски. И JSON."""
import json, os, datetime as dt
import numpy as np
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from auditor import report as AR

F = "Arial"
H = PatternFill("solid", fgColor="1F4E78")


def _hdr(ws, r, cols):
    for i, t in enumerate(cols, 1):
        c = ws.cell(r, i, t); c.font = Font(name=F, bold=True, color="FFFFFF"); c.fill = H
        c.alignment = Alignment(wrap_text=True, vertical="center")


def _f(x):
    if x is None: return None
    if isinstance(x, (np.floating, np.integer)): x = x.item()
    if isinstance(x, float) and not np.isfinite(x): return None
    return x


def write(path, o):
    au = o.get("audit")
    if au:
        AR.write_excel(path, o["file"], au["results"], au.get("extra"))
        wb = load_workbook(path)
        wb["Summary"].title = "Аудит — сводка"
    else:
        from openpyxl import Workbook
        wb = Workbook(); wb.remove(wb.active)
    cur = o.get("currency") or ""
    d = o["decision"]; m = o.get("metrics")

    ws = wb.create_sheet("Решение", 0)
    ws["A1"] = f"Инвестиционное заключение: {o['file']}"; ws["A1"].font = Font(name=F, size=14, bold=True)
    ws["A2"] = f"Сформировано {dt.datetime.now():%d.%m.%Y %H:%M} · Financial Model Analyzer"; ws["A2"].font = Font(name=F, italic=True, color="666666")
    ws["A4"] = "Вывод"; ws["B4"] = d["verdict"]; ws["B4"].font = Font(name=F, bold=True, size=13); AR._color(ws["B4"], d["color"])
    ws["A5"] = "Статус модели (аудит)"; ws["B5"] = au["status"] if au else "не проводился"; AR._color(ws["B5"], ws["B5"].value)
    r = 7
    if m:
        ws.cell(r, 1, "Ключевые показатели").font = Font(name=F, bold=True); r += 1
        for k, lab, fmt in (("NPV", f"NPV, {cur}", "#,##0.00"), ("IRR", "IRR", "0.0%"), ("MIRR", "MIRR", "0.0%"), ("PI", "Индекс доходности PI", "0.00"),
                            ("WACC", "WACC", "0.0%"), ("Payback", "Простая окупаемость, лет", "0.0"), ("DPayback", "Дисконтированная окупаемость, лет", "0.0"),
                            ("Peak funding", f"Пиковое финансирование, {cur}", "#,##0.0"), ("Total CAPEX", f"CAPEX всего, {cur}", "#,##0.0")):
            ws.cell(r, 1, lab); c = ws.cell(r, 2, _f(m[k])); c.number_format = fmt; r += 1
        mc = o.get("mc")
        if mc:
            for lab, v, fmt in (("Монте-Карло: P(NPV<0)", mc["prob_loss"], "0.0%"), ("Монте-Карло: ожидаемый NPV", mc["mean"], "#,##0.0"),
                                ("Монте-Карло: P5 / P95", f"{mc['p5']:,.1f} / {mc['p95']:,.1f}", None)):
                ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.number_format = fmt or "General"; r += 1
    r += 1
    ws.cell(r, 1, "Обоснование").font = Font(name=F, bold=True); r += 1
    for x in d["reasons"]:
        ws.cell(r, 1, "•"); ws.cell(r, 2, x).alignment = Alignment(wrap_text=True); r += 1
    if d["conditions"]:
        r += 1; ws.cell(r, 1, "Условия и риски").font = Font(name=F, bold=True); r += 1
        for x in d["conditions"]:
            ws.cell(r, 1, "•"); ws.cell(r, 2, x).alignment = Alignment(wrap_text=True); r += 1
    notes = (o["inputs"].notes if o.get("inputs") else []) + ([o["fcf_source"]] if o.get("fcf_source") else [])
    if notes:
        r += 1; ws.cell(r, 1, "Допущения расчёта").font = Font(name=F, bold=True); r += 1
        for x in notes:
            ws.cell(r, 2, x).alignment = Alignment(wrap_text=True); r += 1
    ws.column_dimensions["A"].width = 38; ws.column_dimensions["B"].width = 110

    # --- DCF ---
    if m:
        inp = o["inputs"]; ws = wb.create_sheet("Оценка DCF", 1)
        ws["A1"] = f"Независимый DCF ({o['fcf_source']}), {cur}"; ws["A1"].font = Font(name=F, bold=True, size=12)
        _hdr(ws, 3, ["Статья"] + inp.years)
        rows = []
        if o.get("flows"):
            for k in ("Выручка", "OPEX", "Фискальные платежи", "EBITDA", "Налог на прибыль", "ΔNWC", "CAPEX"):
                rows.append((k, o["flows"][k]))
        rows += [("FCF", o["fcf"]), ("Период дисконтирования", inp.t), ("Коэффициент дисконтирования", m["DF"]),
                 ("PV FCF", m["PV"]), ("Накопленный FCF", m["Cumulative"]), ("Накопленный PV", m["Cumulative PV"])]
        for i, (lab, v) in enumerate(rows, 4):
            ws.cell(i, 1, lab).font = Font(name=F, bold=lab in ("FCF", "PV FCF"))
            for j, x in enumerate(v, 2):
                c = ws.cell(i, j, _f(float(x))); c.number_format = "0.0000" if "оэфф" in lab else "#,##0.00"
        ws.column_dimensions["A"].width = 30
        fr = 4 + [x[0] for x in rows].index("FCF")
        ch = BarChart(); ch.title = "FCF по годам"; ch.height = 7; ch.width = 22
        ch.add_data(Reference(ws, min_col=1, max_col=len(inp.years) + 1, min_row=fr), from_rows=True, titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, max_col=len(inp.years) + 1, min_row=3))
        ws.add_chart(ch, f"A{len(rows) + 6}")

    # --- Фин. анализ ---
    if o.get("ratios"):
        ws = wb.create_sheet("Фин. анализ", 2); yrs = o["md"].years
        _hdr(ws, 1, ["Группа", "Показатель", "Формула", "Ед."] + yrs)
        for i, (g, n, f, v, u) in enumerate(o["ratios"], 2):
            for j, x in enumerate([g, n, f, u], 1): ws.cell(i, j, x)
            for j, x in enumerate(v, 5):
                c = ws.cell(i, j, _f(float(x))); c.number_format = "0.0%" if u == "%" else "#,##0.00"
        for col, w in zip("ABCD", (20, 30, 40, 9)): ws.column_dimensions[col].width = w

    # --- Риски ---
    if o.get("tornado"):
        ws = wb.create_sheet("Чувствительность", 3)
        ws["A1"] = f"NPV базовый: {o['sens_base']:,.2f} {cur}"; ws["A1"].font = Font(name=F, bold=True)
        cols = [k for k in o["tornado"][0] if k not in ("key", "Драйвер", "Размах")]
        _hdr(ws, 3, ["Драйвер"] + cols + ["Размах"])
        for i, row in enumerate(o["tornado"], 4):
            ws.cell(i, 1, row["Драйвер"])
            for j, k in enumerate(cols + ["Размах"], 2):
                ws.cell(i, j, _f(row[k])).number_format = "#,##0.00"
        r = 5 + len(o["tornado"])
        ws.cell(r, 1, "Запас прочности (изменение драйвера до NPV = 0)").font = Font(name=F, bold=True); r += 1
        for k, (lab, v) in o["breakeven"].items():
            ws.cell(r, 1, lab); ws.cell(r, 2, "не обнуляет" if v == float("inf") else (_f(v) if v is not None else "NPV ≤ 0 уже в базе")).number_format = "+0.0%;-0.0%"; r += 1
        grid = (-0.2, -0.1, 0, 0.1, 0.2)
        for title, key in (("Цена (строки) × WACC (колонки)", "grid_price_wacc"), ("Цена (строки) × CAPEX (колонки)", "grid_price_capex")):
            r += 1; ws.cell(r, 1, f"NPV: {title}").font = Font(name=F, bold=True); r += 1
            for j, g in enumerate(grid, 2): ws.cell(r, j, g).number_format = "+0%;-0%;0%"
            for i, g in enumerate(grid):
                ws.cell(r + 1 + i, 1, g).number_format = "+0%;-0%;0%"
                for j in range(len(grid)):
                    c = ws.cell(r + 1 + i, 2 + j, float(o[key][i, j])); c.number_format = "#,##0.0"
                    c.fill = PatternFill("solid", fgColor="C6EFCE" if c.value > 0 else "FFC7CE")
            r += len(grid) + 1
        ws.column_dimensions["A"].width = 34

        ws = wb.create_sheet("Сценарии и МК", 4)
        cols = ["Сценарий", "Цена", "Объём", "OPEX", "CAPEX", "WACC", "Задержка", "NPV", "IRR", "PI", "Окупаемость", "Дисконт. окупаемость"]
        _hdr(ws, 1, cols)
        for i, s in enumerate(o["scenarios"], 2):
            for j, k in enumerate(cols, 1):
                c = ws.cell(i, j, _f(s[k])); c.number_format = "0.0%" if k in ("WACC", "IRR") else "#,##0.00"
        mc = o["mc"]; r = len(o["scenarios"]) + 4
        ws.cell(r, 1, f"Монте-Карло, {mc['n']:,} прогонов").font = Font(name=F, bold=True); r += 1
        for lab, v in (("Ожидаемый NPV", mc["mean"]), ("Стандартное отклонение", mc["std"]), ("P5", mc["p5"]), ("P50 (медиана)", mc["p50"]),
                       ("P95", mc["p95"]), ("Вероятность NPV < 0", mc["prob_loss"]), ("CVaR 5% (средний NPV в худших 5%)", mc["cvar5"])):
            ws.cell(r, 1, lab); ws.cell(r, 2, v).number_format = "0.0%" if "Вероятн" in lab else "#,##0.00"; r += 1
        r += 1; ws.cell(r, 1, "Вклад драйверов (ранговая корреляция с NPV)").font = Font(name=F, bold=True); r += 1
        for k, v in mc["importance"].items():
            ws.cell(r, 1, k); ws.cell(r, 2, v).number_format = "+0.00;-0.00"; r += 1
        r += 1; ws.cell(r, 1, "Параметры распределений").font = Font(name=F, bold=True); r += 1
        for k, v in mc["params"].items():
            ws.cell(r, 1, k); ws.cell(r, 2, str(v)); r += 1
        for col, w in zip("ABCDEFGHIJKL", (34, 12, 10, 10, 10, 10, 10, 14, 10, 10, 12, 14)): ws.column_dimensions[col].width = w

    # --- сопоставление строк ---
    ws = wb.create_sheet("Сопоставление")
    _hdr(ws, 1, ["Показатель", "Найденная строка модели", "Сумма за период"])
    from analysis.extract import ITEMS
    for i, (k, l) in enumerate(o["mapping"].items(), 2):
        ws.cell(i, 1, ITEMS[k][0]); ws.cell(i, 2, l.title if l else "не найдено"); ws.cell(i, 3, sum(l.values) if l else None)
    ws.column_dimensions["A"].width = 45; ws.column_dimensions["B"].width = 80
    for s in wb.worksheets:
        for row in s.iter_rows():
            for c in row:
                if c.font and c.font.name != F: c.font = Font(name=F, bold=c.font.b, italic=c.font.i, color=c.font.color, size=c.font.sz)
    wb.save(path)


def to_json(o):
    au = o.get("audit"); m = o.get("metrics")
    return json.dumps({
        "model": o["file"], "decision": o["decision"],
        "metrics": {k: _f(v) for k, v in (m or {}).items() if not isinstance(v, np.ndarray)},
        "audit_status": au["status"] if au else None,
        "checks": [{"id": r.id, "name": r.name, "status": r.status, "evidence": r.evidence, "findings": [f.__dict__ for f in r.findings]}
                   for r in (au["results"] if au else [])],
        "monte_carlo": {k: v for k, v in (o.get("mc") or {}).items() if k not in ("npv", "irr")},
    }, ensure_ascii=False, indent=2, default=str)
