"""Извлечение данных из ЛЮБОЙ Excel-модели: поиск временной шкалы и ключевых строк по подписям (EN/RU).

Идея: модель — это набор строк «подпись | единицы | значения по годам». Мы индексируем все такие строки,
а затем по словарю синонимов находим выручку, затраты, CAPEX, налоги, FCF, баланс и т.д.
Пользователь может переопределить любое сопоставление в веб-интерфейсе (mapping).
"""
import re, datetime as dt
from collections import Counter
from dataclasses import dataclass, field
from typing import Dict, List, Optional
from openpyxl import load_workbook


@dataclass
class Line:
    key: str            # "Лист!строка"
    sheet: str
    row: int
    label: str
    unit: str
    values: List[float]         # выровнено по общей шкале лет (0.0, если года на листе нет)
    nonzero: int
    named: Optional[str] = None

    @property
    def title(self):
        u = f" [{self.unit}]" if self.unit else ""
        return f"{self.sheet}!{self.row} — {self.label}{u}"


# ---- словарь показателей: ключ -> (описание, [регулярные выражения по убыванию приоритета], тип) ----
# тип: flow — поток по годам; rate — ставка (доля); stock — остаток на конец периода
ITEMS = {
    "revenue":      ("Выручка", [r"^total revenue", r"^(oil |net |gross )?revenue", r"^net sales|^sales$|^turnover", r"выручк|доход.* от реализац"], "flow"),
    "cogs":         ("Себестоимость (cost of sales)", [r"^cost of (sales|goods sold|revenue)", r"^cogs", r"себестоимост"], "flow"),
    "opex":         ("Операционные затраты (OPEX)", [r"^total operating cost", r"^total opex|^operating (expenses|costs)", r"^total cost$|^sg&a|^selling, general", r"операционн.*(расход|затрат)|коммерческ.*расход|управленческ.*расход"], "flow"),
    "fiscal":       ("Прочие налоги и платежи (роялти, НДПИ, пошлины)", [r"^total (petroleum )?fiscal charges", r"royalt|mineral extraction|export duty", r"ндпи|роялти|рентн"], "flow"),
    "ebitda":       ("EBITDA", [r"^(project )?ebitda(?! margin)", r"^ebitda"], "flow"),
    "depreciation": ("Амортизация (D&A)", [r"^total depreciation", r"^depreciation, depletion|^d&a|^dd&a", r"^depreciation", r"амортизац"], "flow"),
    "interest":     ("Процентные расходы", [r"^(net )?interest expense", r"^total interest", r"процент.*расход"], "flow"),
    "tax":          ("Налог на прибыль", [r"^cit without leverage", r"^cit paid", r"^income tax", r"^corporate income tax(?! rate)", r"налог на прибыль"], "flow"),
    "net_income":   ("Чистая прибыль", [r"^net (income|profit)(?! margin| check)", r"чистая прибыль"], "flow"),
    "wc_change":    ("Изменение оборотного капитала (ΔNWC)", [r"^change in (net )?working capital", r"изменени.*оборотн"], "flow"),
    "capex":        ("Капитальные затраты (CAPEX)", [r"^cash (project )?capex|^cash capital expenditure", r"^total capex", r"^capital expenditure|^capex$", r"капитальн.*(затрат|вложен)|капвложен"], "flow"),
    "fcf":          ("Свободный денежный поток (FCF, из модели)", [r"^free cash flow", r"^unlevered free cash flow|^fcf", r"свободн.*денежн"], "flow"),
    "production":   ("Объём производства / добычи", [r"^gross oil production", r"^oil sales volume|^production volume|^sales volume", r"^production$", r"объ[её]м (добычи|производства|продаж)"], "flow"),
    "total_assets": ("Итого активы", [r"^total assets", r"итого актив|баланс актив"], "stock"),
    "total_equity": ("Итого капитал", [r"^total (stockholders'? |shareholders'? )?equity$", r"^total equity", r"итого капитал|собственный капитал"], "stock"),
    "total_liab":   ("Итого обязательства", [r"^total liabilities$", r"итого обязательств"], "stock"),
    "debt":         ("Долг", [r"^debt ending balance", r"^long-term debt|^total debt|^borrowings", r"кредит|займ"], "stock"),
    "cash":         ("Денежные средства", [r"^cash (and cash equivalents|ending balance|on hand ending)", r"денежные средства"], "stock"),
    "cur_assets":   ("Оборотные активы", [r"^total current assets", r"оборотн.*актив"], "stock"),
    "cur_liab":     ("Краткосрочные обязательства", [r"^total current liabilities", r"краткосрочн.*обязательств"], "stock"),
    "wacc":         ("Ставка дисконтирования (WACC)", [r"^project wacc", r"^wacc$", r"discount rate|wacc", r"ставка дисконт|wacc"], "rate"),
    "reserves":     ("Запасы / ресурсная база", [r"^2p recoverable reserves$|^opening 2p", r"reserves", r"запас"], "stock"),
    "model_npv":    ("NPV из модели", [r"^(project )?npv$|^project npv", r"^net present value", r"чистая приведенн|^npv"], "scalar"),
    "model_irr":    ("IRR из модели", [r"^(project )?irr$|^project irr", r"internal rate", r"внутренн.*норм|^irr"], "scalar"),
}

MONEY_UNITS = re.compile(r"(kzt|usd|eur|rub|тенге|руб|долл|\$|€|bn|mn|млн|млрд|тыс|m$|k$)", re.I)


def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def find_timeline(ws, max_row=40, max_col=12):
    """Ищет строку лет: >=3 подряд идущих целых 1990..2200 с шагом 1. Возвращает (row, first_col, [years])."""
    best = None
    for r in range(1, min(ws.max_row, max_row) + 1):
        for c in range(1, max_col + 1):
            v = ws.cell(r, c).value
            if not (_num(v) and float(v).is_integer() and 1990 < v < 2200):
                if isinstance(v, (dt.datetime, dt.date)) and c <= max_col:
                    pass
                continue
            ys = [int(v)]
            cc = c + 1
            while True:
                w = ws.cell(r, cc).value
                if _num(w) and w == ys[-1] + 1:
                    ys.append(int(w)); cc += 1
                else:
                    break
            if len(ys) >= 3 and (best is None or len(ys) > len(best[2])):
                best = (r, c, ys)
            break   # первая числовая ячейка-год в строке — проверили
    if best:
        return best
    # запасной вариант: строка дат на 31 декабря
    for r in range(1, min(ws.max_row, max_row) + 1):
        for c in range(1, max_col + 1):
            v = ws.cell(r, c).value
            if isinstance(v, dt.datetime):
                ys = [v.year]; cc = c + 1
                while isinstance(ws.cell(r, cc).value, dt.datetime) and ws.cell(r, cc).value.year == ys[-1] + 1:
                    ys.append(ws.cell(r, cc).value.year); cc += 1
                if len(ys) >= 3:
                    return (r, c, ys)
                break
    return None


LABEL_COLS = 5          # подписи ищем в первых колонках (A…E), а не только в A


def _is_label(v):
    """Текст-подпись: есть буквы и это не код вида «1.2» / «A»."""
    return isinstance(v, str) and len(v.strip()) > 2 and re.search(r"[A-Za-zА-Яа-яЁё]", v) is not None


def row_label(ws, r, stop_col):
    """Подпись и единицы строки, где бы они ни стояли левее данных.
    Подпись — первый текст в колонках A…E (до начала данных), единицы — последний короткий текст после неё."""
    texts = [(c, ws.cell(r, c).value.strip()) for c in range(1, min(stop_col, LABEL_COLS + 1))
             if isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.strip()]
    labels = [(c, t) for c, t in texts if _is_label(t)]
    if not labels:
        return None, "", None
    c_lab, lab = labels[0]
    after = [t for c, t in texts if c > c_lab and len(t) <= 25]
    return lab, (after[-1] if after else ""), c_lab


class ModelData:
    """Индекс всех числовых строк модели, выровненных по общей шкале лет."""

    def __init__(self, path):
        self.path = path
        self.wb = load_workbook(path, data_only=True)
        self.sheets = self.wb.sheetnames
        self.timelines = {}
        for ws in self.wb:
            t = find_timeline(ws)
            if t:
                self.timelines[ws.title] = t
        # общая шкала: самый длинный ряд лет, при равенстве — самый частый
        if self.timelines:
            cnt = Counter(tuple(t[2]) for t in self.timelines.values())
            self.years = list(max(cnt, key=lambda k: (len(k), cnt[k])))
        else:
            self.years = []
        self.named = self._named_rows()
        self.lines: List[Line] = []
        self.scalars: List[Line] = []
        self._index()
        self.currency = self._dominant_unit()
        self.meta = self._meta()

    # --- именованные диапазоны: (лист, строка) -> имя ---
    def _named_rows(self):
        out = {}
        rx = re.compile(r"^'?([^'!]+)'?!\$?[A-Z]{1,3}\$?(\d+)(?::\$?[A-Z]{1,3}\$?(\d+))?$")
        try:
            items = list(self.wb.defined_names.items())
        except Exception:
            items = []
        for name, dn in items:
            m = rx.match((dn.attr_text or "").strip())
            if m and (m.group(3) is None or m.group(3) == m.group(2)):
                out[(m.group(1), int(m.group(2)))] = name
        return out

    def _index(self):
        ypos = {y: i for i, y in enumerate(self.years)}
        for s, (yr, c0, ys) in self.timelines.items():
            ws = self.wb[s]
            for r in range(yr + 1, ws.max_row + 1):
                lab, unit, _ = row_label(ws, r, c0)
                if not lab:
                    continue
                vals = [0.0] * len(self.years); n_num = 0; nz = 0
                for j, y in enumerate(ys):
                    v = ws.cell(r, c0 + j).value
                    if _num(v) and y in ypos:
                        vals[ypos[y]] = float(v); n_num += 1
                        if abs(v) > 1e-12: nz += 1
                if n_num >= max(2, len(ys) // 2):
                    self.lines.append(Line(f"{s}!{r}", s, r, lab, unit, vals, nz, self.named.get((s, r))))
        # скаляры (итоговые листы без шкалы): подпись в одной из первых колонок, число в следующих двух
        for ws in self.wb:
            for r in range(1, min(ws.max_row, 400) + 1):
                lab, _, c_lab = row_label(ws, r, LABEL_COLS + 1)
                if not lab:
                    continue
                for c in (c_lab + 1, c_lab + 2):
                    v = ws.cell(r, c).value
                    if _num(v):
                        self.scalars.append(Line(f"{ws.title}!{r}", ws.title, r, lab, "", [float(v)], 1, self.named.get((ws.title, r))))
                        break

    def _dominant_unit(self):
        c = Counter(l.unit for l in self.lines if l.unit and MONEY_UNITS.search(l.unit) and l.nonzero)
        return c.most_common(1)[0][0] if c else ""

    def _meta(self):
        meta = {}
        for ws in self.wb.worksheets[:2]:
            for r in range(1, min(ws.max_row, 40) + 1):
                a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
                if isinstance(a, str) and b is not None and not isinstance(b, (list, tuple)):
                    meta.setdefault(a.strip(), b)
        return meta

    # ---------- поиск ----------
    def candidates(self, item):
        desc, pats, kind = ITEMS[item]
        pool = self.scalars if kind == "scalar" else self.lines
        if kind == "rate":       # ставка может быть задана одной ячейкой без временной шкалы
            pool = self.lines + [l for l in self.scalars if 0 < l.values[0] < 0.6]
        out = []
        for l in pool:
            lab = l.label.lower()
            for pi, p in enumerate(pats):
                if re.search(p, lab, re.I):
                    out.append((pi, l)); break
        return out

    def _score(self, item, pi, l):
        kind = ITEMS[item][2]
        s = -pi * 10                                   # ранний шаблон = точнее
        s += 25 if l.nonzero else -50                  # строка с данными
        s += 8 if l.named else 0
        s += 4 if "total" in l.label.lower() or "итого" in l.label.lower() else 0
        if kind in ("flow", "stock") and self.currency:
            s += 6 if l.unit == self.currency else (-4 if l.unit and MONEY_UNITS.search(l.unit) else 0)
        if kind == "rate":
            v = [x for x in l.values if x]
            s += 20 if v and all(0 < x < 0.6 for x in v) else -60
            s += 5 if "selected" in l.label.lower() or not re.search(r"downside|upside|base", l.label, re.I) else -15
        if kind == "scalar":
            s += 5
        if re.search(r"\b(downside|upside|base)\b", l.label, re.I) and kind != "scalar":
            s -= 12                                    # сценарные варианты вводных — не выбранное значение
        if item in ("revenue",) and re.search(r"per |price|цена", l.label, re.I):
            s -= 40
        return s

    def detect(self):
        """Автоматическое сопоставление: item -> Line | None."""
        m = {}
        for item in ITEMS:
            cs = self.candidates(item)
            if not cs:
                m[item] = None; continue
            pi, best = max(cs, key=lambda x: self._score(item, *x))
            m[item] = best if self._score(item, pi, best) > -40 else None
        return m

    def line(self, key):
        for l in self.lines + self.scalars:
            if l.key == key:
                return l
        return None

    def options(self):
        """Все строки с данными — для ручного сопоставления в интерфейсе."""
        return [l for l in self.lines if l.nonzero]

    # ---------- описание структуры ----------
    def structure(self, wf=None):
        """Классификация листов: вводные / расчёт / отчёты / результаты."""
        rows = []
        for s in self.sheets:
            ws = self.wb[s]
            n_lines = sum(1 for l in self.lines if l.sheet == s)
            n_data = sum(1 for l in self.lines if l.sheet == s and l.nonzero)
            n_f = n_c = 0
            if wf is not None:
                for row in wf[s].iter_rows():
                    for c in row:
                        v = c.value
                        if isinstance(v, str) and v.startswith("="): n_f += 1
                        elif hasattr(v, "text"): n_f += 1
                        elif _num(v): n_c += 1
            low = s.lower()
            if re.search(r"cover|title|титул|lists|списк", low): kind = "Служебный"
            elif re.search(r"assum|input|вводн|допущ", low): kind = "Вводные"
            elif re.search(r"result|summary|итог|dashboard|резюм", low): kind = "Результаты"
            elif re.search(r"balance|income|cash_flow_statement|statement|баланс|опу|оддс|отч", low): kind = "Отчётность"
            elif re.search(r"dcf|wacc|valuation|оценк|npv", low): kind = "Оценка"
            else: kind = "Расчёт"
            fill = "пустой" if n_lines and not n_data else ("заполнен" if n_data else "—")
            rows.append({"Лист": s, "Тип": kind, "Строк с рядами": n_lines, "Строк с данными": n_data,
                         "Формул": n_f, "Констант": n_c, "Состояние": fill, "Шкала": f"{self.timelines[s][2][0]}–{self.timelines[s][2][-1]}" if s in self.timelines else "—"})
        return rows
