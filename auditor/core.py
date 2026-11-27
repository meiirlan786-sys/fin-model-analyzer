"""Ядро: загрузка модели (формулы + значения), разбор формул, граф зависимостей."""
import re, warnings, zipfile, datetime as dt
from collections import defaultdict
from dataclasses import dataclass, field
from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import get_column_letter as L, column_index_from_string as CI
from openpyxl.worksheet.formula import ArrayFormula

warnings.filterwarnings("ignore")
CELL = r"\$?[A-Z]{1,3}\$?\d+"
REF_RE = re.compile(rf"^(?:(?:'([^']+)'|([^'!\[\]]+))!)?({CELL})(?::({CELL}))?$")
ERRORS = ("#REF!", "#DIV/0!", "#N/A", "#VALUE!", "#NAME?", "#NUM!", "#NULL!")


def split_cell(a):
    m = re.match(r"\$?([A-Z]{1,3})\$?(\d+)$", a)
    return CI(m.group(1)), int(m.group(2))


@dataclass
class Ref:
    sheet: str
    c1: int
    r1: int
    c2: int
    r2: int
    raw: str
    is_range: bool

    def cells(self, cap=4000):
        n = (self.c2 - self.c1 + 1) * (self.r2 - self.r1 + 1)
        if n > cap:
            return []
        return [(self.sheet, c, r) for c in range(self.c1, self.c2 + 1) for r in range(self.r1, self.r2 + 1)]


@dataclass
class Cfg:
    d: dict
    def __getattr__(self, k):
        return self.d[k]
    def __getitem__(self, k):
        return self.d[k]


class Model:
    def __init__(self, path, cfg):
        self.path = path
        self.cfg = cfg if isinstance(cfg, dict) else cfg
        self.wf = load_workbook(path)                    # формулы
        self.wv = load_workbook(path, data_only=True)    # значения
        self.sheets = self.wf.sheetnames
        t = cfg["timeline"]
        self.first_col, self.years_row, self.dates_row = t["first_col"], t["years_row"], t["dates_row"]
        self.last_col = self._detect_last_col()
        self.timeline_sheets = [s for s in self.sheets if s not in t["skip_sheets"] and self._has_years(s)]
        self._array_members = self._collect_array_members()
        self._formulas = None
        self._graph = None

    # ---------- базовые утилиты ----------
    def val(self, sheet, c, r):
        try:
            return self.wv[sheet].cell(r, c).value
        except KeyError:
            return None

    def raw(self, sheet, c, r):
        return self.wf[sheet].cell(r, c).value

    @staticmethod
    def ftext(v):
        if isinstance(v, ArrayFormula):
            return v.text
        return v if isinstance(v, str) and v.startswith("=") else None

    def _has_years(self, s):
        v = self.val(s, self.first_col, self.years_row)
        if isinstance(v, (int, float)) and 1990 < v < 2200:
            return True
        # лист с шапкой-формулой YEAR(...), но без рассчитанных дат: тоже временная шкала (и кандидат на S-02)
        return bool(self.ftext(self.raw(s, self.first_col, self.years_row)))

    def _detect_last_col(self):
        s = self.cfg["timeline"]["reference_sheet"]
        last = self.first_col
        for c in range(self.first_col, self.first_col + 60):
            v = self.val(s, c, self.years_row)
            if isinstance(v, (int, float)):
                last = c
            else:
                break
        return last

    def _collect_array_members(self):
        mem = set()
        for ws in self.wf:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, ArrayFormula) and c.value.ref:
                        m = REF_RE.match(c.value.ref)
                        if m:
                            c1, r1 = split_cell(m.group(3)); c2, r2 = split_cell(m.group(4) or m.group(3))
                            for cc in range(c1, c2 + 1):
                                for rr in range(r1, r2 + 1):
                                    if (cc, rr) != (c.column, c.row):
                                        mem.add((ws.title, cc, rr))
        return mem

    def is_array_member(self, sheet, c, r):
        return (sheet, c, r) in self._array_members

    def years(self, sheet=None):
        s = sheet or self.cfg["timeline"]["reference_sheet"]
        return [self.val(s, c, self.years_row) for c in range(self.first_col, self.last_col + 1)]

    def formulas(self):
        """Все формулы: [(sheet, col, row, text)]"""
        if self._formulas is None:
            out = []
            for ws in self.wf:
                for row in ws.iter_rows():
                    for c in row:
                        t = self.ftext(c.value)
                        if t:
                            out.append((ws.title, c.column, c.row, t))
            self._formulas = out
        return self._formulas

    # ---------- имена ----------
    def name_targets(self, name):
        dn = self.wf.defined_names.get(name)
        if dn is None:
            return None
        txt = dn.attr_text or ""
        out = []
        for part in txt.split(","):
            m = REF_RE.match(part.strip())
            if m and (m.group(1) or m.group(2)):
                sh = m.group(1) or m.group(2)
                c1, r1 = split_cell(m.group(3)); c2, r2 = split_cell(m.group(4) or m.group(3))
                out.append(Ref(sh, c1, r1, c2, r2, part, bool(m.group(4))))
        return out

    def name_series(self, name):
        t = self.name_targets(name)
        if not t:
            return None
        r = t[0]
        vals = [self.val(r.sheet, c, r.r1) for c in range(r.c1, r.c2 + 1)]
        return vals

    def name_scalar(self, name):
        t = self.name_targets(name)
        if not t:
            return None
        return self.val(t[0].sheet, t[0].c1, t[0].r1)

    # ---------- поиск строк по подписи ----------
    def find_row(self, pattern, sheets=None, col=1):
        rx = re.compile(pattern, re.I)
        for s in (sheets or self.sheets):
            ws = self.wf[s]
            for r in range(1, ws.max_row + 1):
                v = ws.cell(r, col).value
                if isinstance(v, str) and rx.search(v.strip()):
                    return s, r
        return None

    def row_vals(self, sheet, r, c1=None, c2=None):
        c1 = c1 or self.first_col; c2 = c2 or self.last_col
        return [self.val(sheet, c, r) for c in range(c1, c2 + 1)]

    def series(self, key, sheet=None):
        """Числовой ряд по подписи из config.labels; None если строки нет или она пуста."""
        pat = self.cfg["labels"][key]
        hit = self.find_row(pat, [sheet] if sheet else None)
        if not hit:
            return None
        v = self.row_vals(*hit)
        nums = [x for x in v if isinstance(x, (int, float))]
        return [float(x) if isinstance(x, (int, float)) else 0.0 for x in v] if len(nums) >= len(v) // 2 and nums else None

    def scalar(self, key, sheet=None):
        pat = self.cfg["labels"][key]
        hit = self.find_row(pat, [sheet] if sheet else None)
        if not hit:
            return None
        return self.val(hit[0], 2, hit[1])

    # ---------- разбор ссылок ----------
    def parse_refs(self, sheet, text):
        """Возвращает (refs, names, literals, funcs)"""
        refs, names, lits, funcs = [], [], [], []
        try:
            toks = Tokenizer(text).items
        except Exception:
            return refs, names, lits, funcs
        stack = []
        NONDATA = {"ROW", "COLUMN", "ROWS", "COLUMNS"}      # ссылка внутри ROW(A1) — не данные, а счётчик
        for t in toks:
            if t.type == "FUNC" and t.subtype == "OPEN":
                stack.append(t.value.rstrip("(").upper()); funcs.append(stack[-1])
            elif t.type == "FUNC" and t.subtype == "CLOSE":
                if stack:
                    stack.pop()
            elif t.type == "OPERAND" and t.subtype == "NUMBER":
                lits.append((t.value, stack[-1] if stack else ""))
            elif t.type == "OPERAND" and t.subtype == "RANGE":
                if stack and stack[-1] in NONDATA:
                    continue
                v = t.value
                m = REF_RE.match(v)
                if m:
                    sh = m.group(1) or m.group(2) or sheet
                    c1, r1 = split_cell(m.group(3)); c2, r2 = split_cell(m.group(4) or m.group(3))
                    refs.append(Ref(sh, min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2), v, bool(m.group(4))))
                elif v in self.wf.defined_names:
                    names.append(v)
                    refs.extend(self.name_targets(v) or [])
        return refs, names, lits, funcs

    # ---------- граф зависимостей ----------
    def graph(self):
        """precedents[cell] = set(cells); dependents[cell] = set(cells)"""
        if self._graph is None:
            prec, dep = defaultdict(set), defaultdict(set)
            for sh, c, r, t in self.formulas():
                node = (sh, c, r)
                refs, _, _, _ = self.parse_refs(sh, t)
                for ref in refs:
                    for p in ref.cells():
                        prec[node].add(p); dep[p].add(node)
            # элементы массива зависят от якоря
            self._graph = (prec, dep)
        return self._graph

    def ancestors(self, node):
        prec, _ = self.graph()
        seen, st = set(), [node]
        while st:
            n = st.pop()
            for p in prec.get(n, ()):
                if p not in seen:
                    seen.add(p); st.append(p)
        return seen

    def find_cycle(self):
        prec, _ = self.graph()
        WHITE, GRAY, BLACK = 0, 1, 2
        color = defaultdict(int)
        for start in list(prec):
            if color[start]:
                continue
            stack = [(start, iter(prec.get(start, ())))]
            color[start] = GRAY; path = [start]
            while stack:
                n, it = stack[-1]
                nxt = next(it, None)
                if nxt is None:
                    color[n] = BLACK; stack.pop(); path.pop()
                    continue
                if color[nxt] == GRAY:
                    i = path.index(nxt)
                    return path[i:] + [nxt]
                if color[nxt] == WHITE and nxt in prec:
                    color[nxt] = GRAY; path.append(nxt)
                    stack.append((nxt, iter(prec.get(nxt, ()))))
        return None


def addr(sheet, c, r):
    return f"{sheet}!{L(c)}{r}"
