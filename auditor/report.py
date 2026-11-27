"""Генерация отчёта аудитора: Excel (Summary / Checks / Findings / Scenarios / Diff) и JSON."""
import json, datetime as dt, os
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from .registry import SEV

FONT = "Arial"
FILL = {"PASS": "C6EFCE", "FAIL": "FFC7CE", "N/A": "E7E6E6", "Critical": "FF9999", "High": "FFC7CE", "Medium": "FFEB9C", "Low": "DDEBF7",
        "OK": "C6EFCE", "WARNING": "FFEB9C", "ERROR": "FF9999"}
thin = Side(style="thin", color="BFBFBF")


def model_status(findings):
    sev = {f.severity for f in findings}
    if sev & {"Critical", "High"}: return "ERROR"
    if sev: return "WARNING"
    return "OK"


def top_fixes(findings, n=3):
    seen, out = set(), []
    for f in sorted(findings, key=lambda f: (SEV[f.severity], -len(f.where))):
        key = f.check
        if key in seen: continue
        seen.add(key); out.append(f)
        if len(out) == n: break
    return out


def _hdr(ws, row, cols):
    for i, t in enumerate(cols, 1):
        c = ws.cell(row, i, t); c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(wrap_text=True, vertical="center")


def _put(ws, r, vals, widths_wrap=()):
    for i, v in enumerate(vals, 1):
        c = ws.cell(r, i, v); c.font = Font(name=FONT, size=10); c.alignment = Alignment(wrap_text=True, vertical="top"); c.border = Border(top=thin, bottom=thin, left=thin, right=thin)


def _color(c, key):
    if key in FILL: c.fill = PatternFill("solid", fgColor=FILL[key])


def write_excel(path, model_path, results, extra=None, diff=None):
    findings = [f for r in results for f in r.findings]
    st = model_status(findings)
    wb = Workbook(); ws = wb.active; ws.title = "Summary"
    ws["A1"] = "Отчёт автоматического аудита финансовой модели"; ws["A1"].font = Font(name=FONT, size=14, bold=True)
    meta = [("Файл", os.path.basename(model_path)), ("Дата аудита", dt.datetime.now().strftime("%d.%m.%Y %H:%M")), ("Статус модели", st)]
    for i, (k, v) in enumerate(meta, 3):
        ws.cell(i, 1, k).font = Font(name=FONT, bold=True); c = ws.cell(i, 2, v); c.font = Font(name=FONT, bold=(k == "Статус модели"))
        if k == "Статус модели": _color(c, st)
    cnt = Counter(r.status for r in results); sev = Counter(f.severity for f in findings)
    r0 = 7
    ws.cell(r0, 1, "Сводка по проверкам").font = Font(name=FONT, bold=True)
    for i, (k, v) in enumerate((("PASS", cnt["PASS"]), ("FAIL", cnt["FAIL"]), ("N/A", cnt["N/A"]), ("Всего проверок", len(results))), r0 + 1):
        ws.cell(i, 1, k).font = Font(name=FONT); ws.cell(i, 2, v).font = Font(name=FONT); _color(ws.cell(i, 1), k)
    ws.cell(r0 + 6, 1, "Находки по критичности").font = Font(name=FONT, bold=True)
    for i, k in enumerate(("Critical", "High", "Medium", "Low"), r0 + 7):
        ws.cell(i, 1, k).font = Font(name=FONT); ws.cell(i, 2, sev[k]).font = Font(name=FONT); _color(ws.cell(i, 1), k)
    r = r0 + 12
    ws.cell(r, 1, "Топ-3 исправления").font = Font(name=FONT, bold=True)
    for i, f in enumerate(top_fixes(findings), 1):
        ws.cell(r + i, 1, f"{i}. [{f.severity}] {f.check}").font = Font(name=FONT)
        c = ws.cell(r + i, 2, f"{f.issue}  →  {f.fix or 'исправить по месту'}  ({f.where[:80]})"); c.font = Font(name=FONT); c.alignment = Alignment(wrap_text=True, vertical="top")
    na = [x for x in results if x.status == "N/A"]
    if na:
        ws.cell(r + 5, 1, "Ограничение аудита").font = Font(name=FONT, bold=True)
        c = ws.cell(r + 6, 1, f"{len(na)} из {len(results)} проверок не выполнены (N/A): соответствующие блоки модели пусты или не построены. "
                              "Статус модели относится только к проверенной части.")
        c.font = Font(name=FONT, italic=True); c.alignment = Alignment(wrap_text=True); ws.merge_cells(start_row=r + 6, start_column=1, end_row=r + 6, end_column=2)
        ws.row_dimensions[r + 6].height = 45
    ws.column_dimensions["A"].width = 30; ws.column_dimensions["B"].width = 110

    w2 = wb.create_sheet("Checks"); _hdr(w2, 1, ["ID", "Группа", "Проверка", "Результат", "Доказательство"])
    for i, x in enumerate(results, 2):
        _put(w2, i, [x.id, x.group, x.name, x.status, x.evidence]); _color(w2.cell(i, 4), x.status)
    for col, w in zip("ABCDE", (8, 12, 60, 11, 95)): w2.column_dimensions[col].width = w
    w2.freeze_panes = "A2"; w2.auto_filter.ref = f"A1:E{len(results) + 1}"

    w3 = wb.create_sheet("Findings"); _hdr(w3, 1, ["№", "Проверка", "Критичность", "Где", "Что не так", "Влияние", "Как исправить"])
    for i, f in enumerate(sorted(findings, key=lambda f: (SEV[f.severity], f.check)), 2):
        _put(w3, i, [i - 1, f.check, f.severity, f.where, f.issue, f.impact, f.fix]); _color(w3.cell(i, 3), f.severity)
    for col, w in zip("ABCDEFG", (5, 9, 12, 45, 70, 45, 45)): w3.column_dimensions[col].width = w
    w3.freeze_panes = "A2"; w3.auto_filter.ref = f"A1:G{len(findings) + 1}"

    if extra:
        w4 = wb.create_sheet("Scenarios"); row = 1
        cols = ["Прогон", "NPV", "Выручка Σ", "CAPEX Σ", "Добыча Σ", "Первая нефть", "Мин. остаток запасов", "Ошибок"]
        for title, key in (("Сценарии (C-01)", "scenarios"), ("Стресс-тесты (C-02)", "stress"), ("Чувствительность (C-03)", "sens")):
            if key not in extra: continue
            w4.cell(row, 1, title).font = Font(name=FONT, bold=True, size=11); row += 1
            _hdr(w4, row, cols); row += 1
            for rr in extra[key]:
                _put(w4, row, [rr["label"]] + [rr.get(k) if rr.get(k) is not None else "—" for k in cols[1:7]] + [rr["errors"]])
                for j in (3, 4, 5, 7): w4.cell(row, j).number_format = "#,##0.00"
                row += 1
            row += 1
        for i, w in enumerate((28, 12, 14, 14, 14, 14, 20, 10), 1): w4.column_dimensions[L(i)].width = w
    if diff:
        rows, total = diff
        w5 = wb.create_sheet("Версии (C-04)"); _hdr(w5, 1, ["Лист", "Ячейка", "Тип", "Было", "Стало"])
        for i, row in enumerate(rows, 2): _put(w5, i, list(row))
        w5.cell(len(rows) + 3, 1, f"Всего изменений: {total}").font = Font(name=FONT, italic=True)
        for col, w in zip("ABCDE", (26, 10, 10, 50, 50)): w5.column_dimensions[col].width = w
    wb.save(path)
    return st


def write_json(path, model_path, results, status):
    json.dump({"model": os.path.basename(model_path), "status": status, "checks": [
        {"id": r.id, "group": r.group, "name": r.name, "status": r.status, "evidence": r.evidence,
         "findings": [f.__dict__ for f in r.findings]} for r in results]}, open(path, "w"), ensure_ascii=False, indent=2)
